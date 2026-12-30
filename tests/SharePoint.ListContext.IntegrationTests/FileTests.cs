using System.Text;
using Microsoft.Extensions.DependencyInjection;
using PnP.Core.Model.SharePoint;
using PnP.Core.QueryModel;
using PnP.Core.Services;

namespace SharePoint.Lists.IntegrationTests;

/// <summary>A file of the library that customer Site 1 came with, mapped by hand as the guide to files does it.</summary>
public sealed class ItFile
{
    public int Id { get; set; }
    public string? FileName { get; set; }
    public string? Title { get; set; }
    public string? ContentTypeId { get; set; }
}

public class ItFilesContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<ItFile> Files { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model) =>
        model.Entity<ItFile>()
            .ToList("Shared Documents")
            .InSiteRole("CustomerSite")
            .HasColumnName(f => f.FileName, "FileLeafRef")
            .HasReadOnlyColumn(f => f.FileName);
}

public sealed class ItFilesAndFoldersContext(ListContextOptions options) : ItFilesContext(options)
{
    protected override void OnModelCreating(ListModelBuilder model)
    {
        base.OnModelCreating(model);
        model.Entity<ItFile>().Scope(ListScope.ItemsAndFolders);
    }
}

/// <summary>A file or a folder of the same library, with nothing that tells which of them it is.</summary>
public sealed class ItUntoldFile
{
    public int Id { get; set; }
    public string? FileName { get; set; }
}

public sealed class ItUntoldFilesContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<ItUntoldFile> Files { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model) =>
        model.Entity<ItUntoldFile>()
            .ToList("Shared Documents")
            .InSiteRole("CustomerSite")
            .Scope(ListScope.ItemsAndFolders)
            .HasColumnName(f => f.FileName, "FileLeafRef")
            .HasReadOnlyColumn(f => f.FileName);
}

/// <summary>What a form brings back of a file: which one, and in which version. Nothing tells whether it is a folder.</summary>
public sealed class ItPostedFile
{
    public int Id { get; set; }
    public string? FileName { get; set; }
    public int? Version { get; set; }
}

public sealed class ItPostedFilesContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<ItPostedFile> Files { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model) =>
        model.Entity<ItPostedFile>()
            .ToList("Shared Documents")
            .InSiteRole("CustomerSite")
            .Scope(ListScope.ItemsAndFolders)
            .HasVersion(f => f.Version)
            .HasColumnName(f => f.FileName, "FileLeafRef")
            .HasReadOnlyColumn(f => f.FileName);
}

/// <summary>The columns of files, in the document library of customer Site 1, whose content PnP.Core puts there.</summary>
[Collection(CrossSitesCollection.Name)]
public sealed class FileTests(CrossSites sites, ITestOutputHelper output) : IAsyncLifetime
{
    /// <summary>What every document set's content type starts with, by SharePoint's own ids.</summary>
    private const string DocumentSet = "0x0120D520";

    private readonly Tenant _tenant = new(output, services => services
        .AddListContext<ItFilesContext>(options => options.BindSiteRole("CustomerSite", sites.Customer1))
        .AddListContext<ItFilesAndFoldersContext>(options => options.BindSiteRole("CustomerSite", sites.Customer1))
        .AddListContext<ItUntoldFilesContext>(options => options.BindSiteRole("CustomerSite", sites.Customer1))
        .AddListContext<ItPostedFilesContext>(options => options.BindSiteRole("CustomerSite", sites.Customer1))
        .AddListContext<ItNotesContext>(options => options.BindSiteRole("Hub", sites.Hub)));

    public Task InitializeAsync() => Task.CompletedTask;

    public async Task DisposeAsync() => await _tenant.DisposeAsync();

    [TenantFact]
    public async Task Files_are_queried_changed_and_removed_like_items_but_not_added()
    {
        using var site = await _tenant.PnPContextAsync(sites.Customer1);
        var library = await site.Web.Lists.GetByServerRelativeUrlAsync($"{sites.Customer1.AbsolutePath}/Shared Documents", l => l.RootFolder);
        foreach (var name in new[] { "plain-one.txt", "plain-two.txt" })
        {
            using var content = new MemoryStream(Encoding.UTF8.GetBytes(name));
            await library.RootFolder.Files.AddAsync(name, content);
        }

        await using var context = _tenant.Context<ItFilesContext>();
        await context.ValidateModelAsync();
        Assert.Equal(["plain-one.txt", "plain-two.txt"], (await context.Files.Where(f => f.FileName!.StartsWith("plain-")).ToListAsync()).Select(f => f.FileName).Order());
        var one = await context.Files.SingleAsync(f => f.FileName == "plain-one.txt");
        one.Title = "The first";
        context.Files.Update(one, f => f.Title);
        await context.SaveChangesAsync();
        Assert.Equal("plain-one.txt", (await context.Files.SingleAsync(f => f.Title == "The first")).FileName);

        // What PnP.Core changes on the item is a change like anybody else's.
        var file = await site.Web.GetFileByServerRelativeUrlAsync($"{sites.Customer1.AbsolutePath}/Shared Documents/plain-one.txt", f => f.ListItemAllFields);
        file.ListItemAllFields["Title"] = "Changed through PnP.Core";
        await file.ListItemAllFields.UpdateAsync();
        one.Title = "The first again";
        context.Files.Update(one, f => f.Title);
        Assert.True(Assert.Single((await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync())).Changes).IsVersionConflict);
        context.DiscardPendingChange(one);

        // Every library requires the name, and no Add to one is ever saved, so that is not how this Site differs.
        Assert.Empty(await context.GetModelDeviationsAsync());
        var added = new ItFile { Title = "No content" };
        context.Files.Add(added);
        Assert.Contains("Cannot add", (await Assert.ThrowsAsync<InvalidOperationException>(() => context.SaveChangesAsync())).Message);
        context.DiscardPendingChange(added);

        context.Files.RemoveRange(await context.Files.Where(f => f.FileName!.StartsWith("plain-")).ToListAsync());
        await context.SaveChangesAsync();
        Assert.False(await context.Files.AnyAsync(f => f.FileName!.StartsWith("plain-")));
        Assert.Null(await site.Web.GetFileByServerRelativeUrlOrDefaultAsync($"{sites.Customer1.AbsolutePath}/Shared Documents/plain-one.txt"));
    }

    /// <summary>Checked out by the app itself. <c>TwoUsersTests</c> has somebody else check a file out.</summary>
    [TenantFact]
    public async Task A_file_that_the_app_has_checked_out_itself_is_updated()
    {
        using var site = await _tenant.PnPContextAsync(sites.Customer1);
        var library = await site.Web.Lists.GetByServerRelativeUrlAsync($"{sites.Customer1.AbsolutePath}/Shared Documents", l => l.RootFolder);
        using var content = new MemoryStream(Encoding.UTF8.GetBytes("checked out"));
        var file = await library.RootFolder.Files.AddAsync("checked-out.txt", content);
        await file.CheckoutAsync();
        await using var context = _tenant.Context<ItFilesContext>();
        var item = await context.Files.SingleAsync(f => f.FileName == "checked-out.txt");

        item.Title = "Changed while it is checked out";
        context.Files.Update(item, f => f.Title);
        var failure = await Record.ExceptionAsync(() => context.SaveChangesAsync());
        output.WriteLine($"The update: {failure?.ToString() ?? "saved"}");

        Assert.Null(failure);
        Assert.Equal(item.Title, (await context.Files.FindAsync(item.Id))!.Title);
    }

    [TenantFact]
    public async Task An_attachment_that_PnP_Core_adds_gives_the_item_a_new_version()
    {
        var run = Guid.NewGuid().ToString("N")[..8];
        await using var context = _tenant.Context<ItNotesContext>();
        var note = new ItNote { Title = $"{run} with an attachment", Code = $"{run}-1" };
        context.Notes.Add(note);
        await context.SaveChangesAsync();
        using (var hub = await _tenant.PnPContextAsync(sites.Hub))
        {
            var notes = await hub.Web.Lists.GetByTitleAsync("ItNotes");
            var item = await notes.Items.GetByIdAsync(note.Id, i => i.AttachmentFiles);
            using var content = new MemoryStream(Encoding.UTF8.GetBytes("attached"));
            await item.AttachmentFiles.AddAsync("attached.txt", content);
        }

        note.Amount = 1;
        context.Notes.Update(note, n => n.Amount);
        Assert.True(Assert.Single((await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync())).Changes).IsVersionConflict);

        context.DiscardPendingChange(note);
        var again = (await context.Notes.FindAsync(note.Id))!;
        again.Amount = 1;
        context.Notes.Update(again, n => n.Amount);
        Assert.Equal(1, await context.SaveChangesAsync());
    }

    [TenantFact]
    public async Task A_document_set_comes_as_an_item_in_either_scope_and_a_folder_only_where_asked_for()
    {
        using (var site = await _tenant.PnPContextAsync(sites.Customer1))
        {
            var (library, documentSet) = await LibraryWithDocumentSetsAsync(site);
            await AddFolderAsync(library, "set-one", documentSet, "set-content.txt");
            await library.RootFolder.Folders.AddAsync("set-folder");
        }

        await using var both = _tenant.Context<ItFilesAndFoldersContext>();
        Assert.Equal("set-one", (await both.Files.SingleAsync(f => f.ContentTypeId!.StartsWith(DocumentSet))).FileName);
        Assert.Equal(["set-folder", "set-one"], (await both.Files.Where(f => f.ContentTypeId!.StartsWith("0x0120")).ToListAsync()).Select(f => f.FileName).Where(n => n!.StartsWith("set-", StringComparison.Ordinal)).Order());

        await using var context = _tenant.Context<ItFilesContext>();
        Assert.Equal(["set-content.txt", "set-one"], (await context.Files.Where(f => f.FileName!.StartsWith("set-")).ToListAsync()).Select(f => f.FileName).Order());

        // As the guide to files has it, for files only.
        foreach (var files in new[] { both.Files, context.Files })
        {
            Assert.Equal("set-content.txt", (await files.SingleAsync(f => f.FileName!.StartsWith("set-") && f.ContentTypeId!.StartsWith("0x0101"))).FileName);
        }
    }

    /// <summary>What the guide to saving says of removing a folder or a document set.</summary>
    [TenantTheory]
    [InlineData("removed-set", true)]
    [InlineData("removed-folder", false)]
    public async Task A_folder_goes_and_comes_back_with_the_file_in_it_and_is_deleted_for_good_only_if_the_code_says_so(string name, bool isDocumentSet)
    {
        using var site = await _tenant.PnPContextAsync(sites.Customer1);
        var (library, documentSet) = await LibraryWithDocumentSetsAsync(site);
        var file = $"{name}.txt";
        await AddFolderAsync(library, name, isDocumentSet ? documentSet : null, file);
        await using var context = _tenant.Context<ItUntoldFilesContext>();
        var folder = await context.Files.SingleAsync(f => f.FileName == name);

        context.Files.Remove(folder, permanently: true);
        var refused = await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync());
        Assert.Contains($"ItUntoldFile item {folder.Id} in List Shared Documents", refused.Message);
        Assert.Contains("it is a folder or a document set", refused.Message);
        Assert.Equal([name, file], await ThereAsync());
        context.DiscardPendingChange(folder);

        context.Files.Remove(folder);
        Assert.Equal(1, await context.SaveChangesAsync());
        Assert.Empty(await ThereAsync());
        var recycled = await InRecycleBinAsync();
        var inBin = recycled.Select(item => $"{item.LeafName}: {item.ItemType}").ToList();
        output.WriteLine($"In the recycle bin: {string.Join(", ", inBin)}");

        await recycled.Single(item => item.LeafName == name).RestoreAsync();
        Assert.Equal([name, file], await ThereAsync());
        var content = await site.Web.GetFileByServerRelativeUrlAsync($"{sites.Customer1.AbsolutePath}/Shared Documents/{name}/{file}");
        Assert.Equal($"Content of {file}", Encoding.UTF8.GetString(await content.GetContentBytesAsync()));

        // The version that is sent is the folder's, so what somebody else does to the file in the meantime goes unnoticed.
        var restored = await context.Files.SingleAsync(f => f.FileName == name);
        Assert.Equal(folder.Id, restored.Id);
        await using (var theirs = _tenant.Context<ItFilesContext>())
        {
            var inIt = await theirs.Files.SingleAsync(f => f.FileName == file);
            inIt.Title = "Changed by someone else";
            theirs.Files.Update(inIt, f => f.Title);
            await theirs.SaveChangesAsync();
        }

        context.Files.Remove(restored, permanently: true, recursive: true);
        Assert.Equal(1, await context.SaveChangesAsync());
        Assert.Empty(await ThereAsync());
        Assert.Empty(await InRecycleBinAsync());

        // The file had no entry of its own.
        Assert.Equal([$"{name}: Folder"], inBin);

        async Task<IEnumerable<string?>> ThereAsync() =>
            (await context.Files.Where(f => f.FileName!.StartsWith(name)).ToListAsync()).Select(f => f.FileName).Order(StringComparer.Ordinal);

        async Task<List<IRecycleBinItem>> InRecycleBinAsync() =>
            (await site.Web.GetAsync(w => w.RecycleBin)).RecycleBin.AsRequested().Where(item => item.LeafName.StartsWith(name, StringComparison.Ordinal)).ToList();
    }

    /// <summary>What the guide to saving says of an object from a form: SharePoint is asked, and tells a folder from a file, and of one that is gone nothing.</summary>
    [TenantFact]
    public async Task Of_what_a_form_names_a_folder_is_not_deleted_for_good_and_a_file_is_and_one_that_is_gone_is_not_found()
    {
        using var site = await _tenant.PnPContextAsync(sites.Customer1);
        var (library, documentSet) = await LibraryWithDocumentSetsAsync(site);
        await AddFolderAsync(library, "posted-set", documentSet, "posted-in-set.txt");
        await AddFolderAsync(library, "posted-folder", null, "posted-in-folder.txt");
        foreach (var name in new[] { "posted-gone.txt", "posted-recycled.txt" })
        {
            using var content = new MemoryStream(Encoding.UTF8.GetBytes(name));
            await library.RootFolder.Files.AddAsync(name, content);
        }

        await using var context = _tenant.Context<ItPostedFilesContext>();
        var there = await ThereAsync();
        Assert.Equal(6, there.Count);
        foreach (var folder in new[] { "posted-set", "posted-folder" })
        {
            // A fresh List Context, as for each request to a web application.
            await using var request = _tenant.Context<ItPostedFilesContext>();
            request.Files.RemoveRange([Posted(folder), Posted("posted-gone.txt")], permanently: true);
            var refused = await Assert.ThrowsAsync<InvalidChangeException>(() => request.SaveChangesAsync());
            Assert.Contains($"ItPostedFile item {there[folder].Id} in List Shared Documents", refused.Message);
            Assert.Contains("it is a folder or a document set", refused.Message);
        }

        Assert.Equal(there.Keys, (await ThereAsync()).Keys);

        await using (var request = _tenant.Context<ItPostedFilesContext>())
        {
            request.Files.Remove(Posted("posted-gone.txt"), permanently: true);
            request.Files.Remove(Posted("posted-recycled.txt"));
            Assert.Equal(2, await request.SaveChangesAsync());
        }

        await using (var request = _tenant.Context<ItPostedFilesContext>())
        {
            request.Files.RemoveRange([Posted("posted-gone.txt"), Posted("posted-recycled.txt"), Posted("posted-in-set.txt")], permanently: true);
            var error = await Assert.ThrowsAsync<SaveChangesException>(() => request.SaveChangesAsync());
            output.WriteLine(error.Message);
            Assert.Equal([ChangeOutcome.Failed, ChangeOutcome.Failed, ChangeOutcome.Succeeded], error.Changes.Select(change => change.Outcome));
            Assert.All(error.Changes.Take(2), change => Assert.Equal(404, change.Error?.StatusCode));
        }

        Assert.Equal(["posted-folder", "posted-in-folder.txt", "posted-set"], (await ThereAsync()).Keys);

        // If it is meant, they go. The other tests find none of them in the library.
        await using (var request = _tenant.Context<ItPostedFilesContext>())
        {
            var now = await ThereAsync();
            request.Files.RemoveRange(
                new[] { "posted-set", "posted-folder" }.Select(name => new ItPostedFile { Id = now[name].Id, Version = now[name].Version }), permanently: true, recursive: true);
            Assert.Equal(2, await request.SaveChangesAsync());
        }

        Assert.Empty(await ThereAsync());

        ItPostedFile Posted(string name) => new() { Id = there[name].Id, Version = there[name].Version };

        async Task<SortedDictionary<string, ItPostedFile>> ThereAsync() =>
            new((await context.Files.Where(f => f.FileName!.StartsWith("posted-")).ToListAsync()).ToDictionary(f => f.FileName!), StringComparer.Ordinal);
    }

    /// <summary>The library, and the id that the content type of its document sets has there. The first test that asks has the Site and the library take document sets.</summary>
    private async Task<(IList Library, string DocumentSet)> LibraryWithDocumentSetsAsync(PnPContext site)
    {
        var library = await site.Web.Lists.GetByServerRelativeUrlAsync(
            $"{sites.Customer1.AbsolutePath}/Shared Documents", l => l.RootFolder, l => l.ContentTypesEnabled, l => l.ContentTypes.QueryProperties(c => c.StringId));
        if (library.ContentTypes.AsRequested().FirstOrDefault(c => c.StringId.StartsWith(DocumentSet, StringComparison.Ordinal)) is { } known)
        {
            return (library, known.StringId);
        }

        await site.Site.Features.EnableAsync(new Guid("3bae86a2-776d-499d-9db8-fa4cdc7884f8")); // Document Sets, on the site collection.
        library.ContentTypesEnabled = true;
        await library.UpdateAsync();
        return (library, (await library.ContentTypes.AddAvailableContentTypeAsync(DocumentSet)).StringId);
    }

    /// <summary>Adds a folder with a file in it to a library.</summary>
    /// <param name="library">The library.</param>
    /// <param name="name">The folder's name.</param>
    /// <param name="contentType">The id of its content type, as that of a document set; <c>null</c> for an ordinary folder.</param>
    /// <param name="file">The file's name.</param>
    private static async Task AddFolderAsync(IList library, string name, string? contentType, string file)
    {
        var folder = await library.RootFolder.Folders.AddAsync(name);
        if (contentType is not null)
        {
            await folder.ListItemAllFields.LoadAsync();
            folder.ListItemAllFields["ContentTypeId"] = contentType;
            await folder.ListItemAllFields.UpdateAsync();
        }

        using var content = new MemoryStream(Encoding.UTF8.GetBytes($"Content of {file}"));
        await folder.Files.AddAsync(file, content);
    }
}
