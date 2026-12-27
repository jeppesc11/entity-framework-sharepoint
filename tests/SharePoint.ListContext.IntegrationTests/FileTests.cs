using System.Text;
using Microsoft.Extensions.DependencyInjection;
using PnP.Core.Model.SharePoint;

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

/// <summary>The columns of files, in the document library of customer Site 1, whose content PnP.Core puts there.</summary>
[Collection(CrossSitesCollection.Name)]
public sealed class FileTests(CrossSites sites, ITestOutputHelper output) : IAsyncLifetime
{
    /// <summary>What every document set's content type starts with, by SharePoint's own ids.</summary>
    private const string DocumentSet = "0x0120D520";

    private readonly Tenant _tenant = new(output, services => services
        .AddListContext<ItFilesContext>(options => options.BindSiteRole("CustomerSite", sites.Customer1))
        .AddListContext<ItFilesAndFoldersContext>(options => options.BindSiteRole("CustomerSite", sites.Customer1))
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

        var added = new ItFile { Title = "No content" };
        context.Files.Add(added);
        Assert.Contains("Cannot add", (await Assert.ThrowsAsync<InvalidOperationException>(() => context.SaveChangesAsync())).Message);
        context.DiscardPendingChange(added);

        context.Files.RemoveRange(await context.Files.Where(f => f.FileName!.StartsWith("plain-")).ToListAsync());
        await context.SaveChangesAsync();
        Assert.False(await context.Files.AnyAsync(f => f.FileName!.StartsWith("plain-")));
        Assert.Null(await site.Web.GetFileByServerRelativeUrlOrDefaultAsync($"{sites.Customer1.AbsolutePath}/Shared Documents/plain-one.txt"));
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
            await site.Site.Features.EnableAsync(new Guid("3bae86a2-776d-499d-9db8-fa4cdc7884f8")); // Document Sets, on the site collection.
            var library = await site.Web.Lists.GetByServerRelativeUrlAsync($"{sites.Customer1.AbsolutePath}/Shared Documents", l => l.RootFolder, l => l.ContentTypesEnabled);
            library.ContentTypesEnabled = true;
            await library.UpdateAsync();
            var type = await library.ContentTypes.AddAvailableContentTypeAsync(DocumentSet);
            var set = await library.RootFolder.Folders.AddAsync("set-one");
            await set.ListItemAllFields.LoadAsync();
            set.ListItemAllFields["ContentTypeId"] = type.StringId;
            await set.ListItemAllFields.UpdateAsync();
            using var content = new MemoryStream(Encoding.UTF8.GetBytes("in the set"));
            await set.Files.AddAsync("set-content.txt", content);
            await library.RootFolder.Folders.AddAsync("set-folder");
        }

        await using var both = _tenant.Context<ItFilesAndFoldersContext>();
        Assert.Equal("set-one", (await both.Files.SingleAsync(f => f.ContentTypeId!.StartsWith(DocumentSet))).FileName);
        Assert.Equal(["set-folder", "set-one"], (await both.Files.Where(f => f.ContentTypeId!.StartsWith("0x0120")).ToListAsync()).Select(f => f.FileName).Where(n => n!.StartsWith("set-", StringComparison.Ordinal)).Order());

        await using var context = _tenant.Context<ItFilesContext>();
        Assert.Equal(["set-content.txt", "set-one"], (await context.Files.Where(f => f.FileName!.StartsWith("set-")).ToListAsync()).Select(f => f.FileName).Order());
    }
}
