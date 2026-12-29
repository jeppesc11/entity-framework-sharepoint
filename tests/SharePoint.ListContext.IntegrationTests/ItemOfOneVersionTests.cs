using System.Text.RegularExpressions;
using Microsoft.Extensions.DependencyInjection;
using PnP.Core.Model.SharePoint;
using PnP.Core.Services;

namespace SharePoint.Lists.IntegrationTests;

/// <summary>An item that can point at another of its List and at a file. A join brings the title of each, and the notes take a request of their own.</summary>
public sealed class ItRung
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public string? Notes { get; set; }
    public int? ParentId { get; set; }
    public ItRung? Parent { get; set; }

    /// <summary>The same lookup with what it shows, which takes a request of its own if a filter asks for the empty ones.</summary>
    public LookupItemValue? ParentShown { get; set; }
    public int? FileId { get; set; }
    public ItRungFile? File { get; set; }
}

/// <summary>A file, by its metadata.</summary>
public sealed class ItRungFile
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public string? Notes { get; set; }
}

public sealed class ItRungsContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<ItRung> Rungs { get; set; } = null!;
    public ListSet<ItRungFile> Files { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model)
    {
        model.Entity<ItRungFile>().ToList("ItRungFiles").InSiteRole("CustomerSite").HasColumnName(f => f.Notes, "RungNotes"); // A library takes another internal name for a column called Notes.
        model.Entity<ItRung>().ToList("Lists/ItRungs").InSiteRole("CustomerSite")
            .HasColumnName(r => r.ParentShown, "RungParent")
            .HasOne(r => r.Parent).ViaLookup("RungParent")
            .HasOne(r => r.File).ViaLookup("RungFile");
    }
}

/// <summary>
/// The library reads an item in several requests, and holds the versions that they give against each other. A join gives the version as text, and a request for the item itself as a number: they
/// have to be the same for an item that nobody changes, or every such query would take more requests. Tried in a List that requires approval, and in a document library.
/// </summary>
[Collection(CrossSitesCollection.Name)]
public sealed partial class ItemOfOneVersionTests : IAsyncLifetime
{
    private readonly CrossSites _sites;
    private readonly ITestOutputHelper _output;
    private readonly BeforeAView _before = new();
    private readonly Tenant _tenant;

    public ItemOfOneVersionTests(CrossSites sites, ITestOutputHelper output)
    {
        (_sites, _output) = (sites, output);
        _tenant = new(output, services => services
            .AddListContext<ItRungsContext>(options => options.BindSiteRole("CustomerSite", sites.Customer1))
            .AddHttpClient(nameof(SharePointRestClient)).AddHttpMessageHandler(() => new Watching(_before)));
    }

    public Task InitializeAsync() => Task.CompletedTask;

    public async Task DisposeAsync() => await _tenant.DisposeAsync();

    [TenantFact]
    public async Task Its_versions_agree_until_somebody_changes_it_and_then_it_is_read_again_whole()
    {
        using var site = await _tenant.PnPContextAsync(_sites.Customer1);
        await AddListsAsync(site);
        await using var context = _tenant.Context<ItRungsContext>();
        await context.ValidateModelAsync();
        var file = await context.Files.SingleAsync();
        (file.Title, file.Notes) = ("a file", "of the file");
        context.Files.Update(file);
        await context.SaveChangesAsync();
        var fileId = file.Id;
        var root = new ItRung { Title = "root", Notes = "of root", FileId = fileId };
        context.Rungs.Add(root, r => new { r.Title, r.Notes, r.ParentId, r.FileId });
        await context.SaveChangesAsync();
        var middle = new ItRung { Title = "middle", Notes = "of middle", ParentId = root.Id, FileId = fileId };
        context.Rungs.Add(middle, r => new { r.Title, r.Notes, r.ParentId, r.FileId });
        await context.SaveChangesAsync();
        var leaf = new ItRung { Title = "leaf", Notes = "of leaf", ParentId = middle.Id };
        context.Rungs.Add(leaf, r => new { r.Title, r.Notes, r.ParentId, r.FileId });
        await context.SaveChangesAsync();
        foreach (var title in new[] { "root 2", "root 3" })
        {
            root.Title = title; // So that not every version is 1.
            context.Rungs.Update(root, r => r.Title);
            await context.SaveChangesAsync();
        }

        // Nobody changes anything: a request for what joins bring, and one for each path whose items need more.
        var ofLeaf = context.Rungs.Where(r => r.Id == leaf.Id);
        var read = await ofLeaf.Include(r => r.Parent).SingleAsync();
        Assert.Equal(("middle", "of middle", 2), (read.Parent!.Title, read.Parent.Notes, Requests()));
        read = await ofLeaf.Include(r => r.Parent).ThenInclude(p => p!.Parent).SingleAsync();
        Assert.Equal(("root 3", "of root", 3), (read.Parent!.Parent!.Title, read.Parent.Parent.Notes, Requests()));
        var withFile = await context.Rungs.Where(r => r.Id == middle.Id).Include(r => r.File).SingleAsync();
        Assert.Equal(("a file", "of the file", 2), (withFile.File!.Title, withFile.File.Notes, Requests()));
        var all = await context.Rungs.Include(r => r.Parent).OrderBy(r => r.Id).ToListAsync();
        Assert.Equal([null, "of root", "of middle"], all.Select(r => r.Parent?.Notes));
        Assert.Equal(1, Requests()); // The parents are among the items.
        var apart = await context.Rungs.Where(r => r.ParentId == null || r.Title == "leaf").OrderBy(r => r.Id).ToListAsync();
        Assert.Equal([null, "middle"], apart.Select(r => r.ParentShown?.LookupValue));
        Assert.Equal(2, Requests());

        // Somebody changes the item that the join found.
        await using var fresh = _tenant.Context<ItRungsContext>();
        _before.Second = () => ChangeAsync(middle.Id, r => (r.Title, r.Notes) = ("middle, new", "of middle, new"));
        read = await fresh.Rungs.Where(r => r.Id == leaf.Id).Include(r => r.Parent).SingleAsync();
        Assert.Equal(("middle, new", "of middle, new", 3), (read.Parent!.Title, read.Parent.Notes, Requests()));
        read.Parent.Title = "mine";
        fresh.Rungs.Update(read.Parent, r => r.Title);
        Assert.True(Assert.Single((await Assert.ThrowsAsync<SaveChangesException>(() => fresh.SaveChangesAsync())).Changes).IsVersionConflict);

        // And one whose lookup is read apart: it is asked for by its id and the filter, which it meets the first time, and not the second.
        _before.Second = () => ChangeAsync(leaf.Id, r => r.Notes = "of leaf, new");
        apart = await context.Rungs.Where(r => r.ParentId == null || r.Title == "leaf").OrderBy(r => r.Id).ToListAsync();
        Assert.Equal([("root 3", "of root"), ("leaf", "of leaf, new")], apart.Select(r => (r.Title, r.Notes)));
        Assert.Equal(4, Requests());
        _before.Second = () => ChangeAsync(leaf.Id, r => r.Title = "no longer a leaf");
        apart = await context.Rungs.Where(r => r.ParentId == null || r.Title == "leaf").OrderBy(r => r.Id).ToListAsync();
        Assert.Equal(["root 3"], apart.Select(r => r.Title));
        Assert.Equal(3, Requests());
    }

    /// <summary>Makes the two Lists, with a file.</summary>
    private static async Task AddListsAsync(PnPContext site)
    {
        var files = await site.Web.Lists.AddAsync("ItRungFiles", ListTemplateType.DocumentLibrary);
        await files.Fields.AddMultilineTextAsync("RungNotes", new FieldMultilineTextOptions { RichText = false });
        var folder = (await files.GetAsync(list => list.RootFolder)).RootFolder;
        using var content = new MemoryStream([1, 2, 3]);
        await folder.Files.AddAsync("rung.txt", content);

        var rungs = await site.Web.Lists.AddAsync("ItRungs", ListTemplateType.GenericList);
        await rungs.Fields.AddMultilineTextAsync("Notes", new FieldMultilineTextOptions { RichText = false });
        await rungs.Fields.AddLookupAsync("RungParent", new FieldLookupOptions { LookupListId = rungs.Id, LookupFieldName = "Title" });
        await rungs.Fields.AddLookupAsync("RungFile", new FieldLookupOptions { LookupListId = files.Id, LookupFieldName = "Title" });
        rungs.EnableModeration = true;
        await rungs.UpdateAsync();
    }

    private async Task ChangeAsync(int id, Action<ItRung> change)
    {
        await using var other = _tenant.Context<ItRungsContext>();
        var rung = await other.Rungs.SingleAsync(r => r.Id == id);
        change(rung);
        other.Rungs.Update(rung, r => new { r.Title, r.Notes });
        await other.SaveChangesAsync();
    }

    /// <summary>How many requests the last query sent, by the line that the log has of it.</summary>
    private int Requests() => int.Parse(LineOfAQuery().Matches(((Xunit.Sdk.TestOutputHelper)_output).Output)[^1].Groups[1].Value, System.Globalization.CultureInfo.InvariantCulture);

    [GeneratedRegex(@"Ran a query on List .* Requests sent: (\d+)\.")]
    private static partial Regex LineOfAQuery();

    /// <summary>What happens before the second request for items from when it is set, once.</summary>
    private sealed class BeforeAView
    {
        private Func<Task>? _second;
        private int _asked;

        public Func<Task> Second
        {
            set => (_second, _asked) = (value, 0);
        }

        public async Task IsAskedAsync()
        {
            if (_second is { } change && ++_asked == 2)
            {
                _second = null; // The change asks for items too.
                await change();
            }
        }
    }

    private sealed class Watching(BeforeAView before) : DelegatingHandler
    {
        protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
        {
            if (request.Content is { } content && (await content.ReadAsStringAsync(cancellationToken)).Contains("View Scope", StringComparison.Ordinal))
            {
                await before.IsAskedAsync();
            }

            return await base.SendAsync(request, cancellationToken);
        }
    }
}
