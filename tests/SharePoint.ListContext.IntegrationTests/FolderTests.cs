using Microsoft.Extensions.DependencyInjection;
using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.IntegrationTests;

/// <summary>An item of ItFolders, which may lie in a folder, and may point at another item or folder of the List.</summary>
public class ItFiled
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public string? ContentTypeId { get; set; }
    public string? Code { get; set; }
    public string? Body { get; set; }
    public int? TargetId { get; set; }
    public ItFiled? Target { get; set; }
    public string? RelatedCode { get; set; }
    public ItFiled? Related { get; set; }
}

public class ItFoldersContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<ItFiled> Items { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model) =>
        model.Entity<ItFiled>()
            .ToList("Lists/ItFolders")
            .InSiteRole("CustomerSite")
            .HasOne(i => i.Target).ViaLookup("Target")
            .HasOne(i => i.Related).ViaKey(i => i.RelatedCode, i => i.Code);
}

public sealed class ItWithFoldersContext(ListContextOptions options) : ItFoldersContext(options)
{
    protected override void OnModelCreating(ListModelBuilder model)
    {
        base.OnModelCreating(model);
        model.Entity<ItFiled>().Scope(ListScope.ItemsAndFolders);
    }
}

/// <summary>Items in folders, on a List of its own on customer Site 1: root, F1/inside, F1/Sub/deep.</summary>
[Collection(CrossSitesCollection.Name)]
public sealed class FolderTests(CrossSites sites, ITestOutputHelper output) : IAsyncLifetime
{
    private readonly Tenant _tenant = new(output, services => services
        .AddListContext<ItFoldersContext>(options => options.BindSiteRole("CustomerSite", sites.Customer1))
        .AddListContext<ItWithFoldersContext>(options => options.BindSiteRole("CustomerSite", sites.Customer1)));

    public Task InitializeAsync() => Task.CompletedTask;

    public async Task DisposeAsync() => await _tenant.DisposeAsync();

    [TenantFact]
    public async Task Items_are_found_at_every_level_by_every_kind_of_step_and_folders_only_where_asked_for_or_pointed_at()
    {
        using (var site = await _tenant.PnPContextAsync(sites.Customer1))
        {
            var list = await site.Web.Lists.AddAsync("ItFolders", ListTemplateType.GenericList);
            list.EnableFolderCreation = true;
            await list.UpdateAsync();
            await list.Fields.AddTextAsync("Code", new FieldTextOptions());
            await list.Fields.AddMultilineTextAsync("Body", new FieldMultilineTextOptions { RichText = false });
            await list.Fields.AddTextAsync("RelatedCode", new FieldTextOptions());
            await list.Fields.AddLookupAsync("Target", new FieldLookupOptions { LookupListId = list.Id, LookupFieldName = "Title" });
            await list.AddListFolderAsync("F1");
            await list.AddListFolderAsync("Sub", "F1");
            await list.Items.AddAsync(new Dictionary<string, object> { ["Title"] = "deep", ["Code"] = "D", ["Body"] = "deep body" }, "F1/Sub");
            await list.Items.AddAsync(new Dictionary<string, object> { ["Title"] = "inside", ["Code"] = "I", ["Target"] = new FieldLookupValue(1) }, "F1");
            await list.Items.AddAsync(new Dictionary<string, object> { ["Title"] = "root", ["RelatedCode"] = "D", ["Target"] = new FieldLookupValue(3) });
        }

        await using var context = _tenant.Context<ItFoldersContext>();
        await context.ValidateModelAsync();

        // F1 is item 1, Sub 2, deep 3, inside 4 and root 5.
        Assert.Equal(["deep", "inside", "root"], (await context.Items.OrderBy(i => i.Title).ToListAsync()).Select(i => i.Title));
        Assert.Equal("deep", (await context.Items.FindAsync(3))?.Title);
        Assert.Null(await context.Items.FindAsync(1));
        Assert.True(await context.Items.AnyAsync(i => i.Code == "D"));
        int[] ids = [1, 3, 4, 5];
        Assert.Equal([3, 4, 5], (await context.Items.Where(i => ids.Contains(i.Id)).ToListAsync()).Select(i => i.Id));

        // By a lookup, whose Body comes from a follow-up fetch: an item in a folder, and a folder.
        var included = (await context.Items.Include(i => i.Target).Include(i => i.Related).ToListAsync()).ToDictionary(i => i.Title!);
        Assert.Equal(("deep", "deep body"), (included["root"].Target!.Title, included["root"].Target!.Body));
        Assert.Equal(1, included["inside"].Target!.Id);

        // By a key, and by a Reverse Walk over the lookup and over the key.
        Assert.Equal(3, included["root"].Related!.Id);
        Assert.Equal([5], (await context.Items.Where(i => i.Target!.Body == "deep body").ToListAsync()).Select(i => i.Id));
        Assert.Equal([5], (await context.Items.Where(i => i.Related!.Title == "deep").ToListAsync()).Select(i => i.Id));

        await using var withFolders = _tenant.Context<ItWithFoldersContext>();
        var all = await withFolders.Items.OrderBy(i => i.Id).ToListAsync();
        Assert.Equal([1, 2, 3, 4, 5], all.Select(i => i.Id));

        // A folder is told from an item by its content type, in memory and in a filter.
        Assert.Equal([1, 2], all.Where(i => i.ContentTypeId!.StartsWith("0x0120", StringComparison.Ordinal)).Select(i => i.Id));
        Assert.Equal([1, 2], (await withFolders.Items.Where(i => i.ContentTypeId!.StartsWith("0x0120")).ToListAsync()).Select(i => i.Id).Order());

        // An item in a folder is saved like any other.
        var deep = await context.Items.SingleAsync(i => i.Id == 3);
        deep.Title = "deeper";
        context.Items.Update(deep, i => i.Title!);
        await context.SaveChangesAsync();
        Assert.Equal("deeper", (await context.Items.FindAsync(3))!.Title);
    }
}
