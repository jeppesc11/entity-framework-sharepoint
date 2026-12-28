using System.Text;
using Microsoft.Extensions.DependencyInjection;
using PnP.Core.Model.SharePoint;
using PnP.Core.QueryModel;
using PnP.Core.Services;
using SharePoint.Lists.Scaffolding.Tests;

namespace SharePoint.Lists.IntegrationTests;

/// <summary>An item of ItTraces, with what a change leaves on it.</summary>
public sealed class ItTrace
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public string? Stage { get; set; }
    public IReadOnlyList<TermValue>? Topics { get; set; }
    public DateTime? Created { get; set; }
    public int? AuthorId { get; set; }
    public DateTime? Modified { get; set; }
    public int? EditorId { get; set; }
    public int? Version { get; set; }
}

public sealed class ItTracesContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<ItTrace> Items { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model) =>
        model.Entity<ItTrace>().ToList("Lists/ItTraces").InSiteRole("CustomerSite")
            .HasColumnName(i => i.AuthorId, "Author")
            .HasColumnName(i => i.EditorId, "Editor")
            .HasReadOnlyColumn(i => i.Topics)
            .HasVersion(i => i.Version);
}

/// <summary>
/// What the guides to saving and to files say that a change sets off on the item, and what PnP.Core does instead, on a List of customer Site 1 that keeps versions. No test sees what
/// a change does to flows and alerts: for that the guides have Microsoft's word.
/// </summary>
/// <remarks>
/// Not verified on a tenant yet, so what the tests expect of SharePoint is what PnP.Core writes of its methods, and a guess where it writes nothing: that a system update does give the
/// item a new Item Version. Each writes what it saw before it compares. Until they have run, both guides say that this has not been tried.
/// </remarks>
[Collection(CrossSitesCollection.Name)]
public sealed class WhatAChangeSetsOffTests(CrossSites sites, ITestOutputHelper output) : IAsyncLifetime
{
    private const string Folder = "2026";

    private static readonly DateTime Before = new(2020, 3, 4, 9, 0, 0, DateTimeKind.Utc);

    private static Task? _list;

    private readonly Tenant _tenant = new(output, services => services
        .AddListContext<ItTracesContext>(options => options.BindSiteRole("CustomerSite", sites.Customer1)));

    /// <summary>A person, who is not the app that the tests sign in as.</summary>
    private int Ann => sites.Customer1People[0];

    /// <summary>Makes the List for the first of the tests. If it cannot, every one of them says why.</summary>
    public Task InitializeAsync() => _list ??= AddListAsync();

    public async Task DisposeAsync() => await _tenant.DisposeAsync();

    [TenantFact]
    public async Task An_Update_makes_the_application_the_editor_as_of_now_and_adds_a_version()
    {
        using var site = await _tenant.PnPContextAsync(sites.Customer1);
        await using var context = _tenant.Context<ItTracesContext>();
        var id = await AddAsChangedByAnnAsync(site, "update");
        var (item, before) = await LeftOnAsync(site, context, id);

        item.Stage = "Closed";
        context.Items.Update(item, i => i.Stage);
        await context.SaveChangesAsync();

        var (saved, after) = await LeftOnAsync(site, context, id);
        Assert.Equal("Closed", saved.Stage);
        Assert.Equal((Before, Ann), (before.Modified, before.Editor));
        Assert.True(after.Modified > DateTime.UtcNow.AddHours(-1));
        Assert.NotEqual(Ann, after.Editor);
        Assert.Equal(before.Versions + 1, after.Versions);
        Assert.NotEqual(before.ItemVersion, after.ItemVersion);
    }

    /// <summary>Whether an item that was read before a system update can still be updated by the library hangs on whether its Item Version is another.</summary>
    [TenantFact]
    public async Task A_system_update_leaves_the_editor_and_the_versions_alone_and_an_item_that_was_read_before_it_is_not_updated()
    {
        using var site = await _tenant.PnPContextAsync(sites.Customer1);
        await using var context = _tenant.Context<ItTracesContext>();
        var id = await AddAsChangedByAnnAsync(site, "system update");
        var (readBefore, before) = await LeftOnAsync(site, context, id);

        await RunAsync(site, id, "SystemUpdateAsync");

        await using var other = _tenant.Context<ItTracesContext>();
        var (saved, after) = await LeftOnAsync(site, other, id);
        readBefore.Title += ", changed by the library";
        context.Items.Update(readBefore, i => i.Title);
        var failure = await Record.ExceptionAsync(() => context.SaveChangesAsync());
        output.WriteLine($"The update of the item that was read before: {failure?.ToString() ?? "saved"}");

        Assert.Equal("Closed", saved.Stage);
        Assert.Equal((before.Modified, before.Editor, before.Versions), (after.Modified, after.Editor, after.Versions));
        Assert.True(Assert.Single(Assert.IsType<SaveChangesException>(failure).Changes).IsVersionConflict);
        Assert.NotEqual(before.ItemVersion, after.ItemVersion);
    }

    [TenantFact]
    public async Task What_somebody_else_saved_is_overwritten_by_a_system_update_without_an_error()
    {
        using var site = await _tenant.PnPContextAsync(sites.Customer1);
        await using var context = _tenant.Context<ItTracesContext>();
        var id = await AddAsChangedByAnnAsync(site, "overwritten");
        var item = await (await ListAsync(site)).Items.GetByIdAsync(id);
        var theirs = (await context.Items.FindAsync(id))!;
        theirs.Stage = "In progress";
        context.Items.Update(theirs, i => i.Stage);
        await context.SaveChangesAsync();

        item["Stage"] = "Closed";
        await item.SystemUpdateAsync();

        await using var other = _tenant.Context<ItTracesContext>();
        Assert.Equal("Closed", (await other.Items.FindAsync(id))!.Stage);
    }

    /// <summary>Every row of the table in the guide to files, as it stands there. That of the system update has a test of its own too.</summary>
    [TenantFact]
    public async Task Every_row_of_the_table_does_what_it_says()
    {
        using var site = await _tenant.PnPContextAsync(sites.Customer1);
        await using var context = _tenant.Context<ItTracesContext>();
        var checks = new (string Method, Func<int, Task> Check)[]
        {
            ("SystemUpdateAsync", async id => Assert.Equal("Closed", (await context.Items.FindAsync(id))!.Stage)),
            ("UpdateOverwriteVersionAsync", async id =>
            {
                var item = (await context.Items.FindAsync(id))!;
                Assert.Equal((Created, Ann), (item.Created, item.AuthorId));
            }),
            ("Items.AddAsync", async _ =>
            {
                var added = await context.Items.SingleAsync(i => i.Title == "Chairs");
                var folder = await (await (await ListAsync(site)).Items.GetByIdAsync(added.Id)).GetParentFolderAsync();
                Assert.EndsWith($"/Lists/ItTraces/{Folder}", folder.ServerRelativeUrl);
            }),
            ("order.UpdateAsync", async id => Assert.Equal([sites.Terms!.Terms["Cloud"]], (await context.Items.FindAsync(id))!.Topics!.Select(term => term.TermId))),
            ("AttachmentFiles.AddAsync", async id =>
            {
                var item = await (await ListAsync(site)).Items.GetByIdAsync(id, i => i.AttachmentFiles);
                Assert.Equal("drawing.txt", Assert.Single(item.AttachmentFiles.AsRequested()).FileName);
            }),
            ("BreakRoleInheritanceAsync", async id =>
            {
                var item = await (await ListAsync(site)).Items.GetByIdAsync(id, i => i.HasUniqueRoleAssignments);
                Assert.True(item.HasUniqueRoleAssignments);
                Assert.Contains((await item.GetRoleDefinitionsAsync(Ann)).AsRequested(), role => role.Name == "Read");
            }),
        };
        Assert.Equal(WaysOfPnPCore.Compile().All.Count, checks.Length);

        foreach (var (method, check) in checks)
        {
            output.WriteLine(method);
            var id = await AddAsChangedByAnnAsync(site, method);
            await RunAsync(site, id, method);
            await check(id);
        }
    }

    private static DateTime Created { get; } = new(2019, 5, 2, 8, 0, 0, DateTimeKind.Utc);

    /// <summary>Runs the code of the row that has these words in it on an item.</summary>
    private async Task RunAsync(PnPContext site, int id, string method)
    {
        var ways = WaysOfPnPCore.Compile();
        var list = await ListAsync(site);
        using var content = new MemoryStream(Encoding.UTF8.GetBytes("A drawing"));
        await ways.RunAsync(
            ways.All.Single(way => way.Contains(method, StringComparison.Ordinal)), list, await list.Items.GetByIdAsync(id), Ann, Created, sites.Terms!.Terms["Cloud"], content);
    }

    /// <summary>Adds an item that Ann changed last, long ago, as far as SharePoint tells.</summary>
    private async Task<int> AddAsChangedByAnnAsync(PnPContext site, string title)
    {
        var item = await (await ListAsync(site)).Items.AddAsync(new Dictionary<string, object> { ["Title"] = title, ["Stage"] = "Planned" });
        item["Modified"] = Before;
        item["Editor"] = new FieldUserValue(Ann);
        await item.UpdateOverwriteVersionAsync();
        return item.Id;
    }

    /// <summary>The item as the library reads it, and what the changes until now have left on it.</summary>
    private async Task<(ItTrace Item, Left Left)> LeftOnAsync(PnPContext site, ItTracesContext context, int id)
    {
        var item = (await context.Items.FindAsync(id))!;
        var versions = (await (await ListAsync(site)).Items.GetByIdAsync(id, i => i.Versions)).Versions.AsRequested().Count();
        var left = new Left(item.Modified, item.EditorId, versions, item.Version);
        output.WriteLine($"{item.Title}: {left}");
        return (item, left);
    }

    private static Task<IList> ListAsync(PnPContext site) => site.Web.Lists.GetByTitleAsync("ItTraces", l => l.Id);

    private async Task AddListAsync()
    {
        using var site = await _tenant.PnPContextAsync(sites.Customer1);
        var list = await site.Web.Lists.AddAsync("ItTraces", ListTemplateType.GenericList);
        list.EnableVersioning = true;
        list.EnableFolderCreation = true;
        await list.UpdateAsync();
        await list.Fields.AddTextAsync("Stage", new FieldTextOptions());
        await list.Fields.AddTaxonomyMultiAsync("Topics", new FieldTaxonomyOptions { TermStoreId = sites.Terms!.TermStoreId, TermSetId = sites.Terms.TermSetId });
        await list.AddListFolderAsync(Folder);
    }

    /// <param name="Modified">When it was changed last.</param>
    /// <param name="Editor">Who changed it last.</param>
    /// <param name="Versions">How many versions of it the List has.</param>
    /// <param name="ItemVersion">The number that the library's check goes by.</param>
    private sealed record Left(DateTime? Modified, int? Editor, int Versions, int? ItemVersion);
}
