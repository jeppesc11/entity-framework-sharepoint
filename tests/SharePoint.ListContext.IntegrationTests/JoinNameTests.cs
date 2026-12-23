using Microsoft.Extensions.DependencyInjection;
using PnP.Core.Model.SharePoint;
using PnP.Core.QueryModel;

namespace SharePoint.Lists.IntegrationTests;

public sealed class ItOffice
{
    public int Id { get; set; }
    public string? Title { get; set; }
}

/// <summary>A person with an office, and a column of its own named like that navigation and its column.</summary>
public sealed class ItOfficeWorker
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public string? OfficeText { get; set; }
    public int? OfficeId { get; set; }
    public ItOffice? Office { get; set; }
}

/// <summary>An item with an owner, and a navigation named like the path to that owner's office.</summary>
public sealed class ItOwned
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public int? OwnerId { get; set; }
    public ItOfficeWorker? Owner { get; set; }
    public int? DeskId { get; set; }
    public ItOffice? Owner_Office { get; set; }
}

public sealed class ItOwnedContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<ItOwned> Items { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model)
    {
        model.Entity<ItOffice>().ToList("Lists/ItOffices").InSiteRole("CustomerSite");
        model.Entity<ItOfficeWorker>().ToList("Lists/ItOfficeWorkers").InSiteRole("CustomerSite")
            .HasColumnName(p => p.OfficeText, "Office_Title")
            .HasOne(p => p.Office).ViaLookup("Office");
        model.Entity<ItOwned>().ToList("Lists/ItOwned").InSiteRole("CustomerSite")
            .HasOne(i => i.Owner).ViaLookup("Owner")
            .HasOne(i => i.Owner_Office).ViaLookup("Desk", i => i.DeskId);
    }
}

/// <summary>
/// Navigations and columns whose joins and projected fields would get the same name, on Lists of their own on customer
/// Site 1. ItOwned also has a column Owner_Title, which the model does not map.
/// </summary>
[Collection(CrossSitesCollection.Name)]
public sealed class JoinNameTests(CrossSites sites, ITestOutputHelper output) : IAsyncLifetime
{
    private readonly Tenant _tenant = new(output, services => services
        .AddListContext<ItOwnedContext>(options => options.BindSiteRole("CustomerSite", sites.Customer1)));

    public Task InitializeAsync() => Task.CompletedTask;

    public async Task DisposeAsync() => await _tenant.DisposeAsync();

    [TenantFact]
    public async Task Each_navigation_gets_its_own_values_and_a_filter_compares_the_right_one()
    {
        using (var site = await _tenant.PnPContextAsync(sites.Customer1))
        {
            var offices = await site.Web.Lists.AddAsync("ItOffices", ListTemplateType.GenericList);
            var workers = await site.Web.Lists.AddAsync("ItOfficeWorkers", ListTemplateType.GenericList);
            var owned = await site.Web.Lists.AddAsync("ItOwned", ListTemplateType.GenericList);
            await workers.Fields.AddTextAsync("Office_Title", new FieldTextOptions());
            await owned.Fields.AddTextAsync("Owner_Title", new FieldTextOptions());
            await workers.Fields.AddLookupAsync("Office", new FieldLookupOptions { LookupListId = offices.Id, LookupFieldName = "Title" });
            await owned.Fields.AddLookupAsync("Owner", new FieldLookupOptions { LookupListId = workers.Id, LookupFieldName = "Title" });
            await owned.Fields.AddLookupAsync("Desk", new FieldLookupOptions { LookupListId = offices.Id, LookupFieldName = "Title" });

            // Underscores in a name given to SharePoint are kept, or the test would prove nothing.
            Assert.Contains((await site.Web.Lists.GetByTitleAsync("ItOwned", l => l.Fields)).Fields.AsRequested(), f => f.InternalName == "Owner_Title");
            foreach (var title in new[] { "office 1", "office 2" })
            {
                await offices.Items.AddAsync(new Dictionary<string, object> { ["Title"] = title });
            }

            await workers.Items.AddAsync(new Dictionary<string, object> { ["Title"] = "worker", ["Office_Title"] = "worker's own", ["Office"] = new FieldLookupValue(1) });
            await owned.Items.AddAsync(new Dictionary<string, object>
            {
                ["Title"] = "item",
                ["Owner_Title"] = "item's own",
                ["Owner"] = new FieldLookupValue(1),
                ["Desk"] = new FieldLookupValue(2),
            });
        }

        await using var context = _tenant.Context<ItOwnedContext>();
        await context.ValidateModelAsync();
        var item = await context.Items
            .Include(i => i.Owner).ThenInclude(p => p!.Office)
            .Include(i => i.Owner_Office)
            .SingleAsync();

        Assert.Equal(
            ("worker", "worker's own", "office 1", "office 2"),
            (item.Owner!.Title, item.Owner.OfficeText, item.Owner.Office!.Title, item.Owner_Office!.Title));
        Assert.True(await context.Items.AnyAsync(i => i.Owner!.Title == "worker" && i.Owner.OfficeText == "worker's own" && i.Owner_Office!.Title == "office 2"));
        Assert.False(await context.Items.AnyAsync(i => i.Owner!.Title == "item's own"));
        Assert.False(await context.Items.AnyAsync(i => i.Owner_Office!.Title == "office 1"));
    }
}
