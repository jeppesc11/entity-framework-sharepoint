using Microsoft.Extensions.DependencyInjection;
using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.IntegrationTests;

public sealed class ItMaker
{
    public int Id { get; set; }
    public string? Title { get; set; }
}

public sealed class ItPart
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public int? MakerId { get; set; }
    public ItMaker? Maker { get; set; }
}

public sealed class ItPartOrder
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public int? PartId { get; set; }
    public ItPart? Part { get; set; }
}

public sealed class ItPartOrdersContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<ItPartOrder> Orders { get; set; } = null!;
    public ListSet<ItPart> Parts { get; set; } = null!;
    public ListSet<ItMaker> Makers { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model)
    {
        model.Entity<ItMaker>().ToList("Lists/ItMakers").InSiteRole("CustomerSite");
        model.Entity<ItPart>().ToList("Lists/ItParts").InSiteRole("CustomerSite").HasOne(p => p.Maker).ViaLookup("PartMaker");
        model.Entity<ItPartOrder>().ToList("Lists/ItPartOrders").InSiteRole("CustomerSite").HasOne(o => o.Part).ViaLookup("OrderPart");
    }
}

/// <summary>A lookup to an item that is gone, deleted for good or in the recycle bin: it keeps the id, and there is no item to include.</summary>
[Collection(CrossSitesCollection.Name)]
public sealed class GoneItemTests(CrossSites sites, ITestOutputHelper output) : IAsyncLifetime
{
    private readonly Tenant _tenant = new(output, services => services
        .AddListContext<ItPartOrdersContext>(options => options.BindSiteRole("CustomerSite", sites.Customer1)));

    public Task InitializeAsync() => Task.CompletedTask;

    public async Task DisposeAsync() => await _tenant.DisposeAsync();

    [TenantFact]
    public async Task Its_navigation_is_null_at_every_level_and_an_Update_keeps_the_id_until_the_item_is_back()
    {
        using var site = await _tenant.PnPContextAsync(sites.Customer1);
        var makers = await site.Web.Lists.AddAsync("ItMakers", ListTemplateType.GenericList);
        var parts = await site.Web.Lists.AddAsync("ItParts", ListTemplateType.GenericList);
        await parts.Fields.AddLookupAsync("PartMaker", new FieldLookupOptions { LookupListId = makers.Id, LookupFieldName = "Title" });
        var orders = await site.Web.Lists.AddAsync("ItPartOrders", ListTemplateType.GenericList);
        await orders.Fields.AddLookupAsync("OrderPart", new FieldLookupOptions { LookupListId = parts.Id, LookupFieldName = "Title" });

        await using var context = _tenant.Context<ItPartOrdersContext>();
        await context.ValidateModelAsync();
        var (there, recycled) = (new ItMaker { Title = "there" }, new ItMaker { Title = "recycled" });
        context.Makers.AddRange([there, recycled]);
        await context.SaveChangesAsync();
        ItPart[] made = [new() { Title = "a", MakerId = there.Id }, new() { Title = "b", MakerId = recycled.Id }, new() { Title = "c" }, new() { Title = "d", MakerId = there.Id }];
        context.Parts.AddRange(made);
        await context.SaveChangesAsync();
        context.Orders.AddRange([.. made.Select(part => new ItPartOrder { Title = $"of {part.Title}", PartId = part.Id }), new ItPartOrder { Title = "of none" }]);
        await context.SaveChangesAsync();
        context.Parts.Remove(made[3], permanently: true);
        await context.SaveChangesAsync();
        var inBin = await (await makers.Items.GetByIdAsync(recycled.Id)).RecycleAsync();

        // A part's own lookup is read by a follow-up fetch, which must not ask for the part that is gone.
        var included = await context.Orders.Include(o => o.Part).OrderBy(o => o.Id).ToListAsync();
        Assert.Equal([made[0].Id, made[1].Id, made[2].Id, made[3].Id, null], included.Select(o => o.PartId));
        Assert.Equal(["a", "b", "c", null, null], included.Select(o => o.Part?.Title));
        Assert.Equal([there.Id, recycled.Id, null, null, null], included.Select(o => o.Part?.MakerId));

        // Now the maker's id comes from the join that includes the maker, or, where it finds none, from the part.
        var chained = await context.Orders.Include(o => o.Part).ThenInclude(p => p!.Maker).OrderBy(o => o.Id).ToListAsync();
        Assert.Equal(["there", null, null, null, null], chained.Select(o => o.Part?.Maker?.Title));
        Assert.Equal([there.Id, recycled.Id, null, null, null], chained.Select(o => o.Part?.MakerId));

        var selected = await context.Orders.OrderBy(o => o.Id)
            .Select(o => new { Id = (int?)o.Part!.Id, o.Part.Title, IsThere = o.Part != null, o.Part!.MakerId, Maker = o.Part.Maker!.Title }).ToListAsync();
        Assert.Equal(
            [
                new { Id = (int?)made[0].Id, Title = (string?)"a", IsThere = true, MakerId = (int?)there.Id, Maker = (string?)"there" },
                new { Id = (int?)made[1].Id, Title = (string?)"b", IsThere = true, MakerId = (int?)recycled.Id, Maker = (string?)null },
                new { Id = (int?)made[2].Id, Title = (string?)"c", IsThere = true, MakerId = (int?)null, Maker = (string?)null },
                new { Id = (int?)made[3].Id, Title = (string?)null, IsThere = false, MakerId = (int?)null, Maker = (string?)null },
                new { Id = (int?)null, Title = (string?)null, IsThere = false, MakerId = (int?)null, Maker = (string?)null },
            ],
            selected);

        foreach (var order in chained)
        {
            order.Title += ", edited";
        }

        var orphan = chained[1].Part!;
        orphan.Title = "b, edited";
        context.Orders.UpdateRange(chained);
        context.Parts.Update(orphan);
        await context.SaveChangesAsync();
        await (await site.Web.RecycleBin.GetByIdAsync(inBin)).RestoreAsync();
        var after = await context.Orders.Include(o => o.Part).ThenInclude(p => p!.Maker).OrderBy(o => o.Id).ToListAsync();
        Assert.All(after, order => Assert.EndsWith(", edited", order.Title));
        Assert.Equal(included.Select(o => o.PartId), after.Select(o => o.PartId));
        Assert.Equal(("b, edited", recycled.Id, "recycled"), (after[1].Part!.Title, after[1].Part!.MakerId, after[1].Part!.Maker?.Title));
    }
}
