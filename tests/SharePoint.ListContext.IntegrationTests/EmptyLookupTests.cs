using System.Linq.Expressions;
using Microsoft.Extensions.DependencyInjection;
using PnP.Core.Model.SharePoint;
using PnP.Core.Services;

namespace SharePoint.Lists.IntegrationTests;

public sealed class ItRegion
{
    public int Id { get; set; }
    public string? Title { get; set; }
}

public sealed class ItBuyer
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public double? Credit { get; set; }
    public int? RegionId { get; set; }
    public ItRegion? Region { get; set; }
}

public sealed class ItPurchase
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public int? BuyerId { get; set; }
    public ItBuyer? Buyer { get; set; }

    /// <summary>A lookup to the same buyer, read as a value.</summary>
    public IFieldLookupValue? Payer { get; set; }

    /// <summary>The code of the payer, which that lookup shows beside it.</summary>
    public IFieldLookupValue? PayerCode { get; set; }
}

public sealed class ItPurchasesContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<ItPurchase> Purchases { get; set; } = null!;
    public ListSet<ItBuyer> Buyers { get; set; } = null!;
    public ListSet<ItRegion> Regions { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model)
    {
        model.Entity<ItRegion>().ToList("Lists/ItRegions").InSiteRole("CustomerSite");
        model.Entity<ItBuyer>().ToList("Lists/ItBuyers").InSiteRole("CustomerSite").HasOne(b => b.Region).ViaLookup("BuyerRegion");
        model.Entity<ItPurchase>().ToList("Lists/ItPurchases").InSiteRole("CustomerSite").HasOne(p => p.Buyer).ViaLookup("PurchaseBuyer");
    }
}

/// <summary>
/// Filters on whether a lookup is empty and on whether it leads to an item, where SharePoint takes some lookups for empty that hold an id:
/// their item is deleted, in the recycle bin or without a title.
/// </summary>
[Collection(CrossSitesCollection.Name)]
public sealed class EmptyLookupTests(CrossSites sites, ITestOutputHelper output) : IAsyncLifetime
{
    private readonly Tenant _tenant = new(output, services => services
        .AddListContext<ItPurchasesContext>(options => options.BindSiteRole("CustomerSite", sites.Customer1)));

    public Task InitializeAsync() => Task.CompletedTask;

    public async Task DisposeAsync() => await _tenant.DisposeAsync();

    [TenantFact]
    public async Task A_filter_goes_by_the_id_a_lookup_holds_or_by_the_item_it_leads_to()
    {
        using var site = await _tenant.PnPContextAsync(sites.Customer1);
        var regions = await site.Web.Lists.AddAsync("ItRegions", ListTemplateType.GenericList);
        var buyers = await site.Web.Lists.AddAsync("ItBuyers", ListTemplateType.GenericList);
        await buyers.Fields.AddTextAsync("Code", new FieldTextOptions());
        await buyers.Fields.AddNumberAsync("Credit", new FieldNumberOptions());
        await buyers.Fields.AddLookupAsync("BuyerRegion", new FieldLookupOptions { LookupListId = regions.Id, LookupFieldName = "Title" });
        var purchases = await site.Web.Lists.AddAsync("ItPurchases", ListTemplateType.GenericList);
        await purchases.Fields.AddLookupAsync("PurchaseBuyer", new FieldLookupOptions { LookupListId = buyers.Id, LookupFieldName = "Title" });
        var payer = await purchases.Fields.AddLookupAsync("Payer", new FieldLookupOptions { LookupListId = buyers.Id, LookupFieldName = "Title" });
        await site.Web.ExecuteRequestAsync(new ApiRequest(HttpMethod.Post, ApiRequestType.SPORest,
            $"_api/web/lists(guid'{purchases.Id}')/fields/adddependentlookupfield(displayName='PayerCode',primaryLookupFieldId='{payer.Id}',showField='Code')", ""));

        await regions.Items.AddAsync(new Dictionary<string, object> { ["Title"] = "North" });
        await regions.Items.AddAsync(new Dictionary<string, object> { ["Title"] = "closed" });

        // Buyers 1 to 5, by title, except that 3 has none. The region of 1 and 2 stays, that of 3 is deleted, and 4 and 5 have none. 5 has no code.
        string?[] titles = ["there", "deleted", null, "recycled", "rich"];
        for (var i = 0; i < titles.Length; i++)
        {
            var values = new Dictionary<string, object> { ["Credit"] = titles[i] == "rich" ? 2 : 1 };
            if (titles[i] is { } title)
            {
                values.Add("Title", title);
            }

            if (titles[i] != "rich")
            {
                values.Add("Code", $"B{i + 1}");
            }

            if (i < 3)
            {
                values.Add("BuyerRegion", new FieldLookupValue(i < 2 ? 1 : 2));
            }

            await buyers.Items.AddAsync(values);
        }

        const string there = "of there", deleted = "of deleted", untitled = "of untitled", recycled = "of recycled", rich = "of rich", none = "of none";
        string[] all = [there, deleted, untitled, recycled, rich, none];
        for (var i = 0; i < all.Length; i++)
        {
            var values = new Dictionary<string, object> { ["Title"] = all[i] };
            if (all[i] != none)
            {
                values.Add("PurchaseBuyer", new FieldLookupValue(i + 1));
                values.Add("Payer", new FieldLookupValue(i + 1));
            }

            await purchases.Items.AddAsync(values);
        }

        await (await buyers.Items.GetByIdAsync(2)).DeleteAsync();
        await (await buyers.Items.GetByIdAsync(4)).RecycleAsync();
        await (await regions.Items.GetByIdAsync(2)).DeleteAsync();
        await using var context = _tenant.Context<ItPurchasesContext>();
        await context.ValidateModelAsync();

        await FindsAsync([none], p => p.BuyerId == null);
        await FindsAsync([there, deleted, untitled, recycled, rich], p => p.BuyerId != null);
        await FindsAsync([there, untitled, recycled, rich, none], p => p.BuyerId != 2);
        await FindsAsync([there, deleted, recycled, rich, none], p => p.BuyerId != 3);
        await FindsAsync([there, deleted, untitled, none], p => !(p.BuyerId > 3));
        int?[] some = [null, 2, 5];
        await FindsAsync([deleted, rich, none], p => some.Contains(p.BuyerId));
        await FindsAsync([rich, none], p => p.BuyerId == null || p.Title == rich);

        await FindsAsync([deleted, recycled, none], p => p.Buyer == null);
        await FindsAsync([there, untitled, rich], p => p.Buyer != null);
        await FindsAsync([deleted, recycled], p => p.BuyerId != null && p.Buyer == null);
        await FindsAsync([there, untitled, rich, none], p => p.Buyer != null || p.BuyerId == null);
        await FindsAsync([deleted, untitled, recycled, none], p => p.Buyer!.Title == null);

        // Its credit is no text, so these find the buyers first.
        await FindsAsync([there, untitled], p => p.Buyer!.Credit == 1);
        await FindsAsync([deleted, recycled, rich, none], p => p.Buyer!.Credit != 1);
        await FindsAsync([rich], p => p.Buyer != null && p.Buyer.Credit != 1);
        await FindsAsync([deleted, recycled, rich, none], p => p.Buyer == null || p.Buyer.Credit == 2);
        await FindsAsync([rich], p => (p.Buyer != null && p.Buyer.Credit > 1) || (p.Buyer != null && p.Buyer.Credit < 1));

        // The buyer's own lookup: that of 3 holds the id of a region that is gone.
        await FindsAsync([deleted, recycled, rich, none], p => p.Buyer!.RegionId == null);
        await FindsAsync([deleted, untitled, recycled, rich, none], p => p.Buyer!.RegionId != 1);
        await FindsAsync([there, untitled], p => p.Buyer!.RegionId != null);

        await FindsAsync([none], p => p.Payer == null);
        await FindsAsync([there, deleted, untitled, recycled, rich], p => p.Payer != null);
        await FindsAsync([there, untitled, none], p => p.Payer == null || p.Title == there || p.Title == untitled);

        // It holds no id, only the code it shows: none of a payer that is gone, or that has none.
        await FindsAsync([deleted, recycled, rich, none], p => p.PayerCode == null);
        await FindsAsync([there, untitled], p => p.PayerCode != null);

        async Task FindsAsync(string[] due, Expression<Func<ItPurchase, bool>> filter)
        {
            var found = await context.Purchases.Where(filter).Include(p => p.Buyer).ToListAsync();
            var selected = await context.Purchases.Where(filter).Select(p => p.Title).ToListAsync();

            Assert.Equal((filter.ToString(), string.Join(", ", due)), (filter.ToString(), string.Join(", ", found.Select(p => p.Title))));
            Assert.Equal(due, selected);

            // Whatever the filter has a lookup read by, all it holds comes back.
            Assert.All(found, purchase =>
            {
                int? id = purchase.Title == none ? null : Array.IndexOf(all, purchase.Title) + 1;
                Assert.Equal((id, id ?? -1, id ?? -1), (purchase.BuyerId, purchase.Payer!.LookupId, purchase.PayerCode!.LookupId));
                Assert.Equal(purchase.Title is there or untitled or rich ? id : null, purchase.Buyer?.Id);
                if (id is not null)
                {
                    Assert.Equal(purchase.Title is there or rich ? purchase.Title["of ".Length..] : null, purchase.Payer.LookupValue);
                    Assert.Equal(purchase.Title is there or untitled ? $"B{id}" : null, purchase.PayerCode.LookupValue);
                }
            });
        }
    }
}
