using Microsoft.Extensions.DependencyInjection;
using PnP.Core.Model.SharePoint;
using PnP.Core.QueryModel;

namespace SharePoint.Lists.IntegrationTests;

public sealed class ItCase
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public string? ContentTypeId { get; set; }
    public int? ParentId { get; set; }
    public ItCase? Parent { get; set; }
}

public sealed class ItCasesContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<ItCase> Cases { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model) =>
        model.Entity<ItCase>().ToList("Lists/ItCases").InSiteRole("CustomerSite").HasOne(c => c.Parent).ViaLookup("Parent");
}

/// <summary>The content type of an item, on a List of its own on customer Site 1, whose default content type is Item.</summary>
[Collection(CrossSitesCollection.Name)]
public sealed class ContentTypeTests(CrossSites sites, ITestOutputHelper output) : IAsyncLifetime
{
    private readonly Tenant _tenant = new(output, services => services
        .AddListContext<ItCasesContext>(options => options.BindSiteRole("CustomerSite", sites.Customer1)));

    public Task InitializeAsync() => Task.CompletedTask;

    public async Task DisposeAsync() => await _tenant.DisposeAsync();

    [TenantFact]
    public async Task An_item_is_added_read_filtered_on_and_updated_with_a_content_type_that_is_not_the_Lists_default()
    {
        const string siteIncident = "0x0100A1B2C3D4E5F60718293A4B5C6D7E8F91";
        string incident, item;
        using (var site = await _tenant.PnPContextAsync(sites.Customer1))
        {
            await site.Web.ContentTypes.AddAsync(siteIncident, "ItIncident", "", "ListContext integration");
            var list = await site.Web.Lists.AddAsync("ItCases", ListTemplateType.GenericList);
            list.ContentTypesEnabled = true;
            await list.UpdateAsync();
            await list.ContentTypes.AddAvailableContentTypeAsync(siteIncident);
            await list.Fields.AddLookupAsync("Parent", new FieldLookupOptions { LookupListId = list.Id, LookupFieldName = "Title" });
            var types = (await site.Web.Lists.GetByTitleAsync("ItCases", l => l.ContentTypes.QueryProperties(c => c.StringId, c => c.Name))).ContentTypes.AsRequested().ToList();
            incident = types.Single(c => c.Name == "ItIncident").StringId;
            item = types.Single(c => c.Name == "Item").StringId;
        }

        await using var context = _tenant.Context<ItCasesContext>();
        await context.ValidateModelAsync();
        var (byList, bySite, byDefault) = (
            new ItCase { Title = "by its id on the List", ContentTypeId = incident },
            new ItCase { Title = "by its id on the Site", ContentTypeId = siteIncident },
            new ItCase { Title = "default" });
        context.Cases.AddRange([byList, bySite, byDefault]);
        Assert.Equal(3, await context.SaveChangesAsync());

        var read = await context.Cases.OrderBy(c => c.Id).ToListAsync();
        Assert.Equal([incident, incident, item], read.Select(c => c.ContentTypeId));

        string[] both = [incident, item];
        Assert.Equal(2, (await context.Cases.Where(c => c.ContentTypeId!.StartsWith(siteIncident)).ToListAsync()).Count);
        Assert.Equal([byDefault.Id], (await context.Cases.Where(c => c.ContentTypeId != incident).ToListAsync()).Select(c => c.Id));
        Assert.Equal(3, (await context.Cases.Where(c => both.Contains(c.ContentTypeId)).ToListAsync()).Count);

        // Each Update raises the Item Version by one, as the library counts on: the third is made with the second's.
        read[0].ContentTypeId = item;
        read[0].ParentId = bySite.Id;
        context.Cases.Update(read[0], c => new { c.ContentTypeId, c.ParentId });
        await context.SaveChangesAsync();
        read[0].Title = "changed";
        context.Cases.Update(read[0]);
        await context.SaveChangesAsync();
        context.Cases.Update(read[0], c => c.Title!);
        await context.SaveChangesAsync();

        var changed = await context.Cases.Include(c => c.Parent).SingleAsync(c => c.Id == byList.Id);
        Assert.Equal((item, incident), (changed.ContentTypeId, changed.Parent!.ContentTypeId));

        context.Cases.Add(new ItCase { Title = "unknown", ContentTypeId = "0x0100FFFFFFFFFFFFFFFFFFFFFFFFFFFFFFFF" });
        Assert.Contains($"ItIncident ({incident})", (await Assert.ThrowsAsync<InvalidOperationException>(() => context.SaveChangesAsync())).Message);
    }
}
