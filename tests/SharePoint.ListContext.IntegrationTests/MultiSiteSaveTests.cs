using Microsoft.Extensions.DependencyInjection;

namespace SharePoint.Lists.IntegrationTests;

/// <summary>
/// Saving changes on two Sites in one save, on the ItNotes Lists of the hub and of customer Site 1, which the
/// run provisions empty.
/// </summary>
[Collection(CrossSitesCollection.Name)]
public sealed class MultiSiteSaveTests(CrossSites sites, ITestOutputHelper output) : IAsyncLifetime
{
    private readonly Tenant _tenant = new(output, services => services.AddListContext<ItNotesAcrossSitesContext>(options => options
        .BindSiteRole("Hub", sites.Hub)
        .BindSiteRole("CustomerSite", sites.Customer1)));

    public Task InitializeAsync() => Task.CompletedTask;

    public async Task DisposeAsync() => await _tenant.DisposeAsync();

    [TenantFact]
    public async Task One_save_creates_the_changes_of_the_hub_and_a_customer_Site_and_a_change_refused_on_the_hub_stops_neither_Site()
    {
        var run = Guid.NewGuid().ToString("N")[..8];
        ItNote hubFirst = new() { Title = "Hub first", Code = $"{run}-1" }, hubDuplicate = new() { Title = "Hub duplicate", Code = $"{run}-1" }, hubLast = new() { Title = "Hub last", Code = $"{run}-3", Amount = 3 };
        ItCustomerNote customerFirst = new() { Title = "Customer first", Code = $"{run}-1" }, customerLast = new() { Title = "Customer last", Code = $"{run}-2", Amount = 2.5 };
        await using var context = _tenant.Context<ItNotesAcrossSitesContext>();
        context.HubNotes.Add(hubFirst);
        context.CustomerNotes.Add(customerFirst);
        context.HubNotes.Add(hubDuplicate);
        context.CustomerNotes.Add(customerLast);
        context.HubNotes.Add(hubLast);

        var error = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        output.WriteLine(error.Message);
        Assert.Equal([hubFirst, customerFirst, hubDuplicate, customerLast, hubLast], error.Changes.Select(c => c.Entity));
        Assert.Equal(
            [ChangeOutcome.Succeeded, ChangeOutcome.Succeeded, ChangeOutcome.Failed, ChangeOutcome.Succeeded, ChangeOutcome.Succeeded],
            error.Changes.Select(c => c.Outcome));
        Assert.Equal([sites.Hub, sites.Customer1, sites.Hub, sites.Customer1, sites.Hub], error.Changes.Select(c => c.Site));
        Assert.Contains("SPDuplicateValuesFoundException", error.Changes[2].Error!.Code);
        Assert.Equal(0, hubDuplicate.Id);

        hubDuplicate.Code = $"{run}-2";
        Assert.Equal(1, await context.SaveChangesAsync());

        await using var reader = _tenant.Context<ItNotesAcrossSitesContext>();
        var hub = await reader.HubNotes.Where(n => n.Code!.StartsWith(run)).ToListAsync();
        Assert.Equal(
            [(hubFirst.Id, "Hub first", (double?)null), (hubLast.Id, "Hub last", 3), (hubDuplicate.Id, "Hub duplicate", null)],
            hub.OrderBy(n => n.Id).Select(n => (n.Id, n.Title, n.Amount)));
        var customer = await reader.CustomerNotes.Where(n => n.Code!.StartsWith(run)).ToListAsync();
        Assert.Equal(
            [(customerFirst.Id, "Customer first", (double?)null), (customerLast.Id, "Customer last", 2.5)],
            customer.OrderBy(n => n.Id).Select(n => (n.Id, n.Title, n.Amount)));
    }
}
