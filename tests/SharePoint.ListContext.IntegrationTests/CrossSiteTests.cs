using Microsoft.Extensions.DependencyInjection;

namespace SharePoint.Lists.IntegrationTests;

/// <summary>
/// Relationships across Sites, against a hub Site and two customer Sites provisioned for the run: one model,
/// its hub bound in code as configuration would, its customer Site bound per List Context.
/// </summary>
[Collection(CrossSitesCollection.Name)]
public sealed class CrossSiteTests(CrossSites sites, ITestOutputHelper output) : IAsyncLifetime
{
    private readonly Tenant _tenant = new(output, services => services.AddListContext<CrossSiteContext>(options => options.BindSiteRole("Hub", sites.Hub)));

    public Task InitializeAsync() => Task.CompletedTask;

    public async Task DisposeAsync() => await _tenant.DisposeAsync();

    [TenantFact]
    public async Task An_In_Memory_Join_fills_engagements_on_a_customer_Site_with_their_clients_from_the_hub()
    {
        await using var customer = Customer(sites.Customer1);
        await customer.ValidateModelAsync();
        var query = customer.Engagements.Include(e => e.Client);

        var plan = await query.ToQueryPlanAsync();
        var engagements = await query.ToListAsync();

        Assert.Equal([QueryPlanStepKind.Query, QueryPlanStepKind.InMemoryJoin], plan.Steps.Select(s => s.Kind));
        Assert.Equal([sites.Customer1, sites.Hub], plan.Steps.Select(s => s.Site));
        Assert.Equal(
            [("Contoso audit", "Contoso"), ("Fabrikam setup", "Fabrikam"), ("Orphan", null), ("No client", null)],
            engagements.OrderBy(e => e.Id).Select(e => (e.Title, e.Client?.Title)));
    }

    [TenantFact]
    public async Task One_model_reads_whichever_customer_Site_a_List_Context_is_bound_to()
    {
        await using var first = Customer(sites.Customer1);
        await using var second = Customer(sites.Customer2);

        var fromFirst = await first.Engagements.Include(e => e.Client).ToListAsync();
        var fromSecond = await second.Engagements.Include(e => e.Client).ToListAsync();

        Assert.Equal(4, fromFirst.Count);
        Assert.Equal(
            [("Northwind rollout", "Northwind"), ("Contoso support", "Contoso")],
            fromSecond.OrderBy(e => e.Id).Select(e => (e.Title, e.Client?.Title)));
    }

    [TenantFact]
    public async Task A_chain_from_task_to_engagement_to_hub_client_is_a_Server_Join_then_an_In_Memory_Join()
    {
        await using var customer = Customer(sites.Customer1);
        var query = customer.Tasks.Include(t => t.Engagement).ThenInclude(e => e!.Client);

        var plan = await query.ToQueryPlanAsync();
        var tasks = await query.ToListAsync();

        Assert.Equal([QueryPlanStepKind.Query, QueryPlanStepKind.InMemoryJoin], plan.Steps.Select(s => s.Kind));
        Assert.Equal(["Engagement"], plan.Steps[0].ServerJoins);
        Assert.Equal(sites.Hub, plan.Steps[1].Site);
        Assert.Equal(
            [("Plan audit", "Contoso audit", "Contoso"), ("Install", "Fabrikam setup", "Fabrikam"), ("Chase", "Orphan", null), ("Unassigned", null, null)],
            tasks.OrderBy(t => t.Id).Select(t => (t.Title, t.Engagement?.Title, t.Engagement?.Client?.Title)));
    }

    [TenantFact]
    public async Task A_filter_on_a_hub_client_column_walks_the_hub_first_and_matches_the_same_filter_in_memory()
    {
        foreach (var site in new[] { sites.Customer1, sites.Customer2 })
        {
            await using var customer = Customer(site);
            var all = await customer.Engagements.Include(e => e.Client).ToListAsync();
            var query = customer.Engagements.Include(e => e.Client).Where(e => e.Client!.Revenue > 1000);

            var plan = await query.ToQueryPlanAsync();
            var filtered = await query.ToListAsync();

            Assert.Equal(QueryPlanStepKind.ReverseWalk, plan.Steps[0].Kind);
            Assert.Equal(sites.Hub, plan.Steps[0].Site);
            Assert.Equal(
                all.Where(e => e.Client?.Revenue > 1000).Select(e => e.Title).Order(),
                filtered.Select(e => e.Title).Order());
            Assert.NotEmpty(filtered);
        }
    }

    [TenantFact]
    public async Task Item_Versions_are_read_directly_and_through_a_Server_Join()
    {
        await using var customer = Customer(sites.Customer1);

        // The fixture edited the second engagement twice after adding it; every other item was only added.
        var engagements = await customer.Engagements.ToListAsync();
        var query = customer.Tasks.Include(t => t.Engagement);
        var plan = await query.ToQueryPlanAsync();
        var tasks = await query.ToListAsync();

        Assert.Equal(
            [("Contoso audit", 1), ("Fabrikam setup", 3), ("Orphan", 1), ("No client", 1)],
            engagements.OrderBy(e => e.Id).Select(e => (e.Title, e.Version)));
        Assert.Contains("""<Field Name="Engagement_owshiddenversion" Type="Lookup" List="Engagement" ShowField="owshiddenversion" />""", Assert.Single(plan.Steps).Caml);
        Assert.Equal(
            [("Plan audit", 1), ("Install", 3), ("Chase", 1), ("Unassigned", null)],
            tasks.OrderBy(t => t.Id).Select(t => (t.Title, t.Engagement?.Version)));
    }

    private CrossSiteContext Customer(Uri site) => _tenant.Context<CrossSiteContext>(bind => bind.BindSiteRole("CustomerSite", site));
}
