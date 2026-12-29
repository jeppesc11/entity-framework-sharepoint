using PnP.Core.Model.SharePoint;
using static SharePoint.Lists.Tests.MixedChains;

namespace SharePoint.Lists.Tests;

/// <summary>
/// Include chains mixing Lookup and Logical Relationships across Sites: the include tree is split into Server
/// Join segments, each a chain of Lookup Relationships on one Site, connected by In-Memory Joins.
/// </summary>
public sealed class MixedChainTests
{
    [Fact]
    public async Task A_Logical_then_Lookup_chain_plans_an_In_Memory_Join_into_a_Server_Join_segment_on_the_other_Site()
    {
        var (gateway, _) = Fake();
        await using var context = Context(gateway);

        var plan = await context.Visits.Include(v => v.Client).ThenInclude(c => c!.Region).ToQueryPlanAsync();

        Assert.Equal(
            [QueryPlanStepKind.Query, QueryPlanStepKind.InMemoryJoin, QueryPlanStepKind.FollowUpFetch],
            plan.Steps.Select(s => s.Kind));
        var query = plan.Steps[0];
        Assert.Equal(new Uri(CustomerSiteUrl), query.Site);
        Assert.Empty(query.ServerJoins);

        var join = plan.Steps[1];
        Assert.Equal("Lists/Clients", join.List);
        Assert.Equal(new Uri(HubUrl), join.Site);
        Assert.Equal("Client", join.Navigation);
        Assert.Equal("ClientNumber", join.KeyField);
        Assert.Equal(["Region"], join.ServerJoins);
        Assert.Equal(
            """<View Scope="Recursive"><Query><Where><In><FieldRef Name="ClientNumber" /><Values><!--at most 500 ClientNumber values per chunk--></Values></In></Where></Query>""" +
            """<ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" /><FieldRef Name="Title" /><FieldRef Name="ClientNumber" /><FieldRef Name="Region_owshiddenversion" /><FieldRef Name="Region_Title" /><FieldRef Name="ClientRegion" LookupId="TRUE" /></ViewFields>""" +
            """<Joins><Join Type="LEFT" ListAlias="Region"><Eq><FieldRef Name="ClientRegion" RefType="Id" /><FieldRef List="Region" Name="ID" /></Eq></Join></Joins>""" +
            """<ProjectedFields><Field Name="Region_owshiddenversion" Type="Lookup" List="Region" ShowField="owshiddenversion" /><Field Name="Region_Title" Type="Lookup" List="Region" ShowField="Title" /></ProjectedFields><RowLimit Paged="TRUE">5000</RowLimit></View>""",
            join.Caml);

        // The Region's Note column is not a Projectable Column: it is fetched by id from the hub.
        var followUp = plan.Steps[2];
        Assert.Equal("Client.Region", followUp.Navigation);
        Assert.Equal("Lists/Regions", followUp.List);
        Assert.Equal(new Uri(HubUrl), followUp.Site);
        Assert.Equal(
            """<View Scope="RecursiveAll"><Query><Where><In><FieldRef Name="ID" /><Values><!--at most 500 ID values per chunk--></Values></In></Where></Query>""" +
            """<ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" /><FieldRef Name="Notes" /><FieldRef Name="LedgerNumber" /></ViewFields><RowLimit Paged="TRUE">5000</RowLimit></View>""",
            followUp.Caml);

        Assert.Contains(
            $"2. In-Memory Join of MixedClient for Client from List Lists/Clients on Site {new Uri(HubUrl)} (Hub) with Server Join over Region, " +
            "matching MixedVisit.ClientNumber to ClientNumber",
            plan.ToString());
        Assert.Empty(gateway.CamlRequests);
    }

    [Fact]
    public async Task A_Logical_then_Lookup_chain_materializes_every_level_from_both_Sites()
    {
        var (gateway, lists) = Fake();
        lists.Visits
            .Row(1, ("Title", "V1"), ("ClientNumber", "C-1"), ("VisitProject", Relations.NoLookup()))
            .Row(2, ("Title", "V2"), ("ClientNumber", "C-2"), ("VisitProject", Relations.NoLookup()))
            .Row(3, ("Title", "V3"), ("ClientNumber", "C-1"), ("VisitProject", Relations.NoLookup()))
            .Row(4, ("Title", "V4"), ("ClientNumber", null), ("VisitProject", Relations.NoLookup()));
        lists.Clients
            .Row(70, ("Title", "Contoso"), ("ClientNumber", "C-1"), ("ClientRegion", Relations.Lookup(5)), ("Region_Title", new Projected(5, "North")))
            .Row(80, ("Title", "Fabrikam"), ("ClientNumber", "C-2"), ("ClientRegion", Relations.NoLookup()), ("Region_Title", null));
        lists.Regions.Row(5, ("Notes", "Cold"));
        await using var context = Context(gateway);

        var result = await context.Visits.Include(v => v.Client).ThenInclude(c => c!.Region).ToListAsync();

        var contoso = result[0].Client!;
        Assert.Same(contoso, result[2].Client);
        Assert.Equal((70, "Contoso", 5), (contoso.Id, contoso.Title, contoso.RegionId));
        Assert.Equal((5, "North", "Cold"), (contoso.Region!.Id, contoso.Region.Title, contoso.Region.Notes));
        var fabrikam = result[1].Client!;
        Assert.Equal("Fabrikam", fabrikam.Title);
        Assert.Null(fabrikam.Region);
        Assert.Null(fabrikam.RegionId);
        Assert.Null(result[3].Client);

        Assert.Equal(
            [(new Uri(CustomerSiteUrl), lists.Visits.Id), (new Uri(HubUrl), lists.Clients.Id), (new Uri(HubUrl), lists.Regions.Id)],
            gateway.CamlRequests.Select(r => (r.Site, r.ListId)));
        Assert.Contains("<Joins>", gateway.CamlRequests.ElementAt(1).ViewXml);
        Assert.Equal(["5"], KeysIn(gateway.CamlRequests.Last().ViewXml));
    }

    [Fact]
    public async Task A_Lookup_then_Logical_chain_plans_a_Server_Join_segment_followed_by_an_In_Memory_Join_to_the_other_Site()
    {
        var (gateway, _) = Fake();
        await using var context = Context(gateway);

        var plan = await context.Visits.Include(v => v.Project).ThenInclude(p => p!.Client).ToQueryPlanAsync();

        // The Project's LedgerNumber, a Number column, is not a Projectable Column, so a follow-up fetch brings it.
        Assert.Equal(
            [QueryPlanStepKind.Query, QueryPlanStepKind.FollowUpFetch, QueryPlanStepKind.InMemoryJoin],
            plan.Steps.Select(s => s.Kind));
        var query = plan.Steps[0];
        Assert.Equal(["Project"], query.ServerJoins);
        Assert.Equal(
            """<View Scope="Recursive"><ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" /><FieldRef Name="Title" /><FieldRef Name="ClientNumber" />""" +
            """<FieldRef Name="Project_owshiddenversion" /><FieldRef Name="Project_Title" /><FieldRef Name="Project_ClientNumber" /><FieldRef Name="VisitProject" LookupId="TRUE" /></ViewFields>""" +
            """<Joins><Join Type="LEFT" ListAlias="Project"><Eq><FieldRef Name="VisitProject" RefType="Id" /><FieldRef List="Project" Name="ID" /></Eq></Join></Joins>""" +
            """<ProjectedFields><Field Name="Project_owshiddenversion" Type="Lookup" List="Project" ShowField="owshiddenversion" /><Field Name="Project_Title" Type="Lookup" List="Project" ShowField="Title" />""" +
            """<Field Name="Project_ClientNumber" Type="Lookup" List="Project" ShowField="ClientNumber" /></ProjectedFields><RowLimit Paged="TRUE">5000</RowLimit></View>""",
            query.Caml);
        Assert.Equal("Project", plan.Steps[1].Navigation);

        var join = plan.Steps[2];
        Assert.Equal("Project.Client", join.Navigation);
        Assert.Equal("Lists/Clients", join.List);
        Assert.Equal(new Uri(HubUrl), join.Site);
        Assert.Equal("ClientNumber", join.KeyField);
        Assert.Empty(join.ServerJoins);
        Assert.Contains(
            $"3. In-Memory Join of MixedClient for Project.Client from List Lists/Clients on Site {new Uri(HubUrl)} (Hub), " +
            "matching MixedProject.ClientNumber to ClientNumber",
            plan.ToString());
        Assert.Empty(gateway.CamlRequests);
    }

    [Fact]
    public async Task A_Lookup_then_Logical_chain_matches_the_joined_Entities_keys_on_the_other_Site()
    {
        var (gateway, lists) = Fake();
        SeedVisit(lists.Visits, 1, project: (10, "Alpha", "C-1"), clientNumber: null);
        SeedVisit(lists.Visits, 2, project: (11, "Beta", "C-2"), clientNumber: null);
        SeedVisit(lists.Visits, 3, project: (10, "Alpha", "C-1"), clientNumber: null);
        SeedVisit(lists.Visits, 4, project: null, clientNumber: null);
        lists.Projects.Row(10, ("LedgerNumber", 4100d)).Row(11, ("LedgerNumber", null));
        lists.Clients
            .Row(70, ("Title", "Contoso"), ("ClientNumber", "C-1"), ("ClientRegion", Relations.NoLookup()))
            .Row(80, ("Title", "Fabrikam"), ("ClientNumber", "C-2"), ("ClientRegion", Relations.NoLookup()));
        await using var context = Context(gateway);

        var result = await context.Visits.Include(v => v.Project).ThenInclude(p => p!.Client).ToListAsync();

        var alpha = result[0].Project!;
        Assert.Same(alpha, result[2].Project);
        Assert.Equal((10, "Alpha", 4100), (alpha.Id, alpha.Title, alpha.LedgerNumber));
        Assert.Equal((70, "Contoso", (int?)null), (alpha.Client!.Id, alpha.Client.Title, alpha.Client.RegionId));
        Assert.Equal("Fabrikam", result[1].Project!.Client!.Title);
        Assert.Null(result[3].Project);
        Assert.All(result, v => Assert.Null(v.Client));

        Assert.Equal(
            [(new Uri(CustomerSiteUrl), lists.Visits.Id), (new Uri(CustomerSiteUrl), lists.Projects.Id), (new Uri(HubUrl), lists.Clients.Id)],
            gateway.CamlRequests.Select(r => (r.Site, r.ListId)));
        Assert.Equal(["C-1", "C-2"], KeysIn(gateway.CamlRequests.Last().ViewXml));
    }

    [Fact]
    public async Task A_key_that_is_not_a_Projectable_Column_is_matched_once_the_follow_up_fetch_has_brought_it()
    {
        var (gateway, lists) = Fake();
        SeedVisit(lists.Visits, 1, project: (10, "Alpha", "C-1"), clientNumber: null);
        SeedVisit(lists.Visits, 2, project: (11, "Beta", "C-2"), clientNumber: null);
        lists.Projects.Row(10, ("LedgerNumber", 4100d)).Row(11, ("LedgerNumber", 4200d));
        lists.Ledgers.Row(5, ("Title", "Sales"), ("LedgerNumber", 4100d)).Row(6, ("Title", "Services"), ("LedgerNumber", 4200d));
        await using var context = Context(gateway);
        var query = context.Visits.Include(v => v.Project).ThenInclude(p => p!.Ledger);

        var plan = await query.ToQueryPlanAsync();
        var result = await query.ToListAsync();

        Assert.Equal(
            [QueryPlanStepKind.Query, QueryPlanStepKind.FollowUpFetch, QueryPlanStepKind.InMemoryJoin],
            plan.Steps.Select(s => s.Kind));
        Assert.Equal("Project.Ledger", plan.Steps[2].Navigation);
        Assert.Equal(["Sales", "Services"], result.Select(v => v.Project!.Ledger!.Title));
        Assert.Equal(["4100", "4200"], KeysIn(gateway.CamlRequests.Last().ViewXml));
    }

    [Fact]
    public async Task A_Number_key_projected_through_the_Server_Join_is_matched_without_a_follow_up_fetch()
    {
        var (gateway, lists) = Fake(ledgerNumberOnJoinedLists: FieldType.Number);
        foreach (var (visit, project, title, ledgerNumber) in new[] { (1, 10, "Alpha", "4100.00000000000"), (2, 11, "Beta", "4200.00000000000") })
        {
            lists.Visits.Row(visit,
                ("Title", $"V{visit}"), ("ClientNumber", null), ("VisitProject", Relations.Lookup(project)),
                ("Project_Title", new Projected(project, title)), ("Project_ClientNumber", new Projected(project, "C-1")),
                ("Project_LedgerNumber", new Projected(project, ledgerNumber)));
        }

        lists.Ledgers.Row(5, ("Title", "Sales"), ("LedgerNumber", 4100d)).Row(6, ("Title", "Services"), ("LedgerNumber", 4200d));
        await using var context = Context(gateway);
        var query = context.Visits.Include(v => v.Project).ThenInclude(p => p!.Ledger);

        var plan = await query.ToQueryPlanAsync();
        var result = await query.ToListAsync();

        Assert.Equal([QueryPlanStepKind.Query, QueryPlanStepKind.InMemoryJoin], plan.Steps.Select(s => s.Kind));
        Assert.Equal(["Sales", "Services"], result.Select(v => v.Project!.Ledger!.Title));
        Assert.Equal([4100, 4200], result.Select(v => v.Project!.LedgerNumber));
        Assert.Equal(["4100", "4200"], KeysIn(gateway.CamlRequests.Last().ViewXml));
    }

    [Fact]
    public async Task Sites_are_queried_in_parallel_but_the_requests_to_one_Site_one_after_another()
    {
        var (gateway, lists) = Fake();
        SeedVisit(lists.Visits, 1, project: (10, "Alpha", "C-1"), clientNumber: "C-1");
        SeedVisit(lists.Visits, 2, project: (11, "Beta", "C-2"), clientNumber: "C-1");
        lists.Projects.Row(10, ("LedgerNumber", 4100d)).Row(11, ("LedgerNumber", null));
        lists.Clients
            .Row(70, ("Title", "Contoso"), ("ClientNumber", "C-1"), ("ClientRegion", Relations.NoLookup()))
            .Row(80, ("Title", "Fabrikam"), ("ClientNumber", "C-2"), ("ClientRegion", Relations.NoLookup()));
        lists.Ledgers.Row(5, ("Title", "Sales"), ("LedgerNumber", 4100d));
        gateway.Latency = TimeSpan.FromMilliseconds(50);
        gateway.AnswersInCompany = request => request is Gateway.CamlQueryRequest query && (query.ListId == lists.Clients.Id || query.ListId == lists.Projects.Id);
        await using var context = Context(gateway);

        // The Visit's Client and the Project's Client are In-Memory Joins on the hub, the Project's follow-up fetch is on
        // the customer Site, and the Project's Ledger waits for the follow-up fetch that brings its key.
        var result = await context.Visits
            .Include(v => v.Client)
            .Include(v => v.Project).ThenInclude(p => p!.Client)
            .Include(v => v.Project).ThenInclude(p => p!.Ledger)
            .ToListAsync();

        Assert.Equal(["Contoso", "Contoso"], result.Select(v => v.Client!.Title));
        Assert.Equal(["Contoso", "Fabrikam"], result.Select(v => v.Project!.Client!.Title));
        Assert.Equal("Sales", result[0].Project!.Ledger!.Title);
        Assert.Null(result[1].Project!.Ledger);
        Assert.Equal(1, gateway.MostRequestsInFlightToOneSite);
        Assert.Equal(2, gateway.MostRequestsInFlight);
    }

    [Fact]
    public async Task An_item_reached_through_two_In_Memory_Joins_is_one_instance()
    {
        var (gateway, lists) = Fake();
        SeedVisit(lists.Visits, 1, project: (10, "Alpha", "C-1"), clientNumber: "C-1");
        SeedVisit(lists.Visits, 2, project: (10, "Alpha", "C-1"), clientNumber: "C-2");
        lists.Projects.Row(10, ("LedgerNumber", null));
        lists.Clients
            .Row(70, ("Title", "Contoso"), ("ClientNumber", "C-1"), ("ClientRegion", Relations.Lookup(5)), ("Region_Title", new Projected(5, "North")))
            .Row(80, ("Title", "Fabrikam"), ("ClientNumber", "C-2"), ("ClientRegion", Relations.Lookup(5)), ("Region_Title", new Projected(5, "North")));
        lists.Regions.Row(5, ("Notes", "Cold"));
        await using var context = Context(gateway);

        var result = await context.Visits
            .Include(v => v.Client).ThenInclude(c => c!.Region)
            .Include(v => v.Project).ThenInclude(p => p!.Client)
            .ToListAsync();

        var contoso = result[0].Client!;
        Assert.Same(contoso, result[0].Project!.Client);
        Assert.Same(contoso, result[1].Project!.Client);
        Assert.Same(contoso.Region, result[1].Client!.Region);
        Assert.Equal("Cold", contoso.Region!.Notes);
    }

    [Fact]
    public async Task A_Logical_Relationship_continued_from_a_join_inside_an_In_Memory_Join_waits_for_that_joins_follow_up_fetch()
    {
        var (gateway, lists) = Fake();
        lists.Visits.Row(1, ("Title", "V1"), ("ClientNumber", "C-1"), ("VisitProject", Relations.NoLookup()));
        lists.Clients.Row(70, ("Title", "Contoso"), ("ClientNumber", "C-1"), ("ClientRegion", Relations.Lookup(5)), ("Region_Title", new Projected(5, "North")));
        lists.Regions.Row(5, ("Notes", "Cold"), ("LedgerNumber", 4100d));
        lists.Ledgers.Row(9, ("Title", "Sales"), ("LedgerNumber", 4100d));
        await using var context = Context(gateway);
        var query = context.Visits.Include(v => v.Client).ThenInclude(c => c!.Region).ThenInclude(r => r!.Ledger);

        var plan = await query.ToQueryPlanAsync();
        var visit = Assert.Single(await query.ToListAsync());

        Assert.Equal(
            [QueryPlanStepKind.Query, QueryPlanStepKind.InMemoryJoin, QueryPlanStepKind.FollowUpFetch, QueryPlanStepKind.InMemoryJoin],
            plan.Steps.Select(s => s.Kind));
        Assert.Equal([null, "Client", "Client.Region", "Client.Region.Ledger"], plan.Steps.Select(s => s.Navigation));
        Assert.Contains("matching MixedRegion.LedgerNumber to LedgerNumber", plan.Steps[3].ToString());
        var region = visit.Client!.Region!;
        Assert.Equal((5, "North", "Cold", 4100), (region.Id, region.Title, region.Notes, region.LedgerNumber));
        Assert.Equal((9, "Sales"), (region.Ledger!.Id, region.Ledger.Title));
        Assert.Equal(["4100"], KeysIn(gateway.CamlRequests.Last().ViewXml));
    }

    [Fact]
    public async Task A_mixed_chain_runs_after_the_Reverse_Walk_of_a_filter_across_a_Logical_Relationship()
    {
        var (gateway, lists) = Fake();
        SeedVisit(lists.Visits, 1, project: (10, "Alpha", "C-2"), clientNumber: "C-1");
        lists.Projects.Row(10, ("LedgerNumber", 4100d));
        lists.Clients
            .Row(70, ("Title", "Contoso"), ("ClientNumber", "C-1"), ("ClientRegion", Relations.NoLookup()))
            .Row(80, ("Title", "Fabrikam"), ("ClientNumber", "C-2"), ("ClientRegion", Relations.NoLookup()));
        lists.Ledgers.Row(5, ("Title", "Sales"), ("LedgerNumber", 4100d));
        await using var context = Context(gateway);
        var query = context.Visits
            .Where(v => v.Client!.Title == "Contoso")
            .Include(v => v.Project).ThenInclude(p => p!.Client)
            .Include(v => v.Project).ThenInclude(p => p!.Ledger);

        var plan = await query.ToQueryPlanAsync();
        var visit = Assert.Single(await query.ToListAsync());

        Assert.Equal(
            [QueryPlanStepKind.ReverseWalk, QueryPlanStepKind.Query, QueryPlanStepKind.FollowUpFetch, QueryPlanStepKind.InMemoryJoin, QueryPlanStepKind.InMemoryJoin],
            plan.Steps.Select(s => s.Kind));
        Assert.Equal(["Project.Client", "Project.Ledger"], plan.Steps.Skip(3).Select(s => s.Navigation));
        Assert.Equal("Fabrikam", visit.Project!.Client!.Title);
        Assert.Equal("Sales", visit.Project.Ledger!.Title);
    }

    [Fact]
    public async Task A_Select_through_mixed_chains_reads_only_the_selected_columns_across_Sites()
    {
        var (gateway, lists) = Fake();
        SeedVisit(lists.Visits, 1, project: (10, "Alpha", "C-2"), clientNumber: "C-1");
        lists.Clients
            .Row(70, ("Title", "Contoso"), ("ClientNumber", "C-1"), ("ClientRegion", Relations.Lookup(5)), ("Region_Title", new Projected(5, "North")))
            .Row(80, ("Title", "Fabrikam"), ("ClientNumber", "C-2"), ("ClientRegion", Relations.NoLookup()));
        await using var context = Context(gateway);
        var query = context.Visits.Select(v => new { Region = v.Client!.Region!.Title, Client = v.Project!.Client!.Title });

        var plan = await query.ToQueryPlanAsync();
        var visit = Assert.Single(await query.ToListAsync());

        Assert.Equal(("North", "Fabrikam"), (visit.Region, visit.Client));
        Assert.Equal(["Client", "Project.Client"], plan.Steps.Skip(1).Select(s => s.Navigation));
        Assert.Equal(["Region"], plan.Steps[1].ServerJoins);
        Assert.DoesNotContain("Region_Notes", plan.Steps[1].Caml);
        Assert.DoesNotContain(plan.Steps, s => s.Kind == QueryPlanStepKind.FollowUpFetch);
    }

    [Fact]
    public async Task An_item_reached_through_a_Logical_Relationship_and_a_multi_value_lookup_is_one_instance()
    {
        var (gateway, products, categories) = Catalog.Fake();
        products.Column("FeaturedTitle", FieldType.Text)
            .Row(1, ("Title", "P1"), ("ProductCategories", Catalog.Lookups(12, 10)), ("FeaturedTitle", "Tools"));
        categories
            .Row(10, ("Title", "Tools"), ("Notes", "Hand tools"), ("Rank", 1d))
            .Row(12, ("Title", "Toys"), ("Notes", null), ("Rank", 2d));
        await using var context = new FeaturedProductsContext(new ListContextOptions()
            .BindSiteRole("CustomerSite", new Uri(Catalog.CustomerSiteUrl))
            .UseGateway(gateway));

        var product = Assert.Single(await context.Products.Include(p => p.Featured).Include(p => p.Categories).ToListAsync());

        Assert.Equal(["Toys", "Tools"], product.Categories!.Select(c => c.Title));
        Assert.Same(product.Featured, product.Categories![1]);
        Assert.Equal("Hand tools", product.Featured!.Notes);
    }

    /// <summary>
    /// A Visits row as SharePoint returns it for a Server Join over the Project lookup: the Project's Text columns
    /// projected as lookup values holding the Project's id, or bare nulls where the LEFT join found nothing.
    /// </summary>
    private static void SeedVisit(FakeSharePointGateway.FakeList visits, int id, (int Id, string Title, string ClientNumber)? project, string? clientNumber) =>
        visits.Row(id,
            ("Title", $"V{id}"),
            ("ClientNumber", clientNumber),
            ("VisitProject", project is { } p ? Relations.Lookup(p.Id) : Relations.NoLookup()),
            ("Project_Title", project is { } p1 ? new Projected(p1.Id, p1.Title) : null),
            ("Project_ClientNumber", project is { } p2 ? new Projected(p2.Id, p2.ClientNumber) : null));

    public sealed class FeaturedProduct
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public List<ProductCategory>? Categories { get; set; }
        public string? FeaturedTitle { get; set; }
        public ProductCategory? Featured { get; set; }
    }

    private sealed class FeaturedProductsContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<FeaturedProduct> Products { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model)
        {
            model.Entity<ProductCategory>().ToList("Lists/Categories").InSiteRole("CustomerSite");
            model.Entity<FeaturedProduct>()
                .ToList("Lists/Products")
                .InSiteRole("CustomerSite")
                .HasMany(p => p.Categories).ViaLookup("ProductCategories")
                .HasOne(p => p.Featured).ViaKey(p => p.FeaturedTitle, c => c.Title);
        }
    }

    /// <summary>The keys a keyed request's <c>In</c> asks for.</summary>
    private static List<string> KeysIn(string caml) =>
        System.Xml.Linq.XElement.Parse(caml).Descendants("In").Single().Element("Values")!.Elements("Value").Select(v => v.Value).ToList();
}

/// <summary>
/// Visits and Projects on a customer Site; Clients, their Regions and Ledgers on the hub. A Visit references its Client
/// by client number (Logical) and its Project by lookup; a Project references its Client by client number and its
/// Ledger by ledger number, held on Projects and Regions in a column of the type
/// <c>Fake</c> is given: by default Integer, which a Server Join does not project, so the key arrives with the follow-up fetch.
/// </summary>
internal static class MixedChains
{
    public const string HubUrl = Portal.HubUrl;
    public static readonly string CustomerSiteUrl = Portal.CustomerSiteUrl(1);

    public sealed record Lists(
        FakeSharePointGateway.FakeList Visits,
        FakeSharePointGateway.FakeList Projects,
        FakeSharePointGateway.FakeList Clients,
        FakeSharePointGateway.FakeList Regions,
        FakeSharePointGateway.FakeList Ledgers);

    public static (FakeSharePointGateway Gateway, Lists Lists) Fake(FieldType ledgerNumberOnJoinedLists = FieldType.Integer)
    {
        var gateway = new FakeSharePointGateway();
        var regions = gateway.AddList(HubUrl, "Lists/Regions")
            .Column("Title", FieldType.Text)
            .Column("Notes", FieldType.Note)
            .Column("LedgerNumber", ledgerNumberOnJoinedLists);
        var clients = gateway.AddList(HubUrl, "Lists/Clients")
            .Column("Title", FieldType.Text)
            .Column("ClientNumber", FieldType.Text)
            .Column("ClientRegion", FieldType.Lookup);
        var ledgers = gateway.AddList(HubUrl, "Lists/Ledgers")
            .Column("Title", FieldType.Text)
            .Column("LedgerNumber", FieldType.Number);
        var projects = gateway.AddList(CustomerSiteUrl, "Lists/Projects")
            .Column("Title", FieldType.Text)
            .Column("ClientNumber", FieldType.Text)
            .Column("LedgerNumber", ledgerNumberOnJoinedLists);
        var visits = gateway.AddList(CustomerSiteUrl, "Lists/Visits")
            .Column("Title", FieldType.Text)
            .Column("ClientNumber", FieldType.Text)
            .Column("VisitProject", FieldType.Lookup);
        return (gateway, new Lists(visits, projects, clients, regions, ledgers));
    }

    public static MixedContext Context(FakeSharePointGateway gateway) =>
        new(new ListContextOptions()
            .BindSiteRole("Hub", new Uri(HubUrl))
            .BindSiteRole("CustomerSite", new Uri(CustomerSiteUrl))
            .UseGateway(gateway));
}

public sealed class MixedRegion
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public string? Notes { get; set; }
    public int? LedgerNumber { get; set; }
    public MixedLedger? Ledger { get; set; }
}

public sealed class MixedClient
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public string? ClientNumber { get; set; }
    public int? RegionId { get; set; }
    public MixedRegion? Region { get; set; }
}

public sealed class MixedLedger
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public int? LedgerNumber { get; set; }
}

public sealed class MixedProject
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public string? ClientNumber { get; set; }
    public MixedClient? Client { get; set; }
    public int? LedgerNumber { get; set; }
    public MixedLedger? Ledger { get; set; }
}

public sealed class MixedVisit
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public string? ClientNumber { get; set; }
    public MixedClient? Client { get; set; }
    public int? ProjectId { get; set; }
    public MixedProject? Project { get; set; }
}

public sealed class MixedContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<MixedVisit> Visits { get; set; } = null!;

    public ListSet<MixedClient> Clients { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model)
    {
        model.Entity<MixedRegion>()
            .ToList("Lists/Regions")
            .InSiteRole("Hub")
            .HasOne(r => r.Ledger).ViaKey(r => r.LedgerNumber, l => l.LedgerNumber);
        model.Entity<MixedLedger>().ToList("Lists/Ledgers").InSiteRole("Hub");
        model.Entity<MixedClient>()
            .ToList("Lists/Clients")
            .InSiteRole("Hub")
            .HasOne(c => c.Region).ViaLookup("ClientRegion");
        model.Entity<MixedProject>()
            .ToList("Lists/Projects")
            .InSiteRole("CustomerSite")
            .HasOne(p => p.Client).ViaKey(p => p.ClientNumber, c => c.ClientNumber)
            .HasOne(p => p.Ledger).ViaKey(p => p.LedgerNumber, l => l.LedgerNumber);
        model.Entity<MixedVisit>()
            .ToList("Lists/Visits")
            .InSiteRole("CustomerSite")
            .HasOne(v => v.Client).ViaKey(v => v.ClientNumber, c => c.ClientNumber)
            .HasOne(v => v.Project).ViaLookup("VisitProject");
    }
}
