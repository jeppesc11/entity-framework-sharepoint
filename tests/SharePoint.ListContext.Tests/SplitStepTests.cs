using Microsoft.Extensions.Logging;
using Microsoft.Extensions.Logging.Abstractions;
using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.Tests;

/// <summary>
/// A step past the lookup column threshold, which planning replaces by a copy that reads some columns otherwise, still serves the
/// steps that start from it.
/// </summary>
public sealed class SplitStepTests
{
    private const string Site = "https://contoso.sharepoint.com/sites/customer-1";
    private const string HubSite = "https://contoso.sharepoint.com/sites/hub";

    public sealed class Office { public int Id { get; set; } public string? Title { get; set; } public string? Notes { get; set; } }
    public sealed class Client { public int Id { get; set; } public string? Title { get; set; } public string? Number { get; set; } }
    public sealed class Ledger { public int Id { get; set; } public string? Title { get; set; } public int? LedgerNumber { get; set; } }

    public sealed class Deal
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public string? ClientNumber { get; set; }
        public Client? Client { get; set; }
        public int? LedgerNumber { get; set; }
        public Ledger? Ledger { get; set; }
        public int? OfficeId { get; set; }
        public Office? Office { get; set; }

        /// <summary>A person.</summary>
        public int? OwnerId { get; set; }
        public IFieldLookupValue? F1 { get; set; }
        public IFieldLookupValue? F2 { get; set; }
        public IFieldLookupValue? F3 { get; set; }
        public IFieldLookupValue? F4 { get; set; }
        public IFieldLookupValue? F5 { get; set; }
        public IFieldLookupValue? F6 { get; set; }
        public IFieldLookupValue? F7 { get; set; }
        public IFieldLookupValue? F8 { get; set; }
        public IFieldLookupValue? F9 { get; set; }
        public IFieldLookupValue? F10 { get; set; }
        public IFieldLookupValue? F11 { get; set; }
        public IFieldLookupValue? F12 { get; set; }
        public IFieldLookupValue? F13 { get; set; }
        public IFieldLookupValue? F14 { get; set; }
    }

    public sealed class Visit
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public string? DealTitle { get; set; }
        public Deal? Deal { get; set; }
        public int? MainDealId { get; set; }
        public Deal? MainDeal { get; set; }
    }

    public sealed class DealsContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Deal> Deals { get; set; } = null!;
        public ListSet<Visit> Visits { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model)
        {
            model.Entity<Office>().ToList("Lists/Offices").InSiteRole("CustomerSite");
            model.Entity<Client>().ToList("Lists/Clients").InSiteRole("Hub");
            model.Entity<Ledger>().ToList("Lists/Ledgers").InSiteRole("Hub");
            model.Entity<Deal>().ToList("Lists/Deals").InSiteRole("CustomerSite")
                .HasOne(d => d.Office).ViaLookup("DealOffice")
                .HasOne(d => d.Client).ViaKey(d => d.ClientNumber, c => c.Number)
                .HasOne(d => d.Ledger).ViaKey(d => d.LedgerNumber, l => l.LedgerNumber);
            model.Entity<Visit>().ToList("Lists/Visits").InSiteRole("CustomerSite")
                .HasOne(v => v.Deal).ViaKey(v => v.DealTitle, d => d.Title)
                .HasOne(v => v.MainDeal).ViaLookup("MainDeal");
        }
    }

    private static (FakeSharePointGateway Gateway, DealsContext Context) Fake(ILoggerFactory? log = null)
    {
        var gateway = new FakeSharePointGateway();
        gateway.AddList(Site, "Lists/Offices").Column("Title", FieldType.Text).Column("Notes", FieldType.Note)
            .Row(3, ("Title", "Aarhus"), ("Notes", "By the harbour"));
        gateway.AddList(HubSite, "Lists/Clients").Column("Title", FieldType.Text).Column("Number", FieldType.Text)
            .Row(70, ("Title", "Contoso"), ("Number", "C-1"));
        gateway.AddList(HubSite, "Lists/Ledgers").Column("Title", FieldType.Text).Column("LedgerNumber", FieldType.Number)
            .Row(9, ("Title", "Sales"), ("LedgerNumber", 4100d));
        var deals = gateway.AddList(Site, "Lists/Deals").Column("Title", FieldType.Text).Column("ClientNumber", FieldType.Text)
            .Column("LedgerNumber", FieldType.Integer).Column("DealOffice", FieldType.Lookup).Column("OwnerId", FieldType.User);
        for (var i = 1; i <= 14; i++)
        {
            deals.Column($"F{i}", FieldType.Lookup);
        }

        deals.Row(5,
        [
            ("Title", "D5"), ("ClientNumber", "C-1"), ("LedgerNumber", 4100d), ("DealOffice", new FieldLookupValue(3)),
            ("Office_Title", new Projected(3, "Aarhus")), ("OwnerId", new FieldUserValue(21)),
            .. Enumerable.Range(1, 14).Select(i => ($"F{i}", (object?)new FieldLookupValue(i))),
        ]);
        deals.ServesLikeSharePoint = true;
        var visits = gateway.AddList(Site, "Lists/Visits").Column("Title", FieldType.Text).Column("DealTitle", FieldType.Text).Column("MainDeal", FieldType.Lookup)
            .Row(1, ("Title", "V1"), ("DealTitle", "D5"), ("MainDeal", new FieldLookupValue(5)),
                ("MainDeal_Title", new Projected(5, "D5")), ("MainDeal_ClientNumber", new Projected(5, "C-1")));
        visits.ServesLikeSharePoint = true;
        return (gateway, new DealsContext(new ListContextOptions()
            .BindSiteRole("CustomerSite", new Uri(Site)).BindSiteRole("Hub", new Uri(HubSite)).UseGateway(gateway).UseLoggerFactory(log ?? NullLoggerFactory.Instance)));
    }

    /// <summary>
    /// That a Deal has what each of its lookups shows, and the ids of its office and owner, though one request cannot read them all, and
    /// that the plan says how it got them.
    /// </summary>
    /// <param name="deal">The Deal.</param>
    /// <param name="gateway">What it was read through.</param>
    /// <param name="step">The step that read it.</param>
    /// <param name="lookedUp">How many columns SharePoint would look up to read it in one request.</param>
    /// <param name="apart">The columns that takes a second request.</param>
    private static void HasEveryLookup(Deal deal, FakeSharePointGateway gateway, QueryPlanStep step, int lookedUp, params string[] apart)
    {
        Assert.Equal(Enumerable.Range(1, 14), Enumerable.Range(1, 14).Select(i => ((IFieldLookupValue)typeof(Deal).GetProperty($"F{i}")!.GetValue(deal)!).LookupId));
        Assert.Equal((3, 21), (deal.OfficeId, deal.OwnerId));

        var requests = gateway.CamlRequests.Select(request => request.ViewXml).Where(view => view.Contains("\"F1\"") || view.Contains("\"F14\"")).ToList();
        Assert.Equal(2, requests.Count);
        Assert.Contains("""<FieldRef Name="OwnerId" LookupId="TRUE" />""", requests[0]);
        Assert.Contains($"""<ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" />{string.Concat(apart.Select(name => $"<FieldRef Name=\"{name}\" />"))}</ViewFields>""", requests[1]);
        Assert.Contains(
            $"Lookup column threshold: SharePoint would look up as many as {lookedUp} columns for the step, more than its limit of 12, so OwnerId is read by id, " +
            $"and {string.Join(", ", apart)} are fetched by ID once its items are known, per chunk of at most 500 items",
            step.ToString());
    }

    [Fact]
    public async Task The_query_itself_is_split_and_a_follow_up_fetch_and_an_In_Memory_Join_start_from_it()
    {
        var (gateway, context) = Fake();
        await using var _1 = context;
        var query = context.Deals.Include(d => d.Office).Include(d => d.Client);

        var plan = await query.ToQueryPlanAsync();
        var deal = Assert.Single(await query.ToListAsync());

        Assert.Equal([QueryPlanStepKind.Query, QueryPlanStepKind.FollowUpFetch, QueryPlanStepKind.InMemoryJoin], plan.Steps.Select(s => s.Kind));
        HasEveryLookup(deal, gateway, plan.Steps[0], 16, "F12", "F13", "F14");
        Assert.Equal(("Aarhus", "By the harbour", "Contoso"), (deal.Office!.Title, deal.Office.Notes, deal.Client!.Title));
    }

    [Fact]
    public async Task An_In_Memory_Join_is_split_and_a_follow_up_fetch_starts_from_it()
    {
        var (gateway, context) = Fake();
        await using var _1 = context;
        var query = context.Visits.Include(v => v.Deal).ThenInclude(d => d!.Office);

        var plan = await query.ToQueryPlanAsync();
        var visit = Assert.Single(await query.ToListAsync());

        Assert.Equal([QueryPlanStepKind.Query, QueryPlanStepKind.InMemoryJoin, QueryPlanStepKind.FollowUpFetch], plan.Steps.Select(s => s.Kind));
        HasEveryLookup(visit.Deal!, gateway, plan.Steps[1], 16, "F12", "F13", "F14");
        Assert.Equal("By the harbour", visit.Deal!.Office!.Notes);
    }

    [Fact]
    public async Task The_log_names_what_a_split_step_fetched_of_its_items_by_the_path_to_them()
    {
        var log = new RecordingLoggerProvider();
        using var loggerFactory = LoggerFactory.Create(logging => logging.AddProvider(log));
        var (_, context) = Fake(loggerFactory);
        await using var _1 = context;

        await context.Visits.Include(v => v.Deal).ThenInclude(d => d!.Office).ToListAsync();

        Assert.Equal(
            "Ran a query on List Lists/Visits. Requests sent: 4. Items: 1. Joined by SharePoint: Deal.Office. Fetched separately: Deal (SharePoint joins only across lookups); " +
            "Deal.Office.Notes (a join brings only lines of text, numbers, amounts and dates); " +
            "Deal.F12, Deal.F13, Deal.F14 (SharePoint looks up at most 12 columns for one query).",
            Assert.Single(log.Queries));
    }

    [Fact]
    public async Task A_follow_up_fetch_is_split_and_an_In_Memory_Join_waits_for_the_key_it_brings()
    {
        var (gateway, context) = Fake();
        await using var _1 = context;
        var query = context.Visits.Include(v => v.MainDeal).ThenInclude(d => d!.Ledger);

        var plan = await query.ToQueryPlanAsync();
        var visit = Assert.Single(await query.ToListAsync());

        Assert.Equal([QueryPlanStepKind.Query, QueryPlanStepKind.FollowUpFetch, QueryPlanStepKind.InMemoryJoin], plan.Steps.Select(s => s.Kind));
        HasEveryLookup(visit.MainDeal!, gateway, plan.Steps[1], 15, "F13", "F14");
        Assert.Equal("Sales", visit.MainDeal!.Ledger!.Title);
    }

    /// <summary>It is asked for by the filter once more, so one that does not meet that any more would be left out.</summary>
    [Fact]
    public async Task An_item_changed_before_its_lookups_past_the_threshold_are_fetched_is_asked_for_anew()
    {
        var (gateway, context) = Fake();
        await using var _1 = context;
        var deals = gateway.ListAt("Lists/Deals");
        gateway.OnCamlQuery = _ =>
        {
            if (gateway.CamlRequests.Count() == 2)
            {
                deals.ChangeElsewhere(5, ("Title", "D5, new"), ("F1", new FieldLookupValue(101)), ("F14", new FieldLookupValue(114)));
            }
        };

        var deal = Assert.Single(await context.Deals.Where(d => d.Title!.StartsWith("D")).OrderBy(d => d.Title).Take(3).ToListAsync());

        Assert.Equal(("D5, new", 101, 114), (deal.Title, deal.F1!.LookupId, deal.F14!.LookupId));
        Assert.Equal(4, gateway.CamlRequests.Count());
        var again = gateway.CamlRequests.ElementAt(2).ViewXml;
        Assert.StartsWith(
            """<View Scope="Recursive"><Query><Where><And><In><FieldRef Name="ID" /><Values><Value Type="Counter">5</Value></Values></In>""" +
            """<BeginsWith><FieldRef Name="Title" /><Value Type="Text">D</Value></BeginsWith></And></Where></Query><ViewFields>""", again);
        Assert.EndsWith("""<RowLimit Paged="TRUE">5000</RowLimit></View>""", again);
        context.Deals.Update(deal, d => d.Title);
        await context.SaveChangesAsync();
    }

    [Fact]
    public async Task One_that_is_changed_each_time_fails_the_query_after_five()
    {
        var (gateway, context) = Fake();
        await using var _1 = context;
        gateway.OnCamlQuery = _ => gateway.ListAt("Lists/Deals").ChangeElsewhere(5, ("Title", "D5, new"));

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.Deals.ToListAsync());

        Assert.StartsWith($"Item 5 of List Lists/Deals on Site {Site} was changed each of the 5 times that the query read it", error.Message);
        Assert.Equal(10, gateway.CamlRequests.Count());
    }

    /// <summary>As if the query had run a moment later.</summary>
    [Fact]
    public async Task An_item_deleted_before_its_lookups_past_the_threshold_are_fetched_is_left_out_rather_than_lack_them()
    {
        var (gateway, context) = Fake();
        await using var _1 = context;
        gateway.OnCamlQuery = request =>
        {
            if (gateway.CamlRequests.Count() == 2)
            {
                gateway.ListWith(request.ListId).Rows.Clear();
            }
        };

        Assert.Empty(await context.Deals.ToListAsync());
    }
}
