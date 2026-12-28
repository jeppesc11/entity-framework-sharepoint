using System.Linq.Expressions;
using Microsoft.Extensions.Logging;
using Microsoft.Extensions.Logging.Abstractions;
using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.Tests;

/// <summary>
/// Filters on whether a lookup is empty, which go by the id it holds, and on whether it leads to an item, which go by the item.
/// SharePoint left to itself goes by what the lookup shows, and takes one that shows nothing for empty: its item may be deleted, in the
/// recycle bin or without a title (verified on a tenant).
/// </summary>
public sealed class EmptyLookupTests
{
    private const string CustomerJoin =
        """<Joins><Join Type="LEFT" ListAlias="Customer"><Eq><FieldRef Name="RelationCustomer" RefType="Id" /><FieldRef List="Customer" Name="ID" /></Eq></Join></Joins>""";

    private const string Id = """<FieldRef Name="RelationCustomer" LookupId="TRUE" />""";

    /// <summary>What SharePoint finds an empty lookup by, if the view reads the lookup by its id.</summary>
    private const string Empty = $"<IsNull>{Id}</IsNull>";

    /// <summary>What it finds a lookup that holds an id by, whatever the view reads.</summary>
    private const string NotEmpty = $"""<Geq>{Id}<Value Type="Integer">1</Value></Geq>""";

    public static TheoryData<Expression<Func<UserCustomerRelation, bool>>, string, bool> Filters()
    {
        int?[] some = [null, 5];
        return new()
        {
            { r => r.CustomerId == null, Empty, true },
            { r => !r.CustomerId.HasValue, Empty, true },
            { r => some.Contains(r.CustomerId), $"""<Or>{Empty}<In>{Id}<Values><Value Type="Integer">5</Value></Values></In></Or>""", true },
            { r => some.Contains(r.Customer!.Id), $"""<Or>{Empty}<In>{Id}<Values><Value Type="Integer">5</Value></Values></In></Or>""", true },
            { r => !(r.CustomerId > 5), $"""<Or><Leq>{Id}<Value Type="Lookup">5</Value></Leq>{Empty}</Or>""", true },
            { r => r.CustomerId != null, NotEmpty, false },
            { r => r.CustomerId.HasValue, NotEmpty, false },
            { r => r.CustomerId != 5, $"""<Neq>{Id}<Value Type="Lookup">5</Value></Neq>""", false },
            { r => !(r.CustomerId == 5), $"""<Neq>{Id}<Value Type="Lookup">5</Value></Neq>""", false },
        };
    }

    [Theory]
    [MemberData(nameof(Filters))]
    public async Task A_filter_goes_by_the_id_which_the_view_reads_where_it_asks_for_an_empty_lookup(
        Expression<Func<UserCustomerRelation, bool>> filter, string where, bool isReadById)
    {
        var (gateway, _) = Relations.Fake();
        await using var context = Relations.Context(gateway);

        var whole = Assert.Single((await context.Relations.Where(filter).ToQueryPlanAsync()).Steps);
        var title = Assert.Single((await context.Relations.Where(filter).Select(r => r.Title).ToQueryPlanAsync()).Steps);

        // A whole item holds the id, so it is read by that anyway.
        var view = $"""<View Scope="Recursive"><Query><Where>{where}</Where></Query><ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" /><FieldRef Name="Title" />""";
        const string end = """</ViewFields><RowLimit Paged="TRUE">5000</RowLimit></View>""";
        Assert.Equal($"""{view}<FieldRef Name="RelationUser" LookupId="TRUE" />{Id}{end}""", whole.Caml);
        Assert.Equal($"{view}{(isReadById ? Id : "")}{end}", title.Caml);
        Assert.Empty(gateway.Requests);
    }

    [Fact]
    public async Task Comparing_a_navigation_with_null_asks_a_Server_Join_whether_it_finds_an_item()
    {
        var (gateway, _) = Relations.Fake();
        await using var context = Relations.Context(gateway);

        var none = Assert.Single((await context.Relations.Where(r => r.Customer == null).ToQueryPlanAsync()).Steps);
        var some = Assert.Single((await context.Relations.Where(r => !(null == r.Customer)).ToQueryPlanAsync()).Steps);

        const string view =
            """<View Scope="Recursive"><Query><Where>{0}</Where></Query>""" +
            """<ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" /><FieldRef Name="Title" /><FieldRef Name="Customer_owshiddenversion" /><FieldRef Name="RelationUser" LookupId="TRUE" /><FieldRef Name="RelationCustomer" LookupId="TRUE" /></ViewFields>""" +
            CustomerJoin +
            """<ProjectedFields><Field Name="Customer_owshiddenversion" Type="Lookup" List="Customer" ShowField="owshiddenversion" /></ProjectedFields><RowLimit Paged="TRUE">5000</RowLimit></View>""";
        Assert.Equal(["Customer"], none.ServerJoins);
        Assert.Equal(string.Format(view, """<IsNull><FieldRef Name="Customer_owshiddenversion" /></IsNull>"""), none.Caml);

        // One that leads to an item holds an id, which an index on the lookup tells: that makes the query possible on a large List.
        Assert.Equal(string.Format(view, $"""<And>{NotEmpty}<IsNotNull><FieldRef Name="Customer_owshiddenversion" /></IsNotNull></And>"""), some.Caml);
        Assert.Empty(gateway.CamlRequests);
    }

    [Fact]
    public async Task The_join_of_an_Include_tells_it_too()
    {
        var (gateway, _) = Relations.Fake();
        await using var context = Relations.Context(gateway);
        var included = context.Relations.Include(r => r.Customer);

        var plain = Assert.Single((await included.ToQueryPlanAsync()).Steps).Caml;
        var filtered = Assert.Single((await included.Where(r => r.Customer == null && r.Customer!.City == null).ToQueryPlanAsync()).Steps).Caml;

        Assert.Equal(
            plain.Replace(
                "<ViewFields>",
                """<Query><Where><And><IsNull><FieldRef Name="Customer_owshiddenversion" /></IsNull><IsNull><FieldRef Name="Customer_City" /></IsNull></And></Where></Query><ViewFields>"""),
            filtered);
    }

    [Fact]
    public async Task Lookups_that_hold_the_id_of_an_item_that_is_gone_can_be_asked_for()
    {
        var (gateway, _) = Relations.Fake();
        await using var context = Relations.Context(gateway);

        var step = Assert.Single((await context.Relations.Where(r => r.CustomerId != null && r.Customer == null).ToQueryPlanAsync()).Steps);

        Assert.Contains($"""<Where><And>{NotEmpty}<IsNull><FieldRef Name="Customer_owshiddenversion" /></IsNull></And></Where>""", step.Caml);
    }

    [Theory]
    [InlineData(true, """<FieldRef Name="AccountRegion" LookupId="TRUE" />""", """<IsNull><FieldRef Name="AccountRegion" LookupId="TRUE" /></IsNull>""")]
    [InlineData(false, "", """<Neq><FieldRef Name="AccountRegion" LookupId="TRUE" /><Value Type="Lookup">3</Value></Neq>""")]
    public async Task A_lookup_of_a_related_item_is_asked_on_its_own_List_and_no_item_has_none(bool isEmpty, string read, string where)
    {
        var (gateway, _, _) = Accounts.Fake();
        await using var context = Accounts.Context(gateway);

        var plan = await context.Orders.Where(isEmpty ? o => o.Account!.RegionId == null : o => o.Account!.RegionId != 3).ToQueryPlanAsync();

        Assert.Equal([QueryPlanStepKind.ReverseWalk, QueryPlanStepKind.Query], plan.Steps.Select(step => step.Kind));
        Assert.Equal($"""<View Scope="RecursiveAll"><Query><Where>{where}</Where></Query><ViewFields><FieldRef Name="ID" />{read}</ViewFields><RowLimit Paged="TRUE">5000</RowLimit></View>""", plan.Steps[0].Caml);
        Assert.Contains("""</In><IsNull><FieldRef Name="Account_owshiddenversion" /></IsNull></Or></Where>""", plan.Steps[1].Caml);
    }

    [Fact]
    public async Task A_Reverse_Walk_tells_whether_there_is_an_item_so_the_query_need_not_ask()
    {
        var (gateway, _, _) = Accounts.Fake();
        await using var context = Accounts.Context(gateway);
        const string found = """<In><FieldRef Name="OrderAccount" LookupId="TRUE" /><Values><!--at most 500 OrderAccount values per chunk--></Values></In>""";
        const string notVip = """<Or><Neq><FieldRef Name="Notes" /><Value Type="Text">VIP</Value></Neq><IsNull><FieldRef Name="Notes" /></IsNull></Or>""";

        var there = await context.Orders.Where(o => o.Account != null && o.Account.Notes != "VIP").ToQueryPlanAsync();
        var noneOrVip = await context.Orders.Where(o => o.Account == null || o.Account.Notes == "VIP").ToQueryPlanAsync();
        var either = await context.Orders.Where(o => (o.Account != null && o.Account.Revenue > 3) || (o.Account != null && o.Account.Revenue < 1)).ToQueryPlanAsync();

        Assert.Contains($"""<Where><And>{notVip}<IsNotNull><FieldRef Name="ID" /></IsNotNull></And></Where>""", there.Steps[0].Caml);
        Assert.Contains($"<Where>{found}</Where>", there.Steps[1].Caml);
        Assert.Empty(there.Steps[1].ServerJoins);
        Assert.Contains("holds a key the Reverse Walk found, in chunks", there.Steps[1].ToString());

        Assert.Contains("""<Where><Or><IsNull><FieldRef Name="ID" /></IsNull><Eq><FieldRef Name="Notes" /><Value Type="Text">VIP</Value></Eq></Or></Where>""", noneOrVip.Steps[0].Caml);
        Assert.Contains($"""<Where><Or>{found}<IsNull><FieldRef Name="Account_owshiddenversion" /></IsNull></Or></Where>""", noneOrVip.Steps[1].Caml);
        Assert.Contains("holds a key the Reverse Walk found, or leads to no item, in chunks", noneOrVip.Steps[1].ToString());

        Assert.Contains($"<Where>{found}</Where>", either.Steps[1].Caml);
    }

    /// <summary>The accounts cannot be asked about the order, so only what asks nothing but whether there is an account goes along to them.</summary>
    [Fact]
    public async Task A_condition_that_asks_about_the_order_too_stays_with_the_orders_beside_a_Reverse_Walk()
    {
        var (gateway, _, _) = Accounts.Fake();
        await using var context = Accounts.Context(gateway);

        var plan = await context.Orders.Where(o => o.Account!.Revenue > 5 && (o.Account != null || o.Title == "Chairs")).ToQueryPlanAsync();

        Assert.Equal([QueryPlanStepKind.ReverseWalk, QueryPlanStepKind.Query], plan.Steps.Select(step => step.Kind));
        Assert.Contains("""<Where><Gt><FieldRef Name="Revenue" /><Value Type="Number">5</Value></Gt></Where>""", plan.Steps[0].Caml);
        Assert.Contains(
            """<Or><And><Geq><FieldRef Name="OrderAccount" LookupId="TRUE" /><Value Type="Integer">1</Value></Geq><IsNotNull><FieldRef Name="Account_owshiddenversion" /></IsNotNull></And><Eq><FieldRef Name="Title" /><Value Type="Text">Chairs</Value></Eq></Or>""",
            plan.Steps[1].Caml);
    }

    [Fact]
    public async Task A_navigation_across_a_Logical_Relationship_cannot_be_compared_with_null()
    {
        var (gateway, _, _, _) = Engagements.Fake();
        await using var context = Engagements.Context(gateway);

        var error = await Assert.ThrowsAsync<NotSupportedException>(() => context.Engagements.Where(e => e.Client == null).ToQueryPlanAsync());

        Assert.Contains("the key that Logical Relationship 'Engagement.Client' follows", error.Message);
        Assert.Contains("e.g. r.Client!.Title", error.Message);
    }

    [Fact]
    public async Task A_lookup_read_as_a_value_is_asked_for_by_its_id_too_but_not_a_person_nor_a_dependent_lookup()
    {
        var (gateway, _) = Invoices();
        await using var context = Context(gateway);
        const string any = """<Value Type="Integer">1</Value></Geq>""";

        await SendsAsync(i => i.Project == null, """<IsNull><FieldRef Name="Project" LookupId="TRUE" /></IsNull>""", """<FieldRef Name="Project" LookupId="TRUE" />""");
        await SendsAsync(i => i.Project != null, $"""<Geq><FieldRef Name="Project" LookupId="TRUE" />{any}""", """<FieldRef Name="Project" />""");
        await SendsAsync(i => i.Source == null, """<IsNull><FieldRef Name="Source" LookupId="TRUE" /></IsNull>""", """<FieldRef Name="Source" LookupId="TRUE" />""");
        await SendsAsync(i => i.Source != null, $"""<Geq><FieldRef Name="Source" LookupId="TRUE" />{any}""", """<FieldRef Name="Source" />""");
        await SendsAsync(i => i.Approver == null, """<IsNull><FieldRef Name="Approver" /></IsNull>""", """<FieldRef Name="Approver" />""");
        await SendsAsync(i => i.Approver != null, """<IsNotNull><FieldRef Name="Approver" /></IsNotNull>""", """<FieldRef Name="Approver" />""");

        // It shows more of the project, and holds no id.
        await SendsAsync(i => i.ProjectCode == null, """<IsNull><FieldRef Name="Project_x003a_Code" /></IsNull>""", """<FieldRef Name="Project_x003a_Code" />""");
        await SendsAsync(i => i.ProjectCode != null, """<IsNotNull><FieldRef Name="Project_x003a_Code" /></IsNotNull>""", """<FieldRef Name="Project_x003a_Code" />""");

        async Task SendsAsync(Expression<Func<Invoice, bool>> filter, string where, string read)
        {
            var step = Assert.Single((await context.Invoices.Where(filter).ToQueryPlanAsync()).Steps);
            Assert.Contains($"<Where>{where}</Where>", step.Caml);
            Assert.Contains(read, step.Caml[..step.Caml.IndexOf("</ViewFields>", StringComparison.Ordinal)]);
        }
    }

    [Fact]
    public async Task A_lookup_is_read_by_its_id_last_or_a_dependent_lookup_after_it_would_come_without_one()
    {
        var (gateway, _) = Invoices();
        await using var context = Context(gateway);

        var step = Assert.Single((await context.Invoices.Where(i => i.Source == null && i.Project == null).ToQueryPlanAsync()).Steps);

        Assert.Contains(
            """<FieldRef Name="Title" /><FieldRef Name="Project_x003a_Code" /><FieldRef Name="Approver" /><FieldRef Name="Website" />""" +
            """<FieldRef Name="Source" LookupId="TRUE" /><FieldRef Name="Project" LookupId="TRUE" /></ViewFields>""",
            step.Caml);
    }

    [Fact]
    public async Task Only_a_value_that_may_be_a_lookups_needs_the_schema_to_be_asked_whether_it_is_empty()
    {
        var (gateway, _) = Invoices();
        await using var context = Context(gateway);

        await context.Invoices.Where(i => i.Website == null).ToQueryPlanAsync();
        Assert.Empty(gateway.Requests);

        await context.Invoices.Where(i => i.Project == null).ToQueryPlanAsync();
        Assert.NotEmpty(gateway.Requests);
    }

    [Fact]
    public async Task What_a_lookup_shows_is_fetched_apart_where_a_filter_has_the_query_read_its_id()
    {
        var (gateway, invoices) = Invoices();
        invoices
            .Row(1, ("Title", "I1"), ("Project", new Projected(7, "Apollo")))
            .Row(2, ("Title", "I2"), ("Project", Relations.NoLookup()));
        var log = new RecordingLoggerProvider();
        using var loggerFactory = LoggerFactory.Create(logging => logging.AddProvider(log));
        await using var context = Context(gateway, loggerFactory);
        var query = context.Invoices.Where(i => i.Project == null || i.Title == "I1");

        var plan = await query.ToQueryPlanAsync();
        var found = await query.ToListAsync();

        Assert.Equal((7, "Apollo"), (found[0].Project!.LookupId, found[0].Project!.LookupValue));
        Assert.Equal(-1, found[1].Project!.LookupId);
        Assert.Equal(2, gateway.CamlRequests.Count());
        Assert.Contains("the step reads Project by id, so what it shows is fetched by ID once its items are known", plan.ToString());
        Assert.Null(plan.ExpectedRequests);
        Assert.Equal(
            "Ran a query on List Lists/Invoices. Requests sent: 2. Items: 2. Fetched separately: Project (SharePoint gives only the id of a lookup that the filter asks to be empty).",
            Assert.Single(log.Queries));
    }

    [Fact]
    public async Task Nothing_is_fetched_apart_where_every_lookup_found_is_empty_or_none_is_shown()
    {
        var (gateway, _) = Invoices();
        await using var context = Context(gateway);

        await SendsOneAsync(context.Invoices.Where(i => i.Project == null && i.Title == "I1"));
        await SendsOneAsync(context.Invoices.Where(i => (i.Project == null && i.Title == "I1") || (i.Title == "I2" && i.Project == null)));
        await SendsOneAsync(context.Invoices.Where(i => i.Project == null || i.Title == "I1").Select(i => i.Title));
        await SendsOneAsync(context.Invoices.Where(i => i.Project != null || i.Title == "I1"));

        // The project of a related invoice is another: its List is asked for it apart, and nothing else is read there.
        var related = await context.Invoices.Where(i => i.Replaced!.Project == null || i.Replaced.Title == "I1").ToQueryPlanAsync();
        Assert.All(related.Steps, step => Assert.DoesNotContain("fetched by ID", step.ToString()));

        async Task SendsOneAsync<T>(IListQueryable<T> query) => Assert.Equal(1, (await query.ToQueryPlanAsync()).ExpectedRequests);
    }

    private static (FakeSharePointGateway Gateway, FakeSharePointGateway.FakeList Invoices) Invoices()
    {
        var gateway = new FakeSharePointGateway();
        return (gateway, gateway.AddList(Relations.CustomerSiteUrl, "Lists/Invoices")
            .Column("Title", FieldType.Text).Column("Project", FieldType.Lookup).Column("Project_x003a_Code", FieldType.Lookup, dependentLookup: true)
            .Column("Source", FieldType.Lookup).Column("Approver", FieldType.User).Column("Website", FieldType.URL).Column("InvoiceReplaced", FieldType.Lookup));
    }

    private static InvoicesContext Context(FakeSharePointGateway gateway, ILoggerFactory? log = null) =>
        new(new ListContextOptions().BindSiteRole("CustomerSite", new Uri(Relations.CustomerSiteUrl)).UseGateway(gateway).UseLoggerFactory(log ?? NullLoggerFactory.Instance));

    public sealed class Invoice
    {
        public int Id { get; set; }
        public string? Title { get; set; }

        /// <summary>A lookup to a List the model does not have, as the scaffolding writes one.</summary>
        public IFieldLookupValue? Project { get; set; }

        /// <summary>Another column of the project, which the lookup shows beside it.</summary>
        public IFieldLookupValue? ProjectCode { get; set; }

        /// <summary>A lookup read as whatever it holds.</summary>
        public IFieldValue? Source { get; set; }

        /// <summary>A person, read as the lookup value that one is too.</summary>
        public IFieldLookupValue? Approver { get; set; }

        public IFieldUrlValue? Website { get; set; }
        public Invoice? Replaced { get; set; }
    }

    private sealed class InvoicesContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Invoice> Invoices { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model) =>
            model.Entity<Invoice>().ToList("Lists/Invoices").InSiteRole("CustomerSite")
                .HasColumnName(i => i.ProjectCode, "Project_x003a_Code")
                .HasOne(i => i.Replaced).ViaLookup("InvoiceReplaced");
    }
}
