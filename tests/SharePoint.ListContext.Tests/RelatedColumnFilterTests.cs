using static SharePoint.Lists.Tests.Relations;

namespace SharePoint.Lists.Tests;

public sealed class RelatedColumnFilterTests
{
    private const string RelationViewFields =
        """<ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" /><FieldRef Name="Title" /><FieldRef Name="RelationUser" LookupId="TRUE" /><FieldRef Name="RelationCustomer" LookupId="TRUE" /></ViewFields>""";

    private const string CustomerTitleJoin =
        """<Joins><Join Type="LEFT" ListAlias="Customer"><Eq><FieldRef Name="RelationCustomer" RefType="Id" /><FieldRef List="Customer" Name="ID" /></Eq></Join></Joins>""" +
        """<ProjectedFields><Field Name="Customer_Title" Type="Lookup" List="Customer" ShowField="Title" /></ProjectedFields>""";

    /// <summary>The CAML of a query on the Junction List with a filter that joins Customer for its Title only.</summary>
    private static string FilterJoinView(string where) =>
        """<View Scope="Recursive"><ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" /><FieldRef Name="Title" />""" +
        """<FieldRef Name="Customer_Title" /><FieldRef Name="RelationUser" LookupId="TRUE" /><FieldRef Name="RelationCustomer" LookupId="TRUE" /></ViewFields>""" +
        CustomerTitleJoin +
        $"<Query><Where>{where}</Where></Query><RowLimit Paged=\"TRUE\">5000</RowLimit></View>";

    [Fact]
    public async Task A_filter_on_a_lookup_id_property_compares_the_lookup_column_by_id()
    {
        var (gateway, relations) = Fake();
        relations.Row(1, ("Title", "R1"), ("RelationUser", NoLookup()), ("RelationCustomer", Lookup(5)));
        await using var context = Context(gateway);
        var query = context.Relations.Where(r => r.CustomerId == 5);

        var step = Assert.Single((await query.ToQueryPlanAsync()).Steps);
        var relation = Assert.Single(await query.ToListAsync());

        var expected =
            $"""<View Scope="Recursive">{RelationViewFields}<Query><Where><Eq><FieldRef Name="RelationCustomer" LookupId="TRUE" /><Value Type="Lookup">5</Value></Eq></Where></Query><RowLimit Paged="TRUE">5000</RowLimit></View>""";
        Assert.Equal(expected, step.Caml);
        Assert.Empty(step.ServerJoins);
        Assert.Equal(expected, Assert.Single(gateway.CamlRequests).ViewXml);
        Assert.Equal(5, relation.CustomerId);
    }

    [Fact]
    public async Task A_filter_on_a_related_Text_column_runs_inside_one_Server_Join_step()
    {
        var (gateway, relations) = Fake();
        relations.Row(1,
            ("Title", "R1"), ("RelationUser", NoLookup()), ("RelationCustomer", Lookup(3)),
            ("Customer_Title", new Projected(3, "Contoso")));
        await using var context = Context(gateway);
        var query = context.Relations.Where(r => r.Customer!.Title == "Contoso");

        var plan = await query.ToQueryPlanAsync();
        var relation = Assert.Single(await query.ToListAsync());

        var expected = FilterJoinView("""<Eq><FieldRef Name="Customer_Title" /><Value Type="Lookup">Contoso</Value></Eq>""");
        var step = Assert.Single(plan.Steps);
        Assert.Equal(expected, step.Caml);
        Assert.Equal(["Customer"], step.ServerJoins);
        Assert.Contains("Server Join over Customer", plan.ToString());
        Assert.Equal(expected, Assert.Single(gateway.CamlRequests).ViewXml);

        // Filtering on a navigation does not load it: only Include does.
        Assert.Null(relation.Customer);
        Assert.Equal(3, relation.CustomerId);
    }

    [Fact]
    public async Task A_filter_on_an_included_navigations_Text_column_reuses_the_Include_Server_Join()
    {
        var (gateway, relations) = Fake();
        relations.Row(1,
            ("Title", "R1"), ("RelationUser", NoLookup()), ("RelationCustomer", Lookup(3)),
            ("Customer_Title", new Projected(3, "Contoso")), ("Customer_City", new Projected(3, "Aarhus")));
        await using var context = Context(gateway);
        var query = context.Relations.Include(r => r.Customer).Where(r => r.Customer!.City == "Aarhus");

        var step = Assert.Single((await query.ToQueryPlanAsync()).Steps);
        var relation = Assert.Single(await query.ToListAsync());

        var expected =
            """<View Scope="Recursive"><ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" /><FieldRef Name="Title" />""" +
            """<FieldRef Name="Customer_owshiddenversion" /><FieldRef Name="Customer_Title" /><FieldRef Name="Customer_City" /><FieldRef Name="RelationUser" LookupId="TRUE" /><FieldRef Name="RelationCustomer" LookupId="TRUE" /></ViewFields>""" +
            """<Joins><Join Type="LEFT" ListAlias="Customer"><Eq><FieldRef Name="RelationCustomer" RefType="Id" /><FieldRef List="Customer" Name="ID" /></Eq></Join></Joins>""" +
            """<ProjectedFields><Field Name="Customer_owshiddenversion" Type="Lookup" List="Customer" ShowField="owshiddenversion" /><Field Name="Customer_Title" Type="Lookup" List="Customer" ShowField="Title" />""" +
            """<Field Name="Customer_City" Type="Lookup" List="Customer" ShowField="City" /></ProjectedFields>""" +
            """<Query><Where><Eq><FieldRef Name="Customer_City" /><Value Type="Lookup">Aarhus</Value></Eq></Where></Query><RowLimit Paged="TRUE">5000</RowLimit></View>""";
        Assert.Equal(expected, step.Caml);
        Assert.Equal(["Customer"], step.ServerJoins);
        Assert.Equal(expected, Assert.Single(gateway.CamlRequests).ViewXml);
        Assert.Equal("Contoso", relation.Customer!.Title);
        Assert.Equal("Aarhus", relation.Customer.City);
    }

    [Fact]
    public async Task The_same_filter_reads_the_same_whether_Include_comes_before_or_after_it()
    {
        var (gateway, _) = Fake();
        await using var context = Context(gateway);

        var before = (await context.Relations.Include(r => r.Customer).Where(r => r.Customer!.Title == "Contoso").ToQueryPlanAsync()).Steps;
        var after = (await context.Relations.Where(r => r.Customer!.Title == "Contoso").Include(r => r.Customer).ToQueryPlanAsync()).Steps;

        Assert.Equal(Assert.Single(before).Caml, Assert.Single(after).Caml);
        Assert.Empty(gateway.CamlRequests);
    }

    [Fact]
    public async Task A_filter_on_one_navigation_joins_it_after_the_included_ones_and_loads_only_the_included()
    {
        var (gateway, relations) = Fake();
        relations.Row(1,
            ("Title", "R1"), ("RelationUser", Lookup(11)), ("RelationCustomer", Lookup(3)),
            ("User_Title", new Projected(11, "Ada")), ("User_Email", new Projected(11, "ada@contoso.com")),
            ("Customer_Title", new Projected(3, "Contoso")));
        await using var context = Context(gateway);
        var query = context.Relations.Include(r => r.User).Where(r => r.Customer!.Title == "Contoso");

        var step = Assert.Single((await query.ToQueryPlanAsync()).Steps);
        var relation = Assert.Single(await query.ToListAsync());

        Assert.Equal(["User", "Customer"], step.ServerJoins);
        Assert.Equal(
            """<View Scope="Recursive"><ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" /><FieldRef Name="Title" />""" +
            """<FieldRef Name="User_owshiddenversion" /><FieldRef Name="User_Title" /><FieldRef Name="User_Email" /><FieldRef Name="Customer_Title" /><FieldRef Name="RelationUser" LookupId="TRUE" /><FieldRef Name="RelationCustomer" LookupId="TRUE" /></ViewFields>""" +
            """<Joins><Join Type="LEFT" ListAlias="User"><Eq><FieldRef Name="RelationUser" RefType="Id" /><FieldRef List="User" Name="ID" /></Eq></Join>""" +
            """<Join Type="LEFT" ListAlias="Customer"><Eq><FieldRef Name="RelationCustomer" RefType="Id" /><FieldRef List="Customer" Name="ID" /></Eq></Join></Joins>""" +
            """<ProjectedFields><Field Name="User_owshiddenversion" Type="Lookup" List="User" ShowField="owshiddenversion" /><Field Name="User_Title" Type="Lookup" List="User" ShowField="Title" /><Field Name="User_Email" Type="Lookup" List="User" ShowField="Email" />""" +
            """<Field Name="Customer_Title" Type="Lookup" List="Customer" ShowField="Title" /></ProjectedFields>""" +
            """<Query><Where><Eq><FieldRef Name="Customer_Title" /><Value Type="Lookup">Contoso</Value></Eq></Where></Query><RowLimit Paged="TRUE">5000</RowLimit></View>""",
            Assert.Single(gateway.CamlRequests).ViewXml);
        Assert.Equal("Ada", relation.User!.Title);
        Assert.Null(relation.Customer);
    }

    [Fact]
    public async Task Filters_on_related_and_own_columns_combine_and_project_each_filtered_column_once()
    {
        var (gateway, _) = Fake();
        await using var context = Context(gateway);
        string[] cities = ["Aarhus", "Odense"];

        var step = Assert.Single((await context.Relations
            .Where(r => (r.Customer!.Title!.StartsWith("Con") || cities.Contains(r.Customer.City)) && r.Title != "R2")
            .Where(r => r.Customer!.Title!.Contains("so"))
            .ToQueryPlanAsync()).Steps);

        Assert.Equal(
            """<View Scope="Recursive"><ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" /><FieldRef Name="Title" />""" +
            """<FieldRef Name="Customer_Title" /><FieldRef Name="Customer_City" /><FieldRef Name="RelationUser" LookupId="TRUE" /><FieldRef Name="RelationCustomer" LookupId="TRUE" /></ViewFields>""" +
            """<Joins><Join Type="LEFT" ListAlias="Customer"><Eq><FieldRef Name="RelationCustomer" RefType="Id" /><FieldRef List="Customer" Name="ID" /></Eq></Join></Joins>""" +
            """<ProjectedFields><Field Name="Customer_Title" Type="Lookup" List="Customer" ShowField="Title" />""" +
            """<Field Name="Customer_City" Type="Lookup" List="Customer" ShowField="City" /></ProjectedFields>""" +
            "<Query><Where><And><And><Or>" +
            """<BeginsWith><FieldRef Name="Customer_Title" /><Value Type="Lookup">Con</Value></BeginsWith>""" +
            """<In><FieldRef Name="Customer_City" /><Values><Value Type="Lookup">Aarhus</Value><Value Type="Lookup">Odense</Value></Values></In>""" +
            "</Or>" +
            """<Or><Neq><FieldRef Name="Title" /><Value Type="Text">R2</Value></Neq><IsNull><FieldRef Name="Title" /></IsNull></Or>""" +
            "</And>" +
            """<Contains><FieldRef Name="Customer_Title" /><Value Type="Lookup">so</Value></Contains>""" +
            "</And></Where></Query><RowLimit Paged=\"TRUE\">5000</RowLimit></View>",
            step.Caml);
    }

    [Fact]
    public async Task A_related_column_is_empty_when_nothing_is_referenced_so_inequality_and_null_checks_include_those_rows()
    {
        var (gateway, _) = Fake();
        await using var context = Context(gateway);

        var notContoso = Assert.Single((await context.Relations.Where(r => r.Customer!.Title != "Contoso").ToQueryPlanAsync()).Steps).Caml;
        var noTitle = Assert.Single((await context.Relations.Where(r => r.Customer!.Title == null).ToQueryPlanAsync()).Steps).Caml;

        Assert.Equal(
            FilterJoinView(
                """<Or><Neq><FieldRef Name="Customer_Title" /><Value Type="Lookup">Contoso</Value></Neq><IsNull><FieldRef Name="Customer_Title" /></IsNull></Or>"""),
            notContoso);
        Assert.Equal(FilterJoinView("""<IsNull><FieldRef Name="Customer_Title" /></IsNull>"""), noTitle);
    }

    [Fact]
    public async Task Lookup_id_filters_cover_local_collections()
    {
        var (gateway, _) = Fake();
        await using var context = Context(gateway);
        int?[] ids = [5, 7];

        var any = Assert.Single((await context.Relations.Where(r => ids.Contains(r.CustomerId)).ToQueryPlanAsync()).Steps).Caml;

        Assert.Equal(
            $"""<View Scope="Recursive">{RelationViewFields}<Query><Where><In><FieldRef Name="RelationCustomer" LookupId="TRUE" /><Values><Value Type="Integer">5</Value><Value Type="Integer">7</Value></Values></In></Where></Query><RowLimit Paged="TRUE">5000</RowLimit></View>""",
            any);
        Assert.Empty(gateway.Requests);
    }

    [Fact]
    public async Task A_filter_on_the_related_Entitys_id_compares_the_lookup_column_by_id_without_a_join()
    {
        var (gateway, _) = Fake();
        await using var context = Context(gateway);

        var step = Assert.Single((await context.Relations.Where(r => r.Customer!.Id == 5).ToQueryPlanAsync()).Steps);

        Assert.Empty(step.ServerJoins);
        Assert.Equal(
            $"""<View Scope="Recursive">{RelationViewFields}<Query><Where><Eq><FieldRef Name="RelationCustomer" LookupId="TRUE" /><Value Type="Lookup">5</Value></Eq></Where></Query><RowLimit Paged="TRUE">5000</RowLimit></View>""",
            step.Caml);
        Assert.Empty(gateway.Requests);
    }

    [Fact]
    public async Task A_filter_over_more_than_one_Relationship_throws_naming_it()
    {
        var (gateway, _, _) = Accounts.Fake();
        await using var context = Accounts.Context(gateway);

        var error = await Assert.ThrowsAsync<NotSupportedException>(() => context.Orders.Where(o => o.Account!.Region!.Title == "North").ToQueryPlanAsync());

        Assert.Contains("o.Account.Region.Title", error.Message);
        Assert.Contains("more than one Relationship", error.Message);
        Assert.Empty(gateway.Requests);
    }

    [Fact]
    public async Task Comparing_a_navigation_with_an_Entity_throws_suggesting_its_id()
    {
        var (gateway, _) = Fake();
        await using var context = Context(gateway);
        var contoso = new ClientCustomer { Id = 3 };

        var error = await Assert.ThrowsAsync<NotSupportedException>(() => context.Relations.Where(r => r.Customer == contoso).ToQueryPlanAsync());

        Assert.Contains("r.Customer", error.Message);
        Assert.Contains("id", error.Message);
    }

    [Fact]
    public async Task A_related_filter_on_an_included_navigation_with_a_follow_up_filters_only_the_first_step()
    {
        var (gateway, _, _) = Accounts.Fake();
        await using var context = Accounts.Context(gateway);

        var filtered = (await context.Orders.Include(o => o.Account).Where(o => o.Account!.Title == "Contoso").ToQueryPlanAsync()).Steps;
        var unfiltered = (await context.Orders.Include(o => o.Account).ToQueryPlanAsync()).Steps;

        Assert.Equal(2, filtered.Count);
        Assert.Equal(
            unfiltered[0].Caml.Replace("<RowLimit Paged=\"TRUE\">5000</RowLimit></View>", string.Empty) +
            """<Query><Where><Eq><FieldRef Name="Account_Title" /><Value Type="Lookup">Contoso</Value></Eq></Where></Query><RowLimit Paged="TRUE">5000</RowLimit></View>""",
            filtered[0].Caml);
        Assert.Equal(QueryPlanStepKind.FollowUpFetch, filtered[1].Kind);
        Assert.Equal(unfiltered[1].Caml, filtered[1].Caml);
        Assert.Empty(gateway.CamlRequests);
    }
}
