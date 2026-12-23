using static SharePoint.Lists.Tests.Chains;

namespace SharePoint.Lists.Tests;

public sealed class ThenIncludeTests
{
    private const string ThreeHopCaml =
        """<View Scope="Recursive"><ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" /><FieldRef Name="Title" />""" +
        """<FieldRef Name="Employee_owshiddenversion" /><FieldRef Name="Employee_Title" /><FieldRef Name="Employee_Office_ID" /><FieldRef Name="Employee_Office_owshiddenversion" /><FieldRef Name="Employee_Office_Title" />""" +
        """<FieldRef Name="Employee_Office_Country_ID" /><FieldRef Name="Employee_Office_Country_owshiddenversion" /><FieldRef Name="Employee_Office_Country_Title" /><FieldRef Name="Employee_Office_Country_Code" /><FieldRef Name="ExpenseEmployee" LookupId="TRUE" /></ViewFields>""" +
        """<Joins>""" +
        """<Join Type="LEFT" ListAlias="Employee"><Eq><FieldRef Name="ExpenseEmployee" RefType="Id" /><FieldRef List="Employee" Name="ID" /></Eq></Join>""" +
        """<Join Type="LEFT" ListAlias="Employee_Office"><Eq><FieldRef List="Employee" Name="StaffOffice" RefType="Id" /><FieldRef List="Employee_Office" Name="ID" /></Eq></Join>""" +
        """<Join Type="LEFT" ListAlias="Employee_Office_Country"><Eq><FieldRef List="Employee_Office" Name="OfficeCountry" RefType="Id" /><FieldRef List="Employee_Office_Country" Name="ID" /></Eq></Join>""" +
        """</Joins>""" +
        """<ProjectedFields>""" +
        """<Field Name="Employee_owshiddenversion" Type="Lookup" List="Employee" ShowField="owshiddenversion" /><Field Name="Employee_Title" Type="Lookup" List="Employee" ShowField="Title" />""" +
        """<Field Name="Employee_Office_ID" Type="Lookup" List="Employee_Office" ShowField="ID" />""" +
        """<Field Name="Employee_Office_owshiddenversion" Type="Lookup" List="Employee_Office" ShowField="owshiddenversion" /><Field Name="Employee_Office_Title" Type="Lookup" List="Employee_Office" ShowField="Title" />""" +
        """<Field Name="Employee_Office_Country_ID" Type="Lookup" List="Employee_Office_Country" ShowField="ID" />""" +
        """<Field Name="Employee_Office_Country_owshiddenversion" Type="Lookup" List="Employee_Office_Country" ShowField="owshiddenversion" /><Field Name="Employee_Office_Country_Title" Type="Lookup" List="Employee_Office_Country" ShowField="Title" />""" +
        """<Field Name="Employee_Office_Country_Code" Type="Lookup" List="Employee_Office_Country" ShowField="Code" />""" +
        """</ProjectedFields><RowLimit Paged="TRUE">5000</RowLimit></View>""";

    [Fact]
    public async Task A_three_hop_chain_plans_one_Server_Join_step_with_three_joins()
    {
        var (gateway, _) = Fake();
        await using var context = Context(gateway);

        var plan = await ThreeHops(context).ToQueryPlanAsync();

        var step = plan.Steps[0];
        Assert.Equal(QueryPlanStepKind.Query, step.Kind);
        Assert.Equal("Lists/Expenses", step.List);
        Assert.Equal(["Employee", "Employee.Office", "Employee.Office.Country"], step.ServerJoins);
        Assert.Equal(ThreeHopCaml, step.Caml);
        Assert.Contains("Server Join over Employee, Employee.Office, Employee.Office.Country", plan.ToString());
        Assert.Empty(gateway.CamlRequests);

        // The lookups that joins continue over are read by themselves only where those find nothing.
        Assert.Equal(["Employee", "Employee.Office"], plan.Steps.Skip(1).Select(s => s.Navigation));
        Assert.StartsWith(
            $"Follow-up fetch of StaffMember for Employee from List Lists/Staff on Site {CustomerSiteUrl} (CustomerSite) by ID, " +
            "only of those whose Office the Server Join does not find, in chunks of at most 500 keys",
            plan.Steps[1].ToString());
        Assert.Contains("only of those whose Country the Server Join does not find", plan.Steps[2].ToString());
        Assert.Contains("""<ViewFields><FieldRef Name="ID" /><FieldRef Name="OfficeCountry" LookupId="TRUE" /></ViewFields>""", plan.Steps[2].Caml);
    }

    [Fact]
    public async Task Every_level_of_the_chain_is_materialized_from_one_CAML_query()
    {
        var (gateway, lists) = Fake();
        Seed(lists.Expenses, 1, employee: (5, "Ada"), office: (20, "Aarhus"), country: (30, "Denmark", "DK"));
        Seed(lists.Expenses, 2, employee: null, office: null, country: null);
        await using var context = Context(gateway);

        var result = await ThreeHops(context).ToListAsync();

        var ada = result[0].Employee!;
        Assert.Equal((5, "Ada"), (ada.Id, ada.Title));
        Assert.Equal(5, result[0].EmployeeId);
        Assert.Equal((20, "Aarhus"), (ada.Office!.Id, ada.Office.Title));
        Assert.Equal(20, ada.OfficeId);
        Assert.Equal((30, "Denmark", "DK"), (ada.Office.Country!.Id, ada.Office.Country.Title, ada.Office.Country.Code));
        Assert.Equal(30, ada.Office.CountryId);
        Assert.Null(ada.Manager);

        Assert.Null(result[1].Employee);
        Assert.Null(result[1].EmployeeId);

        var caml = Assert.Single(gateway.CamlRequests);
        Assert.Equal(ThreeHopCaml, caml.ViewXml);
        Assert.Equal(lists.Expenses.Id, caml.ListId);
    }

    [Fact]
    public async Task Where_a_further_level_has_no_item_the_navigation_is_null_and_the_item_before_it_is_asked_for_its_lookup()
    {
        var (gateway, lists) = Fake();
        Seed(lists.Expenses, 1, employee: (5, "Ada"), office: (20, "Aarhus"), country: (30, "Denmark", "DK"));
        Seed(lists.Expenses, 2, employee: (6, "Bo"), office: (21, "Remote"), country: null);
        Seed(lists.Expenses, 3, employee: (7, "Cy"), office: null, country: null);
        lists.Staff.Row(7, ("StaffOffice", Relations.NoLookup()));
        lists.Offices.Row(21, ("OfficeCountry", Relations.NoLookup()));
        await using var context = Context(gateway);

        var result = await ThreeHops(context).ToListAsync();

        Assert.Equal("Denmark", result[0].Employee!.Office!.Country!.Title);
        var remote = result[1].Employee!.Office!;
        Assert.Equal("Remote", remote.Title);
        Assert.Null(remote.Country);
        Assert.Null(remote.CountryId);

        Assert.Equal("Cy", result[2].Employee!.Title);
        Assert.Null(result[2].Employee!.Office);
        Assert.Null(result[2].Employee!.OfficeId);

        Assert.Equal([(lists.Expenses.Id, ""), (lists.Staff.Id, "7"), (lists.Offices.Id, "21")], gateway.CamlRequests.Select(r => (r.ListId, KeysIn(r.ViewXml))));
    }

    [Fact]
    public async Task An_item_referenced_on_many_rows_is_one_instance_at_every_level_across_pages()
    {
        var (gateway, lists) = Fake();
        lists.Expenses.PageSize = 2;
        foreach (var (id, employee) in new[] { (1, 5), (2, 6), (3, 5), (4, 6), (5, 5) })
        {
            Seed(lists.Expenses, id, employee: (employee, $"S{employee}"), office: (20, "Aarhus"), country: (30, "Denmark", "DK"));
        }

        await using var context = Context(gateway);

        var result = new List<Expense>();
        await foreach (var expense in ThreeHops(context).AsAsyncEnumerable())
        {
            result.Add(expense);
        }

        Assert.Equal(3, gateway.CamlRequests.Count());
        Assert.Equal(2, result.Select(e => e.Employee).Distinct(ReferenceEqualityComparer.Instance).Count());
        Assert.Same(result[0].Employee, result[4].Employee);
        Assert.Single(result.Select(e => e.Employee!.Office).Distinct(ReferenceEqualityComparer.Instance));
        Assert.Single(result.Select(e => e.Employee!.Office!.Country).Distinct(ReferenceEqualityComparer.Instance));
    }

    [Fact]
    public async Task An_item_reached_at_two_levels_is_one_instance_with_the_navigations_of_both()
    {
        var (gateway, lists) = Fake();
        // Expense 1 is by Ada (5), managed by Bo (6); expense 2 is by Bo, managed by Cy (7).
        lists.Expenses
            .Row(1,
                ("Title", "E1"), ("ExpenseEmployee", Relations.Lookup(5)), ("Employee_Title", new Projected(5, "Ada")),
                ("Employee_Manager_ID", new Projected(6, "6")), ("Employee_Manager_Title", new Projected(6, "Bo")))
            .Row(2,
                ("Title", "E2"), ("ExpenseEmployee", Relations.Lookup(6)), ("Employee_Title", new Projected(6, "Bo")),
                ("Employee_Manager_ID", new Projected(7, "7")), ("Employee_Manager_Title", new Projected(7, "Cy")));
        // A StaffMember's own lookup id comes from a follow-up fetch at both levels, as its Office is not included.
        foreach (var id in new[] { 5, 6, 7 })
        {
            lists.Staff.Row(id, ("StaffOffice", Relations.NoLookup()));
        }

        await using var context = Context(gateway);
        var query = context.Expenses.Include(e => e.Employee).ThenInclude(s => s!.Manager);

        var result = await query.ToListAsync();

        var plan = await query.ToQueryPlanAsync();
        Assert.Equal(["Employee", "Employee.Manager"], plan.Steps[0].ServerJoins);
        Assert.Equal(["Employee", "Employee.Manager"], plan.Steps.Skip(1).Select(s => s.Navigation));
        var bo = result[1].Employee!;
        Assert.Same(bo, result[0].Employee!.Manager);
        Assert.Equal("Cy", bo.Manager!.Title);
        Assert.Null(bo.Manager.Manager);
    }

    [Fact]
    public async Task An_item_of_the_query_also_reached_as_a_related_item_is_one_instance_and_is_not_fetched_again()
    {
        var (gateway, lists) = Fake();
        lists.Staff
            .Row(5, ("Title", "Ada"), ("StaffOffice", Relations.NoLookup()), ("StaffManager", Relations.Lookup(6)), ("Manager_Title", new Projected(6, "Bo")))
            .Row(6, ("Title", "Bo"), ("StaffOffice", Relations.Lookup(20)), ("StaffManager", Relations.NoLookup()), ("Manager_Title", null));
        await using var context = Context(gateway);

        var result = await context.Staff.Include(s => s.Manager).ToListAsync();

        var bo = result[1];
        Assert.Same(bo, result[0].Manager);
        Assert.Equal(20, bo.OfficeId);
        Assert.Null(bo.Manager);

        // Bo's own row brought the Office id a follow-up fetch would otherwise fetch for the manager.
        Assert.Single(gateway.CamlRequests);
    }

    [Fact]
    public async Task An_item_that_references_itself_is_its_own_navigation()
    {
        var (gateway, lists) = Fake();
        lists.Staff.Row(5,
            ("Title", "Ada"), ("StaffOffice", Relations.Lookup(20)), ("StaffManager", Relations.Lookup(5)), ("Manager_Title", new Projected(5, "Ada")));
        await using var context = Context(gateway);

        var ada = Assert.Single(await context.Staff.Include(s => s.Manager).ToListAsync());

        Assert.Same(ada, ada.Manager);
        Assert.Equal((5, "Ada", 20), (ada.Id, ada.Title, ada.OfficeId));
        Assert.Single(gateway.CamlRequests);
    }

    [Fact]
    public async Task Two_items_that_reference_each_other_are_each_others_navigations()
    {
        var (gateway, lists) = Fake();
        lists.Staff
            .Row(5,
                ("Title", "Ada"), ("StaffOffice", Relations.NoLookup()), ("StaffManager", Relations.Lookup(6)), ("Manager_Title", new Projected(6, "Bo")),
                ("Manager_Manager_ID", new Projected(5, "5")), ("Manager_Manager_Title", new Projected(5, "Ada")))
            .Row(6,
                ("Title", "Bo"), ("StaffOffice", Relations.NoLookup()), ("StaffManager", Relations.Lookup(5)), ("Manager_Title", new Projected(5, "Ada")),
                ("Manager_Manager_ID", new Projected(6, "6")), ("Manager_Manager_Title", new Projected(6, "Bo")));
        await using var context = Context(gateway);

        var result = await context.Staff.Include(s => s.Manager).ThenInclude(m => m!.Manager).ToListAsync();

        Assert.Equal(["Ada", "Bo"], result.Select(s => s.Title));
        Assert.Same(result[1], result[0].Manager);
        Assert.Same(result[0], result[1].Manager);
        Assert.Single(gateway.CamlRequests);
    }

    [Fact]
    public async Task A_column_of_a_further_level_that_is_not_a_Projectable_Column_is_fetched_by_id_into_the_same_instances()
    {
        var (gateway, lists) = Fake(countryCodeType: PnP.Core.Model.SharePoint.FieldType.Note);
        Seed(lists.Expenses, 1, employee: (5, "Ada"), office: (20, "Aarhus"), country: (30, "Denmark", "unused"));
        Seed(lists.Expenses, 2, employee: (6, "Bo"), office: (21, "Malmö"), country: (31, "Sweden", "unused"));
        Seed(lists.Expenses, 3, employee: (7, "Cy"), office: (20, "Aarhus"), country: (30, "Denmark", "unused"));
        lists.Countries.Row(30, ("Code", "DK")).Row(31, ("Code", "SE"));
        await using var context = Context(gateway);

        var plan = await ThreeHops(context).ToQueryPlanAsync();
        var result = await ThreeHops(context).ToListAsync();

        Assert.Equal(["Employee", "Employee.Office", "Employee.Office.Country"], plan.Steps[0].ServerJoins);
        Assert.DoesNotContain("_Code", plan.Steps[0].Caml);
        Assert.Equal(["Employee", "Employee.Office", "Employee.Office.Country"], plan.Steps.Skip(1).Select(s => s.Navigation));
        var followUp = plan.Steps[3];
        Assert.Equal(QueryPlanStepKind.FollowUpFetch, followUp.Kind);
        Assert.Equal("Employee.Office.Country", followUp.Navigation);
        Assert.Equal("Lists/Countries", followUp.List);
        Assert.Equal(
            """<View Scope="RecursiveAll"><ViewFields><FieldRef Name="ID" /><FieldRef Name="Code" /></ViewFields>""" +
            """<Query><Where><In><FieldRef Name="ID" /><Values><!--at most 500 ID values per chunk--></Values></In></Where></Query><RowLimit Paged="TRUE">5000</RowLimit></View>""",
            followUp.Caml);

        Assert.Equal(["DK", "SE", "DK"], result.Select(e => e.Employee!.Office!.Country!.Code));
        Assert.Equal("Denmark", result[0].Employee!.Office!.Country!.Title);
        Assert.Equal([(lists.Expenses.Id, ""), (lists.Countries.Id, "30,31")], gateway.CamlRequests.Select(r => (r.ListId, KeysIn(r.ViewXml))));
    }

    [Fact]
    public async Task Two_ThenIncludes_from_one_Include_share_its_join()
    {
        var (gateway, _) = Fake();
        await using var context = Context(gateway);
        var query = context.Expenses
            .Include(e => e.Employee).ThenInclude(s => s!.Office)
            .Include(e => e.Employee).ThenInclude(s => s!.Manager)
            .Include(e => e.Employee).ThenInclude(s => s!.Office).ThenInclude(o => o!.Country);

        // The manager's own Office is not included, so its id comes from a follow-up step.
        var step = (await query.ToQueryPlanAsync()).Steps[0];

        Assert.Equal(["Employee", "Employee.Office", "Employee.Office.Country", "Employee.Manager"], step.ServerJoins);
        Assert.Contains(
            """<Join Type="LEFT" ListAlias="Employee_Manager"><Eq><FieldRef List="Employee" Name="StaffManager" RefType="Id" /><FieldRef List="Employee_Manager" Name="ID" /></Eq></Join>""",
            step.Caml);
    }

    [Fact]
    public async Task A_filter_on_the_first_levels_column_runs_inside_the_chains_Server_Join()
    {
        var (gateway, lists) = Fake();
        Seed(lists.Expenses, 1, employee: (5, "Ada"), office: (20, "Aarhus"), country: (30, "Denmark", "DK"));
        await using var context = Context(gateway);

        var expense = Assert.Single(await ThreeHops(context).Where(e => e.Employee!.Title == "Ada").ToListAsync());

        Assert.Equal("DK", expense.Employee!.Office!.Country!.Code);
        Assert.Equal(
            ThreeHopCaml.Replace("<RowLimit Paged=\"TRUE\">5000</RowLimit></View>", string.Empty) +
            """<Query><Where><Eq><FieldRef Name="Employee_Title" /><Value Type="Lookup">Ada</Value></Eq></Where></Query><RowLimit Paged="TRUE">5000</RowLimit></View>""",
            Assert.Single(gateway.CamlRequests).ViewXml);
    }

    [Fact]
    public async Task ThenInclude_of_a_property_that_is_not_a_navigation_throws_naming_it_and_the_included_Entity()
    {
        var (gateway, _) = Fake();
        await using var context = Context(gateway);

        var error = await Assert.ThrowsAsync<NotSupportedException>(
            () => context.Expenses.Include(e => e.Employee).ThenInclude(s => s!.Title).ToQueryPlanAsync());

        Assert.Contains("s.Title", error.Message);
        Assert.Contains("'ThenInclude'", error.Message);
        Assert.Contains("StaffMember", error.Message);
        Assert.Empty(gateway.CamlRequests);
    }

    private static IListQueryable<Expense> ThreeHops(ChainsContext context) =>
        context.Expenses.Include(e => e.Employee).ThenInclude(s => s!.Office).ThenInclude(o => o!.Country);

    /// <summary>The ids a request asks for; empty for a request that asks for none.</summary>
    private static string KeysIn(string caml) => string.Join(",", System.Xml.Linq.XElement.Parse(caml).Descendants("Value").Select(v => v.Value));

    /// <summary>
    /// An Expenses row as SharePoint returns it for the three-hop Server Join: each joined List's projected ID and Text
    /// columns as lookup values holding the joined item's id, or bare nulls where the LEFT join found nothing.
    /// </summary>
    private static void Seed(
        FakeSharePointGateway.FakeList expenses,
        int id,
        (int Id, string Title)? employee,
        (int Id, string Title)? office,
        (int Id, string Title, string Code)? country) =>
        expenses.Row(id,
            ("Title", $"E{id}"),
            ("ExpenseEmployee", employee is { } e ? Relations.Lookup(e.Id) : Relations.NoLookup()),
            ("Employee_Title", employee is { } e1 ? new Projected(e1.Id, e1.Title) : null),
            ("Employee_Office_ID", office is { } o ? new Projected(o.Id, $"{o.Id}") : null),
            ("Employee_Office_Title", office is { } o1 ? new Projected(o1.Id, o1.Title) : null),
            ("Employee_Office_Country_ID", country is { } c ? new Projected(c.Id, $"{c.Id}") : null),
            ("Employee_Office_Country_Title", country is { } c1 ? new Projected(c1.Id, c1.Title) : null),
            ("Employee_Office_Country_Code", country is { } c2 ? new Projected(c2.Id, c2.Code) : null));
}
