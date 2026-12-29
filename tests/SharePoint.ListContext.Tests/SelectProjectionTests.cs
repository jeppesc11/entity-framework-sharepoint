using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.Tests;

public sealed class SelectProjectionTests
{
    [Theory]
    [InlineData("FirstAsync", "returned no items")]
    [InlineData("SingleAsync", "returned no items")]
    [InlineData("SingleAsync two", "more than one item")]
    [InlineData("FirstAsync after Take(0)", "returned no items")]
    public async Task A_projected_query_that_finds_no_single_item_names_the_Entity_it_queried_not_the_projected_type(string @operator, string expected)
    {
        var (gateway, relations) = Relations.Fake();
        if (@operator == "SingleAsync two")
        {
            relations
                .Row(1, ("Title", "R1"), ("RelationUser", Relations.NoLookup()), ("RelationCustomer", Relations.NoLookup()))
                .Row(2, ("Title", "R2"), ("RelationUser", Relations.NoLookup()), ("RelationCustomer", Relations.NoLookup()));
        }

        await using var context = Relations.Context(gateway);
        var projected = context.Relations.Select(r => new { r.Title });
        Func<Task> run = @operator switch
        {
            "FirstAsync" => () => projected.FirstAsync(),
            "FirstAsync after Take(0)" => () => context.Relations.Take(0).Select(r => new { r.Title }).FirstAsync(),
            _ => () => projected.SingleAsync(),
        };

        var error = await Assert.ThrowsAsync<InvalidOperationException>(run);

        Assert.Contains("Entity 'UserCustomerRelation'", error.Message);
        Assert.Contains(expected, error.Message);
        Assert.DoesNotContain("AnonymousType", error.Message);
    }

    [Fact]
    public async Task A_projection_of_own_columns_limits_ViewFields_to_those_columns()
    {
        var (gateway, _, accounts) = Accounts.Fake();
        // Only the projected columns come back; Tier is non-nullable and is not fetched, so it must not be read.
        accounts.Row(7, ("Title", "Contoso"), ("Revenue", 1250.5d));
        await using var context = Accounts.Context(gateway);
        var query = context.Accounts.Select(a => new { a.Title, a.Revenue });

        var plan = await query.ToQueryPlanAsync();
        var result = await query.ToListAsync();

        var step = Assert.Single(plan.Steps);
        Assert.Equal(
            """<View Scope="Recursive"><ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" /><FieldRef Name="Title" /><FieldRef Name="Revenue" /></ViewFields><RowLimit Paged="TRUE">5000</RowLimit></View>""",
            step.Caml);
        Assert.Equal(step.Caml, Assert.Single(gateway.CamlRequests).ViewXml);
        Assert.Equal([new { Title = (string?)"Contoso", Revenue = (double?)1250.5d }], result);
    }

    [Fact]
    public async Task A_projection_through_a_Lookup_Relationship_joins_and_projects_only_the_projected_related_columns_without_Include()
    {
        var (gateway, orders, _) = Accounts.Fake();
        orders
            .Row(1, ("Title", "O1"), ("OrderAccount", Relations.Lookup(7)), ("Account_Title", new Projected(7, "Contoso")))
            .Row(2, ("Title", "O2"), ("OrderAccount", Relations.NoLookup()), ("Account_Title", null));
        await using var context = Accounts.Context(gateway);
        var query = context.Orders.Select(o => new { o.Title, Account = o.Account!.Title });

        var plan = await query.ToQueryPlanAsync();
        var result = await query.ToListAsync();

        // The Account's Notes, Revenue, Since, Tier and RegionId are not projected, so there is no follow-up fetch.
        var step = Assert.Single(plan.Steps);
        Assert.Equal(["Account"], step.ServerJoins);
        Assert.Equal(
            """<View Scope="Recursive"><ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" /><FieldRef Name="Title" /><FieldRef Name="Account_owshiddenversion" /><FieldRef Name="Account_Title" /><FieldRef Name="OrderAccount" LookupId="TRUE" /></ViewFields>""" +
            """<Joins><Join Type="LEFT" ListAlias="Account"><Eq><FieldRef Name="OrderAccount" RefType="Id" /><FieldRef List="Account" Name="ID" /></Eq></Join></Joins>""" +
            """<ProjectedFields><Field Name="Account_owshiddenversion" Type="Lookup" List="Account" ShowField="owshiddenversion" /><Field Name="Account_Title" Type="Lookup" List="Account" ShowField="Title" /></ProjectedFields><RowLimit Paged="TRUE">5000</RowLimit></View>""",
            step.Caml);
        Assert.Equal(step.Caml, Assert.Single(gateway.CamlRequests).ViewXml);

        // An item that references no account projects null, as a LEFT join does.
        Assert.Equal([new { Title = (string?)"O1", Account = (string?)"Contoso" }, new { Title = (string?)"O2", Account = (string?)null }], result);
    }

    [Fact]
    public async Task A_projected_related_column_that_is_not_a_Projectable_Column_is_fetched_alone_in_the_follow_up()
    {
        var (gateway, orders, accounts) = Accounts.Fake();
        orders
            .Row(1, ("Title", "O1"), ("OrderAccount", Relations.Lookup(7)))
            .Row(2, ("Title", "O2"), ("OrderAccount", Relations.Lookup(8)));
        accounts
            .Row(7, ("Notes", "Key account"), ("Tier", "Gold"))
            .Row(8, ("Notes", null), ("Tier", "Bronze"));
        await using var context = Accounts.Context(gateway);
        var query = context.Orders.Select(o => new { o.Title, o.Account!.Notes, o.Account.Tier });

        var plan = await query.ToQueryPlanAsync();
        var result = await query.ToListAsync();

        Assert.Equal(2, plan.Steps.Count);
        Assert.Equal(
            """<View Scope="Recursive"><ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" /><FieldRef Name="Title" /><FieldRef Name="Account_owshiddenversion" /><FieldRef Name="OrderAccount" LookupId="TRUE" /></ViewFields>""" +
            """<Joins><Join Type="LEFT" ListAlias="Account"><Eq><FieldRef Name="OrderAccount" RefType="Id" /><FieldRef List="Account" Name="ID" /></Eq></Join></Joins><ProjectedFields><Field Name="Account_owshiddenversion" Type="Lookup" List="Account" ShowField="owshiddenversion" /></ProjectedFields><RowLimit Paged="TRUE">5000</RowLimit></View>""",
            plan.Steps[0].Caml);
        var followUp = plan.Steps[1];
        Assert.Equal(QueryPlanStepKind.FollowUpFetch, followUp.Kind);
        Assert.Equal(
            """<View Scope="RecursiveAll"><Query><Where><In><FieldRef Name="ID" /><Values><!--at most 500 ID values per chunk--></Values></In></Where></Query>""" +
            """<ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" /><FieldRef Name="Notes" /><FieldRef Name="Tier" /></ViewFields><RowLimit Paged="TRUE">5000</RowLimit></View>""",
            followUp.Caml);

        Assert.Equal(2, gateway.CamlRequests.Count());
        Assert.Equal(
            [new { Title = (string?)"O1", Notes = (string?)"Key account", Tier = AccountTier.Gold }, new { Title = (string?)"O2", Notes = (string?)null, Tier = AccountTier.Bronze }],
            result);
    }

    [Fact]
    public async Task A_projection_through_a_Logical_Relationship_fetches_only_the_projected_columns_and_the_keys_from_the_Referenced_List()
    {
        var (gateway, engagements, clients, _) = Engagements.Fake();
        engagements
            .Row(1, ("Title", "E1"), ("ClientNumber", "C-100"))
            .Row(2, ("Title", "E2"), ("ClientNumber", "C-999"));
        clients.Row(70, ("Title", "Contoso"), ("ClientNumber", "C-100"));
        await using var context = Engagements.Context(gateway);
        var query = context.Engagements.Select(e => new { e.Title, Client = e.Client!.Title });

        var plan = await query.ToQueryPlanAsync();
        var result = await query.ToListAsync();

        Assert.Equal(2, plan.Steps.Count);
        // The referencing key is fetched to match on, though the projection does not read it; LedgerNumber is not.
        Assert.Equal(
            """<View Scope="Recursive"><ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" /><FieldRef Name="Title" /><FieldRef Name="ClientNumber" /></ViewFields><RowLimit Paged="TRUE">5000</RowLimit></View>""",
            plan.Steps[0].Caml);
        var join = plan.Steps[1];
        Assert.Equal(QueryPlanStepKind.InMemoryJoin, join.Kind);
        Assert.Equal("Client", join.Navigation);
        // The referenced key is fetched to match on; Revenue is not.
        Assert.Equal(
            """<View Scope="Recursive"><Query><Where><In><FieldRef Name="ClientNumber" /><Values><!--at most 500 ClientNumber values per chunk--></Values></In></Where></Query>""" +
            """<ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" /><FieldRef Name="Title" /><FieldRef Name="ClientNumber" /></ViewFields><RowLimit Paged="TRUE">5000</RowLimit></View>""",
            join.Caml);

        Assert.Equal(2, gateway.CamlRequests.Count());
        Assert.Equal([new { Title = (string?)"E1", Client = (string?)"Contoso" }, new { Title = (string?)"E2", Client = (string?)null }], result);
    }

    [Fact]
    public async Task A_non_nullable_member_of_a_null_navigation_fails_and_says_how_to_project_it()
    {
        var (gateway, engagements, _, _) = Engagements.Fake();
        engagements.Row(1, ("Title", "E1"), ("LedgerNumber", null));
        await using var context = Engagements.Context(gateway);

        var error = await Assert.ThrowsAsync<InvalidOperationException>(
            () => context.Engagements.Select(e => new { e.Title, e.Ledger!.LedgerNumber }).ToListAsync());

        Assert.Contains("'e.Ledger.LedgerNumber' of type int", error.Message);
        Assert.Contains("(int?)e.Ledger.LedgerNumber", error.Message);

        // Projected as nullable, it is null.
        var result = await context.Engagements.Select(e => new { e.Title, Number = (int?)e.Ledger!.LedgerNumber }).ToListAsync();
        Assert.Null(Assert.Single(result).Number);
    }

    [Fact]
    public async Task The_spec_example_projects_one_column_from_each_of_two_navigations_through_one_Server_Join()
    {
        var (gateway, relations) = Relations.Fake();
        relations.Row(1,
            ("RelationUser", Relations.Lookup(11)), ("RelationCustomer", Relations.Lookup(3)),
            ("User_Email", new Projected(11, "ada@contoso.com")), ("Customer_Title", new Projected(3, "Contoso")));
        await using var context = Relations.Context(gateway);
        var query = context.Relations.Select(r => new { r.User!.Email, Customer = r.Customer!.Title });

        var step = Assert.Single((await query.ToQueryPlanAsync()).Steps);
        var result = Assert.Single(await query.ToListAsync());

        Assert.Equal(["User", "Customer"], step.ServerJoins);
        Assert.Equal(
            """<View Scope="Recursive"><ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" />""" +
            """<FieldRef Name="User_owshiddenversion" /><FieldRef Name="User_Email" /><FieldRef Name="Customer_owshiddenversion" /><FieldRef Name="Customer_Title" /><FieldRef Name="RelationUser" LookupId="TRUE" /><FieldRef Name="RelationCustomer" LookupId="TRUE" /></ViewFields>""" +
            """<Joins><Join Type="LEFT" ListAlias="User"><Eq><FieldRef Name="RelationUser" RefType="Id" /><FieldRef List="User" Name="ID" /></Eq></Join>""" +
            """<Join Type="LEFT" ListAlias="Customer"><Eq><FieldRef Name="RelationCustomer" RefType="Id" /><FieldRef List="Customer" Name="ID" /></Eq></Join></Joins>""" +
            """<ProjectedFields><Field Name="User_owshiddenversion" Type="Lookup" List="User" ShowField="owshiddenversion" /><Field Name="User_Email" Type="Lookup" List="User" ShowField="Email" />""" +
            """<Field Name="Customer_owshiddenversion" Type="Lookup" List="Customer" ShowField="owshiddenversion" /><Field Name="Customer_Title" Type="Lookup" List="Customer" ShowField="Title" /></ProjectedFields><RowLimit Paged="TRUE">5000</RowLimit></View>""",
            step.Caml);
        Assert.Equal(new { Email = (string?)"ada@contoso.com", Customer = (string?)"Contoso" }, result);
    }

    [Fact]
    public async Task A_scalar_projection_returns_the_values_and_a_lookup_id_property_needs_no_join()
    {
        var (gateway, relations) = Relations.Fake();
        relations
            .Row(1, ("RelationCustomer", Relations.Lookup(3)))
            .Row(2, ("RelationCustomer", Relations.NoLookup()));
        await using var context = Relations.Context(gateway);
        var query = context.Relations.Select(r => r.CustomerId);

        var step = Assert.Single((await query.ToQueryPlanAsync()).Steps);
        List<int?> ids = await query.ToListAsync();

        Assert.Empty(step.ServerJoins);
        Assert.Equal("""<View Scope="Recursive"><ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" /><FieldRef Name="RelationCustomer" LookupId="TRUE" /></ViewFields><RowLimit Paged="TRUE">5000</RowLimit></View>""", step.Caml);
        Assert.Equal([3, null], ids);
    }

    [Fact]
    public async Task Where_OrderBy_and_Take_before_Select_and_Take_after_it_still_run_in_SharePoint()
    {
        var (gateway, relations) = Relations.Fake();
        relations.Row(1, ("RelationCustomer", Relations.Lookup(3)), ("Customer_Title", new Projected(3, "Contoso")));
        await using var context = Relations.Context(gateway);
        var query = context.Relations
            .Where(r => r.Title == "R1")
            .OrderBy(r => r.Title)
            .Take(10)
            .Select(r => r.Customer!.Title)
            .Take(5);

        var step = Assert.Single((await query.ToQueryPlanAsync()).Steps);
        var first = await query.FirstOrDefaultAsync();

        Assert.Equal(
            """<View Scope="Recursive"><Query><Where><Eq><FieldRef Name="Title" /><Value Type="Text">R1</Value></Eq></Where><OrderBy><FieldRef Name="Title" /></OrderBy></Query>""" +
            """<ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" /><FieldRef Name="Customer_owshiddenversion" /><FieldRef Name="Customer_Title" /><FieldRef Name="RelationCustomer" LookupId="TRUE" /></ViewFields>""" +
            """<Joins><Join Type="LEFT" ListAlias="Customer"><Eq><FieldRef Name="RelationCustomer" RefType="Id" /><FieldRef List="Customer" Name="ID" /></Eq></Join></Joins>""" +
            """<ProjectedFields><Field Name="Customer_owshiddenversion" Type="Lookup" List="Customer" ShowField="owshiddenversion" /><Field Name="Customer_Title" Type="Lookup" List="Customer" ShowField="Title" /></ProjectedFields><RowLimit Paged="TRUE">5</RowLimit></View>""",
            step.Caml);
        Assert.Equal("Contoso", first);
        Assert.Contains("<RowLimit Paged=\"TRUE\">1</RowLimit>", Assert.Single(gateway.CamlRequests).ViewXml);
    }

    [Fact]
    public async Task A_projected_query_streams_page_by_page()
    {
        var (gateway, relations) = Relations.Fake();
        relations.PageSize = 2;
        for (var id = 1; id <= 3; id++)
        {
            relations.Row(id, ("Title", $"R{id}"));
        }

        await using var context = Relations.Context(gateway);

        var titles = new List<string?>();
        await foreach (var title in context.Relations.Select(r => r.Title).AsAsyncEnumerable())
        {
            titles.Add(title);
        }

        Assert.Equal(["R1", "R2", "R3"], titles);
        Assert.Equal(2, gateway.CamlRequests.Count());
    }

    [Theory]
    [InlineData("Where")]
    [InlineData("OrderBy")]
    [InlineData("Include")]
    [InlineData("FirstAsync")]
    public async Task An_operator_after_Select_that_would_work_on_the_projected_values_throws_before_any_request(string @operator)
    {
        var (gateway, _) = Relations.Fake();
        await using var context = Relations.Context(gateway);
        var projected = context.Relations.Select(r => r);
        Func<Task> run = @operator switch
        {
            "Where" => () => projected.Where(r => r.Title == "R1").ToListAsync(),
            "OrderBy" => () => projected.OrderBy(r => r.Title).ToListAsync(),
            "Include" => () => projected.Include(r => r.Customer).ToListAsync(),
            _ => () => projected.FirstAsync(r => r.Title == "R1"),
        };

        var error = await Assert.ThrowsAsync<NotSupportedException>(run);

        Assert.Contains("after 'Select'", error.Message);
        Assert.Contains("before 'Select'", error.Message);
        Assert.Empty(gateway.CamlRequests);
    }

    [Theory]
    [InlineData("FirstAsync")]
    [InlineData("FirstOrDefaultAsync")]
    [InlineData("SingleAsync")]
    [InlineData("SingleOrDefaultAsync")]
    [InlineData("AnyAsync")]
    public async Task A_condition_after_Select_is_refused_by_the_name_of_the_method_that_it_was_given_to(string method)
    {
        var (gateway, _) = Relations.Fake();
        await using var context = Relations.Context(gateway);
        var titles = context.Relations.Select(r => r.Title).Take(5);
        Func<Task> run = method switch
        {
            "FirstAsync" => () => titles.FirstAsync(t => t == "R1"),
            "FirstOrDefaultAsync" => () => titles.FirstOrDefaultAsync(t => t == "R1"),
            "SingleAsync" => () => titles.SingleAsync(t => t == "R1"),
            "SingleOrDefaultAsync" => () => titles.SingleOrDefaultAsync(t => t == "R1"),
            _ => () => titles.AnyAsync(t => t == "R1"),
        };

        var error = await Assert.ThrowsAsync<NotSupportedException>(run);

        Assert.StartsWith($"'{method}' with a condition after 'Select' on Entity 'UserCustomerRelation' cannot be translated", error.Message, StringComparison.Ordinal);
        Assert.EndsWith("Give the condition to a 'Where' before 'Select'.", error.Message, StringComparison.Ordinal);
        Assert.Empty(gateway.Requests);
    }

    /// <summary>C# makes a Select of it, which the developer has not written.</summary>
    [Theory]
    [InlineData("select", "'let n = r.Customer'", "Write 'r.Customer' where 'n' is used")]
    [InlineData("where", "'let n = r.Customer'", "Write 'r.Customer' where 'n' is used")]
    [InlineData("orderby", "'let n = r.Title'", "Write 'r.Title' where 'n' is used")]
    [InlineData("two", "'let n = r.Customer'", "Write 'r.Customer' where 'n' is used")]
    public async Task A_let_is_refused_as_what_it_is(string then, string let, string instead)
    {
        var (gateway, _) = Relations.Fake();
        await using var context = Relations.Context(gateway);
        Func<Task> run = then switch
        {
            "select" => () => (from r in context.Relations let n = r.Customer select new { r.Title, Customer = n!.Title }).ToListAsync(),
            "where" => () => (from r in context.Relations let n = r.Customer where n!.Title == "Contoso" select r.Title).ToListAsync(),
            "orderby" => () => (from r in context.Relations let n = r.Title orderby n select n).ToListAsync(),
            _ => () => (from r in context.Relations let n = r.Customer let t = n!.Title select t).ToListAsync(),
        };

        var error = await Assert.ThrowsAsync<NotSupportedException>(run);

        Assert.Equal($"{let} in a query on Entity 'UserCustomerRelation' cannot be translated to a SharePoint query. {instead}.", error.Message);
        Assert.Empty(gateway.Requests);
    }

    [Fact]
    public async Task A_second_Select_throws()
    {
        var (gateway, _) = Relations.Fake();
        await using var context = Relations.Context(gateway);

        var error = await Assert.ThrowsAsync<NotSupportedException>(
            () => context.Relations.Select(r => new { r.Title }).Select(x => x.Title).ToListAsync());

        Assert.Contains("second 'Select'", error.Message);
    }

    [Fact]
    public async Task Reading_an_unmapped_property_in_a_projection_throws_instead_of_returning_its_default()
    {
        await using var context = new ScratchContext(new ListContextOptions()
            .BindSiteRole("CustomerSite", new Uri(Projects.CustomerSiteUrl))
            .UseGateway(new FakeSharePointGateway()));

        var error = await Assert.ThrowsAsync<NotSupportedException>(
            () => context.Notes.Select(n => new { n.Title, n.Scratch }).ToQueryPlanAsync());

        Assert.Contains("'ScratchNote.Scratch'", error.Message);
        Assert.Contains("not mapped", error.Message);
    }

    [Fact]
    public async Task Computing_in_the_projection_runs_on_the_fetched_columns()
    {
        var (gateway, relations) = Relations.Fake();
        relations.Row(1, ("Title", "r1"), ("RelationCustomer", Relations.Lookup(3)), ("Customer_Title", new Projected(3, "Contoso")));
        await using var context = Relations.Context(gateway);
        var query = context.Relations.Select(r => $"{r.Title!.ToUpperInvariant()} for {r.Customer!.Title} ({r.Customer.Id})");

        var step = Assert.Single((await query.ToQueryPlanAsync()).Steps);
        var text = Assert.Single(await query.ToListAsync());

        Assert.Equal("R1 for Contoso (3)", text);
        Assert.Equal(["Customer"], step.ServerJoins);
        Assert.Contains("""<ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" /><FieldRef Name="Title" /><FieldRef Name="Customer_owshiddenversion" /><FieldRef Name="Customer_Title" /><FieldRef Name="RelationCustomer" LookupId="TRUE" /></ViewFields>""", step.Caml);
    }

    [Fact]
    public async Task Calculating_in_the_projection_reads_the_columns_it_calculates_with()
    {
        var (gateway, projects) = Projects.Fake();
        projects.Row(1, ("Title", "A"), ("Budget", 100d), ("Cost", 40d));
        await using var context = Projects.Context(gateway);
        var query = context.ProjectRequests.Select(p => p.Budget - (double)p.Cost!);

        var step = Assert.Single((await query.ToQueryPlanAsync()).Steps);

        Assert.Equal([60d], await query.ToListAsync());
        Assert.Contains("""<ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" /><FieldRef Name="Budget" /><FieldRef Name="Cost" /></ViewFields>""", step.Caml);
    }

    [Fact]
    public async Task Projecting_a_navigation_whole_fetches_all_its_columns_like_Include()
    {
        var (gateway, _, _) = Accounts.Fake();
        await using var context = Accounts.Context(gateway);

        var included = await context.Orders.Include(o => o.Account).ToQueryPlanAsync();
        var projected = await context.Orders.Select(o => new { o.Title, o.Account }).ToQueryPlanAsync();

        Assert.Equal(included.Steps.Select(s => s.Caml), projected.Steps.Select(s => s.Caml));
    }

    [Fact]
    public async Task A_navigation_projected_whole_is_materialized_with_its_follow_up_columns()
    {
        var (gateway, orders, accounts) = Accounts.Fake();
        orders.Row(1, ("Title", "O1"), ("OrderAccount", Relations.Lookup(7)), ("Account_Title", new Projected(7, "Contoso")),
            ("Account_Revenue", new Projected(7, "1250.50000000000")), ("Account_Since", new Projected(7, "")), ("Account_Balance", new Projected(7, "")));
        accounts.Row(7, ("Notes", "Key account"), ("Revenue", null), ("Since", null), ("Tier", "Gold"), ("AccountRegion", Relations.Lookup(2)));
        await using var context = Accounts.Context(gateway);

        var result = Assert.Single(await context.Orders.Select(o => new { o.Title, o.Account }).ToListAsync());

        Assert.Equal("O1", result.Title);
        Assert.Equal(("Contoso", "Key account", 1250.5d, AccountTier.Gold, (int?)2), (result.Account!.Title, result.Account.Notes, result.Account.Revenue, result.Account.Tier, result.Account.RegionId));
    }

    [Fact]
    public async Task Include_is_ignored_unless_the_projection_returns_the_Entity_it_loads_from()
    {
        var (gateway, _, _) = Accounts.Fake();
        await using var context = Accounts.Context(gateway);

        var ignored = await context.Orders.Include(o => o.Account).Select(o => o.Title).ToQueryPlanAsync();
        var kept = await context.Orders.Include(o => o.Account).Select(o => new { Order = o }).ToQueryPlanAsync();
        var included = await context.Orders.Include(o => o.Account).ToQueryPlanAsync();

        Assert.Equal(
            """<View Scope="Recursive"><ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" /><FieldRef Name="Title" /></ViewFields><RowLimit Paged="TRUE">5000</RowLimit></View>""",
            Assert.Single(ignored.Steps).Caml);
        Assert.Equal(included.Steps.Select(s => s.Caml), kept.Steps.Select(s => s.Caml));
    }

    [Fact]
    public async Task A_projection_through_a_chain_of_Lookup_Relationships_joins_each_List_and_projects_only_the_last_column()
    {
        var (gateway, lists) = Chains.Fake();
        lists.Expenses
            .Row(1, ("Title", "X1"), ("ExpenseEmployee", Relations.Lookup(5)),
                ("Employee_Office_ID", new Projected(20, "20")), ("Employee_Office_Country_ID", new Projected(30, "30")),
                ("Employee_Office_Country_Code", new Projected(30, "DK")))
            .Row(2, ("Title", "X2"), ("ExpenseEmployee", Relations.Lookup(6)),
                ("Employee_Office_ID", null), ("Employee_Office_Country_ID", null), ("Employee_Office_Country_Code", null));
        await using var context = Chains.Context(gateway);
        var query = context.Expenses.Select(e => new { e.Title, e.Employee!.Office!.Country!.Code });

        var step = Assert.Single((await query.ToQueryPlanAsync()).Steps);
        var result = await query.ToListAsync();

        Assert.Equal(["Employee", "Employee.Office", "Employee.Office.Country"], step.ServerJoins);
        Assert.Equal(
            """<View Scope="Recursive"><ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" /><FieldRef Name="Title" />""" +
            """<FieldRef Name="Employee_owshiddenversion" /><FieldRef Name="Employee_Office_ID" /><FieldRef Name="Employee_Office_owshiddenversion" /><FieldRef Name="Employee_Office_Country_ID" /><FieldRef Name="Employee_Office_Country_owshiddenversion" /><FieldRef Name="Employee_Office_Country_Code" /><FieldRef Name="ExpenseEmployee" LookupId="TRUE" /></ViewFields>""" +
            """<Joins>""" +
            """<Join Type="LEFT" ListAlias="Employee"><Eq><FieldRef Name="ExpenseEmployee" RefType="Id" /><FieldRef List="Employee" Name="ID" /></Eq></Join>""" +
            """<Join Type="LEFT" ListAlias="Employee_Office"><Eq><FieldRef List="Employee" Name="StaffOffice" RefType="Id" /><FieldRef List="Employee_Office" Name="ID" /></Eq></Join>""" +
            """<Join Type="LEFT" ListAlias="Employee_Office_Country"><Eq><FieldRef List="Employee_Office" Name="OfficeCountry" RefType="Id" /><FieldRef List="Employee_Office_Country" Name="ID" /></Eq></Join>""" +
            """</Joins>""" +
            """<ProjectedFields>""" +
            """<Field Name="Employee_owshiddenversion" Type="Lookup" List="Employee" ShowField="owshiddenversion" /><Field Name="Employee_Office_ID" Type="Lookup" List="Employee_Office" ShowField="ID" /><Field Name="Employee_Office_owshiddenversion" Type="Lookup" List="Employee_Office" ShowField="owshiddenversion" />""" +
            """<Field Name="Employee_Office_Country_ID" Type="Lookup" List="Employee_Office_Country" ShowField="ID" />""" +
            """<Field Name="Employee_Office_Country_owshiddenversion" Type="Lookup" List="Employee_Office_Country" ShowField="owshiddenversion" /><Field Name="Employee_Office_Country_Code" Type="Lookup" List="Employee_Office_Country" ShowField="Code" />""" +
            """</ProjectedFields><RowLimit Paged="TRUE">5000</RowLimit></View>""",
            step.Caml);
        Assert.Equal([new { Title = (string?)"X1", Code = (string?)"DK" }, new { Title = (string?)"X2", Code = (string?)null }], result);
    }

    [Fact]
    public async Task An_item_that_two_navigations_lead_to_is_fetched_by_each_with_the_columns_read_through_it()
    {
        var (gateway, lists) = Chains.Fake();
        lists.Expenses.Row(1, ("Title", "X1"), ("ExpenseEmployee", Relations.Lookup(5)),
            ("Employee_Title", new Projected(5, "Ada")),
            ("Employee_Manager_ID", new Projected(5, "5")), ("Employee_Manager_Title", new Projected(5, "Ada")));
        lists.Staff.Row(5, ("StaffOffice", Relations.Lookup(20)));
        await using var context = Chains.Context(gateway);

        // Ada manages herself, so both navigations lead to her: Employee for her OfficeId, and Manager for her Title.
        var query = context.Expenses.Select(e => new { e.Employee!.OfficeId, Manager = e.Employee.Manager!.Title });

        var plan = await query.ToQueryPlanAsync();
        var result = Assert.Single(await query.ToListAsync());

        Assert.Equal(["Employee", "Employee.Manager"], plan.Steps[0].ServerJoins);
        Assert.DoesNotContain("Employee_Title", plan.Steps[0].Caml);
        Assert.Contains("""<Field Name="Employee_Manager_owshiddenversion" Type="Lookup" List="Employee_Manager" ShowField="owshiddenversion" /><Field Name="Employee_Manager_Title" Type="Lookup" List="Employee_Manager" ShowField="Title" />""", plan.Steps[0].Caml);
        Assert.Equal(
            """<View Scope="RecursiveAll"><Query><Where><In><FieldRef Name="ID" /><Values><!--at most 500 ID values per chunk--></Values></In></Where></Query>""" +
            """<ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" /><FieldRef Name="StaffOffice" LookupId="TRUE" /></ViewFields><RowLimit Paged="TRUE">5000</RowLimit></View>""",
            plan.Steps[1].Caml);
        Assert.Equal(new { OfficeId = (int?)20, Manager = (string?)"Ada" }, result);
    }

    [Fact]
    public async Task A_filter_on_a_related_column_and_a_projection_of_the_same_navigation_share_one_join()
    {
        var (gateway, relations) = Relations.Fake();
        relations.Row(1, ("RelationCustomer", Relations.Lookup(3)),
            ("Customer_Title", new Projected(3, "Contoso")), ("Customer_City", new Projected(3, "Aarhus")));
        await using var context = Relations.Context(gateway);
        var query = context.Relations.Where(r => r.Customer!.Title == "Contoso").Select(r => r.Customer!.City);

        var step = Assert.Single((await query.ToQueryPlanAsync()).Steps);
        var city = Assert.Single(await query.ToListAsync());

        Assert.Equal(["Customer"], step.ServerJoins);
        Assert.Equal(
            """<View Scope="Recursive"><Query><Where><Eq><FieldRef Name="Customer_Title" /><Value Type="Lookup">Contoso</Value></Eq></Where></Query>""" +
            """<ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" /><FieldRef Name="Customer_owshiddenversion" /><FieldRef Name="Customer_City" /><FieldRef Name="Customer_Title" /><FieldRef Name="RelationCustomer" LookupId="TRUE" /></ViewFields>""" +
            """<Joins><Join Type="LEFT" ListAlias="Customer"><Eq><FieldRef Name="RelationCustomer" RefType="Id" /><FieldRef List="Customer" Name="ID" /></Eq></Join></Joins>""" +
            """<ProjectedFields><Field Name="Customer_owshiddenversion" Type="Lookup" List="Customer" ShowField="owshiddenversion" /><Field Name="Customer_City" Type="Lookup" List="Customer" ShowField="City" />""" +
            """<Field Name="Customer_Title" Type="Lookup" List="Customer" ShowField="Title" /></ProjectedFields><RowLimit Paged="TRUE">5000</RowLimit></View>""",
            step.Caml);
        Assert.Equal("Aarhus", city);
    }

    [Fact]
    public async Task Projecting_a_Logical_Relationship_navigation_whole_fetches_all_its_columns_like_Include()
    {
        var (gateway, _, _, _) = Engagements.Fake();
        await using var context = Engagements.Context(gateway);

        var included = await context.Engagements.Include(e => e.Client).ToQueryPlanAsync();
        var projected = await context.Engagements.Select(e => new { e.Title, e.ClientNumber, e.LedgerNumber, e.Client }).ToQueryPlanAsync();

        Assert.Equal(included.Steps.Select(s => s.Caml), projected.Steps.Select(s => s.Caml));
    }

    [Fact]
    public async Task Checking_a_navigation_for_null_joins_it_and_reads_none_of_its_columns()
    {
        var (gateway, relations) = Relations.Fake();
        relations
            .Row(1, ("Title", "R1"), ("RelationCustomer", Relations.Lookup(3)))
            .Row(2, ("Title", "R2"), ("RelationCustomer", Relations.NoLookup()));
        await using var context = Relations.Context(gateway);
        var query = context.Relations.Select(r => new { r.Title, HasCustomer = r.Customer != null, NoCustomer = null == r.Customer });

        var step = Assert.Single((await query.ToQueryPlanAsync()).Steps);
        var result = await query.ToListAsync();

        Assert.Equal(
            """<View Scope="Recursive"><ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" /><FieldRef Name="Title" /><FieldRef Name="Customer_owshiddenversion" /><FieldRef Name="RelationCustomer" LookupId="TRUE" /></ViewFields>""" +
            """<Joins><Join Type="LEFT" ListAlias="Customer"><Eq><FieldRef Name="RelationCustomer" RefType="Id" /><FieldRef List="Customer" Name="ID" /></Eq></Join></Joins>""" +
            """<ProjectedFields><Field Name="Customer_owshiddenversion" Type="Lookup" List="Customer" ShowField="owshiddenversion" /></ProjectedFields><RowLimit Paged="TRUE">5000</RowLimit></View>""",
            step.Caml);
        Assert.Equal(
            [
                new { Title = (string?)"R1", HasCustomer = true, NoCustomer = false },
                new { Title = (string?)"R2", HasCustomer = false, NoCustomer = true },
            ],
            result);
    }

    [Fact]
    public async Task Reading_a_navigations_id_reads_its_lookup_column_without_a_Server_Join()
    {
        var (gateway, relations) = Relations.Fake();
        relations
            .Row(1, ("Title", "R1"), ("RelationCustomer", Relations.Lookup(3)))
            .Row(2, ("Title", "R2"), ("RelationCustomer", Relations.NoLookup()));
        await using var context = Relations.Context(gateway);
        var query = context.Relations.Select(r => new { r.Title, Customer = (int?)r.Customer!.Id, Id = r.CustomerId });

        var step = Assert.Single((await query.ToQueryPlanAsync()).Steps);
        var result = await query.ToListAsync();

        Assert.Empty(step.ServerJoins);
        Assert.Equal(
            """<View Scope="Recursive"><ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" /><FieldRef Name="Title" /><FieldRef Name="RelationCustomer" LookupId="TRUE" /></ViewFields><RowLimit Paged="TRUE">5000</RowLimit></View>""",
            step.Caml);
        Assert.Equal(
            [
                new { Title = (string?)"R1", Customer = (int?)3, Id = (int?)3 },
                new { Title = (string?)"R2", Customer = (int?)null, Id = (int?)null },
            ],
            result);
    }

    [Fact]
    public async Task A_navigations_id_read_as_an_int_fails_for_an_item_that_references_nothing()
    {
        var (gateway, relations) = Relations.Fake();
        relations.Row(1, ("RelationCustomer", Relations.Lookup(3)));
        await using var context = Relations.Context(gateway);
        var query = context.Relations.Select(r => r.Customer!.Id);

        Assert.Equal([3], await query.ToListAsync());
        relations.Row(2, ("RelationCustomer", Relations.NoLookup()));
        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => query.ToListAsync());

        Assert.Contains("'r.Customer.Id' of type int", error.Message);
        Assert.Contains("(int?)r.Customer.Id", error.Message);
    }

    [Fact]
    public async Task Reading_the_ids_of_navigations_without_an_id_property_or_with_one_reads_their_lookup_columns_without_a_Server_Join()
    {
        var (gateway, lists) = Chains.Fake();
        lists.Staff
            .Row(1, ("Title", "Ada"), ("StaffOffice", Relations.Lookup(20)), ("StaffManager", Relations.Lookup(9)))
            .Row(2, ("Title", "Bob"), ("StaffOffice", Relations.NoLookup()), ("StaffManager", Relations.NoLookup()));
        await using var context = Chains.Context(gateway);
        var query = context.Staff.Select(s => new { s.Title, Manager = (int?)s.Manager!.Id, Office = (int?)s.Office!.Id, Again = (int?)s.Manager.Id });

        var step = Assert.Single((await query.ToQueryPlanAsync()).Steps);
        var result = await query.ToListAsync();

        Assert.Empty(step.ServerJoins);
        Assert.Equal(
            """<View Scope="Recursive"><ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" /><FieldRef Name="Title" /><FieldRef Name="StaffManager" LookupId="TRUE" /><FieldRef Name="StaffOffice" LookupId="TRUE" /></ViewFields><RowLimit Paged="TRUE">5000</RowLimit></View>""",
            step.Caml);
        Assert.Equal(
            [
                new { Title = (string?)"Ada", Manager = (int?)9, Office = (int?)20, Again = (int?)9 },
                new { Title = (string?)"Bob", Manager = (int?)null, Office = (int?)null, Again = (int?)null },
            ],
            result);
    }

    [Fact]
    public async Task A_navigation_whose_id_and_columns_are_both_read_is_still_joined()
    {
        var (gateway, relations) = Relations.Fake();
        relations.Row(1, ("Title", "R1"), ("RelationCustomer", Relations.Lookup(3)), ("Customer_Title", new Projected(3, "Contoso")));
        await using var context = Relations.Context(gateway);
        var query = context.Relations.Select(r => new { Id = (int?)r.Customer!.Id, r.Customer.Title });

        var step = Assert.Single((await query.ToQueryPlanAsync()).Steps);
        var result = await query.ToListAsync();

        Assert.Equal(["Customer"], step.ServerJoins);
        Assert.Equal([new { Id = (int?)3, Title = (string?)"Contoso" }], result);
    }

    [Fact]
    public async Task An_Entity_projected_whole_keeps_the_included_join_of_a_navigation_whose_id_it_reads()
    {
        var (gateway, relations) = Relations.Fake();
        relations.Row(1,
            ("Title", "R1"), ("RelationUser", Relations.NoLookup()), ("RelationCustomer", Relations.Lookup(3)),
            ("Customer_Title", new Projected(3, "Contoso")), ("Customer_City", new Projected(3, "Aarhus")));
        await using var context = Relations.Context(gateway);
        var query = context.Relations.Include(r => r.Customer).Select(r => new { Relation = r, CustomerId = (int?)r.Customer!.Id });

        var result = Assert.Single(await query.ToListAsync());

        Assert.Equal(3, result.CustomerId);
        Assert.Equal("Contoso", result.Relation.Customer!.Title);
    }

    /// <summary>Bo is both an item of the query and Ada's manager. Of the one his office's id is read, and of the other its title.</summary>
    [Fact]
    public async Task Reading_the_id_of_a_navigation_does_not_join_it_where_another_path_reads_the_columns_of_its_Entity()
    {
        var (gateway, lists) = Chains.Fake();
        lists.Staff
            .Row(1,
                ("StaffOffice", Relations.Lookup(21)), ("StaffManager", Relations.Lookup(2)),
                ("Manager_Office_ID", new Projected(20, "20")), ("Manager_Office_Title", new Projected(20, "Aarhus")))
            .Row(2, ("StaffOffice", Relations.Lookup(20)), ("StaffManager", Relations.NoLookup()));
        await using var context = Chains.Context(gateway);
        var query = context.Staff.Select(s => new { Office = (int?)s.Office!.Id, ManagersOffice = s.Manager!.Office!.Title });

        var step = Assert.Single((await query.ToQueryPlanAsync()).Steps);
        var result = await query.ToListAsync();

        Assert.Equal(["Manager", "Manager.Office"], step.ServerJoins);
        Assert.Equal([new { Office = (int?)21, ManagersOffice = (string?)"Aarhus" }, new { Office = (int?)20, ManagersOffice = (string?)null }], result);
    }

    [Fact]
    public async Task Reading_the_id_of_a_navigation_does_not_join_it_where_a_path_leads_to_the_whole_Entity_of_the_query()
    {
        var (gateway, lists) = Chains.Fake();
        lists.Staff
            .Row(1, ("Title", "Ada"), ("StaffOffice", Relations.Lookup(21)), ("StaffManager", Relations.Lookup(2)), ("Manager_Title", new Projected(2, "Bo")))
            .Row(2, ("Title", "Bo"), ("StaffOffice", Relations.Lookup(20)), ("StaffManager", Relations.NoLookup()));
        await using var context = Chains.Context(gateway);
        var query = context.Staff.Select(s => new { Office = (int?)s.Office!.Id, s.Manager });

        var plan = await query.ToQueryPlanAsync();
        var result = await query.ToListAsync();

        Assert.Equal(["Manager"], plan.Steps[0].ServerJoins);
        Assert.Equal([21, 20], result.Select(r => r.Office));
        Assert.Equal(("Bo", 20), (result[0].Manager!.Title, result[0].Manager!.OfficeId));
        Assert.Null(result[1].Manager);
    }

    [Fact]
    public async Task Reading_the_id_of_a_navigation_does_not_join_it_where_a_path_leads_to_the_Entity_of_the_query()
    {
        var (gateway, lists) = Chains.Fake();
        lists.Staff.PageSize = 1;
        lists.Staff
            .Row(1, ("Title", "Ada"), ("StaffOffice", Relations.Lookup(21)), ("StaffManager", Relations.Lookup(2)), ("Manager_Title", new Projected(2, "Bo")))
            .Row(2, ("Title", "Bo"), ("StaffOffice", Relations.Lookup(20)), ("StaffManager", Relations.NoLookup()));
        await using var context = Chains.Context(gateway);
        var query = context.Staff.Select(s => new { Office = (int?)s.Office!.Id, Manager = s.Manager!.Title });

        var step = Assert.Single((await query.ToQueryPlanAsync()).Steps);
        var result = await query.ToListAsync();

        Assert.Equal(["Manager"], step.ServerJoins);
        Assert.Equal([new { Office = (int?)21, Manager = (string?)"Bo" }, new { Office = (int?)20, Manager = (string?)null }], result);
    }

    [Fact]
    public async Task A_projection_through_a_multi_value_lookup_reads_the_projected_columns_of_its_items_and_an_ids_property_needs_no_join()
    {
        var (gateway, products, categories) = Catalog.Fake();
        products
            .Row(1, ("Title", "P1"), ("ProductCategories", Catalog.Lookups(4, 3)))
            .Row(2, ("Title", "P2"), ("ProductCategories", Catalog.Lookups()));
        categories
            .Row(3, ("Title", "Tools"), ("Notes", null), ("Rank", 1d))
            .Row(4, ("Title", "Garden"), ("Notes", null), ("Rank", 2d));
        await using var context = Catalog.Context(gateway);
        var query = context.Products.Select(p => new { p.Title, Categories = p.Categories!.Select(c => c.Title).ToList() });

        var plan = await query.ToQueryPlanAsync();
        var result = await query.ToListAsync();
        var ids = await context.Products.Select(p => p.CategoryIds).ToQueryPlanAsync();

        Assert.Equal(
            """<View Scope="Recursive"><ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" /><FieldRef Name="Title" /><FieldRef Name="ProductCategories" /></ViewFields><RowLimit Paged="TRUE">5000</RowLimit></View>""",
            plan.Steps[0].Caml);
        Assert.Equal(QueryPlanStepKind.InMemoryJoin, plan.Steps[1].Kind);
        Assert.EndsWith(
            """<ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" /><FieldRef Name="Title" /></ViewFields><RowLimit Paged="TRUE">5000</RowLimit></View>""",
            plan.Steps[1].Caml);
        Assert.Equal(["P1", "P2"], result.Select(r => r.Title));
        Assert.Equal(["Garden", "Tools"], result[0].Categories);
        Assert.Empty(result[1].Categories);
        Assert.Equal(
            """<View Scope="Recursive"><ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" /><FieldRef Name="ProductCategories" /></ViewFields><RowLimit Paged="TRUE">5000</RowLimit></View>""",
            Assert.Single(ids.Steps).Caml);
        var idLists = await context.Products.Select(p => p.CategoryIds).ToListAsync();
        Assert.Equal([[4, 3], []], idLists);
    }

    public sealed class ScratchNote
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public string? Scratch { get; set; }
    }

    private sealed class ScratchContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<ScratchNote> Notes { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model) =>
            model.Entity<ScratchNote>().ToList("Lists/Notes").InSiteRole("CustomerSite").Ignore(n => n.Scratch);
    }
}
