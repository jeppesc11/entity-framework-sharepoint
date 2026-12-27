using PnP.Core.Model.SharePoint;
using static SharePoint.Lists.Tests.Relations;

namespace SharePoint.Lists.Tests;

public sealed class ServerJoinTests
{
    private const string CustomerJoinCaml =
        """<View Scope="Recursive"><ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" /><FieldRef Name="Title" />""" +
        """<FieldRef Name="Customer_owshiddenversion" /><FieldRef Name="Customer_Title" /><FieldRef Name="Customer_City" /><FieldRef Name="RelationUser" LookupId="TRUE" /><FieldRef Name="RelationCustomer" LookupId="TRUE" /></ViewFields>""" +
        """<Joins><Join Type="LEFT" ListAlias="Customer"><Eq><FieldRef Name="RelationCustomer" RefType="Id" /><FieldRef List="Customer" Name="ID" /></Eq></Join></Joins>""" +
        """<ProjectedFields><Field Name="Customer_owshiddenversion" Type="Lookup" List="Customer" ShowField="owshiddenversion" /><Field Name="Customer_Title" Type="Lookup" List="Customer" ShowField="Title" />""" +
        """<Field Name="Customer_City" Type="Lookup" List="Customer" ShowField="City" /></ProjectedFields><RowLimit Paged="TRUE">5000</RowLimit></View>""";

    [Fact]
    public async Task Include_plans_one_Server_Join_step_with_the_join_and_every_projected_field_in_ViewFields()
    {
        var (gateway, _) = Fake();
        await using var context = Context(gateway);

        var plan = await context.Relations.Include(r => r.Customer).ToQueryPlanAsync();

        var step = Assert.Single(plan.Steps);
        Assert.Equal("Lists/UsersCustomerRelations", step.List);
        Assert.Equal(["Customer"], step.ServerJoins);
        Assert.Equal(CustomerJoinCaml, step.Caml);
        Assert.Contains("Server Join", plan.ToString());
        Assert.Empty(gateway.CamlRequests);
    }

    [Fact]
    public async Task Included_Text_columns_are_materialized_from_the_projected_values_in_one_CAML_query()
    {
        var (gateway, relations) = Fake();
        relations.Row(1,
            ("Title", "R1"), ("RelationUser", NoLookup()), ("RelationCustomer", Lookup(3)),
            ("Customer_Title", new Projected(3, "Contoso")), ("Customer_City", new Projected(3, "Aarhus")));
        await using var context = Context(gateway);

        var relation = Assert.Single(await context.Relations.Include(r => r.Customer).ToListAsync());

        Assert.NotNull(relation.Customer);
        Assert.Equal(3, relation.Customer.Id);
        Assert.Equal("Contoso", relation.Customer.Title);
        Assert.Equal("Aarhus", relation.Customer.City);
        Assert.Equal(3, relation.CustomerId);
        var caml = Assert.Single(gateway.CamlRequests);
        Assert.Equal(CustomerJoinCaml, caml.ViewXml);
        Assert.Equal(relations.Id, caml.ListId);
    }

    [Fact]
    public async Task A_row_with_no_related_item_has_a_null_navigation()
    {
        var (gateway, relations) = Fake();
        // A LEFT join that finds nothing: the lookup is empty (id -1) and CSOM returns bare nulls for the projected fields.
        relations.Row(1,
            ("Title", "R1"), ("RelationUser", NoLookup()), ("RelationCustomer", NoLookup()),
            ("Customer_Title", null), ("Customer_City", null));
        await using var context = Context(gateway);

        var relation = Assert.Single(await context.Relations.Include(r => r.Customer).ToListAsync());

        Assert.Null(relation.Customer);
        Assert.Null(relation.CustomerId);
    }

    [Fact]
    public async Task A_related_item_whose_Text_columns_are_empty_is_still_a_navigation()
    {
        var (gateway, relations) = Fake();
        relations.Row(1,
            ("Title", "R1"), ("RelationUser", NoLookup()), ("RelationCustomer", Lookup(3)),
            ("Customer_Title", null), ("Customer_City", new Projected(3, null)));
        await using var context = Context(gateway);

        var relation = Assert.Single(await context.Relations.Include(r => r.Customer).ToListAsync());

        Assert.NotNull(relation.Customer);
        Assert.Equal(3, relation.Customer.Id);
        Assert.Null(relation.Customer.Title);
        Assert.Null(relation.Customer.City);
    }

    [Fact]
    public async Task Many_rows_referencing_one_related_item_share_one_navigation_instance_across_pages()
    {
        var (gateway, relations) = Fake();
        relations.PageSize = 2;
        for (var id = 1; id <= 5; id++)
        {
            var customer = id % 2 == 0 ? 4 : 3;
            relations.Row(id,
                ("Title", $"R{id}"), ("RelationUser", NoLookup()), ("RelationCustomer", Lookup(customer)),
                ("Customer_Title", new Projected(customer, $"Customer {customer}")), ("Customer_City", null));
        }

        await using var context = Context(gateway);

        var result = new List<UserCustomerRelation>();
        await foreach (var relation in context.Relations.Include(r => r.Customer).AsAsyncEnumerable())
        {
            result.Add(relation);
        }

        Assert.Equal(3, gateway.CamlRequests.Count());
        Assert.Equal(["Customer 3", "Customer 4", "Customer 3", "Customer 4", "Customer 3"], result.Select(r => r.Customer!.Title));
        Assert.Equal(2, result.Select(r => r.Customer).Distinct(ReferenceEqualityComparer.Instance).Count());
        Assert.Same(result[0].Customer, result[4].Customer);
    }

    [Fact]
    public async Task A_Junction_List_can_Include_both_navigations_in_one_Server_Join()
    {
        var (gateway, relations) = Fake();
        relations.Row(1,
            ("Title", "R1"), ("RelationUser", Lookup(11)), ("RelationCustomer", Lookup(3)),
            ("User_Title", new Projected(11, "Ada")), ("User_Email", new Projected(11, "ada@contoso.com")),
            ("Customer_Title", new Projected(3, "Contoso")), ("Customer_City", new Projected(3, "Aarhus")));
        await using var context = Context(gateway);
        var query = context.Relations.Include(r => r.User).Include(r => r.Customer);

        var relation = Assert.Single(await query.ToListAsync());

        Assert.Equal("Ada", relation.User!.Title);
        Assert.Equal("ada@contoso.com", relation.User.Email);
        Assert.Equal("Contoso", relation.Customer!.Title);
        Assert.Equal("Aarhus", relation.Customer.City);
        var step = Assert.Single((await query.ToQueryPlanAsync()).Steps);
        Assert.Equal(["User", "Customer"], step.ServerJoins);
        Assert.Equal(
            """<View Scope="Recursive"><ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" /><FieldRef Name="Title" />""" +
            """<FieldRef Name="User_owshiddenversion" /><FieldRef Name="User_Title" /><FieldRef Name="User_Email" /><FieldRef Name="Customer_owshiddenversion" /><FieldRef Name="Customer_Title" /><FieldRef Name="Customer_City" /><FieldRef Name="RelationUser" LookupId="TRUE" /><FieldRef Name="RelationCustomer" LookupId="TRUE" /></ViewFields>""" +
            """<Joins><Join Type="LEFT" ListAlias="User"><Eq><FieldRef Name="RelationUser" RefType="Id" /><FieldRef List="User" Name="ID" /></Eq></Join>""" +
            """<Join Type="LEFT" ListAlias="Customer"><Eq><FieldRef Name="RelationCustomer" RefType="Id" /><FieldRef List="Customer" Name="ID" /></Eq></Join></Joins>""" +
            """<ProjectedFields><Field Name="User_owshiddenversion" Type="Lookup" List="User" ShowField="owshiddenversion" /><Field Name="User_Title" Type="Lookup" List="User" ShowField="Title" /><Field Name="User_Email" Type="Lookup" List="User" ShowField="Email" />""" +
            """<Field Name="Customer_owshiddenversion" Type="Lookup" List="Customer" ShowField="owshiddenversion" /><Field Name="Customer_Title" Type="Lookup" List="Customer" ShowField="Title" /><Field Name="Customer_City" Type="Lookup" List="Customer" ShowField="City" /></ProjectedFields><RowLimit Paged="TRUE">5000</RowLimit></View>""",
            Assert.Single(gateway.CamlRequests).ViewXml);
    }

    [Fact]
    public async Task Including_a_navigation_twice_joins_it_once()
    {
        var (gateway, _) = Fake();
        await using var context = Context(gateway);

        var step = Assert.Single((await context.Relations.Include(r => r.Customer).Include(r => r.Customer).ToQueryPlanAsync()).Steps);

        Assert.Equal(CustomerJoinCaml, step.Caml);
    }

    [Fact]
    public async Task Including_a_property_that_is_not_a_navigation_throws_naming_it()
    {
        var (gateway, _) = Fake();
        await using var context = Context(gateway);

        var error = await Assert.ThrowsAsync<NotSupportedException>(() => context.Relations.Include(r => r.Title).ToQueryPlanAsync());

        Assert.Contains("r.Title", error.Message);
        Assert.Contains("UserCustomerRelation", error.Message);
        Assert.Empty(gateway.Requests);
    }

    [Fact]
    public async Task Include_composes_with_ordering_and_a_row_limit()
    {
        var (gateway, _) = Fake();
        await using var context = Context(gateway);

        var step = Assert.Single((await context.Relations.OrderBy(r => r.Title).Take(10).Include(r => r.Customer).ToQueryPlanAsync()).Steps);

        Assert.StartsWith("""<View Scope="Recursive"><Query><OrderBy><FieldRef Name="Title" /></OrderBy></Query><ViewFields>""", step.Caml);
        Assert.EndsWith("""</ProjectedFields><RowLimit Paged="TRUE">10</RowLimit></View>""", step.Caml);
    }

    [Fact]
    public async Task Include_composes_with_a_filter_on_the_Entitys_own_columns()
    {
        var (gateway, relations) = Fake();
        relations.Row(1,
            ("Title", "R1"), ("RelationUser", NoLookup()), ("RelationCustomer", Lookup(3)),
            ("Customer_Title", new Projected(3, "Contoso")), ("Customer_City", null));
        await using var context = Context(gateway);

        var relation = await context.Relations.Include(r => r.Customer).FirstOrDefaultAsync(r => r.Title == "R1");

        Assert.Equal("Contoso", relation!.Customer!.Title);
        Assert.Equal(
            CustomerJoinCaml
                .Replace("<ViewFields>", """<Query><Where><Eq><FieldRef Name="Title" /><Value Type="Text">R1</Value></Eq></Where></Query><ViewFields>""")
                .Replace("""<RowLimit Paged="TRUE">5000""", """<RowLimit Paged="TRUE">1"""),
            Assert.Single(gateway.CamlRequests).ViewXml);
    }

    [Fact]
    public async Task A_lookup_column_holding_something_other_than_one_lookup_value_fails_naming_item_and_column()
    {
        var (gateway, relations) = Fake();
        // A multi-value lookup column is also a Lookup column in the schema, but holds a collection of lookup values.
        relations.Row(9,
            ("Title", "R9"), ("RelationUser", NoLookup()),
            ("RelationCustomer", new FieldValueCollection([new FieldLookupValue(3), new FieldLookupValue(4)])));
        await using var context = Context(gateway);

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.Relations.ToListAsync());

        Assert.Contains("item 9", error.Message);
        Assert.Contains("'RelationCustomer'", error.Message);
        Assert.Contains("UserCustomerRelation.Customer", error.Message);
    }

    [Fact]
    public async Task A_lookup_column_that_is_not_a_lookup_in_the_List_fails_before_the_query_is_sent()
    {
        var gateway = new FakeSharePointGateway();
        gateway.AddList(CustomerSiteUrl, "Lists/Customers").Column("Title", FieldType.Text).Column("City", FieldType.Text);
        gateway.AddList(CustomerSiteUrl, "Lists/SiteUsers").Column("Title", FieldType.Text).Column("Email", FieldType.Text);
        gateway.AddList(CustomerSiteUrl, "Lists/UsersCustomerRelations")
            .Column("Title", FieldType.Text)
            .Column("RelationUser", FieldType.Lookup)
            .Column("RelationCustomer", FieldType.Text);
        await using var context = Context(gateway);

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.Relations.ToListAsync());

        Assert.Contains("UserCustomerRelation.Customer", error.Message);
        Assert.Contains("'RelationCustomer'", error.Message);
        Assert.Contains("Lists/UsersCustomerRelations", error.Message);
        Assert.Empty(gateway.CamlRequests);
    }
}
