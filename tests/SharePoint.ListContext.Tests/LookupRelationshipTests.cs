using static SharePoint.Lists.Tests.Relations;

namespace SharePoint.Lists.Tests;

public sealed class LookupRelationshipTests
{
    [Fact]
    public async Task The_id_property_of_a_Lookup_Relationship_is_filled_from_the_lookup_column_without_Include()
    {
        var (gateway, relations) = Fake();
        relations
            .Row(1, ("Title", "R1"), ("RelationUser", Lookup(11)), ("RelationCustomer", Lookup(3)))
            .Row(2, ("Title", "R2"), ("RelationUser", NoLookup()), ("RelationCustomer", NoLookup()));
        await using var context = Context(gateway);

        var result = await context.Relations.ToListAsync();

        Assert.Equal([11, null], result.Select(r => r.UserId));
        Assert.Equal([3, null], result.Select(r => r.CustomerId));
        Assert.All(result, r => Assert.Null(r.Customer));
        Assert.All(result, r => Assert.Null(r.User));
        Assert.Equal(
            """<View Scope="Recursive"><ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" /><FieldRef Name="Title" /><FieldRef Name="RelationUser" LookupId="TRUE" /><FieldRef Name="RelationCustomer" LookupId="TRUE" /></ViewFields><RowLimit Paged="TRUE">5000</RowLimit></View>""",
            Assert.Single(gateway.CamlRequests).ViewXml);
    }

    /// <summary>
    /// SharePoint refuses a projected field with another letter in its name: "Value does not fall within the expected range" (verified on a tenant).
    /// </summary>
    [Fact]
    public async Task Including_a_navigation_with_other_letters_than_ASCII_in_its_name_sends_only_ASCII_names()
    {
        var (gateway, relations) = Fake();
        relations.Row(1, ("RelationCustomer", Lookup(3)), ("K_x00f8_ber_Title", new Projected(3, "Contoso")), ("K_x00f8_ber_City", new Projected(3, "Aarhus")));
        await using var context = new DanishContext(new ListContextOptions().BindSiteRole("CustomerSite", new Uri(CustomerSiteUrl)).UseGateway(gateway));

        var relation = Assert.Single(await context.Relations.Include(r => r.Køber).ToListAsync());

        Assert.Equal((3, "Contoso", "Aarhus"), (relation.Køber!.Id, relation.Køber.Title, relation.Køber.City));
        Assert.All(Assert.Single(gateway.CamlRequests).ViewXml, c => Assert.True(char.IsAscii(c)));
    }

    /// <summary>As SharePoint does in internal names, the underscore that starts what looks like an escaped letter is escaped itself, and no other.</summary>
    [Fact]
    public async Task Navigations_whose_names_are_the_same_once_their_letters_are_ASCII_are_read_apart()
    {
        var (gateway, relations) = Fake();
        relations.Row(
            1,
            ("RelationCustomer", Lookup(3)), ("K_x00f8_ber_Title", new Projected(3, "Contoso")),
            ("RelationUser", Lookup(4)), ("K_x005f_x00f8_ber_Title", new Projected(4, "Fabrikam")));
        await using var context = new DanishContext(new ListContextOptions().BindSiteRole("CustomerSite", new Uri(CustomerSiteUrl)).UseGateway(gateway));

        var relation = Assert.Single(await context.Relations.Include(r => r.Køber).Include(r => r.K_x00f8_ber).Include(r => r.Main_x_user).ToListAsync());

        Assert.Equal(("Contoso", "Fabrikam"), (relation.Køber!.Title, relation.K_x00f8_ber!.Title));
        Assert.Contains("\"Main_x_user_Title\"", Assert.Single(gateway.CamlRequests).ViewXml);
    }

    [Fact]
    public void A_Lookup_Relationship_crossing_Site_Roles_fails_at_model_build_naming_both_Lists_and_Site_Roles()
    {
        var gateway = new FakeSharePointGateway();

        var error = Assert.Throws<InvalidOperationException>(() => new CrossSiteRoleContext(new ListContextOptions()
            .BindSiteRole("CustomerSite", new Uri(CustomerSiteUrl))
            .BindSiteRole("Hub", new Uri("https://contoso.sharepoint.com/sites/hub"))
            .UseGateway(gateway)));

        Assert.Contains("UserCustomerRelation.Customer", error.Message);
        Assert.Contains("Lists/UsersCustomerRelations", error.Message);
        Assert.Contains("CustomerSite", error.Message);
        Assert.Contains("Lists/Customers", error.Message);
        Assert.Contains("Hub", error.Message);
        Assert.Empty(gateway.Requests);
    }

    [Fact]
    public void A_navigation_to_an_Entity_outside_the_model_fails_at_model_build()
    {
        var error = Assert.Throws<InvalidOperationException>(() => new UnmodelledReferenceContext(new ListContextOptions()
            .BindSiteRole("CustomerSite", new Uri(CustomerSiteUrl))
            .UseGateway(new FakeSharePointGateway())));

        Assert.Contains("UserCustomerRelation.Customer", error.Message);
        Assert.Contains("'ClientCustomer'", error.Message);
        Assert.Contains("model.Entity<ClientCustomer>()", error.Message);
    }

    [Fact]
    public void A_navigation_declared_without_ViaLookup_fails_at_model_build()
    {
        var error = Assert.Throws<InvalidOperationException>(() => new UndeclaredLookupContext(new ListContextOptions()
            .BindSiteRole("CustomerSite", new Uri(CustomerSiteUrl))
            .UseGateway(new FakeSharePointGateway())));

        Assert.Contains("UserCustomerRelation.Customer", error.Message);
        Assert.Contains("ViaLookup", error.Message);
    }

    [Fact]
    public async Task The_id_property_can_be_named_explicitly()
    {
        var gateway = new FakeSharePointGateway();
        gateway.AddList(CustomerSiteUrl, "Lists/Customers").Column("Title", PnP.Core.Model.SharePoint.FieldType.Text);
        gateway.AddList(CustomerSiteUrl, "Lists/Orders")
            .Column("OrderCustomer", PnP.Core.Model.SharePoint.FieldType.Lookup)
            .Row(1, ("OrderCustomer", Lookup(8)));
        await using var context = new OrdersContext(new ListContextOptions()
            .BindSiteRole("CustomerSite", new Uri(CustomerSiteUrl))
            .UseGateway(gateway));

        var order = Assert.Single(await context.Orders.ToListAsync());

        Assert.Equal(8, order.CustomerRef);
    }

    [Fact]
    public async Task An_id_property_that_cannot_hold_null_fails_on_an_item_whose_lookup_is_empty()
    {
        var gateway = new FakeSharePointGateway();
        gateway.AddList(CustomerSiteUrl, "Lists/Orders")
            .Column("OrderCustomer", PnP.Core.Model.SharePoint.FieldType.Lookup)
            .Row(1, ("OrderCustomer", NoLookup()));
        await using var context = new OrdersContext(new ListContextOptions()
            .BindSiteRole("CustomerSite", new Uri(CustomerSiteUrl))
            .UseGateway(gateway));

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.Orders.ToListAsync());

        Assert.Contains("Lookup column 'OrderCustomer' of item 1 in List Lists/Orders", error.Message);
        Assert.Contains("'Order.CustomerRef' of type Int32 cannot hold null. Make the property nullable.", error.Message);
    }

    [Fact]
    public async Task Validating_a_Site_checks_that_each_lookup_column_exists_as_a_lookup_column()
    {
        var gateway = new FakeSharePointGateway();
        gateway.AddList(CustomerSiteUrl, "Lists/Customers").Column("Title", PnP.Core.Model.SharePoint.FieldType.Text).Column("City", PnP.Core.Model.SharePoint.FieldType.Text);
        gateway.AddList(CustomerSiteUrl, "Lists/SiteUsers").Column("Title", PnP.Core.Model.SharePoint.FieldType.Text).Column("Email", PnP.Core.Model.SharePoint.FieldType.Text);
        gateway.AddList(CustomerSiteUrl, "Lists/UsersCustomerRelations")
            .Column("Title", PnP.Core.Model.SharePoint.FieldType.Text)
            .Column("RelationCustomer", PnP.Core.Model.SharePoint.FieldType.Text);
        await using var context = Context(gateway);

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.ValidateModelAsync());

        Assert.Contains("2 deviations", error.Message);
        Assert.Contains($"List Lists/UsersCustomerRelations on Site {CustomerSiteUrl} has no lookup column 'RelationUser' for Lookup Relationship 'UserCustomerRelation.User'", error.Message);
        Assert.Contains($"Column 'RelationCustomer' of List Lists/UsersCustomerRelations on Site {CustomerSiteUrl} is of type Text, which is not a lookup column for Lookup Relationship 'UserCustomerRelation.Customer'", error.Message);
    }

    [Fact]
    public async Task A_navigation_over_a_dependent_lookup_which_holds_no_id_is_refused_before_anything_is_fetched()
    {
        var (gateway, relations) = Fake();
        relations.Columns[relations.Columns.FindIndex(c => c.InternalName == "RelationCustomer")] =
            new("RelationCustomer", PnP.Core.Model.SharePoint.FieldType.Lookup) { IsDependentLookup = true };
        await using var context = Context(gateway);

        var invalid = await Assert.ThrowsAsync<InvalidOperationException>(() => context.ValidateModelAsync());
        var refused = await Assert.ThrowsAsync<InvalidOperationException>(() => context.Relations.ToListAsync());

        Assert.Equal(
            $"Lookup Relationship 'UserCustomerRelation.Customer' follows lookup column 'RelationCustomer' of List Lists/UsersCustomerRelations on Site {CustomerSiteUrl}, " +
            "which only shows another column of the item that a lookup column beside it points at, and holds no id. Name that lookup column in " +
            "HasOne(e => e.Customer).ViaLookup(\"InternalName\").",
            refused.Message);
        Assert.Contains(refused.Message, invalid.Message);
        Assert.Empty(gateway.CamlRequests);
    }

    [Fact]
    public async Task Validating_a_Site_with_matching_lookup_columns_succeeds()
    {
        var (gateway, _) = Fake();
        await using var context = Context(gateway);

        await context.ValidateModelAsync();
    }

    public sealed class Order
    {
        public int Id { get; set; }
        public int CustomerRef { get; set; }
        public ClientCustomer? Customer { get; set; }
    }

    private sealed class OrdersContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Order> Orders { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model)
        {
            model.Entity<ClientCustomer>().ToList("Lists/Customers").InSiteRole("CustomerSite").Ignore(c => c.City);
            model.Entity<Order>().ToList("Lists/Orders").InSiteRole("CustomerSite")
                .HasOne(o => o.Customer).ViaLookup("OrderCustomer", o => o.CustomerRef);
        }
    }

    private sealed class CrossSiteRoleContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<UserCustomerRelation> Relations { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model)
        {
            model.Entity<ClientCustomer>().ToList("Lists/Customers").InSiteRole("Hub");
            model.Entity<SiteUser>().ToList("Lists/SiteUsers").InSiteRole("CustomerSite");
            model.Entity<UserCustomerRelation>()
                .ToList("Lists/UsersCustomerRelations")
                .InSiteRole("CustomerSite")
                .HasOne(r => r.User).ViaLookup("RelationUser")
                .HasOne(r => r.Customer).ViaLookup("RelationCustomer");
        }
    }

    private sealed class UnmodelledReferenceContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<UserCustomerRelation> Relations { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model)
        {
            model.Entity<SiteUser>().ToList("Lists/SiteUsers").InSiteRole("CustomerSite");
            model.Entity<UserCustomerRelation>()
                .ToList("Lists/UsersCustomerRelations")
                .InSiteRole("CustomerSite")
                .HasOne(r => r.User).ViaLookup("RelationUser")
                .HasOne(r => r.Customer).ViaLookup("RelationCustomer");
        }
    }

    private sealed class DanishRelation
    {
        public int Id { get; set; }
        public ClientCustomer? Køber { get; set; }
        public ClientCustomer? K_x00f8_ber { get; set; }
        public ClientCustomer? Main_x_user { get; set; }
    }

    private sealed class DanishContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<DanishRelation> Relations { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model)
        {
            model.Entity<ClientCustomer>().ToList("Lists/Customers").InSiteRole("CustomerSite");
            model.Entity<DanishRelation>().ToList("Lists/UsersCustomerRelations").InSiteRole("CustomerSite")
                .HasOne(r => r.Køber).ViaLookup("RelationCustomer")
                .HasOne(r => r.K_x00f8_ber).ViaLookup("RelationUser")
                .HasOne(r => r.Main_x_user).ViaLookup("RelationUser");
        }
    }

    private sealed class UndeclaredLookupContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<UserCustomerRelation> Relations { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model)
        {
            model.Entity<ClientCustomer>().ToList("Lists/Customers").InSiteRole("CustomerSite");
            model.Entity<SiteUser>().ToList("Lists/SiteUsers").InSiteRole("CustomerSite");
            var relations = model.Entity<UserCustomerRelation>()
                .ToList("Lists/UsersCustomerRelations")
                .InSiteRole("CustomerSite")
                .HasOne(r => r.User).ViaLookup("RelationUser");
            relations.HasOne(r => r.Customer);
        }
    }
}
