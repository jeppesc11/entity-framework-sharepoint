using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.Tests;

public sealed class SiteValidationTests
{
    [Fact]
    public async Task Validating_a_Site_that_matches_the_model_succeeds()
    {
        var (gateway, _) = Projects.Fake();
        await using var context = Projects.Context(gateway);

        await context.ValidateModelAsync();

        Assert.Empty(gateway.CamlRequests);
    }

    [Fact]
    public async Task A_missing_List_fails_naming_the_Site_and_List()
    {
        var gateway = new FakeSharePointGateway();
        await using var context = Projects.Context(gateway);

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.ValidateModelAsync());

        Assert.Contains($"List Lists/ProjectRequests of Entity 'ProjectRequest' (Site Role CustomerSite) does not exist on Site {Projects.CustomerSiteUrl}", error.Message);
    }

    [Fact]
    public async Task A_missing_column_fails_naming_the_Site_List_and_column()
    {
        var gateway = new FakeSharePointGateway();
        gateway.AddList(Projects.CustomerSiteUrl, "Lists/ProjectRequests")
            .Column("Title", FieldType.Text)
            .Column("Cost", FieldType.Currency)
            .Column("Deadline", FieldType.DateTime)
            .Column("Approved", FieldType.Boolean);
        await using var context = Projects.Context(gateway);

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.ValidateModelAsync());

        Assert.Contains(
            $"List Lists/ProjectRequests on Site {Projects.CustomerSiteUrl} has no column 'Budget' for property 'ProjectRequest.Budget'",
            error.Message);
    }

    [Fact]
    public async Task A_column_of_an_incompatible_type_fails_naming_the_Site_List_column_and_both_types()
    {
        var gateway = new FakeSharePointGateway();
        gateway.AddList(Projects.CustomerSiteUrl, "Lists/ProjectRequests")
            .Column("Title", FieldType.Text)
            .Column("Budget", FieldType.Text)
            .Column("Cost", FieldType.Currency)
            .Column("Deadline", FieldType.DateTime)
            .Column("Approved", FieldType.Boolean);
        await using var context = Projects.Context(gateway);

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.ValidateModelAsync());

        Assert.Contains(
            $"Column 'Budget' of List Lists/ProjectRequests on Site {Projects.CustomerSiteUrl} is of type Text, " +
            "which is not compatible with property 'ProjectRequest.Budget' of type Int32",
            error.Message);
    }

    [Theory]
    [InlineData(FieldType.Number)]
    [InlineData(FieldType.Currency)]
    [InlineData(FieldType.Integer)]
    [InlineData(FieldType.Counter)]
    public async Task A_numeric_property_is_compatible_with_every_numeric_column_type(FieldType type)
    {
        var gateway = new FakeSharePointGateway();
        gateway.AddList(Projects.CustomerSiteUrl, "Lists/ProjectRequests")
            .Column("Title", FieldType.Text)
            .Column("Budget", type)
            .Column("Cost", type)
            .Column("Deadline", FieldType.DateTime)
            .Column("Approved", FieldType.Boolean);
        await using var context = Projects.Context(gateway);

        await context.ValidateModelAsync();
    }

    [Theory]
    [InlineData(FieldType.Text)]
    [InlineData(FieldType.Note)]
    [InlineData(FieldType.Choice)]
    public async Task A_string_property_is_compatible_with_text_and_choice_columns(FieldType type)
    {
        var gateway = new FakeSharePointGateway();
        gateway.AddList(Projects.CustomerSiteUrl, "Lists/ProjectRequests")
            .Column("Title", type)
            .Column("Budget", FieldType.Number)
            .Column("Cost", FieldType.Currency)
            .Column("Deadline", FieldType.DateTime)
            .Column("Approved", FieldType.Boolean);
        await using var context = Projects.Context(gateway);

        await context.ValidateModelAsync();
    }

    [Theory]
    [InlineData("Title", FieldType.Number)]
    [InlineData("Cost", FieldType.Text)]
    [InlineData("Deadline", FieldType.Text)]
    [InlineData("Approved", FieldType.Text)]
    [InlineData("Approved", FieldType.Number)]
    public async Task Each_property_type_rejects_a_column_of_another_kind(string column, FieldType type)
    {
        var gateway = new FakeSharePointGateway();
        var list = gateway.AddList(Projects.CustomerSiteUrl, "Lists/ProjectRequests");
        foreach (var (name, defaultType) in ProjectRequestColumns)
        {
            list.Column(name, name == column ? type : defaultType);
        }

        await using var context = Projects.Context(gateway);

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.ValidateModelAsync());

        Assert.Contains($"Column '{column}' of List Lists/ProjectRequests on Site {Projects.CustomerSiteUrl} is of type {type}", error.Message);
    }

    [Fact]
    public async Task Validation_reports_every_deviation_on_every_Site_not_only_the_first()
    {
        var gateway = new FakeSharePointGateway();
        gateway.AddList(CustomerSiteUrl(1), "Lists/ProjectRequests")
            .Column("Title", FieldType.Number);
        gateway.AddList(HubUrl, "Lists/Customers")
            .Column("Title", FieldType.Text);
        await using var context = Portfolio(gateway, CustomerSiteUrl(1));

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.ValidateModelAsync());

        Assert.Equal(
            [
                $"Column 'Title' of List Lists/ProjectRequests on Site {CustomerSiteUrl(1)} is of type Number, which is not compatible with property 'Request.Title' of type String.",
                $"List Lists/ProjectRequests on Site {CustomerSiteUrl(1)} has no column 'Due' for property 'Request.Due'.",
                $"List Lists/Tasks of Entity 'ProjectTask' (Site Role CustomerSite) does not exist on Site {CustomerSiteUrl(1)}, or whoever is signed in may have no access to it.",
                $"List Lists/Customers on Site {HubUrl} has no column 'Region' for property 'Customer.Region'.",
            ],
            error.Message.Split(Environment.NewLine).Where(line => line.StartsWith("- ", StringComparison.Ordinal)).Select(line => line[2..]));
    }

    [Fact]
    public async Task The_error_names_the_List_Context_and_counts_the_deviations()
    {
        var gateway = new FakeSharePointGateway();
        await using var context = Portfolio(gateway, CustomerSiteUrl(1));

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.ValidateModelAsync());

        Assert.StartsWith("The Sites bound to List Context 'PortfolioContext' deviate from its model (3 deviations):", error.Message);
    }

    [Fact]
    public async Task A_Site_that_drifted_from_its_Site_Role_fails_even_after_a_healthy_Site_of_that_Site_Role_was_queried()
    {
        var gateway = new FakeSharePointGateway();
        AddPortfolioLists(gateway, CustomerSiteUrl(1));
        AddPortfolioLists(gateway, CustomerSiteUrl(2), dueColumn: false);
        AddHubLists(gateway);
        await using (var healthy = Portfolio(gateway, CustomerSiteUrl(1)))
        {
            await healthy.ProjectRequests.ToListAsync();
        }

        await using var drifted = Portfolio(gateway, CustomerSiteUrl(2));
        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => drifted.ValidateModelAsync());

        Assert.Contains($"List Lists/ProjectRequests on Site {CustomerSiteUrl(2)} has no column 'Due'", error.Message);
    }

    [Fact]
    public async Task Validating_a_drifted_Site_does_not_affect_queries_on_healthy_Sites_of_its_Site_Role()
    {
        var gateway = new FakeSharePointGateway();
        AddPortfolioLists(gateway, CustomerSiteUrl(1));
        AddPortfolioLists(gateway, CustomerSiteUrl(2), dueColumn: false);
        AddHubLists(gateway);
        await using (var drifted = Portfolio(gateway, CustomerSiteUrl(2)))
        {
            await Assert.ThrowsAsync<InvalidOperationException>(() => drifted.ValidateModelAsync());
        }

        await using var healthy = Portfolio(gateway, CustomerSiteUrl(1));
        var requests = await healthy.ProjectRequests.ToListAsync();

        Assert.Equal(new DateTime(2026, 3, 1), Assert.Single(requests).Due);
    }

    [Fact]
    public void A_List_Context_with_an_unbound_Site_Role_cannot_be_created_so_never_validates()
    {
        var gateway = new FakeSharePointGateway();

        var error = Assert.Throws<InvalidOperationException>(() => new PortfolioContext(new ListContextOptions()
            .BindSiteRole("CustomerSite", new Uri(CustomerSiteUrl(1)))
            .UseGateway(gateway)));

        Assert.Contains("Site Role 'Hub' is not bound", error.Message);
        Assert.Empty(gateway.Requests);
    }

    [Fact]
    public async Task Enums_and_PnP_Core_field_value_types_are_compatible_with_their_column_types()
    {
        var gateway = new FakeSharePointGateway();
        var list = gateway.AddList(Projects.CustomerSiteUrl, "Lists/Assets");
        foreach (var (name, type, multi) in AssetColumns)
        {
            list.Column(name, type, multi);
        }

        await using var context = Assets(gateway);

        await context.ValidateModelAsync();
    }

    [Theory]
    [InlineData("Stage", FieldType.MultiChoice)]
    [InlineData("Owner", FieldType.Lookup)]
    [InlineData("Customer", FieldType.Text)]
    [InlineData("Website", FieldType.Text)]
    [InlineData("Department", FieldType.Text)]
    [InlineData("Reviewers", FieldType.MultiChoice)]
    [InlineData("Reviewers", FieldType.User, false)]
    [InlineData("Owner", FieldType.User, true)]
    [InlineData("Customer", FieldType.Lookup, true)]
    [InlineData("Department", FieldType.Invalid, true)]
    public async Task Enums_and_PnP_Core_field_value_types_reject_a_column_of_another_kind(string column, FieldType type, bool multi = false)
    {
        var gateway = new FakeSharePointGateway();
        var list = gateway.AddList(Projects.CustomerSiteUrl, "Lists/Assets");
        foreach (var (name, defaultType, defaultMulti) in AssetColumns)
        {
            list.Column(name, name == column ? type : defaultType, name == column ? multi : defaultMulti);
        }

        await using var context = Assets(gateway);

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.ValidateModelAsync());

        Assert.Contains($"Column '{column}' of List Lists/Assets on Site {Projects.CustomerSiteUrl} is of type {type}", error.Message);
    }

    [Theory]
    [InlineData("Title", FieldType.Calculated)]
    [InlineData("Title", FieldType.Computed)]
    [InlineData("Budget", FieldType.Calculated)]
    [InlineData("Deadline", FieldType.Calculated)]
    public async Task A_column_whose_type_does_not_tell_its_values_is_not_judged(string column, FieldType type)
    {
        var gateway = new FakeSharePointGateway();
        var list = gateway.AddList(Projects.CustomerSiteUrl, "Lists/ProjectRequests");
        foreach (var (name, defaultType) in ProjectRequestColumns)
        {
            list.Column(name, name == column ? type : defaultType);
        }

        await using var context = Projects.Context(gateway);

        await context.ValidateModelAsync();
    }

    private static readonly (string Name, FieldType Type, bool Multi)[] AssetColumns =
    [
        ("Stage", FieldType.Choice, false),
        ("Owner", FieldType.User, false),
        ("Customer", FieldType.Lookup, false),
        ("Website", FieldType.URL, false),
        ("Department", FieldType.Invalid, false),
        ("Reviewers", FieldType.User, true),
    ];

    private static AssetsContext Assets(FakeSharePointGateway gateway) =>
        new(new ListContextOptions()
            .BindSiteRole("CustomerSite", new Uri(Projects.CustomerSiteUrl))
            .UseGateway(gateway));

    public enum AssetStage
    {
        Planned,
        Active,
    }

    public sealed class Asset
    {
        public int Id { get; set; }
        public AssetStage? Stage { get; set; }
        public IFieldUserValue? Owner { get; set; }
        public IFieldLookupValue? Customer { get; set; }
        public IFieldUrlValue? Website { get; set; }
        public IFieldTaxonomyValue? Department { get; set; }
        public IFieldValueCollection? Reviewers { get; set; }
    }

    private sealed class AssetsContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Asset> Assets { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model) =>
            model.Entity<Asset>().ToList("Lists/Assets").InSiteRole("CustomerSite");
    }

    private const string HubUrl = "https://contoso.sharepoint.com/sites/hub";

    private static string CustomerSiteUrl(int number) => $"https://contoso.sharepoint.com/sites/customer-{number}";

    private static void AddPortfolioLists(FakeSharePointGateway gateway, string customerSiteUrl, bool dueColumn = true)
    {
        var requests = gateway.AddList(customerSiteUrl, "Lists/ProjectRequests")
            .Column("Title", FieldType.Text)
            .Row(1, ("Title", "A"), ("Due", new DateTime(2026, 3, 1)));
        if (dueColumn)
        {
            requests.Column("Due", FieldType.DateTime);
        }

        gateway.AddList(customerSiteUrl, "Lists/Tasks").Column("Title", FieldType.Text);
    }

    private static void AddHubLists(FakeSharePointGateway gateway) =>
        gateway.AddList(HubUrl, "Lists/Customers").Column("Title", FieldType.Text).Column("Region", FieldType.Choice);

    private static PortfolioContext Portfolio(FakeSharePointGateway gateway, string customerSiteUrl) =>
        new(new ListContextOptions()
            .BindSiteRole("Hub", new Uri(HubUrl))
            .BindSiteRole("CustomerSite", new Uri(customerSiteUrl))
            .UseGateway(gateway));

    public sealed class Request
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public DateTime? Due { get; set; }
    }

    public sealed class ProjectTask
    {
        public int Id { get; set; }
        public string? Title { get; set; }
    }

    public sealed class Customer
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public string? Region { get; set; }
    }

    private sealed class PortfolioContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Request> ProjectRequests { get; set; } = null!;

        public ListSet<ProjectTask> Tasks { get; set; } = null!;

        public ListSet<Customer> Customers { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model)
        {
            model.Entity<Request>().ToList("Lists/ProjectRequests").InSiteRole("CustomerSite");
            model.Entity<ProjectTask>().ToList("Lists/Tasks").InSiteRole("CustomerSite");
            model.Entity<Customer>().ToList("Lists/Customers").InSiteRole("Hub");
        }
    }

    private static readonly (string Name, FieldType Type)[] ProjectRequestColumns =
    [
        ("Title", FieldType.Text),
        ("Budget", FieldType.Number),
        ("Cost", FieldType.Currency),
        ("Deadline", FieldType.DateTime),
        ("Approved", FieldType.Boolean),
    ];
}
