using Microsoft.Extensions.Configuration;
using Microsoft.Extensions.DependencyInjection;

namespace SharePoint.Lists.Tests;

public sealed class DependencyInjectionTests
{
    [Fact]
    public async Task A_fixed_Site_Role_bound_in_configuration_and_a_varying_one_bound_at_creation_both_appear_in_the_Query_Plan()
    {
        var gateway = Portal.Fake(7);
        await using var services = Services(gateway, ("SharePoint:Portal:SiteRoles:Hub", Portal.HubUrl));

        await using var context = services.GetRequiredService<IListContextFactory<PortalContext>>()
            .Create(sites => sites.BindSiteRole("CustomerSite", new Uri(Portal.CustomerSiteUrl(7))));

        var customers = Assert.Single((await context.Customers.ToQueryPlanAsync()).Steps);
        Assert.Equal("Hub", customers.SiteRole);
        Assert.Equal(new Uri(Portal.HubUrl), customers.Site);
        var requests = Assert.Single((await context.ProjectRequests.ToQueryPlanAsync()).Steps);
        Assert.Equal("CustomerSite", requests.SiteRole);
        Assert.Equal(new Uri(Portal.CustomerSiteUrl(7)), requests.Site);
    }

    [Fact]
    public async Task Each_List_Context_binds_its_own_varying_Site_and_queries_it()
    {
        var gateway = Portal.Fake(1, 2);
        await using var services = Services(gateway, ("SharePoint:Portal:SiteRoles:Hub", Portal.HubUrl));
        var factory = services.GetRequiredService<IListContextFactory<PortalContext>>();

        await using var first = factory.Create(sites => sites.BindSiteRole("CustomerSite", new Uri(Portal.CustomerSiteUrl(1))));
        await using var second = factory.Create(sites => sites.BindSiteRole("CustomerSite", new Uri(Portal.CustomerSiteUrl(2))));

        Assert.Equal(1, Assert.Single(await first.ProjectRequests.ToListAsync()).Id);
        Assert.Equal(2, Assert.Single(await second.ProjectRequests.ToListAsync()).Id);
    }

    [Fact]
    public async Task A_fixed_Site_Role_can_be_bound_in_code_when_registering_the_List_Context()
    {
        var gateway = Portal.Fake(1);
        var collection = new ServiceCollection();
        collection.AddListContext<PortalContext>(options => options
            .BindSiteRole("Hub", new Uri(Portal.HubUrl))
            .UseGateway(gateway));
        await using var services = collection.BuildServiceProvider();

        await using var context = services.GetRequiredService<IListContextFactory<PortalContext>>()
            .Create(sites => sites.BindSiteRole("CustomerSite", new Uri(Portal.CustomerSiteUrl(1))));

        Assert.Equal("Contoso", Assert.Single(await context.Customers.ToListAsync()).Title);
    }

    [Fact]
    public async Task Creating_a_List_Context_without_binding_its_varying_Site_Role_fails_naming_the_Site_Role()
    {
        await using var services = Services(Portal.Fake(), ("SharePoint:Portal:SiteRoles:Hub", Portal.HubUrl));

        var error = Assert.Throws<InvalidOperationException>(
            () => services.GetRequiredService<IListContextFactory<PortalContext>>().Create());

        Assert.Contains("'CustomerSite'", error.Message);
    }

    [Fact]
    public async Task Binding_an_unknown_Site_Role_in_configuration_fails_naming_the_Site_Role()
    {
        await using var services = Services(
            Portal.Fake(),
            ("SharePoint:Portal:SiteRoles:Hub", Portal.HubUrl),
            ("SharePoint:Portal:SiteRoles:Intranet", "https://contoso.sharepoint.com/sites/intranet"));

        var error = Assert.Throws<InvalidOperationException>(
            () => services.GetRequiredService<IListContextFactory<PortalContext>>()
                .Create(sites => sites.BindSiteRole("CustomerSite", new Uri(Portal.CustomerSiteUrl(1)))));

        Assert.Contains("'Intranet'", error.Message);
    }

    [Theory]
    [InlineData("http://contoso.sharepoint.com/sites/hub")]
    [InlineData("sites/hub")]
    [InlineData("/sites/hub")] // On Linux and macOS that is a file, and absolute.
    public async Task A_Site_URL_in_configuration_that_is_not_an_absolute_https_URL_fails_naming_the_Site_Role_and_the_setting(string url)
    {
        await using var services = Services(Portal.Fake(), ("SharePoint:Portal:SiteRoles:Hub", url));

        var error = Assert.Throws<InvalidOperationException>(
            () => services.GetRequiredService<IListContextFactory<PortalContext>>()
                .Create(sites => sites.BindSiteRole("CustomerSite", new Uri(Portal.CustomerSiteUrl(1)))));

        Assert.Contains("'Hub'", error.Message);
        Assert.Contains("'SharePoint:Portal:SiteRoles:Hub'", error.Message);
        Assert.Contains("an absolute https URL", error.Message);
        Assert.Contains($"'{url}'", error.Message);
    }

    [Fact]
    public async Task A_Site_URL_may_begin_with_HTTPS_in_capitals_in_configuration_and_in_code()
    {
        await using var services = Services(Portal.Fake(1), ("SharePoint:Portal:SiteRoles:Hub", "HTTPS://contoso.sharepoint.com/sites/hub"));

        await using var context = services.GetRequiredService<IListContextFactory<PortalContext>>()
            .Create(sites => sites.BindSiteRole("CustomerSite", new Uri("HTTPS://contoso.sharepoint.com/sites/customer-1")));

        Assert.Equal("Contoso", Assert.Single(await context.Customers.ToListAsync()).Title);
        Assert.Equal(1, Assert.Single(await context.ProjectRequests.ToListAsync()).Id);
    }

    [Fact]
    public async Task A_List_Context_whose_Site_Roles_are_all_fixed_is_injected_directly_and_disposed_with_its_scope()
    {
        var (gateway, list) = Projects.Fake();
        list.Row(4, ("Title", "A"), ("Budget", 1d), ("Cost", null), ("Deadline", DateTime.UtcNow), ("Approved", false));
        var collection = new ServiceCollection();
        collection.AddListContext<ProjectsContext>(
            Configuration(("Projects:SiteRoles:CustomerSite", Projects.CustomerSiteUrl)).GetSection("Projects"),
            options => options.UseGateway(gateway));
        await using var services = collection.BuildServiceProvider();

        ProjectsContext context;
        await using (var scope = services.CreateAsyncScope())
        {
            context = scope.ServiceProvider.GetRequiredService<ProjectsContext>();
            Assert.Same(context, scope.ServiceProvider.GetRequiredService<ProjectsContext>());
            Assert.Equal(4, Assert.Single(await context.ProjectRequests.ToListAsync()).Id);
        }

        await Assert.ThrowsAsync<ObjectDisposedException>(() => context.ProjectRequests.ToListAsync());
    }

    [Fact]
    public async Task An_injected_List_Context_gets_its_own_dependencies_from_its_scope()
    {
        var (gateway, _) = Projects.Fake();
        var collection = new ServiceCollection();
        collection.AddScoped<RequestInfo>();
        collection.AddListContext<RequestContext>(options => options
            .BindSiteRole("CustomerSite", new Uri(Projects.CustomerSiteUrl))
            .UseGateway(gateway));
        await using var services = collection.BuildServiceProvider(validateScopes: true);
        await using var scope = services.CreateAsyncScope();

        var context = scope.ServiceProvider.GetRequiredService<RequestContext>();

        Assert.Same(scope.ServiceProvider.GetRequiredService<RequestInfo>(), context.Request);
    }

    /// <summary>A console application has no scope, and in Development .NET gives nothing from the root that belongs to one.</summary>
    [Fact]
    public async Task The_factory_is_a_singleton_that_the_root_service_provider_gives_unless_it_is_registered_with_another_lifetime()
    {
        var (gateway, _) = Projects.Fake();
        var collection = new ServiceCollection();
        collection.AddListContext<ProjectsContext>(options => options.BindSiteRole("CustomerSite", new Uri(Projects.CustomerSiteUrl)).UseGateway(gateway));
        await using var services = collection.BuildServiceProvider(validateScopes: true);
        await using var scope = services.CreateAsyncScope();

        var factory = services.GetRequiredService<IListContextFactory<ProjectsContext>>();

        await using var context = factory.Create();
        Assert.Empty(await context.ProjectRequests.ToListAsync());
        Assert.Same(factory, scope.ServiceProvider.GetRequiredService<IListContextFactory<ProjectsContext>>());
    }

    [Fact]
    public async Task A_factory_registered_as_scoped_binds_Site_Roles_in_configuration_and_in_code_like_the_others()
    {
        var gateway = Portal.Fake(1);
        var collection = new ServiceCollection();
        collection.AddListContext<PortalContext>(
            ServiceLifetime.Scoped,
            Configuration(("Portal:SiteRoles:Hub", Portal.HubUrl)).GetSection("Portal"),
            options => options.BindSiteRole("CustomerSite", new Uri(Portal.CustomerSiteUrl(1))).UseGateway(gateway));
        await using var services = collection.BuildServiceProvider(validateScopes: true);
        await using var scope = services.CreateAsyncScope();
        await using var other = services.CreateAsyncScope();

        var factory = scope.ServiceProvider.GetRequiredService<IListContextFactory<PortalContext>>();

        await using var context = factory.Create();
        Assert.Equal("Contoso", Assert.Single(await context.Customers.ToListAsync()).Title);
        Assert.Equal(1, Assert.Single(await context.ProjectRequests.ToListAsync()).Id);
        Assert.NotSame(factory, other.ServiceProvider.GetRequiredService<IListContextFactory<PortalContext>>());
    }

    [Fact]
    public async Task A_factory_the_application_registers_in_place_of_the_librarys_also_creates_the_injected_List_Context()
    {
        var (gateway, _) = Projects.Fake();
        var factory = new OwnFactory(new ListContextOptions().BindSiteRole("CustomerSite", new Uri(Projects.CustomerSiteUrl)).UseGateway(gateway));
        var collection = new ServiceCollection();
        collection.AddListContext<ProjectsContext>();
        collection.AddSingleton<IListContextFactory<ProjectsContext>>(factory);
        await using var services = collection.BuildServiceProvider();
        await using var scope = services.CreateAsyncScope();

        var context = scope.ServiceProvider.GetRequiredService<ProjectsContext>();

        Assert.Same(factory.Created, context);
    }

    [Fact]
    public async Task Without_PnP_Core_registered_a_query_can_be_planned_but_running_it_fails_suggesting_AddPnPCore()
    {
        var collection = new ServiceCollection();
        collection.AddListContext<ProjectsContext>(options => options.BindSiteRole("CustomerSite", new Uri(Projects.CustomerSiteUrl)));
        await using var services = collection.BuildServiceProvider();
        await using var context = services.GetRequiredService<IListContextFactory<ProjectsContext>>().Create();

        Assert.Single((await context.ProjectRequests.ToQueryPlanAsync()).Steps);
        InvalidOperationException error = await Assert.ThrowsAsync<NotSetUpException>(() => context.ProjectRequests.ToListAsync());

        Assert.Contains("IPnPContextFactory", error.Message);
        Assert.Contains("AddPnPCore", error.Message);
    }

    /// <summary>Whether SharePoint takes the order, only the List's schema tells. That is an extra, which is not to cost an application's own tests the plan.</summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task Without_PnP_Core_or_a_way_to_sign_in_an_ordered_query_can_be_planned_too(bool hasPnPCore)
    {
        var collection = new ServiceCollection();
        collection.AddListContext<ProjectsContext>(options => options.BindSiteRole("CustomerSite", new Uri(Projects.CustomerSiteUrl)));
        if (hasPnPCore)
        {
            collection.AddLogging().AddPnPCore();
        }

        await using var services = collection.BuildServiceProvider();
        await using var context = services.GetRequiredService<IListContextFactory<ProjectsContext>>().Create();
        var query = context.ProjectRequests.Where(r => r.Title == "A").OrderBy(r => r.Budget);

        var plan = await query.ToQueryPlanAsync();

        Assert.Contains("""<OrderBy><FieldRef Name="Budget" /></OrderBy>""", Assert.Single(plan.Steps).Caml);
        Assert.DoesNotContain("Order: ", plan.ToString(), StringComparison.Ordinal);
        Assert.NotNull(await Record.ExceptionAsync(() => query.ToListAsync()));
    }

    /// <summary>A <see cref="SaveChangesException"/> would say that to save again may help. That goes for a Site that cannot be reached, and not for this.</summary>
    [Fact]
    public async Task Without_PnP_Core_registered_a_save_fails_suggesting_AddPnPCore()
    {
        var collection = new ServiceCollection();
        collection.AddListContext<ProjectsContext>(options => options.BindSiteRole("CustomerSite", new Uri(Projects.CustomerSiteUrl)));
        await using var services = collection.BuildServiceProvider();
        await using var context = services.GetRequiredService<IListContextFactory<ProjectsContext>>().Create();
        context.ProjectRequests.Add(new ProjectRequest { Title = "New roof" });

        InvalidOperationException error = await Assert.ThrowsAsync<NotSetUpException>(() => context.SaveChangesAsync());

        Assert.Contains("no IPnPContextFactory is registered", error.Message);
        Assert.Contains("AddPnPCore", error.Message);
    }

    [Fact]
    public async Task A_save_of_a_List_Context_that_AddListContext_has_not_made_fails_suggesting_it()
    {
        await using var context = new ProjectsContext(new ListContextOptions().BindSiteRole("CustomerSite", new Uri(Projects.CustomerSiteUrl)));
        context.ProjectRequests.Add(new ProjectRequest { Title = "New roof" });

        InvalidOperationException error = await Assert.ThrowsAsync<NotSetUpException>(() => context.SaveChangesAsync());

        Assert.StartsWith("No SharePoint gateway is configured", error.Message);
        Assert.Contains("AddListContext<ProjectsContext>", error.Message);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task Without_a_sign_in_registered_a_query_and_a_save_fail_suggesting_one(bool saves)
    {
        var collection = new ServiceCollection();
        collection.AddPnPCore();
        collection.AddListContext<ProjectsContext>(options => options.BindSiteRole("CustomerSite", new Uri(Projects.CustomerSiteUrl)));
        await using var services = collection.BuildServiceProvider();
        await using var context = services.GetRequiredService<IListContextFactory<ProjectsContext>>().Create();
        context.ProjectRequests.Add(new ProjectRequest { Title = "New roof" });

        InvalidOperationException error = await Assert.ThrowsAsync<NotSetUpException>(() => saves ? context.SaveChangesAsync() : context.ProjectRequests.ToListAsync());

        Assert.Contains(Projects.CustomerSiteUrl, error.Message);
        Assert.Contains("options.DefaultAuthenticationProvider", error.Message);
        Assert.IsType<ArgumentNullException>(error.InnerException);
    }

    private static ServiceProvider Services(FakeSharePointGateway gateway, params (string Key, string Value)[] settings)
    {
        var collection = new ServiceCollection();
        collection.AddListContext<PortalContext>(
            Configuration(settings).GetSection("SharePoint:Portal"),
            options => options.UseGateway(gateway));
        return collection.BuildServiceProvider();
    }

    private static IConfiguration Configuration(params (string Key, string Value)[] settings) =>
        new ConfigurationBuilder()
            .AddInMemoryCollection(settings.Select(s => new KeyValuePair<string, string?>(s.Key, s.Value)))
            .Build();

    /// <summary>An application's own factory, e.g. one that binds Site Roles by the request.</summary>
    private sealed class OwnFactory(ListContextOptions options) : IListContextFactory<ProjectsContext>
    {
        public ProjectsContext? Created { get; private set; }

        public ProjectsContext Create(Action<ListContextOptions>? bindSiteRoles = null) => Created = new ProjectsContext(options);
    }

    /// <summary>A service that lives as long as a request, as an application's List Context may take.</summary>
    private sealed class RequestInfo;

    private sealed class RequestContext(ListContextOptions options, RequestInfo request) : ListContext(options)
    {
        public RequestInfo Request { get; } = request;

        protected override void OnModelCreating(ListModelBuilder model) =>
            model.Entity<ProjectRequest>().ToList("Lists/ProjectRequests").InSiteRole("CustomerSite");
    }
}
