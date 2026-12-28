using System.Reflection;
using Microsoft.Extensions.Configuration;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Time.Testing;

namespace SharePoint.Lists.Tests;

/// <summary>
/// What a List Context sets itself in <c>OnConfiguring</c>, as a scaffolded one does with the Sites it was scaffolded from, and that
/// the application has the last word.
/// </summary>
public sealed class OnConfiguringTests
{
    private readonly FakeSharePointGateway _gateway = Portal.Fake(1, 2);

    [Fact]
    public async Task A_List_Context_that_binds_its_own_Sites_has_only_to_be_registered()
    {
        await using var services = new ServiceCollection().AddListContext<OwnSitesContext>(UseFake).BuildServiceProvider();
        await using var scope = services.CreateAsyncScope();

        var injected = scope.ServiceProvider.GetRequiredService<OwnSitesContext>();
        await using var created = services.GetRequiredService<IListContextFactory<OwnSitesContext>>().Create();

        Assert.Equal("Contoso", Assert.Single(await injected.Customers.ToListAsync()).Title);
        Assert.Equal(1, Assert.Single(await injected.ProjectRequests.ToListAsync()).Id);
        Assert.Equal(1, Assert.Single(await created.ProjectRequests.ToListAsync()).Id);
    }

    /// <summary>Were it the other way round, a List Context created for one customer would read another's Site, without a word.</summary>
    [Fact]
    public async Task A_Site_the_application_binds_wins_wherever_it_binds_it()
    {
        var second = new Uri(Portal.CustomerSiteUrl(2));
        var configuration = new ConfigurationBuilder().AddInMemoryCollection([new("SiteRoles:CustomerSite", second.AbsoluteUri)]).Build();

        await AssertReadsTheSecondAsync(services => services.AddListContext<OwnSitesContext>(configuration, UseFake));
        await AssertReadsTheSecondAsync(services => services.AddListContext<OwnSitesContext>(options => UseFake(options.BindSiteRole("CustomerSite", second))));
        await AssertReadsTheSecondAsync(services => services.AddListContext<OwnSitesContext>(UseFake), options => options.BindSiteRole("CustomerSite", second));

        async Task AssertReadsTheSecondAsync(Func<IServiceCollection, IServiceCollection> register, Action<ListContextOptions>? atCreation = null)
        {
            await using var services = register(new ServiceCollection()).BuildServiceProvider();
            await using var context = services.GetRequiredService<IListContextFactory<OwnSitesContext>>().Create(atCreation);

            Assert.Equal(2, Assert.Single(await context.ProjectRequests.ToListAsync()).Id);

            // The Site Role it does not bind stays as the List Context has it.
            Assert.Equal("Contoso", Assert.Single(await context.Customers.ToListAsync()).Title);
        }
    }

    [Fact]
    public async Task A_Site_that_it_binds_without_https_is_refused_naming_the_Site_Role()
    {
        await using var services = new ServiceCollection().AddListContext<HttpSiteContext>(UseFake).BuildServiceProvider();

        var error = Assert.Throws<ArgumentException>(() => services.GetRequiredService<IListContextFactory<HttpSiteContext>>().Create());

        Assert.Contains("'Hub'", error.Message);
        Assert.Contains("'http://contoso.sharepoint.com/sites/hub'", error.Message);
    }

    [Theory]
    [InlineData(null, 2)] // The List Context's own five minutes are over by then, though not the ten there are without them.
    [InlineData(60, 1)]
    public async Task How_long_it_keeps_List_schemas_holds_unless_the_application_says_otherwise(int? minutes, int reads)
    {
        var clock = new FakeTimeProvider(new DateTimeOffset(2026, 12, 23, 8, 0, 0, TimeSpan.Zero));
        await ReadAsync();
        clock.Advance(TimeSpan.FromMinutes(6));
        await ReadAsync();

        Assert.Equal(reads, _gateway.SchemaRequests.Count());

        async Task ReadAsync()
        {
            var options = new ListContextOptions().UseGateway(_gateway).UseClock(clock);
            await using var context = new OwnSitesContext(minutes is { } given ? options.KeepListSchemasFor(TimeSpan.FromMinutes(given)) : options);
            await context.ProjectRequests.ToListAsync();
        }
    }

    [Theory]
    [InlineData(null, false)]
    [InlineData(true, true)]
    public async Task Incremental_results_it_does_without_stay_away_unless_the_application_allows_them(bool? application, bool allowed)
    {
        var options = new ListContextOptions().UseGateway(_gateway);
        await using var context = new OwnSitesContext(application is { } allow ? options.AllowIncrementalResultsByDefault(allow) : options);

        Assert.Equal(allowed, context.AllowIncrementalResultsByDefault);
    }

    [Theory]
    [InlineData(null, 5)]
    [InlineData(100, 100)]
    public async Task How_many_requests_a_query_may_take_without_a_warning_holds_unless_the_application_says_otherwise(int? application, int most)
    {
        var options = new ListContextOptions().UseGateway(_gateway);
        await using var context = new OwnSitesContext(application is { } given ? options.WarnOfMoreRequestsThan(given) : options);

        Assert.Equal(most, context.MostRequests);
    }

    /// <summary>What <c>OnConfiguring</c> sets is taken over option by option, so a new one is easily forgotten.</summary>
    [Fact]
    public void These_are_all_the_options_there_are() =>
        Assert.Equal(
            ["AllowIncrementalResultsByDefault", "BindSiteRole", "KeepListSchemasFor", "WarnOfMoreRequestsThan"],
            typeof(ListContextOptions).GetMethods(BindingFlags.Public | BindingFlags.Instance | BindingFlags.DeclaredOnly).Select(m => m.Name).Order());

    private void UseFake(ListContextOptions options) => options.UseGateway(_gateway);

    /// <summary>The portal's Lists, on the hub and the first customer's Site, as scaffolding binds them.</summary>
    private sealed class OwnSitesContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Customer> Customers { get; set; } = null!;

        public ListSet<ProjectRequest> ProjectRequests { get; set; } = null!;

        protected override void OnConfiguring(ListContextOptions options)
        {
            options.BindSiteRole("Hub", new Uri(Portal.HubUrl));
            options.BindSiteRole("CustomerSite", new Uri(Portal.CustomerSiteUrl(1)));
            options.KeepListSchemasFor(TimeSpan.FromMinutes(5));
            options.AllowIncrementalResultsByDefault(false);
            options.WarnOfMoreRequestsThan(5);
        }

        protected override void OnModelCreating(ListModelBuilder model)
        {
            model.Entity<Customer>().ToList("Lists/Customers").InSiteRole("Hub");
            model.Entity<ProjectRequest>().ToList("Lists/ProjectRequests").InSiteRole("CustomerSite");
        }
    }

    /// <summary>One written by hand, with a letter missing in the address of the hub.</summary>
    private sealed class HttpSiteContext(ListContextOptions options) : ListContext(options)
    {
        protected override void OnConfiguring(ListContextOptions options) => options.BindSiteRole("Hub", new Uri("http://contoso.sharepoint.com/sites/hub"));

        protected override void OnModelCreating(ListModelBuilder model) => model.Entity<Customer>().ToList("Lists/Customers").InSiteRole("Hub");
    }
}
