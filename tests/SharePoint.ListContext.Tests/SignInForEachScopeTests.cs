using Microsoft.Extensions.Configuration;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Logging;
using Microsoft.Extensions.Options;
using Microsoft.Extensions.Time.Testing;
using PnP.Core.Model.SharePoint;
using PnP.Core.Services;

namespace SharePoint.Lists.Tests;

/// <summary>
/// Whom each request is sent as when the application signs in every user with a provider of their own, which it registers for each scope, such as a web
/// request. PnP.Core is the real one, over a stubbed connection, which tells whom a request was sent as by its token.
/// </summary>
public sealed class SignInForEachScopeTests : IAsyncDisposable
{
    /// <summary>Who asks, as an application finds out from the web request that it answers.</summary>
    private readonly AsyncLocal<string> _user = new();

    private readonly List<HttpSharePoint> _opened = [];

    /// <summary>What the application registers for each scope, with the user's provider in it.</summary>
    public enum Registered
    {
        Options,
        PnPCoresFactory,
        OwnFactory,

        /// <summary>The factory itself is made anew each time, but with the provider of the scope.</summary>
        OwnFactoryMadeWithIt,
    }

    /// <summary>Each of them, in Development, where .NET refuses to take a service of a scope from the root, and elsewhere.</summary>
    public static TheoryData<Registered, bool> Everywhere()
    {
        var cases = new TheoryData<Registered, bool>();
        foreach (var registered in Enum.GetValues<Registered>())
        {
            cases.Add(registered, true);
            cases.Add(registered, false);
        }

        return cases;
    }

    public async ValueTask DisposeAsync()
    {
        foreach (var sharePoint in _opened)
        {
            await sharePoint.DisposeAsync();
        }
    }

    [Theory]
    [MemberData(nameof(Everywhere))]
    public async Task An_injected_List_Context_queries_and_saves_as_the_user_of_its_scope(Registered registered, bool isDevelopment)
    {
        var sharePoint = Application(registered, isDevelopment);

        await AssertEachIsSentAsItsOwnUserAsync(sharePoint, services => ReadAndSaveAsync(services.GetRequiredService<NotesContext>()));
    }

    [Theory]
    [MemberData(nameof(Everywhere))]
    public async Task A_factory_of_the_scope_creates_List_Contexts_that_query_and_save_as_its_user(Registered registered, bool isDevelopment)
    {
        foreach (var lifetime in new[] { ServiceLifetime.Scoped, ServiceLifetime.Transient })
        {
            var sharePoint = Application(registered, isDevelopment, lifetime);

            await AssertEachIsSentAsItsOwnUserAsync(sharePoint, async services =>
            {
                await using var context = services.GetRequiredService<IListContextFactory<NotesContext>>().Create();
                await ReadAndSaveAsync(context);
            });
        }
    }

    /// <summary>A Site is opened with two requests, and a List loaded with one more. What it goes by is the provider, not the scope.</summary>
    [Fact]
    public async Task What_is_kept_of_a_connection_is_used_again_by_whoever_signs_in_with_the_very_same_provider()
    {
        string[] opens = ["_api/Web", "_api/Site"], loads = ["_api/web/lists"], reads = ["_vti_bin/client.svc/ProcessQuery"];
        var kept = new Dictionary<string, SignedInAs>();
        var sharePoint = Application(services => services.AddScoped(_ => OptionsOf(kept[_user.Value!])));
        await SentByAsync("Ann"); // The first on the Site asks for the ids of its Lists too.

        Assert.Equal([.. opens, .. loads, .. reads], await SentByAsync("Bo"));
        Assert.Equal(reads, await SentByAsync("Ann"));
        Assert.Equal(reads, await SentByAsync("Bo"));

        // The same user, but another provider, which may sign them in in another way.
        kept.Clear();
        Assert.Equal([.. opens, .. loads, .. reads], await SentByAsync("Bo"));

        async Task<IEnumerable<string>> SentByAsync(string name)
        {
            kept.TryAdd(name, new SignedInAs(name));
            sharePoint.Sent.Clear();
            sharePoint.SentAs.Clear();
            await InScopeOfAsync(name, sharePoint, async services => await services.GetRequiredService<NotesContext>().Notes.ToListAsync());
            Assert.All(sharePoint.SentAs, sent => Assert.Equal(name, sent.User));
            return sharePoint.Sent.ToList();
        }
    }

    [Theory]
    [InlineData(Registered.Options)]
    [InlineData(Registered.PnPCoresFactory)]
    public async Task Requests_of_many_scopes_at_the_same_time_are_each_sent_as_their_own_user(Registered registered)
    {
        var sharePoint = Application(registered, isDevelopment: false);

        await Task.WhenAll(Enumerable.Range(0, 100).Select(number => Task.Run(() => InScopeOfAsync($"user{number % 20}.", sharePoint, async services =>
        {
            var context = services.GetRequiredService<NotesContext>();
            await context.Notes.Where(note => note.Title == _user.Value).ToListAsync();
            context.Notes.Add(new Note { Title = _user.Value });
            await context.SaveChangesAsync();
        }))));

        var theirs = sharePoint.SentAs.Where(sent => sent.Body.Contains("user", StringComparison.Ordinal)).ToList();
        Assert.Equal(200, theirs.Count);
        Assert.All(theirs, sent => Assert.Contains(sent.User!, sent.Body));
        Assert.Equal(100, sharePoint.Sent.Count(url => url == "_api/Web")); // Nobody had anybody else's connection.
    }

    /// <summary>PnP.Core reads the items by the columns that a List had when it was loaded, over whosever connection that was.</summary>
    [Fact]
    public async Task A_List_whose_schema_is_another_when_one_user_reads_it_again_is_loaded_again_for_the_others_too()
    {
        var clock = new FakeTimeProvider(DateTimeOffset.UtcNow);
        var (ann, bo) = (new SignedInAs("Ann"), new SignedInAs("Bo"));
        var sharePoint = Application(services => services
            .AddListContext<NotesContext>(options => options.BindSiteRole("CustomerSite", HttpSharePoint.Site).UseClock(clock))
            .AddScoped(_ => OptionsOf(_user.Value == "Ann" ? ann : bo)));
        await ReadAsync("Ann");
        await ReadAsync("Bo");

        ReusedConnectionTests.GiveNotes(sharePoint, new("Title", FieldType.Text) { Required = true }, new("Amount", FieldType.Number));
        clock.Advance(ListContextOptions.DefaultSchemaLifetime);
        await ReadAsync("Ann");
        sharePoint.Sent.Clear();
        await ReadAsync("Bo");

        Assert.Equal(["_api/web/lists", "_vti_bin/client.svc/ProcessQuery"], sharePoint.Sent);

        Task ReadAsync(string name) => InScopeOfAsync(name, sharePoint, async services => await services.GetRequiredService<NotesContext>().Notes.ToListAsync());
    }

    /// <summary>As one may do whose certificate has been renewed.</summary>
    [Fact]
    public async Task Once_the_application_signs_in_with_another_provider_the_next_List_Context_does_too()
    {
        var sharePoint = Application(_ => { });
        await ReadAsync();

        sharePoint.Services.GetRequiredService<IOptions<PnPContextFactoryOptions>>().Value.DefaultAuthenticationProvider = new SignedInAs("renewed");
        sharePoint.SentAs.Clear();
        await ReadAsync();

        Assert.NotEmpty(sharePoint.SentAs);
        Assert.All(sharePoint.SentAs, sent => Assert.Equal("renewed", sent.User));

        async Task ReadAsync()
        {
            await using var context = sharePoint.CreateListContext();
            await context.Notes.ToListAsync();
        }
    }

    /// <summary>A provider that is made for one web request may hold on to all that belongs to it, and nobody can ask for its connection again.</summary>
    [Fact]
    public async Task Nothing_is_kept_of_a_sign_in_once_the_application_has_let_go_of_it()
    {
        var providers = new List<WeakReference>();
        var sharePoint = Application(services => services.AddScoped(_ =>
        {
            var provider = new SignedInAs(_user.Value!);
            providers.Add(new WeakReference(provider));
            return OptionsOf(provider);
        }));
        foreach (var name in new[] { "Ann", "Bo", "Ann" })
        {
            await InScopeOfAsync(name, sharePoint, services => ReadAndSaveAsync(services.GetRequiredService<NotesContext>()));
        }

        for (var i = 0; i < 3; i++)
        {
            GC.Collect();
            GC.WaitForPendingFinalizers();
        }

        Assert.Equal([false, false, false], providers.Select(provider => provider.IsAlive));
    }

    /// <summary>A singleton is given what the root service provider has: one for everybody, made for whoever came first.</summary>
    [Theory]
    [MemberData(nameof(Everywhere))]
    public async Task A_factory_that_is_a_singleton_refuses_to_create_a_List_Context_and_says_what_to_do(Registered registered, bool isDevelopment)
    {
        var sharePoint = Application(registered, isDevelopment);

        await InScopeOfAsync("Ann", sharePoint, async services =>
        {
            var factory = services.GetRequiredService<IListContextFactory<NotesContext>>();

            var error = await Assert.ThrowsAsync<InvalidOperationException>(() => ReadAndSaveAsync(factory.Create()));

            AssertSaysWhatToDo(error, registered);
        });

        Assert.Empty(sharePoint.Sent);
    }

    /// <summary>In Development .NET refuses that itself. Elsewhere, a singleton of the application's gets it without a word.</summary>
    [Theory]
    [InlineData(Registered.Options)]
    [InlineData(Registered.PnPCoresFactory)]
    [InlineData(Registered.OwnFactory)]
    [InlineData(Registered.OwnFactoryMadeWithIt)]
    public void What_the_root_service_provider_gives_refuses_too_whatever_its_lifetime(Registered registered)
    {
        foreach (var lifetime in new[] { ServiceLifetime.Scoped, ServiceLifetime.Transient })
        {
            var sharePoint = Application(registered, isDevelopment: false, lifetime);
            var factory = sharePoint.Services.GetRequiredService<IListContextFactory<NotesContext>>();

            AssertSaysWhatToDo(Assert.Throws<InvalidOperationException>(() => factory.Create()), registered);
            AssertSaysWhatToDo(Assert.Throws<InvalidOperationException>(sharePoint.Services.GetRequiredService<NotesContext>), registered);
        }
    }

    /// <summary>As Autofac does (tried with version 10), which finds no wrong lifetimes either.</summary>
    [Fact]
    public void A_factory_that_is_a_singleton_refuses_also_where_the_container_gives_the_root_in_another_object_each_time()
    {
        var sharePoint = Application(services =>
        {
            services.AddScoped(_ => new SignedInAs(_user.Value!));
            services.AddScoped(OptionsOf);
            for (var i = 0; i < services.Count; i++)
            {
                if (services[i] is { IsKeyedService: false, ImplementationFactory: { } make } registration)
                {
                    services[i] = new ServiceDescriptor(registration.ServiceType, provider => make(new AnotherObject(provider)), registration.Lifetime);
                }
            }
        });

        var error = Assert.Throws<InvalidOperationException>(() => sharePoint.Services.GetRequiredService<IListContextFactory<NotesContext>>().Create());

        AssertSaysWhatToDo(error, Registered.Options);
    }

    /// <summary>As .NET does when it looks for what an <c>IPnPContextFactory</c> is made with.</summary>
    [Fact]
    public void A_registration_for_every_kind_of_options_counts_for_those_of_PnP_Core_too()
    {
        var sharePoint = Application(services => services.AddScoped(typeof(IOptions<>), typeof(OptionsManager<>)));

        var error = Assert.Throws<InvalidOperationException>(() => sharePoint.Services.GetRequiredService<IListContextFactory<NotesContext>>().Create());

        AssertSaysWhatToDo(error, Registered.Options);
    }

    /// <summary>The application asks for that one itself. List Contexts sign in with the one that has no key.</summary>
    [Fact]
    public async Task What_is_registered_under_a_key_does_not_count()
    {
        var sharePoint = Application(services => services
            .AddScoped(_ => new SignedInAs(_user.Value!))
            .AddKeyedScoped<IPnPContextFactory, UsersContextFactory>("users"));

        await using var context = sharePoint.Services.GetRequiredService<IListContextFactory<NotesContext>>().Create();
        await ReadAndSaveAsync(context);

        Assert.All(sharePoint.SentAs, sent => Assert.Equal("app", sent.User));
    }

    /// <summary>.NET says so when it is to make one.</summary>
    [Fact]
    public async Task A_factory_registered_around_itself_gives_the_error_that_NET_has_for_it()
    {
        var sharePoint = Application(services => services.AddTransient<IPnPContextFactory, FactoryAroundItself>());
        await using var context = sharePoint.CreateListContext();

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.Notes.ToListAsync());

        Assert.Contains("circular dependency", error.Message);
    }

    /// <summary>That each compiles is the test too: an overload can make a call to another ambiguous. The last ones have the order of Entity Framework's <c>AddDbContextFactory</c>.</summary>
    [Fact]
    public void The_factory_has_the_lifetime_that_it_is_registered_with_in_whatever_way_and_is_a_singleton_without()
    {
        var configuration = new ConfigurationBuilder().Build();
        static void Bind(ListContextOptions options) => options.BindSiteRole("CustomerSite", HttpSharePoint.Site);

        AssertLifetime(ServiceLifetime.Singleton, services => services.AddListContext<NotesContext>());
        AssertLifetime(ServiceLifetime.Singleton, services => services.AddListContext<NotesContext>(options => Bind(options)));
        AssertLifetime(ServiceLifetime.Singleton, services => services.AddListContext<NotesContext>(configure: null));
        AssertLifetime(ServiceLifetime.Singleton, services => services.AddListContext<NotesContext>(configuration));
        AssertLifetime(ServiceLifetime.Singleton, services => services.AddListContext<NotesContext>(configuration, options => Bind(options)));
        AssertLifetime(ServiceLifetime.Scoped, services => services.AddListContext<NotesContext>(ServiceLifetime.Scoped));
        AssertLifetime(ServiceLifetime.Scoped, services => services.AddListContext<NotesContext>(factoryLifetime: ServiceLifetime.Scoped));
        AssertLifetime(ServiceLifetime.Scoped, services => services.AddListContext<NotesContext>(ServiceLifetime.Scoped, configuration));
        AssertLifetime(ServiceLifetime.Scoped, services => services.AddListContext<NotesContext>(ServiceLifetime.Scoped, configuration, options => Bind(options)));
        AssertLifetime(ServiceLifetime.Scoped, services => services.AddListContext<NotesContext>(ServiceLifetime.Scoped, configure: options => Bind(options)));
        AssertLifetime(ServiceLifetime.Scoped, services => services.AddListContext<NotesContext>(options => Bind(options), ServiceLifetime.Scoped));
        AssertLifetime(ServiceLifetime.Scoped, services => services.AddListContext<NotesContext>(configure: options => Bind(options), factoryLifetime: ServiceLifetime.Scoped));
        AssertLifetime(ServiceLifetime.Scoped, services => services.AddListContext<NotesContext>(null, ServiceLifetime.Scoped));

        static void AssertLifetime(ServiceLifetime expected, Action<IServiceCollection> register)
        {
            var services = new ServiceCollection();
            register(services);
            Assert.Equal(expected, Assert.Single(services, service => service.ServiceType == typeof(IListContextFactory<NotesContext>)).Lifetime);
        }
    }

    private static void AssertSaysWhatToDo(InvalidOperationException error, Registered registered)
    {
        var ofScope = registered switch
        {
            Registered.Options => "IOptions<PnPContextFactoryOptions>",
            Registered.OwnFactoryMadeWithIt => "SignedInAs",
            _ => "IPnPContextFactory",
        };
        Assert.Contains($"'NotesContext' would sign in as whoever used the application first, whoever uses it now. {ofScope} is registered for each scope", error.Message);
        Assert.Contains("AddListContext<NotesContext>(factoryLifetime: ServiceLifetime.Scoped)", error.Message);
        Assert.Contains("AddListContext<NotesContext>(options => ..., ServiceLifetime.Scoped)", error.Message);
    }

    /// <summary>Two users, one of whom comes twice, each in scopes of their own.</summary>
    private async Task AssertEachIsSentAsItsOwnUserAsync(HttpSharePoint sharePoint, Func<IServiceProvider, Task> readAndSave)
    {
        foreach (var name in new[] { "Ann", "Bo", "Ann" })
        {
            sharePoint.SentAs.Clear();
            await InScopeOfAsync(name, sharePoint, readAndSave);
            Assert.NotEmpty(sharePoint.SentAs);
            Assert.All(sharePoint.SentAs, sent => Assert.Equal(name, sent.User));
        }
    }

    private HttpSharePoint Application(Registered registered, bool isDevelopment, ServiceLifetime factoryLifetime = ServiceLifetime.Singleton) =>
        Application(
            services =>
            {
                services.AddScoped(_ => new SignedInAs(_user.Value!));
                _ = registered switch
                {
                    Registered.Options => services.AddScoped(OptionsOf),
                    Registered.PnPCoresFactory => services.AddScoped<IPnPContextFactory>(scope => ActivatorUtilities.CreateInstance<PnPContextFactory>(scope, OptionsOf(scope))),
                    Registered.OwnFactory => services.AddScoped<IPnPContextFactory, UsersContextFactory>(),
                    _ => services.AddTransient<IPnPContextFactory, UsersContextFactory>(),
                };
            },
            isDevelopment,
            factoryLifetime);

    private HttpSharePoint Application(
        Action<IServiceCollection> register, bool isDevelopment = false, ServiceLifetime factoryLifetime = ServiceLifetime.Singleton)
    {
        var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts(
            services =>
            {
                services.AddListContext<NotesContext>(options => options.BindSiteRole("CustomerSite", HttpSharePoint.Site), factoryLifetime);
                register(services);
            },
            isDevelopment));
        _opened.Add(sharePoint);
        return sharePoint;
    }

    private static IOptions<PnPContextFactoryOptions> OptionsOf(IServiceProvider scope) => OptionsOf(scope.GetRequiredService<SignedInAs>());

    private static IOptions<PnPContextFactoryOptions> OptionsOf(SignedInAs user) =>
        Options.Create(new PnPContextFactoryOptions { DefaultAuthenticationProvider = user });

    private async Task InScopeOfAsync(string name, HttpSharePoint sharePoint, Func<IServiceProvider, Task> work)
    {
        _user.Value = name;
        await using var scope = sharePoint.Services.CreateAsyncScope();
        await work(scope.ServiceProvider);
    }

    private static async Task ReadAndSaveAsync(NotesContext context)
    {
        Assert.Equal("A", Assert.Single(await context.Notes.ToListAsync()).Title);
        context.Notes.Add(new Note { Title = "B" });
        await context.SaveChangesAsync();
    }

    private sealed class AnotherObject(IServiceProvider same) : IServiceProvider
    {
        public object? GetService(Type serviceType) => same.GetService(serviceType);
    }

    private sealed class FactoryAroundItself(
        IPnPContextFactory inner,
        ILogger<PnPContext> logger,
        SharePointRestClient sharePointRestClient,
        MicrosoftGraphClient microsoftGraphClient,
        IOptions<PnPContextFactoryOptions> contextOptions,
        IOptions<PnPGlobalSettingsOptions> globalOptions,
        EventHub eventHub)
        : PnPContextFactory(logger, sharePointRestClient, microsoftGraphClient, contextOptions, globalOptions, eventHub)
    {
        public IPnPContextFactory Inner { get; } = inner;
    }

    /// <summary>A factory of the application's own, which opens every context for one user.</summary>
    private sealed class UsersContextFactory(
        SignedInAs user,
        ILogger<PnPContext> logger,
        SharePointRestClient sharePointRestClient,
        MicrosoftGraphClient microsoftGraphClient,
        IOptions<PnPGlobalSettingsOptions> globalOptions,
        EventHub eventHub)
        : PnPContextFactory(logger, sharePointRestClient, microsoftGraphClient, OptionsOf(user), globalOptions, eventHub);
}
