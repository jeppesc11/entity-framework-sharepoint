using Microsoft.Extensions.Configuration;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Hosting;
using Microsoft.Extensions.Logging;
using PnP.Core.Services;

namespace SharePoint.Lists.IntegrationTests;

/// <summary>How the tests are told apart in a filter.</summary>
internal static class TenantTests
{
    public const string Category = "Category";

    /// <summary>Needs Lists that no test makes, and that README.md tells of. All others can run on any tenant.</summary>
    public const string ExistingLists = "ExistingLists";
}

/// <summary>
/// A test that runs against a real tenant. Skipped unless <c>LISTCONTEXT_TENANT_TESTS=1</c>, so a plain
/// <c>dotnet test</c> never reaches SharePoint.
/// </summary>
public sealed class TenantFactAttribute : FactAttribute
{
    public const string Variable = "LISTCONTEXT_TENANT_TESTS";

    public TenantFactAttribute()
    {
        if (Environment.GetEnvironmentVariable(Variable) != "1")
        {
            Skip = $"Runs against a real tenant; set {Variable}=1 to run it.";
        }
    }
}

/// <summary>A theory that runs against a real tenant, skipped like <see cref="TenantFactAttribute"/>.</summary>
public sealed class TenantTheoryAttribute : TheoryAttribute
{
    public TenantTheoryAttribute()
    {
        if (Environment.GetEnvironmentVariable(TenantFactAttribute.Variable) != "1")
        {
            Skip = $"Runs against a real tenant; set {TenantFactAttribute.Variable}=1 to run it.";
        }
    }
}

/// <summary>
/// The services a test runs with: PnP.Core on the tenant of <see cref="TenantSettings"/>, and both benchmark List Contexts
/// registered as an application would. Query Plans are logged to the test output.
/// </summary>
public sealed class Tenant : IAsyncDisposable
{
    private readonly IHost _host;

    /// <param name="output">Where Query Plans are logged; <c>null</c> for none.</param>
    /// <param name="register">Registers further List Contexts, such as one bound to Sites provisioned for the run.</param>
    public Tenant(ITestOutputHelper? output, Action<IServiceCollection>? register = null)
    {
        var builder = Host.CreateApplicationBuilder(new HostApplicationBuilderSettings
        {
            EnvironmentName = Environments.Development, // So that a service with the wrong lifetime is found, as an application finds it.
            ContentRootPath = AppContext.BaseDirectory,
        });

        builder.AddTenant();

        var charlie = builder.Configuration.GetSection("ProjectCharlie");
        builder.Services.AddListContext<CharlieContext<Small>>(charlie);
        builder.Services.AddListContext<CharlieContext<Large>>(charlie);
        builder.Services.AddListContext<SpikeContext>(charlie);
        builder.Services.AddListContext<SpikeWideContext>(charlie);
        register?.Invoke(builder.Services);

        builder.Logging.ClearProviders();
        if (output is not null)
        {
            builder.Logging.AddProvider(new TestOutputLoggerProvider(output));
        }

        builder.Logging.SetMinimumLevel(LogLevel.Warning);
        builder.Logging.AddFilter("SharePoint.Lists", LogLevel.Debug);

        _host = builder.Build();
    }

    public CharlieContext<TSet> Charlie<TSet>() where TSet : IBenchmarkSet =>
        _host.Services.GetRequiredService<IListContextFactory<CharlieContext<TSet>>>().Create();

    public SpikeContext Spike() => _host.Services.GetRequiredService<IListContextFactory<SpikeContext>>().Create();

    public SpikeWideContext SpikeWide() => _host.Services.GetRequiredService<IListContextFactory<SpikeWideContext>>().Create();

    /// <summary>A List Context registered with <c>register</c>, its varying Site Roles bound by <paramref name="bindSiteRoles"/>.</summary>
    public TContext Context<TContext>(Action<ListContextOptions>? bindSiteRoles = null) where TContext : ListContext =>
        _host.Services.GetRequiredService<IListContextFactory<TContext>>().Create(bindSiteRoles);

    /// <summary>A PnP.Core context for <paramref name="site"/>, authenticated as the List Contexts are; the caller disposes it.</summary>
    public Task<PnPContext> PnPContextAsync(Uri site) => _host.Services.GetRequiredService<IPnPContextFactory>().CreateAsync(site);

    /// <summary>The same, signed in as somebody else.</summary>
    public Task<PnPContext> PnPContextAsync(Uri site, IAuthenticationProvider signIn) => _host.Services.GetRequiredService<IPnPContextFactory>().CreateAsync(site, signIn);

    /// <summary>The settings of <see cref="TenantSettings"/>.</summary>
    public IConfiguration Configuration => _host.Services.GetRequiredService<IConfiguration>();

    /// <summary>A scope of the services, as a web request gets: its List Contexts are scoped services.</summary>
    public AsyncServiceScope Scope() => _host.Services.CreateAsyncScope();

    public ValueTask DisposeAsync()
    {
        _host.Dispose();
        return ValueTask.CompletedTask;
    }
}

internal sealed class TestOutputLoggerProvider(ITestOutputHelper output) : ILoggerProvider
{
    public ILogger CreateLogger(string categoryName) => new Logger(output, categoryName);

    public void Dispose()
    {
    }

    private sealed class Logger(ITestOutputHelper output, string category) : ILogger
    {
        public IDisposable? BeginScope<TState>(TState state) where TState : notnull => null;

        public bool IsEnabled(LogLevel logLevel) => true;

        public void Log<TState>(LogLevel logLevel, EventId eventId, TState state, Exception? exception, Func<TState, Exception?, string> formatter)
        {
            try
            {
                output.WriteLine($"[{logLevel}] {category}: {formatter(state, exception)}{(exception is null ? "" : Environment.NewLine + exception)}");
            }
            catch (InvalidOperationException)
            {
                // The test has finished; its output is closed.
            }
        }
    }
}
