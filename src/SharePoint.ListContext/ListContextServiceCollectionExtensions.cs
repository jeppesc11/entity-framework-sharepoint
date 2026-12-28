using System.Diagnostics.CodeAnalysis;
using Microsoft.Extensions.Configuration;
using Microsoft.Extensions.DependencyInjection.Extensions;
using Microsoft.Extensions.Http;
using Microsoft.Extensions.Options;
using SharePoint.Lists;
using SharePoint.Lists.Gateway;

// In the DI namespace, like AddPnPCore, so the registration is found without an extra using.
namespace Microsoft.Extensions.DependencyInjection;

/// <summary>Registers List Contexts in dependency injection.</summary>
public static class ListContextServiceCollectionExtensions
{
    /// <summary>
    /// Registers a List Context. Inject <see cref="IListContextFactory{TContext}"/> to create one per unit of work,
    /// binding its varying Site Roles; a List Context whose Site Roles are all fixed can also be injected directly, scoped. Those that
    /// a List Context binds itself in its <c>OnConfiguring</c>, as a scaffolded one does, need no binding here. A
    /// factory of your own, registered after this call, creates that one too.
    /// The List Context connects to SharePoint through the <c>IPnPContextFactory</c> registered with <c>AddPnPCore</c>.
    /// </summary>
    /// <remarks>
    /// It takes .NET's resilience handlers off PnP.Core's HTTP client for SharePoint, <c>SharePointRestClient</c>, such as the one that the service defaults of .NET
    /// Aspire put on every client: PnP.Core has a time limit and further tries of its own. The application's other clients keep theirs.
    /// <para>
    /// While the library sends a request, a sign-in, an HTTP handler and a logger of the application's see the invariant culture as <c>CultureInfo.CurrentCulture</c>: under
    /// some cultures PnP.Core would send a batch to a wrong address. If one of them writes a number or a date for the user, give it the user's culture. What they start, such
    /// as a log that writes in the background, goes on in the invariant culture for as long as it runs. <c>CurrentUICulture</c>, the language of texts, stays the caller's, and the rest of the
    /// application's code keeps its culture.
    /// </para>
    /// </remarks>
    /// <param name="services">The services.</param>
    /// <param name="configure">Binds the fixed Site Roles in code, e.g. <c>options => options.BindSiteRole("Hub", hubUrl)</c>.</param>
    [RequiresUnreferencedCode(TrimmingWarnings.Trimmed, Url = TrimmingWarnings.Guide)]
    [RequiresDynamicCode(TrimmingWarnings.NativeAot, Url = TrimmingWarnings.Guide)]
    public static IServiceCollection AddListContext<TContext>(
        this IServiceCollection services,
        Action<ListContextOptions>? configure = null)
        where TContext : ListContext =>
        services.AddListContext<TContext>(configuration: null, configure);

    /// <summary>
    /// Registers a List Context whose fixed Site Roles are bound in configuration, so the same code runs against
    /// dev, test and production tenants. The section lists them under <c>SiteRoles</c>:
    /// <code>
    /// "Portal": { "SiteRoles": { "Hub": "https://contoso.sharepoint.com/sites/hub" } }
    /// </code>
    /// </summary>
    /// <inheritdoc cref="AddListContext{TContext}(IServiceCollection, Action{ListContextOptions})" path="/remarks" />
    /// <param name="services">The services.</param>
    /// <param name="configuration">The List Context's configuration section, e.g. <c>configuration.GetSection("Portal")</c>.</param>
    /// <param name="configure">Further configuration in code, applied before the configuration section.</param>
    [RequiresUnreferencedCode(TrimmingWarnings.Trimmed, Url = TrimmingWarnings.Guide)]
    [RequiresDynamicCode(TrimmingWarnings.NativeAot, Url = TrimmingWarnings.Guide)]
    public static IServiceCollection AddListContext<TContext>(
        this IServiceCollection services,
        IConfiguration? configuration,
        Action<ListContextOptions>? configure = null)
        where TContext : ListContext =>
        services.AddListContext<TContext>(ServiceLifetime.Singleton, configuration, configure);

    /// <summary>
    /// Registers a List Context whose fixed Site Roles are bound in code, and sets the lifetime of its <see cref="IListContextFactory{TContext}"/>, in the order that Entity
    /// Framework's <c>AddDbContextFactory</c> has.
    /// </summary>
    /// <inheritdoc cref="AddListContext{TContext}(IServiceCollection, ServiceLifetime, IConfiguration, Action{ListContextOptions})" path="/remarks" />
    /// <param name="services">The services.</param>
    /// <param name="configure">Binds the fixed Site Roles, e.g. <c>options => options.BindSiteRole("Hub", hubUrl)</c>.</param>
    /// <param name="factoryLifetime">The lifetime of the factory. The List Contexts that it creates sign in as the scope that it was got from.</param>
    [RequiresUnreferencedCode(TrimmingWarnings.Trimmed, Url = TrimmingWarnings.Guide)]
    [RequiresDynamicCode(TrimmingWarnings.NativeAot, Url = TrimmingWarnings.Guide)]
    public static IServiceCollection AddListContext<TContext>(
        this IServiceCollection services,
        Action<ListContextOptions>? configure,
        ServiceLifetime factoryLifetime)
        where TContext : ListContext =>
        services.AddListContext<TContext>(factoryLifetime, configuration: null, configure);

    /// <summary>
    /// Registers a List Context, and sets the lifetime of its <see cref="IListContextFactory{TContext}"/>, as Entity Framework's <c>AddDbContextFactory</c> does. With
    /// an overload that does not take a lifetime it is a singleton, which can be had anywhere, also from the root service provider of a console application.
    /// </summary>
    /// <remarks>
    /// Make it <see cref="ServiceLifetime.Scoped"/> if your application registers how it signs in for each scope, such as a web request: an
    /// <c>IPnPContextFactory</c>, the <c>IOptions&lt;PnPContextFactoryOptions&gt;</c> of PnP.Core's own, or something that either is made with. A singleton would sign in
    /// every user as the first one, so it refuses to create a List Context then. It goes by how they are registered, which does not show what a delegate asks for. A
    /// List Context that is injected itself is always scoped, and signs in as its scope does.
    /// <para>
    /// It takes .NET's resilience handlers off PnP.Core's HTTP client for SharePoint, and what the application has run while a request is sent sees the invariant culture, both as
    /// with <see cref="AddListContext{TContext}(IServiceCollection, Action{ListContextOptions})"/>.
    /// </para>
    /// </remarks>
    /// <param name="services">The services.</param>
    /// <param name="factoryLifetime">The lifetime of the factory. The List Contexts that it creates sign in as the scope that it was got from.</param>
    /// <param name="configuration">The List Context's configuration section, if it has one, e.g. <c>configuration.GetSection("Portal")</c>.</param>
    /// <param name="configure">Binds the fixed Site Roles in code. It is applied before the configuration section.</param>
    [RequiresUnreferencedCode(TrimmingWarnings.Trimmed, Url = TrimmingWarnings.Guide)]
    [RequiresDynamicCode(TrimmingWarnings.NativeAot, Url = TrimmingWarnings.Guide)]
    public static IServiceCollection AddListContext<TContext>(
        this IServiceCollection services,
        ServiceLifetime factoryLifetime,
        IConfiguration? configuration = null,
        Action<ListContextOptions>? configure = null)
        where TContext : ListContext
    {
        ArgumentNullException.ThrowIfNull(services);
        services.TryAddSingleton(root => new PnPCoreMetadataScope(TimeProvider.System, TimeLimit.Of(root)));
        services.TryAddSingleton(root => new SignInGuard(root, services));

        // Among them the Throttle Gate: once SharePoint throttles one request, every PnP.Core request to that host waits it out.
        services.TryAddSingleton(_ => new ThrottleGate(TimeProvider.System));
        services.TryAddEnumerable(ServiceDescriptor.Singleton<IPostConfigureOptions<HttpClientFactoryOptions>, SharePointHandlers>());

        // A singleton gets the root, and the guard has to know it again: see SignInGuard.Root.
        services.Add(new ServiceDescriptor(
            typeof(IListContextFactory<TContext>),
            provider => new ListContextFactory<TContext>(
                factoryLifetime == ServiceLifetime.Singleton ? provider.GetRequiredService<SignInGuard>().Root : provider, configuration, configure),
            factoryLifetime));
        services.AddScoped(provider => provider.GetRequiredService<IListContextFactory<TContext>>() switch
        {
            // Within the scope, so the List Context's own dependencies are the scope's.
            ListContextFactory<TContext> factory => factory.Create(provider, bindSiteRoles: null),

            // One the application registered in its place, or around it: only the interface is known of it.
            var factory => factory.Create(),
        });
        return services;
    }
}
