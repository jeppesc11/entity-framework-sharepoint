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
    /// </remarks>
    /// <param name="services">The services.</param>
    /// <param name="configure">Binds the fixed Site Roles in code, e.g. <c>options => options.BindSiteRole("Hub", hubUrl)</c>.</param>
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
    public static IServiceCollection AddListContext<TContext>(
        this IServiceCollection services,
        IConfiguration? configuration,
        Action<ListContextOptions>? configure = null)
        where TContext : ListContext
    {
        ArgumentNullException.ThrowIfNull(services);
        services.TryAddSingleton<PnPCoreMetadataScope>();

        // Among them the Throttle Gate: once SharePoint throttles one request, every PnP.Core request to that host waits it out.
        services.TryAddSingleton(_ => new ThrottleGate(TimeProvider.System));
        services.TryAddEnumerable(ServiceDescriptor.Singleton<IPostConfigureOptions<HttpClientFactoryOptions>, SharePointHandlers>());
        services.AddSingleton<IListContextFactory<TContext>>(
            provider => new ListContextFactory<TContext>(provider, configuration, configure));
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
