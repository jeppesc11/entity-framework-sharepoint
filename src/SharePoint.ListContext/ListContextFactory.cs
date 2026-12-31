using Microsoft.Extensions.Configuration;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Logging;
using PnP.Core.Services;
using SharePoint.Lists.Gateway;
using SharePoint.Lists.Modeling;

namespace SharePoint.Lists;

/// <summary>The <see cref="IListContextFactory{TContext}"/> that <c>AddListContext</c> registers.</summary>
internal sealed class ListContextFactory<TContext>(
    IServiceProvider services,
    IConfiguration? configuration,
    Action<ListContextOptions>? configure) : IListContextFactory<TContext>
    where TContext : ListContext
{
    public TContext Create(Action<ListContextOptions>? bindSiteRoles = null) => Create(services, bindSiteRoles);

    /// <summary>Creates a List Context, resolving its own constructor dependencies from <paramref name="scope"/>.</summary>
    public TContext Create(IServiceProvider scope, Action<ListContextOptions>? bindSiteRoles)
    {
        // Fresh options per List Context, so each gets its own gateway and Site bindings.
        var options = new ListContextOptions();
        if (scope.GetService<ILoggerFactory>() is { } loggerFactory)
        {
            options.UseLoggerFactory(loggerFactory);
        }

        configure?.Invoke(options);
        if (configuration is not null)
        {
            options.BindSiteRoles(configuration);
        }

        bindSiteRoles?.Invoke(options);
        if (options.CreateGateway is null)
        {
            ThrowIfRootSignsIn(scope);
            var metadataScope = scope.GetRequiredService<PnPCoreMetadataScope>();
            options.UseGateway(() => new PnPCoreSharePointGateway(() => PnPContextFactory(scope), metadataScope));
        }

        return ActivatorUtilities.CreateInstance<TContext>(scope, options);
    }

    /// <summary>It is told at once, also to the first who comes, for whom all would go well.</summary>
    private static void ThrowIfRootSignsIn(IServiceProvider scope)
    {
        if (scope.GetRequiredService<SignInGuard>().TakenFromRoot(scope) is not { } service)
        {
            return;
        }

        var name = PropertyTypes.NameOf(typeof(TContext));
        throw new InvalidOperationException(
            $"List Context '{name}' would sign in as whoever used the application first, whoever uses it now. {PropertyTypes.NameOf(service)} is registered for each " +
            "scope, such as a web request, but the List Context is created from the root service provider, as by a factory that is a singleton. " +
            $"Register it with AddListContext<{name}>(factoryLifetime: ServiceLifetime.Scoped), or with AddListContext<{name}>(options => ..., ServiceLifetime.Scoped) if you " +
            "bind its Sites in code, and get it, or its factory, from the scope.");
    }

    /// <summary>
    /// Resolved only when a List Context first connects to a Site, so a query that takes no schema can be planned without PnP.Core. One that is ordered or
    /// filters on a text would use the schema to say what is wrong with the order or the choice asked for, and is planned without it all the same.
    /// </summary>
    private static IPnPContextFactory PnPContextFactory(IServiceProvider scope) =>
        scope.GetService<IPnPContextFactory>()
        ?? throw new NotSetUpException(
            $"List Context '{typeof(TContext).Name}' connects to SharePoint through PnP.Core, but no IPnPContextFactory is registered. " +
            "Register PnP.Core with services.AddPnPCore(...) and its authentication.");
}
