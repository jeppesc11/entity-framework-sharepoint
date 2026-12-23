using Microsoft.Extensions.Configuration;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Logging;
using PnP.Core.Services;
using SharePoint.Lists.Gateway;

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
            var metadataScope = scope.GetRequiredService<PnPCoreMetadataScope>();
            options.UseGateway(() => new PnPCoreSharePointGateway(() => PnPContextFactory(scope), metadataScope));
        }

        return ActivatorUtilities.CreateInstance<TContext>(scope, options);
    }

    /// <summary>Resolved only when a List Context first connects to a Site, so planning queries needs no PnP.Core.</summary>
    private static IPnPContextFactory PnPContextFactory(IServiceProvider scope) =>
        scope.GetService<IPnPContextFactory>()
        ?? throw new InvalidOperationException(
            $"List Context '{typeof(TContext).Name}' connects to SharePoint through PnP.Core, but no IPnPContextFactory is registered. " +
            "Register PnP.Core with services.AddPnPCore(...) and its authentication.");
}
