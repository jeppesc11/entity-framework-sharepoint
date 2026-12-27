using System.Runtime.CompilerServices;
using PnP.Core.Services;

namespace SharePoint.Lists.Gateway;

/// <summary>
/// Opens a <see cref="PnPContext"/> on a Site by cloning a template of it, kept per service provider, so only the first
/// List Context on a Site pays the two requests (<c>_api/Web</c>, <c>_api/Site</c>) that PnP.Core sends to open one.
/// </summary>
/// <remarks>
/// <para>
/// PnP.Core's <see cref="PnPContext.CloneAsync()"/> of a context to its own Site copies the Web's and Site's ids, URL
/// and regional settings into a new context in memory, sending no request. Every clone is a context of its own, with its
/// own batches and models, disposed with its List Context as before. The template is never used for a request, and is
/// cloned by one thread at a time (PnP.Core's <see cref="PnPContext.Site"/> getter writes to the context).
/// </para>
/// <para>
/// Templates are kept per <see cref="PnPCoreMetadataScope"/>, the singleton of one service provider. A clone
/// authenticates with its template's provider, which is the one <c>CreateAsync(site)</c> would use: PnP.Core's
/// <see cref="PnPContextFactory"/> opens every context with the default provider of its
/// <c>IOptions&lt;PnPContextFactoryOptions&gt;</c>, a singleton of the same service provider. Any other factory,
/// including a subclass, may authenticate or open contexts its own way, so it opens every context itself, as before.
/// Tokens are not held by a context: every request asks the provider, which caches and refreshes them, so a clone's
/// tokens are as fresh as a new context's.
/// </para>
/// <para>
/// A clone also sends its requests through the template's HTTP clients, from the <see cref="IHttpClientFactory"/>. A
/// template is kept for <see cref="Lifetime"/>, the default lifetime of that factory's handlers, so a clone's handler is
/// at most about twice that old when the clone is made, where a new context's is at most that old. A clone is handed on
/// for as long again (<see cref="IdleConnections{T}"/>). The values a
/// template copies (Web and Site ids, the Site's URL casing, regional settings) change only when the Site is recreated,
/// which also invalidates the list ids in the metadata cache; PnP.Core reads regional settings only to write items. A
/// replaced template is left to the garbage collector: <see cref="PnPContext.Dispose()"/> frees nothing.
/// </para>
/// </remarks>
internal static class PnPContextTemplates
{
    public static readonly TimeSpan Lifetime = TimeSpan.FromMinutes(2);

    private static readonly ConditionalWeakTable<PnPCoreMetadataScope, SiteTemplates<PnPContext>> Templates = new();

    /// <summary>Opens a context on <paramref name="site"/> as <c>factory.CreateAsync(site)</c> would.</summary>
    /// <param name="factory">The factory of the service provider <paramref name="scope"/> belongs to.</param>
    /// <param name="site">The Site.</param>
    /// <param name="scope">The singleton of that service provider: templates are never shared between providers.</param>
    /// <remarks>
    /// It takes no token: PnP.Core keeps the token given to <c>CreateAsync</c> for every later request on the context
    /// (and a template's for its clones'), so one cancelled query would fail every later query on the Site.
    /// </remarks>
    public static Task<PnPContext> CreateAsync(IPnPContextFactory factory, Uri site, PnPCoreMetadataScope scope)
    {
        if (!ClonesFromTemplates(factory))
        {
            return factory.CreateAsync(site);
        }

        return Templates.GetValue(scope, _ => new SiteTemplates<PnPContext>(Lifetime, TimeProvider.System))
            .CopyAsync(site, () => factory.CreateAsync(site), template => template.CloneAsync(), CancellationToken.None);
    }

    /// <summary>
    /// Whether contexts of <paramref name="factory"/> are cloned from templates: only PnP.Core's own factory, whose
    /// <c>CreateAsync(site)</c> is known to authenticate every context alike.
    /// </summary>
    internal static bool ClonesFromTemplates(IPnPContextFactory factory) => factory.GetType() == typeof(PnPContextFactory);
}
