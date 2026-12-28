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
/// Templates are kept per <see cref="PnPCoreMetadataScope"/>, the singleton of one service provider, and there per authentication provider: a
/// clone goes on signing in with that of its template, and an application may have one for each user. When it lets go of a provider, the
/// templates of that go too. Which provider <c>CreateAsync(site)</c> would use is known of PnP.Core's own <see cref="PnPContextFactory"/> only
/// (<see cref="ProviderOf"/>). Any other factory, including a subclass, may authenticate or open contexts its own way, so it opens every
/// context itself. Tokens are not held by a context: every request asks the provider, which caches and refreshes them, so a clone's
/// tokens are as fresh as a new context's.
/// </para>
/// <para>
/// A clone also sends its requests through the template's HTTP clients, from the <see cref="IHttpClientFactory"/>. A
/// template is kept for <see cref="Lifetime"/>, the default lifetime of that factory's handlers, so a clone's handler is
/// at most about twice that old when the clone is made, where a new context's is at most that old. A clone is handed on
/// for as long again (<see cref="IdleConnections{T}"/>). A
/// template that is replaced or dropped is left to the garbage collector: <see cref="PnPContext.Dispose()"/> frees nothing.
/// </para>
/// <para>
/// What a template copies (Web and Site ids, the Site's URL casing, regional settings) changes only when the Site is set up again, and PnP.Core asks for items by those ids. Nothing says so
/// but the Lists, which have other ids then too, so a List that has another id has its Site forgotten (<see cref="Forget"/>).
/// </para>
/// </remarks>
internal static class PnPContextTemplates
{
    public static readonly TimeSpan Lifetime = TimeSpan.FromMinutes(2);

    private static readonly ConditionalWeakTable<PnPCoreMetadataScope, SiteTemplates<PnPContext>> Templates = new();

    /// <summary>
    /// The authentication provider that every context <c>factory.CreateAsync(site)</c> opens signs in with, or <c>null</c> if that is not known: a factory of the
    /// application's may open each for one user.
    /// </summary>
    public static IAuthenticationProvider? ProviderOf(IPnPContextFactory factory) =>
        factory.GetType() == typeof(PnPContextFactory) ? OptionsOf((PnPContextFactory)factory)?.DefaultAuthenticationProvider : null;

    /// <summary>
    /// What PnP.Core's factory was made with, which PnP.Core shows to the classes that derive from it. A context tells its provider to everybody, but only once it
    /// is open.
    /// </summary>
    [UnsafeAccessor(UnsafeAccessorKind.Method, Name = "get_ContextOptions")]
    private static extern PnPContextFactoryOptions? OptionsOf(PnPContextFactory factory);

    /// <summary>Has the next context on a Site opened anew, whoever asks for it.</summary>
    public static void Forget(Uri site, PnPCoreMetadataScope scope)
    {
        if (Templates.TryGetValue(scope, out var templates))
        {
            templates.Forget(site);
        }
    }

    /// <summary>Opens a context on <paramref name="site"/> as <c>factory.CreateAsync(site)</c> would.</summary>
    /// <param name="factory">The factory of the service provider <paramref name="scope"/> belongs to.</param>
    /// <param name="provider">Its <see cref="ProviderOf"/>.</param>
    /// <param name="site">The Site.</param>
    /// <param name="scope">The singleton of that service provider: templates are never shared between providers.</param>
    /// <param name="nobodyWaits">Cancelled once nobody wants the context any more. One that SharePoint is asked for by then is opened all the same, for whoever comes next.</param>
    /// <remarks>
    /// PnP.Core does not get the token: it keeps the one given to <c>CreateAsync</c> for every later request on the context
    /// (and a template's for its clones'), so one cancelled query would fail every later query on the Site.
    /// </remarks>
    public static Task<PnPContext> CreateAsync(
        IPnPContextFactory factory, IAuthenticationProvider? provider, Uri site, PnPCoreMetadataScope scope, CancellationToken nobodyWaits)
    {
        return provider is null
            ? OpenAsync(() => OpenAsItSignsInAsync(factory, site), nobodyWaits)
            : Templates.GetValue(scope, _ => new SiteTemplates<PnPContext>(Lifetime, scope.LongestWait, scope.Clock))
                .CopyAsync(site, provider, gone => OpenAsync(() => factory.CreateAsync(site, provider), gone), template => template.CloneAsync(), nobodyWaits);

        static async Task<PnPContext> OpenAsync(Func<Task<PnPContext>> open, CancellationToken nobodyWaits)
        {
            nobodyWaits.ThrowIfCancellationRequested();

            // Without the token, or the second of its two requests would not be sent once nobody waits for the first.
            using var own = OwnRequestScope.Begin(CancellationToken.None);
            return await own.UnlessGivenUpAsync(open(), nobodyWaits).ConfigureAwait(false);
        }
    }

    private static async Task<PnPContext> OpenAsItSignsInAsync(IPnPContextFactory factory, Uri site)
    {
        try
        {
            return await factory.CreateAsync(site).ConfigureAwait(false);
        }
        catch (ArgumentNullException missing) when (missing.ParamName == "authenticationProvider")
        {
            // PnP.Core's error, which it makes for a parameter that nobody has given it: the setting is missing.
            throw new NotSetUpException(
                $"Nobody can sign in to Site {site}, since PnP.Core has no authentication provider. Give it one, for example with options.DefaultAuthenticationProvider in AddPnPCore.", missing);
        }
    }
}
