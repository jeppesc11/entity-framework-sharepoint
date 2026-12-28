using System.Collections.Concurrent;

namespace SharePoint.Lists.Gateway;

/// <summary>
/// The <see cref="ISharePointGateway.MetadataScope"/> of every PnP.Core gateway created from one service provider.
/// Registered as a singleton by <c>AddListContext</c>: PnP.Core registers <c>IPnPContextFactory</c> as transient, so the
/// factory cannot serve as the scope, or each List Context would get a cache of its own.
/// </summary>
/// <param name="clock">Tells how old the Site templates and the idle connections are, which are kept per scope as well.</param>
/// <param name="limit">The time limit for PnP.Core's requests; its usual one if there is none.</param>
internal sealed class PnPCoreMetadataScope(TimeProvider clock, TimeLimit? limit = null)
{
    public TimeProvider Clock { get; } = clock;

    /// <summary>
    /// How many times each Site was forgotten, since it may have been set up again. A List Context may stay open for hours, so this is never dropped: it takes some hundred bytes for a Site of
    /// which a List was made again.
    /// </summary>
    private readonly ConcurrentDictionary<Uri, int> _timesForgotten = new();

    /// <summary>Tells apart what was opened to a Site before it was forgotten and what was opened after that.</summary>
    public int TimesForgotten(Uri site) => _timesForgotten.GetValueOrDefault(site);

    /// <summary>Has nobody use a connection to a Site that was opened before now.</summary>
    public void Forget(Uri site) => _timesForgotten.AddOrUpdate(site, 1, (_, times) => times + 1);

    /// <summary>How long a List Context waits for what another asks of SharePoint.</summary>
    public TimeSpan LongestWait { get; } = (limit ?? new TimeLimit(TimeLimit.Usual)).ForAnothers;
}
