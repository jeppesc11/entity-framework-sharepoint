namespace SharePoint.Lists.Gateway;

/// <summary>
/// The <see cref="ISharePointGateway.MetadataScope"/> of every PnP.Core gateway created from one service provider.
/// Registered as a singleton by <c>AddListContext</c>: PnP.Core registers <c>IPnPContextFactory</c> as transient, so the
/// factory cannot serve as the scope, or each List Context would get a cache of its own.
/// </summary>
/// <param name="clock">Tells how old the Site templates and the idle connections are, which are kept per scope as well.</param>
internal sealed class PnPCoreMetadataScope(TimeProvider clock)
{
    public TimeProvider Clock { get; } = clock;
}
