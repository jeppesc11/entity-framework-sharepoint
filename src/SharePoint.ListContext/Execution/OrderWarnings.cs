using System.Collections.Concurrent;
using System.Runtime.CompilerServices;
using SharePoint.Lists.Gateway;

namespace SharePoint.Lists.Execution;

/// <summary>
/// The orders that the log has warned of, each once for a List and what it is ordered by, while the application runs. Else a page that is opened all day would
/// fill the log with one and the same thing. They are kept per <see cref="ISharePointGateway.MetadataScope"/>, as what is known of the Lists is, and take some hundred bytes each.
/// </summary>
internal sealed class OrderWarnings
{
    private static readonly ConditionalWeakTable<object, OrderWarnings> Kept = new();

    private readonly ConcurrentDictionary<(Uri Site, ListIdentity List, string By), bool> _given = new();

    /// <summary>Returns those shared by every List Context of the scope.</summary>
    public static OrderWarnings For(object metadataScope) => Kept.GetValue(metadataScope, _ => new OrderWarnings());

    /// <summary>Whether nobody has been warned of it yet. From then on somebody has.</summary>
    public bool IsFirst(Uri site, ListIdentity list, string by) => _given.TryAdd((site, list, by), true);
}
