using System.Runtime.CompilerServices;
using SharePoint.Lists.Gateway;

namespace SharePoint.Lists.Execution;

/// <summary>
/// The orders that the log has warned of, each once for a List and what it is ordered by. Else a page that is opened all day would
/// fill the log with one and the same thing. They are kept per <see cref="ISharePointGateway.MetadataScope"/>, as what is known of the Lists is. An application may go through thousands of
/// Sites (ADR 0011), so only the last ones are remembered: a warning that comes once more does no harm.
/// </summary>
internal sealed class OrderWarnings
{
    private const int Remembered = 1_000;

    private static readonly ConditionalWeakTable<object, OrderWarnings> Kept = new();

    private readonly object _sync = new();
    private readonly HashSet<(Uri Site, ListIdentity List, string By)> _given = [];
    private readonly Queue<(Uri Site, ListIdentity List, string By)> _inOrder = new();

    /// <summary>Returns those shared by every List Context of the scope.</summary>
    public static OrderWarnings For(object metadataScope) => Kept.GetValue(metadataScope, _ => new OrderWarnings());

    /// <summary>Whether nobody is known to have been warned of it. From then on somebody has.</summary>
    public bool IsFirst(Uri site, ListIdentity list, string by)
    {
        lock (_sync)
        {
            if (!_given.Add((site, list, by)))
            {
                return false;
            }

            _inOrder.Enqueue((site, list, by));
            if (_inOrder.Count > Remembered)
            {
                _given.Remove(_inOrder.Dequeue());
            }

            return true;
        }
    }
}
