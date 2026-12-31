using System.Runtime.CompilerServices;
using Microsoft.Extensions.Logging;
using SharePoint.Lists.Gateway;

namespace SharePoint.Lists.Execution;

/// <summary>
/// What the log has warned of, each once for a List and the properties that it is about. Else a page that is opened all day would
/// fill the log with one and the same thing. They are kept per <see cref="ISharePointGateway.MetadataScope"/>, as what is known of the Lists is. An application may go through thousands of
/// Sites (ADR 0011), so only the last ones are remembered: a warning that comes once more does no harm.
/// </summary>
internal sealed class GivenWarnings
{
    private const int Remembered = 1_000;

    private static readonly ConditionalWeakTable<object, GivenWarnings> Kept = new();

    private readonly object _sync = new();
    private readonly HashSet<(EventId Warning, Uri Site, ListIdentity List, string Properties)> _given = [];
    private readonly Queue<(EventId Warning, Uri Site, ListIdentity List, string Properties)> _inOrder = new();

    /// <summary>Returns those shared by every List Context of the scope.</summary>
    public static GivenWarnings For(object metadataScope) => Kept.GetValue(metadataScope, _ => new GivenWarnings());

    /// <summary>Whether nobody is known to have been warned of it. From then on somebody has.</summary>
    public bool IsFirst(EventId warning, Uri site, ListIdentity list, string properties)
    {
        lock (_sync)
        {
            if (!_given.Add((warning, site, list, properties)))
            {
                return false;
            }

            _inOrder.Enqueue((warning, site, list, properties));
            if (_inOrder.Count > Remembered)
            {
                _given.Remove(_inOrder.Dequeue());
            }

            return true;
        }
    }
}
