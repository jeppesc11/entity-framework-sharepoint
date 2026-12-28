using System.Diagnostics;

namespace SharePoint.Lists.Tracing;

/// <summary>
/// How long the requests of a query or a save wait because SharePoint throttles the application. Requests to different Sites may wait at the same time, which counts once: so it is never more
/// than the query or the save takes.
/// </summary>
internal sealed class ThrottledTime
{
    private readonly object _sync = new();
    private readonly HashSet<object> _waiting = new(ReferenceEqualityComparer.Instance);
    private TimeSpan _before;
    private long _since;

    /// <summary>All of it until now.</summary>
    public TimeSpan Total
    {
        get
        {
            lock (_sync)
            {
                return _waiting.Count == 0 ? _before : _before + Stopwatch.GetElapsedTime(_since);
            }
        }
    }

    /// <summary>A request waits from now on, unless it did already.</summary>
    public void Begins(object request)
    {
        lock (_sync)
        {
            if (_waiting.Count == 0)
            {
                _since = Stopwatch.GetTimestamp();
            }

            _waiting.Add(request);
        }
    }

    /// <summary>A request waits no more, if it did.</summary>
    public void Ends(object request)
    {
        lock (_sync)
        {
            if (_waiting.Remove(request) && _waiting.Count == 0)
            {
                _before += Stopwatch.GetElapsedTime(_since);
            }
        }
    }
}
