namespace SharePoint.Lists.Gateway;

/// <summary>
/// The connections to Sites that nobody uses at the moment, kept for whoever needs one next, as a database driver keeps its own. A List Context often lives
/// no longer than a web request, and so what it has loaded over a connection serves the next one too.
/// </summary>
/// <remarks>
/// <list type="bullet">
/// <item>One has a single user, from when it is taken until it is given back. The one given back last is taken first, so that no more of them are kept busy
/// than are needed at a time.</item>
/// <item>One is given out for <c>lifetime</c> from when it was opened, and not at all if its Site has been forgotten since: it knows the Site as it was.</item>
/// <item><c>most</c> are kept in all, whatever Sites they are to, since an application may go through thousands. The one given back first goes first.</item>
/// </list>
/// </remarks>
/// <typeparam name="T">A connection.</typeparam>
internal sealed class IdleConnections<T>(TimeSpan lifetime, int most, TimeProvider clock)
    where T : IDisposable
{
    private readonly object _sync = new();

    /// <summary>In the order they were given back.</summary>
    private readonly List<Opened<T>> _idle = [];

    /// <summary>When each Site was last forgotten.</summary>
    private readonly Dictionary<Uri, DateTimeOffset> _forgotten = [];

    /// <summary>Takes a connection to a Site that is idle, or opens one. It is the caller's until they give it back.</summary>
    public async Task<Opened<T>> TakeAsync(Uri site, Func<Task<T>> open)
    {
        lock (_sync)
        {
            DropOld();
            if (_idle.FindLastIndex(idle => idle.Site == site) is >= 0 and var last)
            {
                var taken = _idle[last];
                _idle.RemoveAt(last);
                return taken;
            }
        }

        return await OpenAsync(site, open).ConfigureAwait(false);
    }

    /// <summary>Opens a connection to a Site, whether one is idle or not. It is the caller's until they give it back.</summary>
    public async Task<Opened<T>> OpenAsync(Uri site, Func<Task<T>> open)
    {
        var now = clock.GetUtcNow();
        return new Opened<T>(site, await open().ConfigureAwait(false), now);
    }

    /// <summary>Gives a connection back for others to use, or has it disposed if none may. The caller must not use it any more.</summary>
    public void GiveBack(Opened<T> connection)
    {
        lock (_sync)
        {
            _idle.Add(connection);
            DropOld();
            if (_idle.Count > most)
            {
                Drop(_idle[0]);
            }
        }
    }

    /// <summary>Has nobody be given a connection to a Site that was opened before now, also one that somebody still uses.</summary>
    public void Forget(Uri site)
    {
        lock (_sync)
        {
            _forgotten[site] = clock.GetUtcNow();
            DropOld();
        }
    }

    private void DropOld()
    {
        var oldest = clock.GetUtcNow() - lifetime;
        foreach (var old in _idle.Where(idle => idle.OpenedAt <= oldest || (_forgotten.TryGetValue(idle.Site, out var at) && idle.OpenedAt <= at)).ToList())
        {
            Drop(old);
        }

        // Every connection from before then is too old by now.
        foreach (var (site, _) in _forgotten.Where(forgotten => forgotten.Value <= oldest).ToList())
        {
            _forgotten.Remove(site);
        }
    }

    private void Drop(Opened<T> connection)
    {
        _idle.Remove(connection);
        connection.Connection.Dispose();
    }
}

/// <summary>A connection to a Site.</summary>
/// <param name="Site">The Site.</param>
/// <param name="Connection">The connection.</param>
/// <param name="OpenedAt">When it was opened.</param>
internal sealed record Opened<T>(Uri Site, T Connection, DateTimeOffset OpenedAt);
