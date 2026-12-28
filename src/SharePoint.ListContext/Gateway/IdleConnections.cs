using System.Runtime.CompilerServices;
using PnP.Core.Services;

namespace SharePoint.Lists.Gateway;

/// <summary>
/// The connections to Sites that nobody uses at the moment, kept for whoever needs one next, as a database driver keeps its own. A List Context often lives
/// no longer than a web request, and so what it has loaded over a connection serves the next one too.
/// </summary>
/// <remarks>
/// <list type="bullet">
/// <item>One is used by a single caller, from when it is taken until it is given back. The one given back last is taken first, so that no more of them are kept
/// busy than are needed at a time.</item>
/// <item>One is given only to a caller with the very same authentication provider, since it goes on signing in with the one that opened it. If that is not known,
/// it is given to nobody.</item>
/// <item>One is kept no longer than the application holds on to its provider. If that was made for a single web request, nobody can ask for it afterwards.</item>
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
    private readonly List<WeakReference<Opened<T>>> _idle = [];

    /// <summary>
    /// What keeps each of them: its provider, for as long as the application holds on to that. A connection holds on to its provider, so if it were kept here, one that
    /// was made for a single web request would stay as well, with all that it knows of the request.
    /// </summary>
    private readonly ConditionalWeakTable<IAuthenticationProvider, List<Opened<T>>> _keptBy = new();

    /// <summary>Until when what was opened to each Site is forgotten.</summary>
    private readonly Dictionary<Uri, DateTimeOffset> _forgotten = [];

    /// <summary>Takes a connection to a Site that is idle, or opens one. It is the caller's until they give it back.</summary>
    /// <param name="site">The Site.</param>
    /// <param name="provider">Who signs in for the caller, or <c>null</c> if that is not known.</param>
    /// <param name="open">Opens one that this provider signs in.</param>
    public async Task<Opened<T>> TakeAsync(Uri site, IAuthenticationProvider? provider, Func<Task<T>> open)
    {
        lock (_sync)
        {
            DropOld();
            if (Idle().FindLast(idle => idle.Site == site && ReferenceEquals(idle.Provider, provider)) is { } last)
            {
                Remove(last);
                return last;
            }
        }

        return await OpenAsync(site, provider, open).ConfigureAwait(false);
    }

    /// <summary>Opens a connection to a Site, whether one is idle or not. It is the caller's until they give it back.</summary>
    public async Task<Opened<T>> OpenAsync(Uri site, IAuthenticationProvider? provider, Func<Task<T>> open)
    {
        var now = clock.GetUtcNow();
        return new Opened<T>(site, provider, await open().ConfigureAwait(false), now);
    }

    /// <summary>Gives a connection back for others to use, or has it disposed if none may. The caller must not use it any more.</summary>
    public void GiveBack(Opened<T> connection)
    {
        if (connection.Provider is not { } provider)
        {
            connection.Connection.Dispose();
            return;
        }

        lock (_sync)
        {
            _keptBy.GetOrCreateValue(provider).Add(connection);
            _idle.Add(new WeakReference<Opened<T>>(connection));
            DropOld();
            var idle = Idle();
            if (idle.Count > most)
            {
                Drop(idle[0]);
            }
        }
    }

    /// <summary>Has nobody be given a connection to a Site that was opened before then, or at that very moment, also one that somebody still uses.</summary>
    public void Forget(Uri site, DateTimeOffset then)
    {
        lock (_sync)
        {
            _forgotten[site] = _forgotten.TryGetValue(site, out var before) && before > then ? before : then;
            DropOld();
        }
    }

    /// <summary>Those that have not been collected with their providers.</summary>
    private List<Opened<T>> Idle() => _idle.Select(idle => idle.TryGetTarget(out var left) ? left : null).OfType<Opened<T>>().ToList();

    private void DropOld()
    {
        _idle.RemoveAll(idle => !idle.TryGetTarget(out _));
        var oldest = clock.GetUtcNow() - lifetime;
        foreach (var old in Idle().Where(idle => idle.OpenedAt <= oldest || (_forgotten.TryGetValue(idle.Site, out var at) && idle.OpenedAt <= at)))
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
        Remove(connection);
        connection.Connection.Dispose();
    }

    private void Remove(Opened<T> connection)
    {
        _idle.RemoveAll(idle => idle.TryGetTarget(out var left) && ReferenceEquals(left, connection));
        if (connection.Provider is { } provider && _keptBy.TryGetValue(provider, out var kept))
        {
            kept.Remove(connection);
        }
    }
}

/// <summary>A connection to a Site.</summary>
/// <param name="Site">The Site.</param>
/// <param name="Provider">Who signs in over it, for as long as it lasts, or <c>null</c> if that is not known.</param>
/// <param name="Connection">The connection.</param>
/// <param name="OpenedAt">When it was opened.</param>
internal sealed record Opened<T>(Uri Site, IAuthenticationProvider? Provider, T Connection, DateTimeOffset OpenedAt);
