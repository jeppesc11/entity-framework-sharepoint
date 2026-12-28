using System.Collections.Concurrent;

namespace SharePoint.Lists.Gateway;

/// <summary>
/// The gateway as one List Context sees it: before the first operation on a Site it connects to that Site, once,
/// and it disposes every connection it opened when the List Context is disposed, though not before a request under way on it is answered.
/// Sites a query never touches are never connected to.
/// It sends each Site one request at a time, whatever runs concurrently on the List Context: a <c>PnPContext</c> is not
/// thread-safe, and PnP.Core keeps the items a query read on its list, where another query on the List would clear or
/// overwrite them. Requests to different Sites run in parallel. A caller that cancels is let go at once, but a request that is under way keeps its turn until it is
/// answered.
/// </summary>
internal sealed class SiteConnections(ISharePointGateway gateway) : ISharePointGateway, IDisposable
{
    private readonly object _sync = new();
    private readonly Dictionary<Uri, SharedTask<IDisposable>> _connections = [];
    private readonly ConcurrentDictionary<Uri, SemaphoreSlim> _turns = new();
    private bool _disposed;

    public object MetadataScope => gateway.MetadataScope;

    public TimeSpan LongestWait => gateway.LongestWait;

    /// <summary>Connects to a Site unless already connected. The List Context, not the caller, owns the connection.</summary>
    public async Task<IDisposable> ConnectAsync(Uri site, CancellationToken cancellationToken)
    {
        await EnsureConnectedAsync(site, cancellationToken).ConfigureAwait(false);
        return NotOwned.Instance;
    }

    public Task<IReadOnlyList<ResolvedList>> ResolveListsAsync(Uri site, IReadOnlyList<ListIdentity> lists, CancellationToken cancellationToken) =>
        MetadataAsync(site, () => gateway.ResolveListsAsync(site, lists, cancellationToken), cancellationToken);

    public Task<ListSchema?> LoadSchemaAsync(Uri site, ResolvedList list, bool again, CancellationToken cancellationToken) =>
        MetadataAsync(site, () => gateway.LoadSchemaAsync(site, list, again, cancellationToken), cancellationToken);

    public Task<IReadOnlyList<int?>> EnsureUsersAsync(Uri site, IReadOnlyList<string> names, CancellationToken cancellationToken) =>
        RequestAsync(site, () => gateway.EnsureUsersAsync(site, names, cancellationToken), cancellationToken);

    /// <summary>The time zone set for a Site. It waits for no turn: it was read when the Site was opened, and takes neither a request nor anything of the <c>PnPContext</c>.</summary>
    public async Task<SiteTimeZone> GetTimeZoneAsync(Uri site, CancellationToken cancellationToken)
    {
        await EnsureConnectedAsync(site, cancellationToken).ConfigureAwait(false);
        return await gateway.GetTimeZoneAsync(site, cancellationToken).ConfigureAwait(false);
    }

    public Task<CamlQueryPage> ExecuteCamlQueryAsync(CamlQueryRequest request, CancellationToken cancellationToken) =>
        RequestAsync(request.Site, () => gateway.ExecuteCamlQueryAsync(request, cancellationToken), cancellationToken);

    public async Task<IReadOnlyList<WriteResponse>> SendWriteBatchAsync(Uri site, IReadOnlyList<WriteRequest> requests, CancellationToken cancellationToken)
    {
        try
        {
            await EnsureConnectedAsync(site, cancellationToken).ConfigureAwait(false);
        }
        catch (Exception error) when (!cancellationToken.Caused(error))
        {
            // Not connected, so the batch never left: its changes are NotSent, not an Unknown Outcome.
            throw new WriteBatchNotSentException(error);
        }

        // Cancelled while it waits for its turn, the batch never left, and the save sees its own cancellation. After that the save is not let go: nobody else
        // would tell what came of its changes.
        return await InTurnAsync(site, () => gateway.SendWriteBatchAsync(site, requests, cancellationToken), cancellationToken).ConfigureAwait(false);
    }

    public void Dispose()
    {
        List<KeyValuePair<Uri, SharedTask<IDisposable>>> connections;
        lock (_sync)
        {
            if (_disposed)
            {
                return;
            }

            _disposed = true;
            connections = [.. _connections];
            _connections.Clear();
        }

        foreach (var (site, connection) in connections)
        {
            // One still opening is released once it is open.
            connection.WhenDone(open => _ = ReleaseAsync(site, open));
        }
    }

    /// <summary>
    /// Disposes a connection when its turn comes. The gateway hands on what it has opened to the next List Context, and a query that was cancelled may have left a
    /// request behind.
    /// </summary>
    private Task<bool> ReleaseAsync(Uri site, IDisposable connection) =>
        InTurnAsync(
            site,
            () =>
            {
                connection.Dispose();
                return Task.FromResult(true);
            },
            CancellationToken.None);

    /// <summary>Sends a request over the connection to its Site, opened if need be, when its turn comes. A caller that cancels does not wait for what comes of it.</summary>
    private async Task<T> RequestAsync<T>(Uri site, Func<Task<T>> request, CancellationToken cancellationToken)
    {
        await EnsureConnectedAsync(site, cancellationToken).ConfigureAwait(false);
        return await InTurnAsync(site, request, cancellationToken).UnlessCancelled(cancellationToken).ConfigureAwait(false);
    }

    /// <summary>
    /// Sends a request for what the <see cref="Metadata.ListMetadataCache"/> keeps for every List Context. Once it has left, whoever asked waits for it although cancelled, so that the next
    /// caller finds what came of it. The cache lets its own callers go.
    /// </summary>
    private async Task<T> MetadataAsync<T>(Uri site, Func<Task<T>> request, CancellationToken cancellationToken)
    {
        await EnsureConnectedAsync(site, cancellationToken).ConfigureAwait(false);
        return await InTurnAsync(site, request, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>
    /// Waits until the Site's connection is open. The List Context's concurrent queries share it, so it does not open with the
    /// cancellation of the one that came first: a cancelled one stops waiting, and leaves it to the others.
    /// </summary>
    private async Task EnsureConnectedAsync(Uri site, CancellationToken cancellationToken)
    {
        while (true)
        {
            cancellationToken.ThrowIfCancellationRequested();
            var connection = ConnectionTo(site);
            try
            {
                await connection.WaitAsync(cancellationToken).ConfigureAwait(false);
                return;
            }
            catch (Exception error) when (connection.WasGivenUpBefore(error, cancellationToken))
            {
                // It is opened once more, for this caller.
            }
        }
    }

    /// <summary>The connection to a Site, which is opened once somebody waits for it.</summary>
    private SharedTask<IDisposable> ConnectionTo(Uri site)
    {
        lock (_sync)
        {
            ObjectDisposedException.ThrowIf(_disposed, this);
            if (!_connections.TryGetValue(site, out var connection))
            {
                connection = new SharedTask<IDisposable>(opening => gateway.ConnectAsync(site, opening.NobodyWaits), failed => Forget(site, failed));
                _connections.Add(site, connection);
            }

            return connection;
        }
    }

    private void Forget(Uri site, SharedTask<IDisposable> failed)
    {
        lock (_sync)
        {
            if (_connections.TryGetValue(site, out var current) && current == failed)
            {
                _connections.Remove(site);
            }
        }
    }

    /// <summary>Sends a request once no other request of the List Context to the Site is under way.</summary>
    private async Task<T> InTurnAsync<T>(Uri site, Func<Task<T>> request, CancellationToken cancellationToken)
    {
        var turn = _turns.GetOrAdd(site, _ => new SemaphoreSlim(1, 1));
        await turn.WaitAsync(cancellationToken).ConfigureAwait(false);
        try
        {
            return await request().ConfigureAwait(false);
        }
        finally
        {
            turn.Release();
        }
    }

    private sealed class NotOwned : IDisposable
    {
        public static readonly NotOwned Instance = new();

        public void Dispose()
        {
        }
    }
}
