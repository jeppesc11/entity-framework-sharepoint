using System.Runtime.CompilerServices;
using SharePoint.Lists.Gateway;
using SharePoint.Lists.Modeling;

namespace SharePoint.Lists.Metadata;

/// <summary>A List resolved on the Site a List Context reads it from, with the schema it has there.</summary>
internal sealed record ListMetadata(Uri Site, ResolvedList List, ListSchema Schema);

/// <summary>
/// The process-wide cache of List schemas and list ids, outside any <see cref="ListContext"/>, so that creating a List
/// Context per Site stays cheap and disposing one clears nothing. A List Context reads it through its
/// <see cref="ListMetadataSource"/>. It holds, per (Site, List):
/// <list type="bullet">
/// <item>the List schema, used until it is older than the List Context reading it accepts. It never stands for the List of
/// another Site in the same Site Role, since either may have been changed after they were made alike (ADR 0004);</item>
/// <item>the list id, resolved for all Lists of the Site's Site Role in one batched request the first
/// time a query touches the Site (ADR 0003).</item>
/// </list>
/// </summary>
/// <remarks>
/// There is one cache per <see cref="ISharePointGateway.MetadataScope"/>, shared by every gateway instance over the same
/// SharePoint, so the cache outlives the List Contexts and their gateways. Concurrent first use shares one fetch.
/// Failed or cancelled fetches are not cached, and neither is a List missing from a Site, so a List provisioned after a
/// query found it missing is found by the next query.
/// </remarks>
internal sealed class ListMetadataCache
{
    private static readonly ConditionalWeakTable<object, ListMetadataCache> Caches = new();

    private readonly object _sync = new();
    private readonly Dictionary<ListOnSite, SchemaEntry> _schemas = [];
    private readonly HashSet<ListOnSite> _loadedBefore = [];
    private readonly Dictionary<ListOnSite, SharedTask<IReadOnlyList<ResolvedList>>> _resolutions = [];

    /// <summary>Returns the cache shared by every gateway instance with the same scope as this one.</summary>
    public static ListMetadataCache For(ISharePointGateway gateway) =>
        Caches.GetValue(gateway.MetadataScope, _ => new ListMetadataCache());

    /// <summary>Returns the id of an Entity's List on a Site, resolving every List of its Site Role if the Site is new.</summary>
    public async Task<ResolvedList> ResolveAsync(
        ISharePointGateway gateway,
        ListModel model,
        EntityModel entity,
        Uri site,
        CancellationToken cancellationToken)
    {
        // A List that its user may not see is missing from another's.
        var resolved = await SharedTask.WaitAsync(
            () => ResolutionFor(gateway, model, entity, site), found => found.Any(l => l.Identity == entity.List), cancellationToken).ConfigureAwait(false);
        return resolved.FirstOrDefault(l => l.Identity == entity.List)
            ?? throw new InvalidOperationException(
                $"List {entity.List} of Entity '{entity.Name}' (Site Role {entity.SiteRole}) does not exist on Site {site}.");
    }

    /// <summary>Finds the resolution an Entity's List on a Site is part of, or keeps one of every List of its Site Role: one batch, not one request each.</summary>
    private (SharedTask<IReadOnlyList<ResolvedList>> Work, bool IsOwn) ResolutionFor(
        ISharePointGateway gateway, ListModel model, EntityModel entity, Uri site)
    {
        lock (_sync)
        {
            if (_resolutions.TryGetValue(new ListOnSite(site, entity.List), out var kept))
            {
                return (kept, IsOwn: false);
            }

            var lists = model.ListsIn(entity.SiteRole)
                .Append(entity.List)
                .Distinct()
                .Where(l => !_resolutions.ContainsKey(new ListOnSite(site, l)))
                .ToList();
            var resolution = new SharedTask<IReadOnlyList<ResolvedList>>(
                async resolving =>
                {
                    var found = await gateway.ResolveListsAsync(site, lists, CancellationToken.None).ConfigureAwait(false);

                    // Lists absent from the Site are not cached, so they are found once provisioned.
                    EvictResolutions(resolving, l => !found.Any(f => f.Identity == l));
                    return found;
                },
                failed => EvictResolutions(failed, _ => true));
            foreach (var list in lists)
            {
                _resolutions.Add(new ListOnSite(site, list), resolution);
            }

            return (resolution, IsOwn: true);
        }
    }

    /// <summary>
    /// Returns the schema of a List on a Site: the cached one unless it is older than <paramref name="lifetime"/>, else one
    /// read again, which concurrent callers share.
    /// </summary>
    public Task<ListSchema> GetSchemaAsync(
        ISharePointGateway gateway,
        Uri site,
        ResolvedList list,
        TimeSpan lifetime,
        DateTimeOffset now,
        CancellationToken cancellationToken)
    {
        var key = new ListOnSite(site, list.Identity);
        return SharedTask.WaitAsync(FindOrKeep, cancellationToken);

        (SharedTask<ListSchema> Work, bool IsOwn) FindOrKeep()
        {
            lock (_sync)
            {
                if (_schemas.TryGetValue(key, out var kept) && now - kept.LoadedAt < lifetime)
                {
                    return (kept.Load, IsOwn: false);
                }

                // Once the schema was loaded, only one read from SharePoint again will do, not one a connection still holds.
                var again = !_loadedBefore.Add(key);
                var load = new SharedTask<ListSchema>(
                    _ => gateway.LoadSchemaAsync(site, list, again, CancellationToken.None), failed => EvictSchema(key, failed));
                _schemas[key] = new SchemaEntry(load, now);
                return (load, IsOwn: true);
            }
        }
    }

    /// <summary>
    /// Reads the schema of a List on a Site again, whatever is cached. It replaces the cached schema, unless that was read later
    /// than <paramref name="now"/>.
    /// </summary>
    public async Task<ListSchema> ReloadSchemaAsync(
        ISharePointGateway gateway,
        Uri site,
        ResolvedList list,
        DateTimeOffset now,
        CancellationToken cancellationToken)
    {
        var schema = await gateway.LoadSchemaAsync(site, list, again: true, cancellationToken).ConfigureAwait(false);
        var key = new ListOnSite(site, list.Identity);
        lock (_sync)
        {
            if (_schemas.TryGetValue(key, out var cached) && cached.LoadedAt <= now)
            {
                _schemas[key] = new SchemaEntry(new SharedTask<ListSchema>(schema), now);
            }
        }

        return schema;
    }

    /// <summary>Removes the entries still holding a resolution, for the Lists <paramref name="which"/> selects.</summary>
    private void EvictResolutions(SharedTask<IReadOnlyList<ResolvedList>> resolution, Func<ListIdentity, bool> which)
    {
        lock (_sync)
        {
            foreach (var key in _resolutions.Where(e => e.Value == resolution && which(e.Key.List)).Select(e => e.Key).ToList())
            {
                _resolutions.Remove(key);
            }
        }
    }

    private void EvictSchema(ListOnSite key, SharedTask<ListSchema> failed)
    {
        lock (_sync)
        {
            if (_schemas.TryGetValue(key, out var current) && current.Load == failed)
            {
                _schemas.Remove(key);
            }
        }
    }

    /// <summary>A List's schema, and when it was read.</summary>
    private sealed record SchemaEntry(SharedTask<ListSchema> Load, DateTimeOffset LoadedAt);

    /// <summary>What a schema and an id are kept for, whichever model names the List.</summary>
    private sealed record ListOnSite(Uri Site, ListIdentity List);
}
