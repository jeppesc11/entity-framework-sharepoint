using System.Runtime.CompilerServices;
using SharePoint.Lists.Gateway;
using SharePoint.Lists.Modeling;

namespace SharePoint.Lists.Metadata;

/// <summary>A List resolved on the Site a List Context reads it from, with the schema of that List in its Site Role.</summary>
internal sealed record ListMetadata(Uri Site, ResolvedList List, ListSchema Schema);

/// <summary>
/// The process-wide cache of List schemas and list ids, outside any <see cref="ListContext"/>, so that creating a List
/// Context per Site stays cheap and disposing one clears nothing. A List Context reads it through its
/// <see cref="ListMetadataSource"/>. It holds:
/// <list type="bullet">
/// <item>the List schema per (model, Site Role, List), fetched once and reused for every Site in that Site Role, until it
/// is older than the List Context reading it accepts; per Site for a List with Optional Columns, which not every Site has;</item>
/// <item>the list id per (Site, List), resolved for all Lists of the Site's Site Role in one batched request the first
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
    private readonly Dictionary<SchemaKey, SchemaEntry> _schemas = [];
    private readonly HashSet<SchemaKey> _loadedBefore = [];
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
        var resolved = await SharedAsync(() => ResolutionFor(gateway, model, entity, site), cancellationToken).ConfigureAwait(false);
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
    /// Returns the schema of an Entity's List in its Site Role: the cached one unless it is older than
    /// <paramref name="lifetime"/>, else one read again from <paramref name="site"/>, which concurrent callers share.
    /// </summary>
    public Task<ListSchema> GetSchemaAsync(
        ISharePointGateway gateway,
        ListModel model,
        EntityModel entity,
        Uri site,
        ResolvedList list,
        TimeSpan lifetime,
        DateTimeOffset now,
        CancellationToken cancellationToken)
    {
        var key = KeyOf(model, entity, site);
        return SharedAsync(FindOrKeep, cancellationToken);

        (SharedTask<ListSchema> Work, bool IsOwn) FindOrKeep()
        {
            lock (_sync)
            {
                if (_schemas.TryGetValue(key, out var kept) && now - kept.LoadedAt < lifetime)
                {
                    return (kept.Load, IsOwn: false);
                }

                // Every Site in a Site Role is provisioned with the same Lists, so the first Site's schema serves all.
                // Once the schema was loaded, only one read from SharePoint again will do, not one a connection still holds.
                var again = !_loadedBefore.Add(key);
                var load = new SharedTask<ListSchema>(
                    _ => gateway.LoadSchemaAsync(site, list, again, CancellationToken.None), failed => EvictSchema(key, failed));
                _schemas[key] = new SchemaEntry(load, site, now);
                return (load, IsOwn: true);
            }
        }
    }

    /// <summary>
    /// Reads the schema of an Entity's List again from <paramref name="site"/>, whatever is cached. It replaces the cached
    /// schema if that came from the same Site, or lacks a column the Entity maps and the one read has. Otherwise it does not,
    /// so a Site that drifted from its Site Role never sets it for the others.
    /// </summary>
    public async Task<ListSchema> ReloadSchemaAsync(
        ISharePointGateway gateway,
        ListModel model,
        EntityModel entity,
        Uri site,
        ResolvedList list,
        DateTimeOffset now,
        CancellationToken cancellationToken)
    {
        var schema = await gateway.LoadSchemaAsync(site, list, again: true, cancellationToken).ConfigureAwait(false);
        var key = KeyOf(model, entity, site);
        lock (_sync)
        {
            if (_schemas.TryGetValue(key, out var cached) && cached.LoadedAt <= now &&
                (cached.Site == site || (LacksColumn(cached, entity) && entity.IsCompleteIn(schema))))
            {
                _schemas[key] = new SchemaEntry(new SharedTask<ListSchema>(schema), site, now);
            }
        }

        return schema;
    }

    /// <summary>
    /// The result of work the cache keeps for every List Context. It runs over the connections of the one that asked first, and may
    /// fail for what is wrong with that one alone: it was disposed, or its Site refuses. So when another's fails, this caller looks
    /// once more, and keeps work of its own, unless yet another was quicker.
    /// </summary>
    /// <param name="findOrKeep">Finds the work, or makes and keeps it. <c>IsOwn</c> tells which.</param>
    /// <param name="cancellationToken">Ends the waiting, not the work.</param>
    private static async Task<T> SharedAsync<T>(Func<(SharedTask<T> Work, bool IsOwn)> findOrKeep, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        var (work, isOwn) = findOrKeep();
        try
        {
            return await work.WaitAsync(cancellationToken).ConfigureAwait(false);
        }
        catch (Exception error) when (!isOwn && !cancellationToken.Caused(error))
        {
            return await findOrKeep().Work.WaitAsync(cancellationToken).ConfigureAwait(false);
        }
    }

    private static SchemaKey KeyOf(ListModel model, EntityModel entity, Uri site) =>
        new(model, entity.SiteRole, entity.List, model.VariesBySite(entity.SiteRole, entity.List) ? site : null);

    /// <summary>Whether a cached schema is loaded and lacks a column the Entity maps.</summary>
    private static bool LacksColumn(SchemaEntry cached, EntityModel entity) =>
        cached.Load.TryGetResult(out var loaded) && !entity.IsCompleteIn(loaded);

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

    private void EvictSchema(SchemaKey key, SharedTask<ListSchema> failed)
    {
        lock (_sync)
        {
            if (_schemas.TryGetValue(key, out var current) && current.Load == failed)
            {
                _schemas.Remove(key);
            }
        }
    }

    /// <summary>A List's schema, the Site it was read from, and when.</summary>
    private sealed record SchemaEntry(SharedTask<ListSchema> Load, Uri Site, DateTimeOffset LoadedAt);

    /// <summary>What a schema is kept for: a List in a Site Role, of one Site only (<paramref name="Site"/>) if it varies by Site.</summary>
    private sealed record SchemaKey(ListModel Model, string SiteRole, ListIdentity List, Uri? Site);

    private sealed record ListOnSite(Uri Site, ListIdentity List);
}
