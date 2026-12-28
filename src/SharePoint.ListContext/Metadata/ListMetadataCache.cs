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
/// another Site in the same Site Role, since either may have been changed after they were made alike (ADR 0004). One that is
/// too old for every List Context that has used it is dropped when another is kept, since an application may go through
/// thousands of Sites (ADR 0011);</item>
/// <item>the list id, resolved for all Lists of the Site's Site Role in one batched request the first
/// time a query touches the Site (ADR 0003).</item>
/// </list>
/// </summary>
/// <remarks>
/// There is one cache per <see cref="ISharePointGateway.MetadataScope"/>, shared by every gateway instance over the same
/// SharePoint, so the cache outlives the List Contexts and their gateways. Concurrent first use shares one fetch.
/// Failed or cancelled fetches are not cached, and neither is a List missing from a Site, or refused, so a List provisioned after a
/// query found it missing is found by the next query, as is one that the user has been given access to.
/// </remarks>
internal sealed class ListMetadataCache
{
    private static readonly ConditionalWeakTable<object, ListMetadataCache> Caches = new();

    private readonly object _sync = new();
    private readonly Dictionary<ListOnSite, SchemaEntry> _schemas = [];
    private readonly Dictionary<ListOnSite, Resolution> _resolutions = [];

    /// <summary>Returns the cache shared by every gateway instance with the same scope as this one.</summary>
    public static ListMetadataCache For(ISharePointGateway gateway) =>
        Caches.GetValue(gateway.MetadataScope, _ => new ListMetadataCache());

    /// <summary>
    /// Returns the id of an Entity's List on a Site, resolving every List of its Site Role if the Site is new; <c>null</c> if the Site does not have the List.
    /// </summary>
    public async Task<ResolvedList?> ResolveAsync(
        ISharePointGateway gateway,
        ListModel model,
        EntityModel entity,
        Uri site,
        CancellationToken cancellationToken)
    {
        // A List that its user may not see is missing from another's.
        var resolved = await SharedTask.WaitAsync(
            () => ResolutionFor(gateway, model, entity, site),
            () => ResolveAloneAsync(gateway, model, entity, site),
            found => found.Any(l => l.Identity == entity.List),
            cancellationToken).ConfigureAwait(false);
        return resolved.FirstOrDefault(l => l.Identity == entity.List);
    }

    /// <summary>Finds the resolution an Entity's List on a Site is part of, or keeps one of every List of its Site Role: one batch, not one request each.</summary>
    private (SharedTask<IReadOnlyList<ResolvedList>> Work, bool IsOwn) ResolutionFor(
        ISharePointGateway gateway, ListModel model, EntityModel entity, Uri site)
    {
        lock (_sync)
        {
            if (_resolutions.TryGetValue(new ListOnSite(site, entity.List), out var kept))
            {
                return (kept.Work, IsOwn: false);
            }

            var lists = ListsWith(entity, model).Where(l => !_resolutions.ContainsKey(new ListOnSite(site, l))).ToList();
            var resolution = new SharedTask<IReadOnlyList<ResolvedList>>(
                async resolving =>
                {
                    var found = await gateway.ResolveListsAsync(site, lists, CancellationToken.None).ConfigureAwait(false);

                    // Lists absent from the Site, or refused, are not cached, so they are found once provisioned, or once the user has access.
                    EvictResolutions(resolving, l => !found.Any(f => f.Identity == l));
                    return found;
                },
                failed => EvictResolutions(failed, _ => true));
            foreach (var list in lists)
            {
                _resolutions.Add(new ListOnSite(site, list), new Resolution(resolution, IsSchemaRead: false));
            }

            return (resolution, IsOwn: true);
        }
    }

    /// <summary>
    /// Resolves an Entity's List on a Site for one caller, along with those of its Site Role that nobody has found yet. Those it finds are kept, in place of what others are still
    /// looking for: they may not see them.
    /// </summary>
    private async Task<IReadOnlyList<ResolvedList>> ResolveAloneAsync(ISharePointGateway gateway, ListModel model, EntityModel entity, Uri site)
    {
        List<ListIdentity> lists;
        lock (_sync)
        {
            lists = ListsWith(entity, model).Where(l => l == entity.List || !IsFound(new ListOnSite(site, l))).ToList();
        }

        var found = await gateway.ResolveListsAsync(site, lists, CancellationToken.None).ConfigureAwait(false);
        var resolution = new Resolution(new SharedTask<IReadOnlyList<ResolvedList>>(found), IsSchemaRead: false);
        lock (_sync)
        {
            foreach (var key in found.Select(l => new ListOnSite(site, l.Identity)).Where(key => !IsFound(key)))
            {
                _resolutions[key] = resolution;
            }
        }

        return found;
    }

    /// <summary>The List of an Entity, and the others of its Site Role.</summary>
    private static IEnumerable<ListIdentity> ListsWith(EntityModel entity, ListModel model) => model.ListsIn(entity.SiteRole).Append(entity.List).Distinct();

    private bool IsFound(ListOnSite key) => _resolutions.TryGetValue(key, out var kept) && kept.Work.TryGetResult(out _);

    /// <summary>
    /// Returns the schema of a List on a Site: the cached one unless it is older than <paramref name="lifetime"/>, else one
    /// read again, which concurrent callers share; <c>null</c> if the Site no longer has the List, which is not kept.
    /// </summary>
    public Task<ListSchema?> GetSchemaAsync(
        ISharePointGateway gateway,
        Uri site,
        ResolvedList list,
        TimeSpan lifetime,
        DateTimeOffset now,
        CancellationToken cancellationToken)
    {
        var key = new ListOnSite(site, list.Identity);
        return SharedTask.WaitAsync(
            FindOrKeep, () => ReloadSchemaAsync(gateway, site, list, lifetime, now, CancellationToken.None), schema => schema is not null, cancellationToken);

        (SharedTask<ListSchema?> Work, bool IsOwn) FindOrKeep()
        {
            lock (_sync)
            {
                if (_schemas.TryGetValue(key, out var kept) && now - kept.LoadedAt < lifetime)
                {
                    _schemas[key] = kept.KeptAtLeast(lifetime);
                    return (kept.Load, IsOwn: false);
                }

                // The schema came along with the List's id, for whoever reads it first. After that only one read from SharePoint again will do, not one that a
                // connection still holds: a List Context may have been open since then.
                var again = !_resolutions.TryGetValue(key, out var found) || found.IsSchemaRead;
                var load = new SharedTask<ListSchema?>(
                    async loading =>
                    {
                        var schema = await gateway.LoadSchemaAsync(site, list, again, CancellationToken.None).ConfigureAwait(false);
                        if (schema is null)
                        {
                            EvictSchema(key, loading);
                        }

                        return schema;
                    },
                    failed => EvictSchema(key, failed));
                Keep(key, load, lifetime, now);
                return (load, IsOwn: true);
            }
        }
    }

    /// <summary>
    /// Reads the schema of a List on a Site again, whatever is cached. From then on it is the cached one, unless that was read later
    /// than <paramref name="now"/>. One that somebody else is still reading gives way: SharePoint may refuse that one.
    /// It is <c>null</c> if the Site no longer has the List, which is not kept.
    /// </summary>
    public async Task<ListSchema?> ReloadSchemaAsync(
        ISharePointGateway gateway,
        Uri site,
        ResolvedList list,
        TimeSpan lifetime,
        DateTimeOffset now,
        CancellationToken cancellationToken)
    {
        var schema = await gateway.LoadSchemaAsync(site, list, again: true, cancellationToken).ConfigureAwait(false);
        if (schema is null)
        {
            return null;
        }

        var key = new ListOnSite(site, list.Identity);
        lock (_sync)
        {
            if (!_schemas.TryGetValue(key, out var cached) || cached.LoadedAt <= now || !cached.Load.TryGetResult(out _))
            {
                Keep(key, new SharedTask<ListSchema?>(schema), lifetime, now);
            }
        }

        return schema;
    }

    /// <summary>Removes the entries still holding a resolution, for the Lists <paramref name="which"/> selects.</summary>
    private void EvictResolutions(SharedTask<IReadOnlyList<ResolvedList>> resolution, Func<ListIdentity, bool> which)
    {
        lock (_sync)
        {
            foreach (var key in _resolutions.Where(e => e.Value.Work == resolution && which(e.Key.List)).Select(e => e.Key).ToList())
            {
                _resolutions.Remove(key);
            }
        }
    }

    /// <summary>Keeps a schema that is read now, and drops those that are too old for every List Context that has used them.</summary>
    private void Keep(ListOnSite key, SharedTask<ListSchema?> load, TimeSpan lifetime, DateTimeOffset now)
    {
        foreach (var (old, _) in _schemas.Where(kept => now - kept.Value.LoadedAt >= kept.Value.Lifetime).ToList())
        {
            _schemas.Remove(old);
        }

        // List Contexts share it, and one that has used the schema it replaces may go by one for longer.
        var read = new SchemaEntry(load, now, lifetime);
        _schemas[key] = _schemas.TryGetValue(key, out var replaced) ? read.KeptAtLeast(replaced.Lifetime) : read;
        if (_resolutions.TryGetValue(key, out var found))
        {
            _resolutions[key] = found with { IsSchemaRead = true };
        }
    }

    private void EvictSchema(ListOnSite key, SharedTask<ListSchema?> failed)
    {
        lock (_sync)
        {
            if (_schemas.TryGetValue(key, out var current) && current.Load == failed)
            {
                _schemas.Remove(key);
            }
        }
    }

    /// <summary>A List's schema, when it was read, and how long it is kept: for as long as any List Context that has used it goes by one.</summary>
    private sealed record SchemaEntry(SharedTask<ListSchema?> Load, DateTimeOffset LoadedAt, TimeSpan Lifetime)
    {
        public SchemaEntry KeptAtLeast(TimeSpan lifetime) => lifetime > Lifetime ? this with { Lifetime = lifetime } : this;
    }

    /// <summary>
    /// What finds the id of a List, among others, and whether anybody has read the schema that came along with it. The schema itself may have been dropped since.
    /// </summary>
    private sealed record Resolution(SharedTask<IReadOnlyList<ResolvedList>> Work, bool IsSchemaRead);

    /// <summary>What a schema and an id are kept for, whichever model names the List.</summary>
    private sealed record ListOnSite(Uri Site, ListIdentity List);
}
