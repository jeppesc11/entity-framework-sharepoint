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
/// <item>the list id, resolved for all Lists of the Site's Site Role at once the first
/// time a query touches the Site (ADR 0003), and again once it is as old as a schema may get: the List may have been deleted and
/// made again, or its title given to another.</item>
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
    /// Returns the id of an Entity's List on a Site, resolving every List of its Site Role if the Site is new, or the ids are older than <paramref name="lifetime"/>; <c>null</c> if the Site
    /// does not have the List.
    /// </summary>
    public async Task<ResolvedList?> ResolveAsync(
        ISharePointGateway gateway,
        ListModel model,
        EntityModel entity,
        Uri site,
        TimeSpan lifetime,
        DateTimeOffset now,
        CancellationToken cancellationToken)
    {
        // A List that its user may not see is missing from another's.
        var resolved = await SharedTask.WaitAsync(
            () => ResolutionFor(gateway, model, entity, site, lifetime, now),
            () => ResolveAloneAsync(gateway, model, entity, site, lifetime, now, cancellationToken),
            found => found.Any(l => l.Identity == entity.List),
            gateway.LongestWait,
            cancellationToken).ConfigureAwait(false);
        return resolved.FirstOrDefault(l => l.Identity == entity.List);
    }

    /// <summary>Finds the resolution an Entity's List on a Site is part of, or keeps one of every List of its Site Role: one batch, not one request each.</summary>
    private (SharedTask<IReadOnlyList<ResolvedList>> Work, bool IsOwn) ResolutionFor(
        ISharePointGateway gateway, ListModel model, EntityModel entity, Uri site, TimeSpan lifetime, DateTimeOffset now)
    {
        lock (_sync)
        {
            if (Kept(new ListOnSite(site, entity.List), lifetime, now) is { } kept)
            {
                return (kept.Work, IsOwn: false);
            }

            var lists = ListsWith(entity, model).Where(l => Kept(new ListOnSite(site, l), lifetime, now) is null).ToList();
            var resolution = new SharedTask<IReadOnlyList<ResolvedList>>(
                async resolving =>
                {
                    var found = await gateway.ResolveListsAsync(site, lists, resolving.NobodyWaits).ConfigureAwait(false);
                    ForgetIfMadeAgain(gateway, site, found);

                    // Lists absent from the Site, or refused, are not cached, so they are found once provisioned, or once the user has access.
                    EvictResolutions(resolving, l => !found.Any(f => f.Identity == l));
                    var schemas = found.ToDictionary(l => l.Identity, l => gateway.FindSchemaAtHand(site, l, kept: null));
                    lock (_sync)
                    {
                        DoubtReplaced(site, resolving, found);
                        KeepWithTheirIds(site, resolving, schemas);
                    }

                    return found;
                },
                failed => EvictResolutions(failed, _ => true));
            Keep(site, lists, resolution, lifetime, now);
            return (resolution, IsOwn: true);
        }
    }

    /// <summary>
    /// Resolves an Entity's List on a Site for one caller, along with those of its Site Role that nobody has found yet. Those it finds are kept, in place of what others are still
    /// looking for: they may not see them.
    /// </summary>
    private async Task<IReadOnlyList<ResolvedList>> ResolveAloneAsync(
        ISharePointGateway gateway, ListModel model, EntityModel entity, Uri site, TimeSpan lifetime, DateTimeOffset now, CancellationToken cancellationToken)
    {
        List<ListIdentity> lists;
        lock (_sync)
        {
            lists = ListsWith(entity, model).Where(l => l == entity.List || !IsFound(l)).ToList();
        }

        var found = await gateway.ResolveListsAsync(site, lists, cancellationToken).ConfigureAwait(false);
        ForgetIfMadeAgain(gateway, site, found);
        lock (_sync)
        {
            Keep(site, found.Select(l => l.Identity).Where(l => !IsFound(l)).ToList(), new SharedTask<IReadOnlyList<ResolvedList>>(found), lifetime, now);
        }

        return found;

        bool IsFound(ListIdentity list) => Kept(new ListOnSite(site, list), lifetime, now) is { } kept && kept.Work.TryGetResult(out _);
    }

    /// <summary>
    /// Looks up Lists on a Site again, whatever is kept. Those it finds are the kept ones from then on, unless that was asked for later than <paramref name="now"/>: a title may have gone to
    /// another List since. One it does not find stays: another user may see it, and if it is gone, whoever uses its id finds out.
    /// </summary>
    /// <returns>The Lists that are there, by the ids that are kept from then on.</returns>
    public async Task<IReadOnlyList<ResolvedList>> ResolveAgainAsync(
        ISharePointGateway gateway, Uri site, IReadOnlyList<ListIdentity> lists, TimeSpan lifetime, DateTimeOffset now, CancellationToken cancellationToken)
    {
        var found = await gateway.ResolveListsAsync(site, lists, cancellationToken).ConfigureAwait(false);
        ForgetIfMadeAgain(gateway, site, found);
        lock (_sync)
        {
            Keep(site, found.Select(l => l.Identity).Where(l => LaterIdOf(l) is null).ToList(), new SharedTask<IReadOnlyList<ResolvedList>>(found), lifetime, now);
            return found.Select(l => LaterIdOf(l.Identity) is { } id ? l with { Id = id } : l).ToList();
        }

        Guid? LaterIdOf(ListIdentity list) =>
            _resolutions.TryGetValue(new ListOnSite(site, list), out var kept) && !kept.IsInDoubt && IsAskedLater(kept.Work, kept.FoundAt, now) ? kept.IdOf(list) : null;
    }

    /// <summary>
    /// Has the Site opened anew if a List of it has another id than it was known by. Mostly the Site was set up again then, as in development and in tests, and has another id itself. It is
    /// done before the ids are kept: whoever goes by them must not ask for them over a connection from before.
    /// </summary>
    private void ForgetIfMadeAgain(ISharePointGateway gateway, Uri site, IReadOnlyList<ResolvedList> found)
    {
        bool isAnyMadeAgain;
        lock (_sync)
        {
            isAnyMadeAgain = found.Any(list =>
                _resolutions.TryGetValue(new ListOnSite(site, list.Identity), out var kept) && (kept.IdOf(list.Identity) ?? kept.Before) is { } known && known != list.Id);
        }

        if (isAnyMadeAgain)
        {
            gateway.Forget(site);
        }
    }

    /// <summary>Whether what is kept was asked for later than something that comes now, and has come. An answer that is long on its way does not take its place.</summary>
    private static bool IsAskedLater<T>(SharedTask<T> kept, DateTimeOffset askedAt, DateTimeOffset now) => askedAt > now && kept.TryGetResult(out _);

    /// <summary>The id that a List is known by, without a request; <c>null</c> if it is not known, or has to be looked up again.</summary>
    public Guid? KnownIdOf(Uri site, ListIdentity list, TimeSpan lifetime, DateTimeOffset now)
    {
        lock (_sync)
        {
            return Kept(new ListOnSite(site, list), lifetime, now)?.IdOf(list);
        }
    }

    /// <summary>Has a List looked up again before it is next used, by each name that leads to this id: one Entity may name it by its address, and another by its title.</summary>
    public void Doubt(Uri site, Guid list)
    {
        lock (_sync)
        {
            foreach (var (key, kept) in _resolutions.Where(e => e.Key.Site == site && e.Value.IdOf(e.Key.List) == list).ToList())
            {
                _resolutions[key] = kept with { IsInDoubt = true };
            }
        }
    }

    /// <summary>Puts in doubt what other names lead to, where one of these leads to another List than before.</summary>
    private void DoubtReplaced(Uri site, SharedTask<IReadOnlyList<ResolvedList>> work, IReadOnlyList<ResolvedList> found)
    {
        foreach (var list in found)
        {
            if (_resolutions.TryGetValue(new ListOnSite(site, list.Identity), out var kept) && kept.Work == work && kept.Before is { } before && before != list.Id)
            {
                Doubt(site, before);
            }
        }
    }

    /// <summary>Keeps the schemas that came along with the ids of Lists, until somebody reads them.</summary>
    private void KeepWithTheirIds(Uri site, SharedTask<IReadOnlyList<ResolvedList>> work, IReadOnlyDictionary<ListIdentity, ListSchema?> schemas)
    {
        foreach (var (list, schema) in schemas)
        {
            var key = new ListOnSite(site, list);
            if (_resolutions.TryGetValue(key, out var kept) && kept.Work == work)
            {
                _resolutions[key] = kept with { Schema = schema };
            }
        }
    }

    /// <summary>What finds a List's id; <c>null</c> for nothing that this caller may go by any more.</summary>
    private Resolution? Kept(ListOnSite key, TimeSpan lifetime, DateTimeOffset now) =>
        _resolutions.TryGetValue(key, out var kept) && !kept.IsInDoubt && now - kept.FoundAt < lifetime ? _resolutions[key] = kept.KeptAtLeast(lifetime) : null;

    /// <summary>
    /// Keeps what finds the ids of Lists, and drops those that are too old for every List Context that has used them, though later by as long as a connection is handed on: as long as one may
    /// have a List from before, its id has to tell that its schema is to be read again.
    /// </summary>
    private void Keep(Uri site, IReadOnlyList<ListIdentity> lists, SharedTask<IReadOnlyList<ResolvedList>> work, TimeSpan lifetime, DateTimeOffset now)
    {
        foreach (var list in lists)
        {
            var key = new ListOnSite(site, list);
            var resolution = new Resolution(work, now, lifetime);
            _resolutions[key] = _resolutions.TryGetValue(key, out var replaced)
                ? resolution.KeptAtLeast(replaced.Lifetime) with { Before = replaced.IdOf(list) ?? replaced.Before }
                : resolution;
        }

        if (work.TryGetResult(out var found))
        {
            DoubtReplaced(site, work, found);
        }

        foreach (var (old, _) in _resolutions.Where(kept => now - kept.Value.FoundAt - PnPContextTemplates.Lifetime >= kept.Value.Lifetime).ToList())
        {
            _resolutions.Remove(old);
        }
    }

    /// <summary>The List of an Entity, and the others of its Site Role.</summary>
    private static IEnumerable<ListIdentity> ListsWith(EntityModel entity, ListModel model) => model.ListsIn(entity.SiteRole).Append(entity.List).Distinct();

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
            FindOrKeep, () => ReloadSchemaAsync(gateway, site, list, lifetime, now, cancellationToken), schema => schema is not null, gateway.LongestWait, cancellationToken);

        (SharedTask<ListSchema?> Work, bool IsOwn) FindOrKeep()
        {
            lock (_sync)
            {
                if (_schemas.TryGetValue(key, out var kept) && kept.List == list.Id && now - kept.LoadedAt < lifetime)
                {
                    _schemas[key] = kept.KeptAtLeast(lifetime);
                    return (kept.Load, IsOwn: false);
                }

                // The schema came along with the List's id, for whoever reads it first, and is as old as that. After that, or if the List was known by the same id before,
                // only one read from SharePoint again will do, not one that a connection still holds: a List Context may have been open since then.
                var cameAlong = _resolutions.TryGetValue(key, out var found) && !found.IsSchemaRead && found.IdOf(key.List) == list.Id && found.Before != list.Id ? found : null;
                var before = KeptSchemaOf(key, list.Id);
                if (before is null && cameAlong is { Schema: { } atHand } && now - cameAlong.FoundAt < PnPContextTemplates.Lifetime)
                {
                    // Read again over the connection of this caller, it would have the others wait for its sign-in, which may take long, or stall.
                    var isThere = new SharedTask<ListSchema?>(atHand);
                    Keep(key, new SchemaEntry(list.Id, isThere, cameAlong.FoundAt, lifetime), now);
                    return (isThere, IsOwn: true);
                }

                var load = new SharedTask<ListSchema?>(
                    async loading =>
                    {
                        var schema = await gateway.LoadSchemaAsync(site, list, again: cameAlong is null, before, loading.NobodyWaits).ConfigureAwait(false);
                        if (schema is null)
                        {
                            EvictSchema(key, loading);
                        }

                        return schema;
                    },
                    failed => EvictSchema(key, failed));
                Keep(key, new SchemaEntry(list.Id, load, cameAlong?.FoundAt ?? now, lifetime), now);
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
        var key = new ListOnSite(site, list.Identity);
        ListSchema? before;
        lock (_sync)
        {
            before = KeptSchemaOf(key, list.Id);
        }

        var schema = await gateway.LoadSchemaAsync(site, list, again: true, before, cancellationToken).ConfigureAwait(false);
        if (schema is null)
        {
            return null;
        }

        lock (_sync)
        {
            if (!_schemas.TryGetValue(key, out var cached) || cached.List != list.Id || !IsAskedLater(cached.Load, cached.LoadedAt, now))
            {
                Keep(key, new SchemaEntry(list.Id, new SharedTask<ListSchema?>(schema), now, lifetime), now);
            }
        }

        return schema;
    }

    /// <summary>The schema that is kept of the List with this id, however old; <c>null</c> for none.</summary>
    private ListSchema? KeptSchemaOf(ListOnSite key, Guid id) =>
        _schemas.TryGetValue(key, out var kept) && kept.List == id && kept.Load.TryGetResult(out var schema) ? schema : null;

    /// <summary>
    /// Has the Lists that <paramref name="which"/> selects looked up again, if a resolution is still kept that did not find them. The id that one was known by before stays: whoever finds
    /// that again has to read its schema again too.
    /// </summary>
    private void EvictResolutions(SharedTask<IReadOnlyList<ResolvedList>> resolution, Func<ListIdentity, bool> which)
    {
        lock (_sync)
        {
            foreach (var (key, kept) in _resolutions.Where(e => e.Value.Work == resolution && which(e.Key.List)).ToList())
            {
                if (kept.Before is null)
                {
                    _resolutions.Remove(key);
                }
                else
                {
                    _resolutions[key] = kept with { IsInDoubt = true };
                }
            }
        }
    }

    /// <summary>Keeps a schema, and drops those that are too old for every List Context that has used them.</summary>
    private void Keep(ListOnSite key, SchemaEntry read, DateTimeOffset now)
    {
        foreach (var (old, _) in _schemas.Where(kept => now - kept.Value.LoadedAt >= kept.Value.Lifetime).ToList())
        {
            _schemas.Remove(old);
        }

        // List Contexts share it, and one that has used the schema it replaces may go by one for longer.
        _schemas[key] = _schemas.TryGetValue(key, out var replaced) ? read.KeptAtLeast(replaced.Lifetime) : read;
        if (_resolutions.TryGetValue(key, out var found))
        {
            _resolutions[key] = found with { IsSchemaRead = true, Schema = null };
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

    /// <summary>
    /// The schema of the List with this id, when it was read, and how long it is kept: for as long as any List Context that has used it goes by one.
    /// </summary>
    private sealed record SchemaEntry(Guid List, SharedTask<ListSchema?> Load, DateTimeOffset LoadedAt, TimeSpan Lifetime)
    {
        public SchemaEntry KeptAtLeast(TimeSpan lifetime) => lifetime > Lifetime ? this with { Lifetime = lifetime } : this;
    }

    /// <summary>
    /// What finds the id of a List, among others, when that was asked for, and how long it is kept, as a schema is.
    /// </summary>
    private sealed record Resolution(SharedTask<IReadOnlyList<ResolvedList>> Work, DateTimeOffset FoundAt, TimeSpan Lifetime)
    {
        /// <summary>The id that the List was known by before; <c>null</c> for none.</summary>
        public Guid? Before { get; init; }

        /// <summary>Whether anybody has read the schema that came along with the id. The schema itself may have been dropped since.</summary>
        public bool IsSchemaRead { get; init; }

        /// <summary>The schema that came along with the id, until somebody reads it; <c>null</c> for none.</summary>
        public ListSchema? Schema { get; init; }

        /// <summary>Whether it has to be looked up again: SharePoint has refused something by the id since, another name of the List leads elsewhere by now, or it was not found.</summary>
        public bool IsInDoubt { get; init; }

        public Resolution KeptAtLeast(TimeSpan lifetime) => lifetime > Lifetime ? this with { Lifetime = lifetime } : this;

        /// <summary>The id of a List; <c>null</c> until it is found.</summary>
        public Guid? IdOf(ListIdentity list) => Work.TryGetResult(out var found) ? found.FirstOrDefault(l => l.Identity == list)?.Id : null;
    }

    /// <summary>What a schema and an id are kept for, whichever model names the List.</summary>
    private sealed record ListOnSite(Uri Site, ListIdentity List);
}
