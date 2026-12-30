using PnP.Core;
using System.Diagnostics;
using SharePoint.Lists.Gateway;
using SharePoint.Lists.Metadata;
using SharePoint.Lists.Modeling;
using SharePoint.Lists.Planning;
using SharePoint.Lists.Querying;

namespace SharePoint.Lists.Writing;

/// <summary>A Pending Change, the Site it goes to, the request that carries it out and the columns that writes, if any.</summary>
internal sealed class PlannedChange(PendingChange change, Uri site, WriteRequest request, IReadOnlyList<WrittenColumn> written)
{
    public PendingChange Change { get; } = change;
    public Uri Site { get; } = site;
    public WriteRequest Request { get; } = request;
    public IReadOnlyList<WrittenColumn> Written { get; } = written;

    /// <summary>What happened to the change, as the developer is told.</summary>
    public ChangeResult Result(ChangeOutcome outcome, SharePointError? error = null, int? itemId = null) => Change.Result(Site, outcome, error, itemId);
}

/// <summary>
/// Turns the Pending Changes of a save into the requests that carry them out (ADR 0005), or refuses them all, before anything is
/// sent, when one cannot be written: for what the List Context alone can tell of any of them before any request, for what
/// needs a List's schema once it is read. Whatever it needs of the Sites is asked for here, so a save that cannot reach one of them has sent nothing to any.
/// </summary>
internal static class ChangePlanner
{
    /// <exception cref="InvalidChangeException">A change is wrong, and the application can correct it.</exception>
    /// <exception cref="InvalidOperationException">A change cannot be written, whatever it holds; the message names it. Or the List Context is not set up.</exception>
    /// <exception cref="WriteBatchNotSentException">Something kept the save from reaching a Site, so it sends nothing to any.</exception>
    public static async Task<IReadOnlyList<PlannedChange>> PlanAsync(ListContext context, IReadOnlyList<PendingChange> queue, CancellationToken cancellationToken)
    {
        // First, since what an error says to do about one of two changes leaves the other registered.
        InvalidChanges.ThrowIfTwoForOneItem(queue.Select(change => (change, context.SiteFor(change.Model.SiteRole), change.Model.List)));
        await ThrowIfOfAnotherListAsync(context, queue, cancellationToken).ConfigureAwait(false);
        InvalidChanges.ThrowIfAny(context, queue);
        var drafts = queue.Select(change => (Change: change, RequestFor: RequestOf(context, change))).ToList();

        // Asked for once per Entity, since a schema that lacks a mapped column is read again every time.
        var metadata = new Dictionary<EntityModel, ListMetadata>();
        foreach (var model in queue.Select(change => change.Model).Distinct())
        {
            metadata.Add(model, await AskAsync(() => context.Metadata.FindAsync(model, cancellationToken), cancellationToken).ConfigureAwait(false) ?? throw context.Metadata.Missing(model));
        }

        InvalidChanges.ThrowIfTwoForOneItem(queue.Select(change => (change, metadata[change.Model].Site, metadata[change.Model].List.Id)));

        // The Lists whose schema this save read again: at most once each, on each Site.
        var reread = new Dictionary<(Uri Site, ListIdentity List), ListSchema>();
        var planned = new List<PlannedChange>(queue.Count);
        foreach (var (change, requestFor) in drafts)
        {
            var (site, list, schema) = metadata[change.Model];
            if (change.Kind != ChangeKind.Add && context.ItemVersions.IsOfAnotherList(change.Entity, list.Id))
            {
                throw change.Refused(site, propertyName: null,
                    "this List Context read or saved the object as an item of another List, which the List that is there now has replaced. The item with this id may be another there, so " +
                    "read the item again, and change that object.");
            }

            // A recycle or permanent delete writes no column, so an Entity mapping columns that cannot be written is removable.
            var (body, written) = change.WritesColumns
                ? await PayloadAsync(context, change, schema, site, reread, cancellationToken).ConfigureAwait(false)
                : new Payload.Written("", []);
            planned.Add(new PlannedChange(change, site, requestFor(list.Id, body), written));
        }

        // The process may have known all it needs of a Site. That one is opened too, before another Site is sent anything.
        await AskAsync(() => Task.WhenAll(planned.Select(c => c.Site).Distinct().Select(site => context.Gateway.ConnectAsync(site, cancellationToken))), cancellationToken)
            .ConfigureAwait(false);
        await ThrowIfFilesLostAsync(context, planned, metadata, cancellationToken).ConfigureAwait(false);
        return planned;
    }

    /// <summary>
    /// Asks SharePoint what the items are that are to be deleted for good, if the List Context has not read that they are no folders, such as one that a form names, or that only a Server Join
    /// has found. That takes one request for 500 of them in a List, and none for an item that a query returned. It comes last, so a save that is refused anyway does not ask.
    /// </summary>
    /// <exception cref="InvalidChangeException">One is a folder or a document set, or SharePoint does not tell, and the change does not say that it is meant.</exception>
    private static async Task ThrowIfFilesLostAsync(
        ListContext context, IReadOnlyList<PlannedChange> planned, Dictionary<EntityModel, ListMetadata> metadata, CancellationToken cancellationToken)
    {
        var unknown = planned
            .Where(c => c is { Change: { Kind: ChangeKind.Delete, IsRecursive: false }, Request: WriteRequest.Delete delete } &&
                        !context.ItemVersions.WasReadAsNoFolder(c.Change.Entity, delete.ListId, delete.ItemId))
            .ToList();
        foreach (var list in unknown.GroupBy(c => (c.Site, c.Request.ListId)))
        {
            var ids = list.ToDictionary(c => ((WriteRequest.Delete)c.Request).ItemId);
            var model = list.First().Change.Model;
            foreach (var row in await AskAsync(() => KindsAsync(context, model, metadata[model], ids.Keys, cancellationToken), cancellationToken).ConfigureAwait(false))
            {
                if (row.IsFolder is false || !ids.TryGetValue(row.Id, out var change))
                {
                    continue;
                }

                if (row.IsFolder is null)
                {
                    throw KindUntold(change.Change, change.Site);
                }

                context.ItemVersions.RecordFolder(list.Key.ListId, row.Id);
                throw FilesLost(change.Change, change.Site);
            }
        }
    }

    /// <summary>
    /// The rows of some items, which say whether each is a folder. One that is gone, or that whoever is signed in may not see, has none, and SharePoint refuses to delete it. If it
    /// refuses to say, the List may be gone or made again, so the next save looks it up.
    /// </summary>
    private static async Task<IReadOnlyList<SharePointRow>> KindsAsync(
        ListContext context, EntityModel model, ListMetadata metadata, IEnumerable<int> ids, CancellationToken cancellationToken)
    {
        var (site, list, schema) = metadata;
        var fetch = new KeyedFetch(FilterColumn.Id, [new(EntityModel.KeyColumnName)]);
        var rows = new List<SharePointRow>();
        foreach (var chunk in ids.Cast<object>().Chunk(fetch.KeysPerRequest))
        {
            string? pagingInfo = null;
            do
            {
                CamlQueryPage page;
                try
                {
                    page = await context.Gateway.ExecuteCamlQueryAsync(
                        new CamlQueryRequest(site, list.Id, fetch.Caml(chunk), pagingInfo, AllowIncrementalResults: false, schema.KnownSince), cancellationToken).ConfigureAwait(false);
                }
                catch (Exception error) when (error is SharePointListNotFoundException || (error is PnPException refusal && PnPCoreQueryRefusals.IsRefusal(refusal)))
                {
                    context.Metadata.Doubt(model, list.Id);
                    throw;
                }

                rows.AddRange(page.Rows);
                pagingInfo = page.NextPagingInfo;
            }
            while (pagingInfo is not null);
        }

        return rows;
    }

    /// <summary>
    /// An object that is registered as an Entity which its class is derived from, but is another Entity itself, with another List. Its id is that of another item there, which the change
    /// would be made to, without an error. This comes before the checks of a single change, whose advice is about the List that the change is registered for.
    /// </summary>
    /// <exception cref="InvalidChangeException">There is one; the message says where it belongs.</exception>
    private static async Task ThrowIfOfAnotherListAsync(ListContext context, IReadOnlyList<PendingChange> queue, CancellationToken cancellationToken)
    {
        foreach (var change in queue)
        {
            if (context.Model.EntityOf(change.Entity) is { } own && own != change.Model && !await IsOneListAsync(own, change.Model).ConfigureAwait(false))
            {
                throw InvalidChanges.OfAnotherList(change, own, context.SiteFor(change.Model.SiteRole), context.SiteFor(own.SiteRole));
            }
        }

        // Two names can be of one List, which only the Site tells. So a request is made for this at most if an object is registered as another Entity.
        async Task<bool> IsOneListAsync(EntityModel own, EntityModel registered)
        {
            if (context.SiteFor(own.SiteRole) != context.SiteFor(registered.SiteRole))
            {
                return false;
            }

            if (own.List == registered.List)
            {
                return true;
            }

            var list = await AskAsync(() => context.Metadata.FindIdAsync(registered, cancellationToken), cancellationToken).ConfigureAwait(false) ?? throw context.Metadata.Missing(registered);
            return list == await AskAsync(() => context.Metadata.FindIdAsync(own, cancellationToken), cancellationToken).ConfigureAwait(false);
        }
    }

    /// <summary>Asks a Site for what the save needs before it sends anything.</summary>
    /// <exception cref="WriteBatchNotSentException">It did not get it, whatever the reason: SharePoint refuses, throttles or is too slow, or nobody can sign in.</exception>
    /// <exception cref="NotSetUpException">There is nothing to ask it with. To save again would not help, as a <see cref="SaveChangesException"/> would have it.</exception>
    private static async Task<T> AskAsync<T>(Func<Task<T>> ask, CancellationToken cancellationToken)
    {
        try
        {
            return await ask().ConfigureAwait(false);
        }
        catch (Exception failure) when (failure is not NotSetUpException)
        {
            // Nothing was sent, so a caller that has cancelled is told just that, also if this failed at the same moment.
            cancellationToken.ThrowIfCancellationRequested();
            throw new WriteBatchNotSentException(failure);
        }
    }

    /// <summary>
    /// The request that carries a change out, given the id of its List and the body of the columns it writes, if it writes any.
    /// What names the item, and the Item Version it is checked by, are the List Context's to know, so they are settled here.
    /// </summary>
    private static Func<Guid, string, WriteRequest> RequestOf(ListContext context, PendingChange change)
    {
        if (change.Kind == ChangeKind.Add)
        {
            return (list, body) => new WriteRequest.Add(list, body);
        }

        var site = context.SiteFor(change.Model.SiteRole);
        var itemId = ItemIdOf(change, site);

        // SharePoint cannot check the version of a recycle, and is asked not to by an overwrite.
        if (change.Kind == ChangeKind.Recycle)
        {
            return (list, _) => new WriteRequest.Recycle(list, itemId);
        }

        if (change.Overwrites)
        {
            return (list, body) => new WriteRequest.Overwrite(list, itemId, body);
        }

        var version = VersionOf(context, change, itemId, site);
        if (change.Kind == ChangeKind.Update)
        {
            return (list, body) => new WriteRequest.Update(list, itemId, version, body);
        }

        if (change.IsRecursive)
        {
            return (list, _) => new WriteRequest.Delete(list, itemId, version);
        }

        // The object may tell. If not, one that was read as another Entity on the List may have, which takes the id of the List to know.
        return change.Model.HoldsFolderContentType(change.Entity)
            ? throw FilesLost(change, site)
            : (list, _) => context.ItemVersions.WasReadAsFolder(list, itemId) ? throw FilesLost(change, site) : new WriteRequest.Delete(list, itemId, version);
    }

    /// <summary>The item an Update, recycle or permanent delete writes to.</summary>
    /// <exception cref="InvalidChangeException">The Entity has no <c>Id</c>.</exception>
    private static int ItemIdOf(PendingChange change, Uri site)
    {
        var model = change.Model;
        var itemId = model.IdOf(change.Entity);
        if (itemId > 0)
        {
            return itemId;
        }

        throw change.Refused(site, model.IdProperty.Name,
            $"its {model.IdProperty.Name} is {itemId}, so it names no item. " +
            (change.Kind == ChangeKind.Update
                ? "Add it to create the item, or update an Entity read from the List."
                : $"Only an item of the List can be removed: remove an Entity read from the List, or one carrying its {model.IdProperty.Name}."));
    }

    /// <summary>The Item Version of the item an Update or permanent delete is for, sent as <c>If-Match</c>.</summary>
    /// <exception cref="InvalidChangeException">
    /// It is unknown, or the Entity is another item, or was read only partly and the Update sends it whole.
    /// </exception>
    private static ItemVersion VersionOf(ListContext context, PendingChange change, int itemId, Uri site)
    {
        var model = change.Model;
        if (context.ItemVersions.KnownAs(change.Entity) is { } known && known != itemId)
        {
            throw change.Refused(site, model.IdProperty.Name,
                $"this List Context read or saved the object as item {known}, and '{model.Name}.{model.IdProperty.Name}' has been changed since. An object " +
                $"stays the item it is, and its Item Version says nothing of another. To {change.Kind.Verb()} item {itemId}, read it, or make a new object for it.");
        }

        if (context.ItemVersions.Find(model, change.Entity) is not { } version)
        {
            throw change.Refused(site, model.VersionProperty?.Name, UnknownVersion(change));
        }

        if (change.Kind == ChangeKind.Update && change.Columns.IsWhole && context.ItemVersions.WasReadPartly(change.Entity))
        {
            throw change.Refused(site, propertyName: null,
                "this List Context knows it only partly, from a Select that reads, or an Add that wrote, only some of its columns, so an Update of every " +
                "column would overwrite the others with what the instance holds instead. Name the columns to send, e.g. " +
                $"Update(entity, e => new {{ e.{(model.Columns.Count > 0 ? model.Columns[0].Property.Name : model.IdProperty.Name)} }}), " +
                "or read the item whole.");
        }

        return version;
    }

    /// <summary>
    /// The refusal of a permanent delete that would take the files in a folder or a document set along, unasked.
    /// The Item Version it is sent with is that of the folder alone, so SharePoint would delete files that somebody has changed since.
    /// </summary>
    private static InvalidOperationException FilesLost(PendingChange change, Uri site) =>
        change.Refused(site, propertyName: null,
            "it is a folder or a document set, so all its files would be lost with it, and none of them would be in the recycle bin. " +
            "Remove(entity, permanently: true, recursive: true) deletes it with all that is in it, and Remove(entity) moves all of that to the recycle bin instead.");

    /// <summary>The refusal of a permanent delete of an item that SharePoint has been asked about, and has not said whether it is a folder.</summary>
    private static InvalidOperationException KindUntold(PendingChange change, Uri site) =>
        change.Refused(site, propertyName: null,
            "SharePoint does not say whether it is a folder or a document set, whose files would all be lost with it. " +
            "Remove(entity, permanently: true, recursive: true) deletes it whatever it is, and Remove(entity) moves it to the recycle bin instead.");

    /// <summary>Why an Update or permanent delete is refused whose Item Version is unknown, and where it can have one from.</summary>
    private static string UnknownVersion(PendingChange change)
    {
        var (model, verb) = (change.Model, change.Kind.Verb());
        var (why, remedy) = model.VersionProperty is { } property
            ? ($", as '{model.Name}.{property.Name}' is {property.GetValue(change.Entity) ?? "null"}",
               "Set the property to the version the item was read with, or read the item again")
            : ("",
               $"Read the item, again if this List Context has read it before, and {verb} the object that this gives, or map a version property with " +
               "HasVersion and carry the version the item was read with");
        return $"its Item Version is unknown{why}, so SharePoint could not refuse the {change.Kind.Noun()} if someone changed the item since, and " +
            $"it is never sent without one. {remedy}" +
            (change.Kind == ChangeKind.Delete
                ? ", or recycle the item with Remove(entity), which needs no Item Version and can be undone"
                : ", or, to write whatever the item holds by now, name the columns and pass overwrite: true") +
            ".";
    }

    /// <summary>
    /// What an Add or Update writes, its values checked against its List's schema. The schema may be older than the List, so a
    /// change it refuses is refused only if the schema read again refuses it too. A change that is fine costs no request.
    /// </summary>
    /// <exception cref="InvalidOperationException">The change cannot be written.</exception>
    private static async Task<Payload.Written> PayloadAsync(
        ListContext context,
        PendingChange change,
        ListSchema schema,
        Uri site,
        Dictionary<(Uri Site, ListIdentity List), ListSchema> reread,
        CancellationToken cancellationToken)
    {
        var zone = change.Model.HasDays
            ? await AskAsync(() => context.Gateway.GetTimeZoneAsync(site, cancellationToken), cancellationToken).ConfigureAwait(false)
            : null;
        if (!reread.TryGetValue((site, change.Model.List), out var latest))
        {
            if (ItemPayload.Of(change, context.ItemVersions, schema, site, zone) is Payload.Written written)
            {
                return written;
            }

            latest = await AskAsync(() => context.Metadata.FindSchemaAgainAsync(change.Model, cancellationToken), cancellationToken).ConfigureAwait(false)
                ?? throw context.Metadata.Missing(change.Model);
            reread.Add((site, change.Model.List), latest);
        }

        return ItemPayload.Of(change, context.ItemVersions, latest, site, zone) switch
        {
            Payload.Written written => written,
            Payload.Refused refused => throw change.Refused(refused.Why),
            _ => throw new UnreachableException(),
        };
    }
}
