using System.Collections.Concurrent;
using System.Globalization;
using System.Reflection;
using System.Runtime.CompilerServices;
using PnP.Core.Model.SharePoint;
using SharePoint.Lists.Modeling;

namespace SharePoint.Lists;

/// <summary>
/// The Item Version of every instance a List Context materialized or saved, kept per instance (by reference), and on the
/// Entity's mapped version property if it has one: what an Update or permanent delete sends as <c>If-Match</c>. With it goes
/// which item of which List the instance is, since a version says nothing of another. It also remembers which instances hold only some of what
/// their item does, which an Update must not send whole, and the ids that multi-value lookups were read with, which it
/// must not send back, as they may lack a Hidden Reference. And it remembers which items are folders, which a permanent delete must
/// not take for any other, and which instances are none.
/// </summary>
/// <remarks>
/// Instances are held weakly, so a streamed query's Entities are not kept alive by the List Context. Of a folder only the id is kept. Queries
/// on one List Context may run concurrently; the tables are thread-safe.
/// </remarks>
internal sealed class ItemVersions
{
    /// <summary>
    /// The Site of the item that each instance was last read, added or updated as, by whichever List Context of the process. All of them share it, since the one that is given an object from
    /// another has not met it itself. Every step and save puts in the one <see cref="Uri"/> that it has, so an instance costs no object here.
    /// </summary>
    private static readonly ConditionalWeakTable<object, Uri> Sites = new();

    private readonly ConditionalWeakTable<object, KnownItem> _items = new();
    private readonly ConditionalWeakTable<object, object> _readPartly = new();
    private readonly ConditionalWeakTable<object, ReadLookups> _readLookups = new();

    /// <summary>The folders this List Context has read. They are kept by the ids of their List and themselves, and not by instance, since an item that is a folder is one whichever object names it, and stays one.</summary>
    private readonly ConcurrentDictionary<(Guid List, int Id), bool> _folders = new();

    /// <summary>
    /// The Item Version of an instance: what its mapped version property holds, or, for an Entity without one, what this List
    /// Context remembers for it. <c>null</c> if it is unknown, e.g. for an instance the caller created. A property that holds none
    /// (<c>null</c>, 0 or less) says so too, also of an instance that this List Context read: the version it was read with may be
    /// newer than the one that got lost, and would let an Update overwrite what was changed in between.
    /// </summary>
    /// <param name="entity">The Entity the instance is one of, which its class may be derived from.</param>
    /// <param name="instance">The instance.</param>
    public ItemVersion? Find(EntityModel entity, object instance)
    {
        ArgumentNullException.ThrowIfNull(instance);
        if (entity.VersionProperty is { } property)
        {
            return property.GetValue(instance) is int held and > 0 ? new ItemVersion(held) : null;
        }

        return _items.TryGetValue(instance, out var known) ? known.Version : null;
    }

    /// <summary>
    /// The id of the item that this List Context last read, added or updated an instance as, whichever id the instance holds by
    /// now; <c>null</c> if it did none of these.
    /// </summary>
    public int? KnownAs(object instance) => _items.TryGetValue(instance, out var known) ? known.Id : null;

    /// <summary>
    /// Whether this List Context last read, added or updated an instance as an item of another List than this: that has been made again since, or another has its title by now. The instance's
    /// id, and mostly its Item Version too, are those of some other item there.
    /// </summary>
    /// <param name="instance">The instance.</param>
    /// <param name="list">The id of the List that a change of the instance would go to.</param>
    public bool IsOfAnotherList(object instance, Guid list) => _items.TryGetValue(instance, out var known) && known.List is { } itsOwn && itsOwn != list;

    /// <summary>
    /// The Site of the item that an instance was last read, added or updated as, if that is another than this: its id is that of some other item here. <c>null</c> if it is this one, or if no
    /// List Context of the process has met the instance, as one that a form brings back.
    /// </summary>
    /// <param name="instance">The instance.</param>
    /// <param name="site">The Site that a change of the instance would go to.</param>
    public static Uri? OtherSiteOf(object instance, Uri site) => Sites.TryGetValue(instance, out var itsOwn) && !IsSame(itsOwn, site) ? itsOwn : null;

    /// <summary>SharePoint takes the address of a Site in upper and lower case, and an application may write it with a slash at its end.</summary>
    private static bool IsSame(Uri one, Uri other) =>
        one == other || string.Equals(one.GetLeftPart(UriPartial.Path).TrimEnd('/'), other.GetLeftPart(UriPartial.Path).TrimEnd('/'), StringComparison.OrdinalIgnoreCase);

    /// <summary>
    /// Whether an instance was read without an Optional Column that its List may have: the query went by the columns that the List had before, and did not ask for it. Then an empty property
    /// says nothing of the item.
    /// </summary>
    public bool WasReadWithout(object instance, string columnName) => _items.TryGetValue(instance, out var known) && known.Unread.Contains(columnName);

    /// <summary>
    /// Remembers that this List Context knows an instance only partly, as a <c>Select</c> made it, or it was added naming only some of its
    /// columns: the others hold defaults, not the item's values, so an Update of the whole instance would overwrite them.
    /// </summary>
    public void RecordReadPartly(object instance)
    {
        ArgumentNullException.ThrowIfNull(instance);
        _readPartly.AddOrUpdate(instance, instance);
    }

    /// <summary>Remembers that this List Context knows all of an instance, since an Add wrote every column from it, whatever it was read from before.</summary>
    public void RecordWhole(object instance) => _readPartly.Remove(instance);

    /// <summary>
    /// Remembers an instance that a <c>Select</c> made itself: read only partly, and as the item whose id the selector gave it, if
    /// it gave it one. Its version is what the selector put into its mapped version property.
    /// </summary>
    /// <param name="entity">The Entity the instance is one of.</param>
    /// <param name="instance">The instance.</param>
    /// <param name="site">The Site of the Entity's List.</param>
    /// <param name="list">The id that the Entity's List is known by; <c>null</c> if the query has not looked for it.</param>
    public void RecordMade(EntityModel entity, object instance, Uri site, Guid? list)
    {
        RecordReadPartly(instance);
        if (entity.IdOf(instance) is > 0 and var id)
        {
            _items.AddOrUpdate(instance, new KnownItem(list, id, Version: null, Unread: []));
            Sites.AddOrUpdate(instance, site);
        }
    }

    /// <summary>Whether this List Context knows an instance only partly, as a <c>Select</c> made it, or it was added naming only some of its columns.</summary>
    public bool WasReadPartly(object instance) => _readPartly.TryGetValue(instance, out _);

    /// <summary>Remembers that an item is a folder, as a document set is too.</summary>
    /// <param name="list">The id of its List.</param>
    /// <param name="itemId">The item's id.</param>
    public void RecordFolder(Guid list, int itemId) => _folders[(list, itemId)] = true;

    /// <summary>
    /// Whether this List Context has read an item as a folder, or a document set, by whichever Entity on its List. If not, the item may still be one that it has not read.
    /// </summary>
    /// <param name="list">The id of its List.</param>
    /// <param name="itemId">The item's id.</param>
    public bool WasReadAsFolder(Guid list, int itemId) => _folders.ContainsKey((list, itemId));

    /// <summary>
    /// Remembers that the item which an instance was read as is no folder. That is kept with the instance, and not by the item's id like a folder: there are few folders, and nothing should
    /// grow with every item that a query streams.
    /// </summary>
    public void RecordNoFolder(object instance)
    {
        if (_items.TryGetValue(instance, out var known))
        {
            known.IsNoFolder = true;
        }
    }

    /// <summary>Whether this List Context has read the item that an instance names now, by that instance, and it was no folder. If not, nobody knows whether it is one.</summary>
    /// <param name="instance">The instance.</param>
    /// <param name="list">The id of its List.</param>
    /// <param name="itemId">The item's id.</param>
    public bool WasReadAsNoFolder(object instance, Guid list, int itemId) =>
        _items.TryGetValue(instance, out var known) && known.IsNoFolder && known.List == list && known.Id == itemId;

    /// <summary>
    /// Remembers the item an instance was read, added or updated as, and its Item Version, and sets its mapped version property if
    /// it has one.
    /// </summary>
    /// <param name="entity">The Entity the instance is one of.</param>
    /// <param name="instance">The instance.</param>
    /// <param name="site">The Site of the item's List.</param>
    /// <param name="list">The id of the item's List.</param>
    /// <param name="itemId">The item's id.</param>
    /// <param name="version">The Item Version; <c>null</c> if it is unknown.</param>
    /// <param name="unread">The Optional Columns that it was read without, since the List lacked them as far as was known.</param>
    public void Record(EntityModel entity, object instance, Uri site, Guid list, int itemId, ItemVersion? version, IReadOnlyCollection<string> unread)
    {
        ArgumentNullException.ThrowIfNull(instance);
        SetVersion(entity, instance, version);
        _items.AddOrUpdate(instance, new KnownItem(list, itemId, version, unread));
        Sites.AddOrUpdate(instance, site);
    }

    /// <summary>
    /// Remembers the item an instance was added or updated as, and the Item Version the change gave that. If its multi-value
    /// lookups were read at the version before, those the change did not write are still as they were read.
    /// </summary>
    /// <param name="entity">The Entity the instance is one of.</param>
    /// <param name="instance">The instance.</param>
    /// <param name="site">The Site of the item's List.</param>
    /// <param name="list">The id of the item's List.</param>
    /// <param name="itemId">The item's id.</param>
    /// <param name="version">The Item Version; <c>null</c> after an overwrite, whose answer does not tell.</param>
    /// <param name="written">The internal names of the columns the change wrote.</param>
    public void RecordSaved(EntityModel entity, object instance, Uri site, Guid list, int itemId, ItemVersion? version, IReadOnlySet<string> written)
    {
        var isNoFolder = WasReadAsNoFolder(instance, list, itemId);
        IReadOnlyCollection<string> unread = _items.TryGetValue(instance, out var known) && known.Unread.Count > 0 ? known.Unread.Where(column => !written.Contains(column)).ToList() : [];
        Record(entity, instance, site, list, itemId, version, unread);
        if (isNoFolder)
        {
            RecordNoFolder(instance);
        }

        if (version is { } saved && ReadOf(entity, instance) is { } read && read.Version.Next == saved)
        {
            _readLookups.AddOrUpdate(instance, read with
            {
                Version = saved,
                Ids = read.Ids.Where(ids => !written.Contains(ids.Lookup.LookupColumn)).ToList(),
            });
        }
    }

    /// <summary>
    /// Remembers the ids an instance's multi-value lookups were just read with, as those of its item at the Item Version known for it:
    /// a copy, since the caller may change the list the instance holds. Without a version there is nothing to hold an Update's to.
    /// </summary>
    public void RecordIds(EntityModel entity, object instance, IReadOnlyList<MultiLookupRelationship> lookups)
    {
        if (Find(entity, instance) is not { } version)
        {
            return;
        }

        var ids = new (MultiLookupRelationship, int[])[lookups.Count];
        for (var i = 0; i < ids.Length; i++)
        {
            ids[i] = (lookups[i], lookups[i].IdsOf(instance).ToArray());
        }

        _readLookups.AddOrUpdate(instance, new ReadLookups(entity.IdOf(instance), version, ids));
    }

    /// <summary>
    /// Whether a property holds the ids of a multi-value lookup as they were read, of the item and at the Item Version that an Update
    /// of the instance is for. SharePoint refuses the Update if the item has moved on, so one that leaves the lookup out leaves it as
    /// it was read, Hidden References included.
    /// </summary>
    public bool HoldsIdsAsRead(EntityModel entity, object instance, PropertyInfo property) =>
        ReadOf(entity, instance) is { } read &&
        read.Version == Find(entity, instance) &&
        read.Ids.Any(ids => ids.Lookup.IdProperty == property && ids.Lookup.IdsOf(instance).SequenceEqual(ids.Read));

    /// <summary>What was read of the lookups of the item an instance names; <c>null</c> if nothing was, or if it has been given another id since.</summary>
    private ReadLookups? ReadOf(EntityModel entity, object instance) =>
        _readLookups.TryGetValue(instance, out var read) && read.ItemId == entity.IdOf(instance) ? read : null;

    /// <summary>
    /// Forgets the Item Version of an instance whose item was recycled or deleted, and clears its mapped version property if it
    /// has one. An instance that was read as an item is that item still, and no other.
    /// </summary>
    public void Forget(EntityModel entity, object instance)
    {
        ArgumentNullException.ThrowIfNull(instance);
        SetVersion(entity, instance, null);
        if (_items.TryGetValue(instance, out var known))
        {
            _items.AddOrUpdate(instance, known with { Version = null });
        }
    }

    /// <summary>Sets an instance's mapped version property, if it has one: to <c>null</c>, or 0 for an <c>int</c>, if the version is unknown.</summary>
    private static void SetVersion(EntityModel entity, object instance, ItemVersion? version)
    {
        if (entity.VersionProperty is { } property)
        {
            int? unknown = property.PropertyType == typeof(int) ? 0 : null;
            property.SetUnlessHeld(instance, version?.Value ?? unknown);
        }
    }

    /// <summary>
    /// The Item Version a row's <c>owshiddenversion</c> field, or the field a Server Join projects it as, holds; <c>null</c>
    /// if the row has none. PnP.Core returns it read directly as an <c>int</c>, and projected as a lookup value holding
    /// the version as text (verified against a live tenant); anything else throws rather than guessing.
    /// </summary>
    public static ItemVersion? Of(IReadOnlyDictionary<string, object?> values, string field = EntityModel.VersionColumnName)
    {
        values.TryGetValue(field, out var value);
        return value switch
        {
            null => null,
            int version => new ItemVersion(version),
            long or double or decimal => new ItemVersion(Convert.ToInt32(value, CultureInfo.InvariantCulture)),
            IFieldLookupValue { LookupId: <= 0 } => null, // Its LookupValue must not be read: on an empty lookup it throws.
            IFieldLookupValue { LookupValue: var text } when ItemVersion.Parse(text) is { } projected => projected,
            string text when ItemVersion.Parse(text) is { } parsed => parsed,
            _ => throw new InvalidOperationException(
                $"Field '{field}' holds a value of type {value.GetType().Name} " +
                "that is not an Item Version. Please report this."),
        };
    }

    /// <summary>The item an instance was last read, added or updated as, by the ids of its List and itself, and its Item Version then. The List and the version may be unknown.</summary>
    /// <param name="List">The id of its List.</param>
    /// <param name="Id">Its own.</param>
    /// <param name="Version">The Item Version.</param>
    /// <param name="Unread">The Optional Columns of which nobody knows what the item holds: the instance was read without them, and no change has written them since.</param>
    private sealed record KnownItem(Guid? List, int Id, ItemVersion? Version, IReadOnlyCollection<string> Unread)
    {
        /// <summary>Whether the item's own row has said that it is no folder. It comes after the rest, also on an instance that a Server Join has made long before. An item never becomes one.</summary>
        public bool IsNoFolder { get; set; }
    }

    /// <summary>
    /// The ids an item's multi-value lookups were read with at one of its Item Versions. That is true of the item at that version
    /// whatever happens to it later, so nothing outdates it.
    /// </summary>
    private sealed record ReadLookups(int ItemId, ItemVersion Version, IReadOnlyList<(MultiLookupRelationship Lookup, int[] Read)> Ids);
}
