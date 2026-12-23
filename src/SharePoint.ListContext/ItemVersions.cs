using System.Globalization;
using System.Reflection;
using System.Runtime.CompilerServices;
using PnP.Core.Model.SharePoint;
using SharePoint.Lists.Modeling;

namespace SharePoint.Lists;

/// <summary>
/// The Item Version of every instance a List Context materialized or saved, kept per instance (by reference), and on the
/// Entity's mapped version property if it has one: what an Update or permanent delete sends as <c>If-Match</c>. It also
/// remembers which instances were read only partly, through a <c>Select</c>, which an Update must not send whole, and the ids
/// that multi-value lookups were read with, which it must not send back, as they may lack a Hidden Reference.
/// </summary>
/// <remarks>
/// Instances are held weakly, so a streamed query's Entities are not kept alive by the List Context. Queries on one List
/// Context may run concurrently; the tables are thread-safe.
/// </remarks>
internal sealed class ItemVersions
{
    private readonly ConditionalWeakTable<object, StrongBox<ItemVersion>> _versions = new();
    private readonly ConditionalWeakTable<object, object> _readPartly = new();
    private readonly ConditionalWeakTable<object, ReadLookups> _readLookups = new();

    /// <summary>
    /// The Item Version of an instance: its mapped version property's, if that holds one, else the one this List
    /// Context remembers for it. <c>null</c> if neither knows it, e.g. for an instance the caller created.
    /// </summary>
    /// <param name="entity">The Entity the instance is one of, which its class may be derived from.</param>
    /// <param name="instance">The instance.</param>
    public ItemVersion? Find(EntityModel entity, object instance)
    {
        ArgumentNullException.ThrowIfNull(instance);
        if (entity.VersionProperty?.GetValue(instance) is int mapped and > 0)
        {
            return new ItemVersion(mapped);
        }

        return _versions.TryGetValue(instance, out var remembered) ? remembered.Value : null;
    }

    /// <summary>
    /// Remembers that this List Context read an instance only partly, through a <c>Select</c> that reads only some of its
    /// columns, or added it naming only some: the others hold defaults, not the item's values, so an Update of the whole instance would overwrite them.
    /// </summary>
    public void RecordReadPartly(object instance)
    {
        ArgumentNullException.ThrowIfNull(instance);
        _readPartly.AddOrUpdate(instance, instance);
    }

    /// <summary>Whether this List Context read an instance only partly, or added it naming only some of its columns.</summary>
    public bool WasReadPartly(object instance) => _readPartly.TryGetValue(instance, out _);

    /// <summary>Remembers an instance's Item Version, and sets its mapped version property if it has one.</summary>
    public void Record(EntityModel entity, object instance, ItemVersion version)
    {
        ArgumentNullException.ThrowIfNull(instance);
        entity.VersionProperty?.SetValue(instance, version.Value);
        _versions.AddOrUpdate(instance, new StrongBox<ItemVersion>(version));
    }

    /// <summary>
    /// Remembers the Item Version an Add or Update gave an instance's item. If its multi-value lookups were read at the version
    /// before, those the change did not write are still as they were read.
    /// </summary>
    /// <param name="entity">The Entity the instance is one of.</param>
    /// <param name="instance">The instance.</param>
    /// <param name="version">The Item Version.</param>
    /// <param name="written">The internal names of the columns the change wrote.</param>
    public void RecordSaved(EntityModel entity, object instance, ItemVersion version, IReadOnlySet<string> written)
    {
        Record(entity, instance, version);
        if (ReadOf(entity, instance) is { } read && read.Version.Next == version)
        {
            _readLookups.AddOrUpdate(instance, read with
            {
                Version = version,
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
    /// Forgets an instance's Item Version, and clears its mapped version property if it has one: its item was recycled or
    /// deleted, or overwritten without a version check, so the version known is no longer the item's.
    /// </summary>
    public void Forget(EntityModel entity, object instance)
    {
        ArgumentNullException.ThrowIfNull(instance);
        if (entity.VersionProperty is { } property)
        {
            property.SetValue(instance, property.PropertyType == typeof(int) ? 0 : null);
        }

        _versions.Remove(instance);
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
                $"Field '{field}' holds the {value.GetType().Name} '{(value is IFieldLookupValue lookup ? lookup.LookupValue : value)}', " +
                "which is not an Item Version. Please report this."),
        };
    }

    /// <summary>
    /// The ids an item's multi-value lookups were read with at one of its Item Versions. That is true of the item at that version
    /// whatever happens to it later, so nothing outdates it.
    /// </summary>
    private sealed record ReadLookups(int ItemId, ItemVersion Version, IReadOnlyList<(MultiLookupRelationship Lookup, int[] Read)> Ids);
}
