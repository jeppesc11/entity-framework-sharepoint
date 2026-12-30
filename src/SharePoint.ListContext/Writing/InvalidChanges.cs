using System.Collections;
using System.Reflection;
using SharePoint.Lists.Modeling;

namespace SharePoint.Lists.Writing;

/// <summary>
/// Refuses, before any request, the Pending Changes the model alone can tell are wrong. What needs the List's
/// schema, such as a required column left empty or a value that is not among a Choice column's choices, is refused by
/// <see cref="WrittenValues"/> once the schema is read, still before anything is sent. Rules SharePoint owns, such as
/// unique columns, lengths and column validation, are left to SharePoint, which reports a refused change on its own.
/// </summary>
internal static class InvalidChanges
{
    /// <exception cref="InvalidChangeException">A change is invalid; the message names its Entity, item and property.</exception>
    public static void ThrowIfAny(ListContext context, IReadOnlyList<PendingChange> queue)
    {
        foreach (var change in queue)
        {
            var site = context.SiteFor(change.Model.SiteRole);
            if (change.Kind == ChangeKind.Add)
            {
                ThrowIfIdSet(change, site);
            }
            else if (ItemVersions.OtherSiteOf(change.Entity, site) is { } other)
            {
                throw OfAnotherSite(change, site, other);
            }

            if (change.WritesColumns)
            {
                ThrowIfSystemColumnNamed(change, site);
                ThrowIfNavigationDisagrees(change, site);
            }
        }
    }

    /// <summary>
    /// Two changes for one item in one save: SharePoint would carry out both, in order, so which one wins would depend on
    /// the order, and the second would be refused as a Version Conflict or for an item that is gone. Those of one object that
    /// are one change are so already when a save begins (<see cref="PendingChanges"/>).
    /// </summary>
    /// <typeparam name="TList">What tells one List of a Site from another: its name in the model, and once the Lists are resolved, its id, since Entities may name one List in several ways.</typeparam>
    /// <param name="changes">The changes, each with its Site and its List there.</param>
    /// <exception cref="InvalidChangeException">Two are for one item; the message names it.</exception>
    public static void ThrowIfTwoForOneItem<TList>(IEnumerable<(PendingChange Change, Uri Site, TList List)> changes)
    {
        var byInstance = new Dictionary<object, PendingChange>(ReferenceEqualityComparer.Instance);
        var byItem = new Dictionary<(Uri Site, TList List, int Id), PendingChange>();
        foreach (var (change, site, list) in changes)
        {
            if (!byInstance.TryAdd(change.Entity, change))
            {
                throw TwoChanges(byInstance[change.Entity], change, site);
            }

            // An item is named by its id in its List on its Site. An Add names no item yet; a change without an id is
            // refused when it is planned.
            var id = change.Model.IdOf(change.Entity);
            if (change.Kind != ChangeKind.Add && id > 0 && !byItem.TryAdd((site, list, id), change))
            {
                throw TwoChanges(byItem[(site, list, id)], change, site);
            }
        }
    }

    /// <summary>The refusal of a change of an object that belongs to another List than the one it is registered for.</summary>
    /// <param name="change">The change.</param>
    /// <param name="own">The Entity that the object is, by its own class.</param>
    /// <param name="site">The Site of the List that the change is registered for.</param>
    /// <param name="ownSite">The Site of the List that the object belongs to.</param>
    public static InvalidChangeException OfAnotherList(PendingChange change, EntityModel own, Uri site, Uri ownSite) =>
        new(change.Entity, propertyName: null, change.MessageOf(site,
            $"the object is a {own.Name}, whose items are in List {own.List} on Site {ownSite}, where an id is that of another item. It belongs to ListSet<{own.Name}>. " +
            "The change stays registered, so call DiscardPendingChange(entity) first, and then register it there. If an item of List " +
            $"{change.Model.List} is meant, register an object of class {change.Model.Name} itself."));

    /// <summary>
    /// The refusal of a change of an object that is an item on another Site. Lists that are alike have other items under the same ids there, mostly in the same version, so SharePoint would
    /// make the change to one that nobody meant, without an error. An Add is fine: it makes an item of its own.
    /// </summary>
    private static InvalidOperationException OfAnotherSite(PendingChange change, Uri site, Uri other) =>
        change.Refused(site, propertyName: null,
            $"the object was read or saved as an item on Site {other}, and its id is that of another item here. To {change.Kind.Verb()} that item, use a List Context for its Site. To " +
            $"{change.Kind.Verb()} the one here, read it with this List Context, or make a new object with its id.");

    /// <summary>
    /// An Update naming a system column, which SharePoint sets itself. A whole Add or Update leaves them out, so an Entity
    /// may map them to read them.
    /// </summary>
    private static void ThrowIfSystemColumnNamed(PendingChange change, Uri site)
    {
        foreach (var written in change.Columns.Of(change.Model).Where(c => WrittenColumns.IsSystemColumn(c.ColumnName)))
        {
            throw change.Refused(site, written.Property.Name,
                $"property '{change.Model.Name}.{written.Property.Name}' maps the system column '{written.ColumnName}', which SharePoint sets " +
                $"itself and the library never writes. Leave it out of the columns the {change.Kind} names; an {change.Kind} naming no columns leaves it out.");
        }
    }

    /// <summary>
    /// Navigations are never saved: a Relationship is written through its id property (a lookup's <c>CustomerId</c>, a
    /// multi-value lookup's <c>CategoryIds</c>) or its referencing key (<c>ClientNumber</c>). A navigation the change would
    /// leave contradicting what is written makes it ambiguous which item the change points at, so it is refused; one that
    /// agrees, or is null, is ignored. So is an empty collection navigation, which may be one the Entity initializes, and
    /// a navigation whose id or key property an Update does not write, e.g. because it names other columns. An Add of a
    /// lookup navigation whose Relationship has no id property is refused: the Relationship could not be written at all.
    /// </summary>
    private static void ThrowIfNavigationDisagrees(PendingChange change, Uri site)
    {
        foreach (var relationship in change.Model.Relationships)
        {
            if (relationship.HeldBy(change.Entity) is { } navigation && RefusalOf(change, site, relationship, navigation) is { } refusal)
            {
                throw refusal;
            }
        }
    }

    /// <summary>The refusal of a change for where one of its navigations points; <c>null</c> if that is fine, or ignored.</summary>
    private static InvalidOperationException? RefusalOf(PendingChange change, Uri site, Relationship relationship, object navigation) =>
        relationship switch
        {
            LookupRelationship { IdProperty: null } lookup => Lost(change, site, lookup, navigation),
            SingleLookupRelationship { IdProperty: { } id } lookup => Disagreement(change, site, lookup, id, navigation),
            MultiLookupRelationship { IdProperty: { } ids } lookup => Disagreement(change, site, lookup, ids, ((IEnumerable)navigation).Cast<object>()),
            LogicalRelationship logical => Disagreement(change, site, logical, navigation),
            _ => null,
        };

    private static InvalidOperationException? Disagreement(
        PendingChange change, Uri site, SingleLookupRelationship lookup, PropertyInfo idProperty, object navigation)
    {
        if (!change.Columns.Writes(change.Model, idProperty))
        {
            return null;
        }

        var id = (int?)idProperty.GetValue(change.Entity);
        var referenced = lookup.Referenced.IdOf(navigation);
        if (referenced > 0 && referenced == id)
        {
            return null;
        }

        return Disagrees(change, site, lookup, idProperty, id is { } value ? $"item {value}" : "no item (null)", Points(lookup.Referenced, referenced));
    }

    private static InvalidOperationException? Disagreement(
        PendingChange change, Uri site, MultiLookupRelationship lookup, PropertyInfo idsProperty, IEnumerable<object> navigation)
    {
        if (!change.Columns.Writes(change.Model, idsProperty))
        {
            return null;
        }

        var referenced = navigation.Select(lookup.Referenced.IdOf).ToList();
        var ids = lookup.IdsOf(change.Entity).ToHashSet();
        var notYetAdded = referenced.Exists(id => id <= 0);
        if (referenced.Count == 0 || (!notYetAdded && ids.SetEquals(referenced)))
        {
            return null;
        }

        return Disagrees(change, site, lookup, idsProperty,
            ids.Count == 0 ? "no items" : $"items {string.Join(", ", ids)}",
            notYetAdded
                ? $"{lookup.Referenced.Name} items, one of them not yet added (its {lookup.Referenced.IdProperty.Name} is 0)"
                : $"{lookup.Referenced.Name} items {string.Join(", ", referenced)}");
    }

    private static InvalidOperationException? Disagreement(PendingChange change, Uri site, LogicalRelationship logical, object navigation)
    {
        var (written, referencedKey) = (logical.ReferencingKey.Property, logical.ReferencedKey.Property);
        if (written == change.Model.IdProperty || !change.Columns.Writes(change.Model, written))
        {
            return null;
        }

        var key = logical.ReferencingKey.ValueOf(change.Entity);
        var referenced = logical.ReferencedKey.ValueOf(navigation);
        var points = Points(logical.Referenced, logical.Referenced.IdOf(navigation));

        // A key onto the item id: the referenced item has none until it is added, whatever the key says.
        if (referencedKey == logical.Referenced.IdProperty)
        {
            return referenced is int and > 0 && Equals(key, referenced) ? null : Disagrees(change, site, logical, written, key is null ? "no item (null)" : $"item {key}", points);
        }

        // Two keys that are one on some Site may be so on this one: then a query gave the Entity the item that it is saved with.
        if (KeyComparer.OnSomeSite.Equals(key, referenced))
        {
            return null;
        }

        // A key may be personal, such as an e-mail address. So the two are not told, but how they differ.
        var keyName = $"'{logical.Referenced.Name}.{referencedKey.Name}'";
        return referenced is null
            ? Disagrees(change, site, logical, written, "a key", $"{points}, whose {keyName} is null")
            : Disagrees(change, site, logical, written, key is null ? "no key (null)" : $"another key than its {keyName}", points);
    }

    private static string Points(EntityModel referenced, int id) =>
        id > 0 ? $"{referenced.Name} item {id}" : $"a {referenced.Name} not yet added (its {referenced.IdProperty.Name} is {id})";

    private static InvalidOperationException Disagrees(
        PendingChange change, Uri site, Relationship relationship, PropertyInfo written, string writes, string points)
    {
        var model = change.Model;
        return change.Refused(site, relationship.Navigation.Name,
            $"navigation '{relationship}' points at {points}, but '{model.Name}.{written.Name}', which the change writes, names {writes}. " +
            $"Navigations are never saved: the Relationship is written from '{model.Name}.{written.Name}' alone, so the change would not " +
            $"point where the navigation does. Set '{model.Name}.{written.Name}' to the item meant, and the navigation to null or to that " +
            "item; an item not yet added must be saved first, so it has its id.");
    }

    /// <summary>The refusal of an Add whose lookup navigation points somewhere, though its Relationship has no id property to write it from.</summary>
    private static InvalidOperationException? Lost(PendingChange change, Uri site, LookupRelationship lookup, object navigation)
    {
        var column = lookup.LookupColumn;
        if (change.Kind != ChangeKind.Add || change.Model.ReadOnlyColumns.Contains(column))
        {
            return null;
        }

        if (lookup.HoldsSeveral && !((IEnumerable)navigation).Cast<object>().Any())
        {
            return null;
        }

        var name = lookup.Navigation.Name;
        var (points, declaration) = lookup.HoldsSeveral
            ? ($"{lookup.Referenced.Name} items", $"HasMany(e => e.{name}).ViaLookup(\"{column}\", e => e.{name}Ids)")
            : ($"a {lookup.Referenced.Name}", $"HasOne(e => e.{name}).ViaLookup(\"{column}\", e => e.{name}Id)");
        return change.Refused(site, name,
            $"navigation '{lookup}' points at {points}, but navigations are never saved, and the Relationship " +
            $"has no id property to write lookup column '{column}' from, so the item would be added without it. Map the id property, " +
            $"e.g. {declaration}, and set it; or set the navigation to null to add the item without it.");
    }

    /// <summary>
    /// The refusal of two changes for one item. What it says to do depends on whether they are of one object, since discarding drops all
    /// that is registered for an object.
    /// </summary>
    private static InvalidOperationException TwoChanges(PendingChange first, PendingChange second, Uri site)
    {
        var model = second.Model;
        var id = model.IdOf(second.Entity);
        var item = id > 0 ? $"{model.Name} item {id}" : $"the same new {model.Name}";
        var (registeredFor, whatToDo) = ReferenceEquals(first.Entity, second.Entity)
            ? ("one object",
               "DiscardPendingChange(entity) drops all that is registered for the object: call it, and then register the one change that should be made")
            : ("two objects",
               "Keep the one that should be made, and drop the other: call DiscardPendingChange(entity) with the object it is registered for");
        var why = ReferenceEquals(first.Entity, second.Entity) && first.WhyApart(second) is { } reason ? $"{reason}. " : "";
        return new InvalidChangeException(second.Entity, propertyName: null,
            $"Cannot save two changes for {item} in List {model.List} on Site {site} in one SaveChangesAsync: {first.Noun} and {second.Noun}, " +
            $"registered for {registeredFor}. {why}One save makes one change per item. {whatToDo}. Nothing was sent.");
    }

    /// <summary>SharePoint gives a new item its id: an Entity that already has one names an item that exists, or another List's.</summary>
    private static void ThrowIfIdSet(PendingChange change, Uri site)
    {
        var model = change.Model;
        var id = model.IdOf(change.Entity);
        if (id != 0)
        {
            throw change.Refused(site, model.IdProperty.Name,
                $"its '{model.Name}.{model.IdProperty.Name}' is {id}, but SharePoint gives a new item its id. To change item {id}, Update the Entity instead; to add a copy of it, set " +
                $"{model.IdProperty.Name} to 0.");
        }
    }
}
