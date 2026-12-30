using System.Reflection;
using SharePoint.Lists.Gateway;
using SharePoint.Lists.Metadata;
using SharePoint.Lists.Modeling;
using SharePoint.Lists.Planning;
using SharePoint.Lists.Querying;

namespace SharePoint.Lists.Execution;

/// <summary>
/// Makes an Entity of a row, with the values <see cref="ColumnReader"/> reads of its columns, and navigation Entities of what its
/// Server Joins project. The materializers of one run share its <see cref="QueryItems"/>: an item reached through any
/// step or navigation is one instance across all rows, pages and Sites of the result (identity resolution).
/// </summary>
internal sealed class Materializer
{
    private readonly EntityModel _entity;
    private readonly Guid _list;
    private readonly ListSchema _schema;
    private readonly Uri _site;

    /// <summary>The navigation path from the query's Entity to those it makes; empty for the query's own.</summary>
    private readonly string _navigation;

    /// <summary>What it fills an item with from a row of its own List.</summary>
    private readonly Selection _selection;

    /// <summary>The items that its navigation path leads to.</summary>
    private readonly SelectedItems _items;

    /// <summary>Those that any path of the query leads to.</summary>
    private readonly QueryItems _all;
    private readonly SiteTimeZone? _zone;
    private readonly FailedFormulas _failed;
    private readonly ColumnReader _reader;
    private readonly List<(ServerJoin Join, IncludeNode Include, Materializer Related)> _joins = [];

    /// <summary>The Optional Columns the List lacks.</summary>
    private readonly HashSet<string> _lacking;

    /// <summary>Those of them that hold no lookup. A Server Join does not ask for these, nor does what is fetched after it, while the ids in a lookup are fetched all the same.</summary>
    private readonly string[] _notJoined;

    /// <summary>
    /// Creates a materializer for the Entity whose List a step reads, after checking that every mapped column and lookup
    /// column exists in the List's schema, unless it is an Optional Column.
    /// </summary>
    /// <param name="step">The step.</param>
    /// <param name="selection">What its items are filled with.</param>
    /// <param name="list">Its List, with its schema.</param>
    /// <param name="items">The items the run has met, shared by all its materializers.</param>
    /// <param name="zone">The Site's time zone, needed if the Entity, or one joined to it, has a property holding a day.</param>
    /// <param name="failed">Leaves out what formulas that fail give, for all materializers of the run.</param>
    public Materializer(QueryPlanStep step, Selection selection, ListMetadata list, QueryItems items, SiteTimeZone? zone, FailedFormulas failed)
        : this(selection, list, step.Navigation ?? string.Empty, items, zone, failed)
    {
        foreach (var lookup in step.Entity.Lookups.Where(l => l.IdProperty is not null).Concat(selection.NavigationIds).Concat(selection.Followed))
        {
            CheckLookupColumn(lookup);
        }
    }

    /// <summary>Creates a materializer for an Entity a Server Join projects, whose own lookup columns do not travel through the join.</summary>
    private Materializer(Selection selection, ListMetadata list, string navigation, QueryItems items, SiteTimeZone? zone, FailedFormulas failed)
    {
        var entity = selection.Entity;
        var (site, (id, _), schema) = list;
        _entity = entity;
        _list = id;
        _schema = schema;
        _site = site;
        _navigation = navigation;
        _selection = selection;
        _items = items.Of(selection);
        _all = items;
        _zone = zone;
        _failed = failed;
        _reader = new ColumnReader(entity, site, zone, failed);
        _lacking = entity.OptionalColumns.Where(column => entity.Lacks(column, schema)).ToHashSet(StringComparer.Ordinal);
        _notJoined = entity.Columns.Select(column => column.ColumnName).Where(_lacking.Contains).ToArray();
        if (entity.Columns.FirstOrDefault(c => schema.FindColumn(c.ColumnName) is null && !_lacking.Contains(c.ColumnName)) is { } missing)
        {
            throw entity.NoSuchColumn(missing, site);
        }

        if (entity.HasDays)
        {
            entity.CheckDays(schema, site);
        }
    }

    /// <summary>
    /// Fills the join's navigation from the projected values of each row, after checking the lookup column against
    /// this List's schema. The planner projected only Projectable Columns, with their types from the Referenced List's schema. Add a join
    /// continued with <c>ThenInclude</c> to the materializer this returns for its parent join.
    /// </summary>
    /// <param name="join">A join from this materializer's List.</param>
    /// <param name="referenced">The Referenced List, with its schema.</param>
    /// <returns>The materializer of the join's navigation Entities.</returns>
    public Materializer AddJoin(ServerJoin join, ListMetadata referenced)
    {
        CheckLookupColumn(join.Relationship);
        var related = new Materializer(join.Include?.Selection ?? Selection.Whole(join.Relationship.Referenced), referenced, join.Navigation, _all, _zone, _failed);

        // A join made only to filter leaves the navigation null.
        if (join.Include is { } include)
        {
            _joins.Add((join, include, related));
        }

        return related;
    }

    /// <summary>The item of a row of the Entity's own List, which nothing else in the query reaches, with the navigations of its Server Joins.</summary>
    public QueryItem Materialize(SharePointRow row, ItemPage page) => Fill(_items.New(row.Id), row, page);

    /// <summary>
    /// The item of a full row of its List, as the query or an In-Memory Join fetched it: the one this query already has, filled
    /// from the row, since a Server Join may have created it with its Projectable Columns only, or a new one, which every later
    /// reference to the item shares. That is so before it is filled: the row may lead back to it, through a lookup to the same List.
    /// </summary>
    public QueryItem Resolve(SharePointRow row, ItemPage page) => Fill(_items.Find(row.Id) ?? _items.Meet(row.Id), row, page);

    /// <summary>
    /// Merges a follow-up fetch's row into the item a Server Join found: its columns that are not Projectable Columns, and the
    /// ids in its own lookups.
    /// </summary>
    public void FillFollowUp(QueryItem item, SharePointRow row)
    {
        RememberKind(item, row);
        FillColumns(item, row);
    }

    /// <summary>
    /// Fills an item that a Server Join found, and that was changed since, from a row that holds all of it. The List Context goes on remembering the Item Version of the join, which is the
    /// one that the query's filter has seen: an Update is refused, as of any item that was changed since it was read.
    /// </summary>
    /// <param name="item">The item.</param>
    /// <param name="row">A row of its own List.</param>
    /// <exception cref="ItemChangedException">The query has gone on from the item by a navigation that leads elsewhere now.</exception>
    public void FillAnew(QueryItem item, SharePointRow row)
    {
        // To set a column may change what a navigation holds, so this comes first.
        if (!item.LedOnBy.All(navigation => LeadsAsBefore(item, navigation, row)))
        {
            throw Changed(item);
        }

        item.Version = ItemVersions.Of(row.Values);
        FillFollowUp(item, row);
    }

    /// <summary>Whether a navigation leads to the same by a row as the query went on to before. A row without the lookup does not tell.</summary>
    private bool LeadsAsBefore(QueryItem item, Relationship navigation, SharePointRow row) =>
        navigation switch
        {
            SingleLookupRelationship lookup => row.Values.ContainsKey(lookup.LookupColumn) && lookup.IdIn(row, lookup.LookupColumn, _site) == item.LedTo(lookup),
            LogicalRelationship { ReferencingKey: var key } => KeyComparer.ButForCase.Equals(KeyOf(row, key), key.ValueOf(item.Instance)),
            _ => false,
        };

    /// <summary>
    /// The value a row of the Entity's List holds for a Logical Relationship's key, converted as the key property is,
    /// e.g. a Number column's double to an int; <c>null</c> for none: an empty text key references nothing.
    /// </summary>
    public object? KeyOf(SharePointRow row, KeyProperty key) =>
        key.ColumnName == EntityModel.KeyColumnName
            ? row.Id
            : KeyProperty.ValueOrNone(_reader.Read(row.Values.GetValueOrDefault(key.ColumnName), key.Mapping, row.Id));

    /// <summary>
    /// Fills an item from a row of its List: its columns, with the Item Version they are of, unless the caller has the instance, and
    /// the navigations the row leads on by.
    /// </summary>
    /// <exception cref="ItemChangedException">The query has gone on from another version of the item.</exception>
    private QueryItem Fill(QueryItem item, SharePointRow row, ItemPage page)
    {
        page.Reach(_navigation, item);
        var version = ItemVersions.Of(row.Values);
        if (!item.IsCallers)
        {
            if (item.LedOnBy.Count > 0 && item.Version != version)
            {
                throw Changed(item);
            }

            _items.Remember(item, _site, _list, version, unread: []); // The query asks for every column that is mapped, whether or not the List is known to have it.
            FillColumns(item, row);
        }

        RememberKind(item, row);
        if (_selection.NavigationIds.Count > 0)
        {
            item.LookupIds = LookupIdsIn(row);
        }

        foreach (var (join, include, related) in _joins)
        {
            var referenced = related.MaterializeJoined(join, row, page);
            ThrowIfChanged(item, include, referenced, version);
            item.SetNavigation(include, referenced?.Instance);
        }

        return item;
    }

    /// <summary>
    /// Checks a navigation of an item that is about to be filled with where it leads at some Item Version. If the instance holds the columns of another, they have to say that it leads
    /// there too.
    /// </summary>
    /// <exception cref="ItemChangedException">They do not, or it cannot be told.</exception>
    private void ThrowIfChanged(QueryItem item, IncludeNode include, QueryItem? referenced, ItemVersion? version)
    {
        if (item.Version != version && !item.LeadsTo(include, referenced?.Instance))
        {
            throw Changed(item);
        }
    }

    private ItemChangedException Changed(QueryItem item) =>
        new($"Item {item.Id} of List {_entity.List} on Site {_site} was changed while a query read it, so that what the query found by its lookups or keys may not belong to what it " +
            "holds. Run the query again.");

    /// <summary>
    /// Has the List Context remember whether the item of a row is a folder. A Server Join does not tell that of an item it finds, so the item's own row does, also if
    /// the caller has the instance by then.
    /// </summary>
    private void RememberKind(QueryItem item, SharePointRow row)
    {
        if (row.IsFolder is { } isFolder)
        {
            _items.RememberKind(item, _list, isFolder);
        }
    }

    /// <summary>The ids a row's lookups hold, of those a <c>Select</c> reads the id of through their navigation.</summary>
    private int?[] LookupIdsIn(SharePointRow row)
    {
        var ids = new int?[_selection.NavigationIds.Count];
        for (var i = 0; i < ids.Length; i++) // Indexed, as in FillColumns: it may run once per row.
        {
            var lookup = _selection.NavigationIds[i];
            ids[i] = lookup.IdIn(row, lookup.LookupColumn, _site);
        }

        return ids;
    }

    /// <summary>
    /// Fills an item, whose Item Version is known by now, with the columns and lookup ids the selection reads of a row. Runs once per
    /// row, so it indexes the selection's lists: a <c>foreach</c> over an <see cref="IReadOnlyList{T}"/> allocates an enumerator
    /// every time.
    /// </summary>
    /// <remarks>
    /// What the instance has not been given yet is set, whatever its property gives. Only what it was given before is left alone where it is the same (<see cref="HeldValues"/>): a
    /// column that the query reads once more, and an id that a Server Join has filled the navigation of.
    /// </remarks>
    private void FillColumns(QueryItem item, SharePointRow row)
    {
        var instance = item.Instance;
        for (var i = 0; i < _selection.MultiLookupIds.Count; i++)
        {
            var multiLookup = _selection.MultiLookupIds[i];
            Set(multiLookup.IdProperty!, instance, _lacking.Contains(multiLookup.LookupColumn) ? null : multiLookup.IdsIn(row, _site), item.IsFilled);
        }

        for (var i = 0; i < _selection.Columns.Count; i++)
        {
            var column = _selection.Columns[i];
            row.Values.TryGetValue(column.ColumnName, out var value);
            Set(column.Property, instance, _reader.Read(value, column, row.Id), item.Has(column));
        }

        for (var i = 0; i < _selection.LookupIds.Count; i++)
        {
            var lookup = _selection.LookupIds[i];
            SetLookupId(item, lookup, lookup.IdIn(row, lookup.LookupColumn, _site));
        }

        if (_selection.Followed.Count > 0)
        {
            item.Followed = _selection.Followed.Select(lookup => (lookup, (IReadOnlyList<int>)lookup.IdsIn(row, _site))).ToList();
        }

        _items.RememberIds(item, _selection.MultiLookupIds);
        item.MarkFilled();
    }

    /// <summary>Sets a property to what was read for it.</summary>
    /// <param name="property">The property.</param>
    /// <param name="instance">The Entity.</param>
    /// <param name="value">What was read.</param>
    /// <param name="isAgain">Whether the instance may have been given that before.</param>
    private static void Set(PropertyInfo property, object instance, object? value, bool isAgain)
    {
        if (isAgain)
        {
            property.SetUnlessHeld(instance, value);
        }
        else
        {
            property.SetValue(instance, value);
        }
    }

    private void SetLookupId(QueryItem item, SingleLookupRelationship lookup, int? id)
    {
        var idProperty = lookup.IdProperty!;
        if (id is null && idProperty.PropertyType == typeof(int))
        {
            throw new InvalidOperationException(
                $"Lookup column '{lookup.LookupColumn}' of item {item.Id} in List {_entity.List} on Site {_site} is empty, " +
                $"but property '{_entity.Name}.{idProperty.Name}' of type {idProperty.PropertyType.Name} cannot hold null. Make the property nullable.");
        }

        Set(idProperty, item.Instance, id, item.IsFilled || item.FoundBy is not null);
    }

    /// <summary>
    /// The related item a row's Server Join found, with the navigations of the joins continued from it filled in turn, or
    /// <c>null</c> if it found none (LEFT join): the row references nothing, or an item that is gone. Its Item Version tells, as every
    /// item has one. The lookup keeps the id of an item that is deleted or in the recycle bin (verified on a tenant), and a related
    /// item's empty Text column projects as <c>null</c> too.
    /// </summary>
    private QueryItem? MaterializeJoined(ServerJoin join, SharePointRow row, ItemPage page)
    {
        if (ItemVersions.Of(row.Values, join.VersionField) is not { } version || join.Relationship.IdIn(row, join.IdField, _site) is not { } id)
        {
            return null;
        }

        var met = _items.Find(id);
        var item = met ?? MeetJoined(join, row, id, version);
        page.Reach(_navigation, item);

        // Even on an instance an earlier row or level created: it may have been reached by a path that did not
        // continue the join.
        foreach (var (child, include, related) in _joins)
        {
            var referenced = related.MaterializeJoined(child, row, page);
            ThrowIfChanged(item, include, referenced, version);
            if (referenced is not null && !item.IsCallers && child.Relationship.IdProperty is { } idProperty)
            {
                Set(idProperty, item.Instance, referenced.Id, isAgain: met is not null);
            }

            item.SetNavigation(include, referenced?.Instance);
        }

        return item;
    }

    /// <summary>An item a Server Join is the first to find, with the columns the join projects.</summary>
    private QueryItem MeetJoined(ServerJoin join, SharePointRow row, int id, ItemVersion version)
    {
        var item = _items.Meet(id, foundBy: join);

        // The version read in the same row as the projected columns: never newer than the values it guards.
        _items.Remember(item, _site, _list, version, _notJoined);
        for (var i = 0; i < join.Columns.Count; i++) // Indexed, as in FillColumns: it may run once per row.
        {
            var projected = join.Columns[i];
            row.Values.TryGetValue(projected.FieldName, out var value);
            projected.Column.Property.SetValue(item.Instance, _reader.ReadProjected(value, projected, id));
        }

        return item;
    }

    /// <summary>Checks the column a lookup follows against this List's schema, unless it is an Optional Column the List lacks.</summary>
    private void CheckLookupColumn(LookupRelationship lookup)
    {
        if (!_lacking.Contains(lookup.LookupColumn))
        {
            lookup.CheckColumn(_schema, _site);
        }
    }
}
