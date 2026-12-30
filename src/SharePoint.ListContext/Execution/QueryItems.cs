using SharePoint.Lists.Modeling;
using SharePoint.Lists.Planning;
using SharePoint.Lists.Querying;

namespace SharePoint.Lists.Execution;

/// <summary>The items one run of a query has met, by the navigation paths that lead to them.</summary>
/// <param name="versions">The List Context's Item Versions.</param>
internal sealed class QueryItems(ItemVersions versions)
{
    /// <summary>Paths that share instances have the same object as their Selection (<see cref="SharedItems"/>).</summary>
    private readonly Dictionary<Selection, SelectedItems> _selected = new(ReferenceEqualityComparer.Instance);

    /// <summary>Where the navigations of the items lead that the <c>Select</c> alone goes by.</summary>
    public UnfilledNavigations Unfilled { get; } = new();

    /// <summary>The items that the paths with a Selection lead to.</summary>
    public SelectedItems Of(Selection selection)
    {
        if (!_selected.TryGetValue(selection, out var items))
        {
            _selected.Add(selection, items = new SelectedItems(selection, versions, Unfilled));
        }

        return items;
    }
}

/// <summary>
/// The items that one navigation path of a query leads to, or several that share instances. Each is one instance, however it is reached: across
/// rows, pages, steps, navigations and Sites (identity resolution). It also has the List Context remember what each instance was read as.
/// </summary>
/// <param name="selection">What the query reads of them.</param>
/// <param name="versions">The List Context's Item Versions.</param>
/// <param name="unfilled">Where their navigations lead that the <c>Select</c> alone goes by.</param>
internal sealed class SelectedItems(Selection selection, ItemVersions versions, UnfilledNavigations unfilled)
{
    private readonly EntityModel _entity = selection.Entity;
    private readonly bool _areReadPartly = !selection.IsWhole;
    private readonly Dictionary<int, QueryItem> _items = [];

    /// <summary>An item the run has met; <c>null</c> if it has not.</summary>
    public QueryItem? Find(int id) => _items.GetValueOrDefault(id);

    /// <summary>An item the run has not met before, which every later reference to it shares.</summary>
    /// <param name="id">The item's id.</param>
    /// <param name="foundBy">The Server Join that found it; <c>null</c> for a row of its own List.</param>
    public QueryItem Meet(int id, ServerJoin? foundBy = null)
    {
        var item = New(id, foundBy);
        _items.Add(id, item);
        return item;
    }

    /// <summary>An item nothing else in the query reaches: it is not kept, so a streamed page is not kept alive for the rest of the run.</summary>
    public QueryItem New(int id, ServerJoin? foundBy = null) => new(id, _entity.NewInstance(id), _areReadPartly, unfilled) { FoundBy = foundBy };

    /// <summary>Remembers which item of which List an instance is, the Item Version of the row it is filled from, if the row carries one, and the Optional Columns that the row was read without.</summary>
    public void Remember(QueryItem item, Uri site, Guid list, ItemVersion? version, IReadOnlyCollection<string> unread)
    {
        item.Version = version;
        versions.Record(_entity, item.Instance, site, list, item.Id, version, unread);
    }

    /// <summary>Remembers whether an item of a List is a folder, as its own row says.</summary>
    public void RememberKind(QueryItem item, Guid list, bool isFolder)
    {
        if (isFolder)
        {
            versions.RecordFolder(list, item.Id);
        }
        else
        {
            versions.RecordNoFolder(item.Instance);
        }
    }

    /// <summary>Remembers the ids an instance's multi-value lookups were read with, unless it is read partly, and so never updated.</summary>
    public void RememberIds(QueryItem item, IReadOnlyList<MultiLookupRelationship> lookups)
    {
        if (lookups.Count > 0 && !item.IsReadPartly)
        {
            versions.RecordIds(_entity, item.Instance, lookups);
        }
    }
}
