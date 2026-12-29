using SharePoint.Lists.Modeling;
using SharePoint.Lists.Planning;
using SharePoint.Lists.Querying;

namespace SharePoint.Lists.Execution;

/// <summary>
/// An item a run of a query has met, as the one instance every row, page and navigation that reaches it shares. Once the page that
/// met it is passed on, the instance is the caller's, who may change it while the query still streams, to save it. A later page
/// that reaches the item again writes over nothing: it only fills a navigation that no page before it did.
/// </summary>
/// <param name="id">The item's id.</param>
/// <param name="instance">The instance.</param>
/// <param name="isReadPartly">Whether the query reads only some of the Entity's columns into it.</param>
/// <param name="unfilled">Where the navigations lead that the run follows for the <c>Select</c> alone.</param>
internal sealed class QueryItem(int id, object instance, bool isReadPartly, UnfilledNavigations unfilled)
{
    public int Id { get; } = id;

    public object Instance { get; } = instance;

    /// <summary>Whether the query reads only some of the Entity's columns into the instance. Then only a <c>Select</c> reads it, and the caller does not get it.</summary>
    public bool IsReadPartly { get; } = isReadPartly;

    /// <summary>The ids that its row's lookups hold, of those a <c>Select</c> reads the id of through their navigation.</summary>
    public IReadOnlyList<int?> LookupIds { get; set; } = [];

    /// <summary>
    /// The ids that its row's multi-value lookups hold, of those an <c>Include</c> follows. The instance may have no property for them, and
    /// the caller may have changed that since.
    /// </summary>
    public IReadOnlyList<(MultiLookupRelationship Lookup, IReadOnlyList<int> Ids)> Followed { get; set; } = [];

    /// <summary>The ids that one of the <see cref="Followed"/> lookups holds.</summary>
    public IReadOnlyList<int> IdsIn(MultiLookupRelationship lookup) => Followed.Single(followed => followed.Lookup == lookup).Ids;

    /// <summary>
    /// The Item Version that the instance holds the columns of; <c>null</c> if the row did not tell. A save may go by an older one (<see cref="Materializer.FillAnew"/>).
    /// </summary>
    public ItemVersion? Version { get; set; }

    /// <summary>The navigations by which the query has gone on from the item. They have to lead to the same ever after.</summary>
    public IReadOnlyCollection<Relationship> LedOnBy => _ledOnBy ?? [];

    private HashSet<Relationship>? _ledOnBy;

    /// <summary>Notes that the query goes on from the item by a navigation.</summary>
    public void LeadsOnBy(Relationship navigation) => (_ledOnBy ??= []).Add(navigation);

    /// <summary>The id of the item that the query followed a lookup of this one to; <c>null</c> for none.</summary>
    public int? LedTo(SingleLookupRelationship lookup) => unfilled.Follow(Instance, lookup) is { } referenced ? lookup.Referenced.IdOf(referenced) : null;

    /// <summary>
    /// Whether a navigation leads there by what the instance holds too, which may be of another version of the item than the row that says so. One that is filled already stays as it is, and
    /// then it only counts if the query goes on from there. Without a property for the id, an instance does not say.
    /// </summary>
    public bool LeadsTo(IncludeNode include, object? referenced)
    {
        var lookup = (SingleLookupRelationship)include.Relationship;
        var isFilled = include.IsFilled ? IsCallers && !lookup.IsEmpty(Instance) : unfilled.Knows(Instance, lookup);
        return isFilled
            ? include.Children.Count == 0 || ReferenceEquals(unfilled.Follow(Instance, lookup), referenced)
            : lookup.IdProperty is not null && lookup.PointsAt(Instance, referenced);
    }

    /// <summary>
    /// The Server Join that found the item before a row of its own List did; <c>null</c> if none was. The instance then holds the columns that the join projects, and may hold the
    /// ids of the lookups that are followed from it.
    /// </summary>
    public ServerJoin? FoundBy { get; init; }

    /// <summary>Whether the instance holds everything the query reads of the item but its navigations, so that no step fetches it again.</summary>
    public bool IsFilled { get; private set; }

    /// <summary>Whether the caller has the instance, from an earlier page.</summary>
    public bool IsCallers { get; private set; }

    public void MarkFilled() => IsFilled = true;

    /// <summary>Whether the instance has been given what a column holds. Its property cannot tell: the getter may give a value of the class's own for one that holds none.</summary>
    public bool Has(ColumnMapping column)
    {
        if (IsFilled || FoundBy is not { Columns: var projected })
        {
            return IsFilled;
        }

        for (var i = 0; i < projected.Count; i++) // Indexed, as in the materializer's FillColumns: it runs for each column of a row.
        {
            if (projected[i].Column == column)
            {
                return true;
            }
        }

        return false;
    }

    /// <summary>Hands the instance to the caller, now that every step of the page has filled what it holds.</summary>
    public void PassOn() => (IsFilled, IsCallers) = (true, true);

    /// <summary>
    /// Fills a navigation. On an instance the caller has, that is done only if it holds nothing, as no path that reached the item
    /// before went on by it, and if the caller has not pointed its lookup elsewhere since. One that the <c>Select</c> alone goes by is left as it is.
    /// </summary>
    public void SetNavigation(IncludeNode include, object? referenced)
    {
        var relationship = include.Relationship;
        LeadsOnBy(relationship);
        if (!include.IsFilled)
        {
            unfilled.Note(Instance, relationship, referenced);
            return;
        }

        if (IsCallers && (!relationship.IsEmpty(Instance) || PointsElsewhere(relationship, referenced)))
        {
            return;
        }

        // One that holds nothing is not set to nothing: its getter may throw then, and its setter may write the id, or take no null.
        if (referenced is null && relationship.HeldBy(Instance) is null)
        {
            return;
        }

        if (relationship is LogicalRelationship logical)
        {
            SetWithKey(logical, referenced);
            return;
        }

        relationship.Navigation.SetUnlessHeld(Instance, referenced);
    }

    /// <summary>
    /// Fills a navigation that goes by a key. Its setter may write the key as the referenced item has it, which SharePoint takes for the same though it is written in another way,
    /// so the key is given back what the item's own column holds. If that empties the navigation, the class does not take the two together, and the navigation counts.
    /// </summary>
    private void SetWithKey(LogicalRelationship relationship, object? referenced)
    {
        var key = relationship.ReferencingKey.Property;
        var read = key.GetValue(Instance);
        relationship.Navigation.SetUnlessHeld(Instance, referenced);
        key.SetUnlessHeld(Instance, read);
        relationship.Navigation.SetUnlessHeld(Instance, referenced);
    }

    /// <summary>
    /// Whether the instance names another item than a row does. A Logical Relationship is matched by the key the instance holds, whoever
    /// set it.
    /// </summary>
    private bool PointsElsewhere(Relationship relationship, object? referenced) =>
        relationship is LookupRelationship lookup && !lookup.PointsAt(Instance, referenced);
}
