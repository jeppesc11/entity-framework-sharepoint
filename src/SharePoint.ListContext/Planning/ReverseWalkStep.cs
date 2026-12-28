using SharePoint.Lists.Gateway;
using SharePoint.Lists.Modeling;

namespace SharePoint.Lists.Planning;

/// <summary>
/// A Reverse Walk: the Referenced List of a Relationship filtered on its own, before the query. It collects what the items of the
/// Referencing List hold of the items it finds, their ids or referenced keys, for the query to keep the items that hold one.
/// </summary>
/// <param name="relationship">The Relationship the filter crosses.</param>
/// <param name="site">The Site the Referenced List is on.</param>
/// <param name="caml">The CAML of the filter on the Referenced List.</param>
/// <param name="filteredOn">The columns of the Referenced List that the filter is on, by internal name.</param>
/// <param name="allowIncrementalResults">Whether SharePoint may return its results incrementally.</param>
internal sealed class ReverseWalkStep(Relationship relationship, Uri site, string caml, IReadOnlySet<string> filteredOn, bool allowIncrementalResults)
    : QueryPlanStep(relationship.Referenced, site, caml, allowIncrementalResults)
{
    public override QueryPlanStepKind Kind => QueryPlanStepKind.ReverseWalk;

    public override string Navigation => Relationship.Navigation.Name;

    /// <summary>The Relationship the filter crosses.</summary>
    public Relationship Relationship { get; } = relationship;

    /// <summary>Why SharePoint cannot filter so in the query itself, as the log says it.</summary>
    public string Why => Relationship.NotJoined ?? QueryPlanner.FiltersOnly;

    private protected override string Description =>
        $"Reverse Walk for {Navigation}: query List {List} ({Entity.Name}) on Site {Site} ({SiteRole}) " +
        $"for the {Relationship.ReferencedColumn} of each matching item";

    /// <summary>
    /// Checks that the Referenced List has the columns the walk needs: the one it collects, and those it filters on. SharePoint would
    /// refuse a walk on one it lacks too, but its error names no column.
    /// </summary>
    /// <param name="schema">The Referenced List's schema.</param>
    /// <exception cref="InvalidOperationException">It lacks one.</exception>
    public void CheckColumns(ListSchema schema)
    {
        if (Entity.Columns.FirstOrDefault(column => IsMissing(column.ColumnName)) is { } missing)
        {
            throw Entity.NoSuchColumn(missing, Site);
        }

        foreach (var lookup in Entity.Lookups.Where(lookup => IsMissing(lookup.LookupColumn)))
        {
            lookup.CheckColumn(schema, Site);
        }

        bool IsMissing(string name) => (name == Relationship.ReferencedColumn || filteredOn.Contains(name)) && schema.FindColumn(name) is null;
    }

    /// <summary>What the items of the Referencing List hold of an item found; <c>null</c> if it holds no key.</summary>
    public object? KeyIn(SharePointRow row) =>
        Relationship is LogicalRelationship { ReferencedKey: var key } && key.ColumnName != EntityModel.KeyColumnName
            ? key.ValueIn(row.Values.GetValueOrDefault(key.ColumnName))
            : row.Id;
}
