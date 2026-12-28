using PnP.Core.Model.SharePoint;
using SharePoint.Lists.Gateway;
using SharePoint.Lists.Modeling;
using SharePoint.Lists.Querying;

namespace SharePoint.Lists.Planning;

/// <summary>
/// The order of a query that SharePoint refuses once its List has more items than the list view threshold, however few of them the query finds. While the List is
/// smaller nothing else tells of it.
/// </summary>
/// <param name="By">The properties that the query is ordered by.</param>
/// <param name="Why">What is wrong with them, to go after "since".</param>
/// <param name="Instead">What helps, as sentences of their own.</param>
/// <param name="ItemCount">How many items the List has.</param>
internal sealed record RefusedOrder(string By, string Why, string Instead, int ItemCount)
{
    private const string OrFilter = "or start the filter with a condition on an indexed column, one that leaves at most 5,000 items.";

    /// <summary>
    /// Tells whether SharePoint will refuse a query's order; <c>null</c> if it will not. Past the threshold it orders by the id, or by one indexed column that is no
    /// lookup or person, and by anything only beside a condition that an index finds few enough items by (verified on a tenant). How many that finds, nobody knows
    /// beforehand, so any such condition will do here.
    /// </summary>
    /// <param name="entity">The Entity that the query starts from.</param>
    /// <param name="orderings">What it is ordered by, most significant first.</param>
    /// <param name="filter">Its filter, with the columns of related Entities resolved to the fields of their joins; <c>null</c> for none.</param>
    /// <param name="keys">How it is fetched by the keys that a Reverse Walk finds; <c>null</c> for one that is not.</param>
    /// <param name="schema">The List's schema.</param>
    public static RefusedOrder? Of(EntityModel entity, IReadOnlyList<Ordering> orderings, Filter? filter, KeyedFetch? keys, ListSchema schema)
    {
        if (!MayBe(orderings) || IsFoundByIndex(filter, schema) || IsFoundByIndex(keys, schema))
        {
            return null;
        }

        var by = string.Join(", ", orderings.Select(ordering => PropertyOf(entity, ordering)));
        if (orderings.Count > 1)
        {
            return new(by, $"it is by {orderings.Count} columns", $"Order by one column alone, which has an index, {OrFilter}", schema.ItemCount);
        }

        // A column that the List lacks is told of when the query runs.
        if (schema.FindColumn(orderings[0].ColumnName) is not { } column || (column.Indexed && !column.IsLookedUp))
        {
            return null;
        }

        var (why, instead) = column switch
        {
            { IsLookedUp: true } => ("holds a lookup, a person or a term, whether it has an index or not", "Order by the id or by an indexed column of another kind"),
            { Type: FieldType.Text or FieldType.Choice or FieldType.Number or FieldType.Currency or FieldType.DateTime or FieldType.Boolean } =>
                ("has no index", "Index that column"),
            _ => ($"has no index, which a column of type {column.TypeName} cannot have", "Order by the id or by an indexed column"),
        };
        return new(by, $"column '{column.InternalName}' ({by}) {why}", $"{instead}, {OrFilter}", schema.ItemCount);
    }

    /// <summary>Whether it takes a schema to tell. SharePoint orders any List by the id alone.</summary>
    public static bool MayBe(IReadOnlyList<Ordering> orderings) => orderings is not ([] or [{ ColumnName: EntityModel.KeyColumnName }]);

    private static string PropertyOf(EntityModel entity, Ordering ordering) =>
        ordering.ColumnName == EntityModel.KeyColumnName ? entity.IdProperty.Name : entity.PropertiesOf(ordering.ColumnName).First().Name;

    /// <summary>
    /// Whether every item a filter finds meets a condition on one and the same indexed column. Joined by <c>Or</c>, conditions on two help nothing, though both have an index
    /// (verified on a tenant).
    /// </summary>
    private static bool IsFoundByIndex(Filter? filter, ListSchema schema) =>
        filter is not null &&
        (filter.Conditions.Any(IsOfOneOfSeveralIds) ||
         filter.Columns.Select(column => column.ColumnName).Distinct().Where(name => IsIndexed(name, schema)).Any(name => filter.Implies(leaf => IsOn(leaf, name))));

    /// <summary>Whether the keys that a query is fetched by are found by an index. Items without one may be asked for too, which has to be by the same column.</summary>
    private static bool IsFoundByIndex(KeyedFetch? keys, ListSchema schema) =>
        keys is not null &&
        (keys.Key.IsOfSeveralIds || IsIndexed(keys.Key.ColumnName, schema)) &&
        (keys.FirstChunkAlso is null || keys.FirstChunkAlso.Implies(leaf => IsOn(leaf, keys.Key.ColumnName)));

    /// <summary>
    /// Whether a condition asks a column that holds several ids for one of some, or for none at all. SharePoint finds those by themselves, though such a column has no index,
    /// but not as part of an <c>Or</c>, nor the items that do not hold an id (verified on a tenant).
    /// </summary>
    private static bool IsOfOneOfSeveralIds(Filter condition) =>
        condition is InFilter { Column.IsOfSeveralIds: true } or NullFilter { IsNull: true, Column.IsOfSeveralIds: true };

    private static bool IsIndexed(string columnName, ListSchema schema) =>
        columnName == EntityModel.KeyColumnName || schema.FindColumn(columnName) is { Indexed: true };

    /// <summary>What every item meets stands on the id too, but leaves none out.</summary>
    private static bool IsOn(ColumnFilter condition, string columnName) => condition.Column.ColumnName == columnName && condition != Filter.Everything;
}
