using PnP.Core.Model.SharePoint;
using SharePoint.Lists.Modeling;
using SharePoint.Lists.Querying;

namespace SharePoint.Lists.Planning;

/// <summary>
/// One Lookup Relationship followed inside a step's CAML query: a LEFT join of the Referenced List under
/// <see cref="Alias"/>, and the Referenced Entity's columns projected under their own field names. The CAML writer and
/// the materializer both work from it, so a projected column is addressed the same way when it is requested, read or
/// (later) filtered on.
/// </summary>
/// <param name="Relationship">The Lookup Relationship followed.</param>
/// <param name="Path">
/// The navigation path from the step's Entity, e.g. <c>Customer</c>, or <c>Employee.Office</c> for a join continued
/// with <c>ThenInclude</c>, as shown in the Query Plan.
/// </param>
/// <param name="Alias">The <c>ListAlias</c> of the joined List.</param>
/// <param name="IdField">
/// The field of a row whose <c>IFieldLookupValue.LookupId</c> is the referenced item's id: for a join from the
/// step's own List, its lookup column; for a join from a joined List, the joined List's <c>ID</c> projected under
/// this name. Whether there is such an item is for <see cref="VersionField"/> to tell.
/// </param>
/// <param name="Columns">The Referenced Entity's columns projected through the join.</param>
internal sealed record ServerJoin(
    SingleLookupRelationship Relationship,
    string Path,
    string Alias,
    string IdField,
    IReadOnlyList<ProjectedColumn> Columns)
{
    /// <summary>The navigation path from the query's Entity: <see cref="Path"/>, after the one to the step's own Entity.</summary>
    public required string Navigation { get; init; }

    /// <summary>
    /// The join whose List this join's lookup column is on, for a join continued with <c>ThenInclude</c>; <c>null</c>
    /// for a join from the step's own List.
    /// </summary>
    public ServerJoin? Parent { get; init; }

    /// <summary>
    /// The included navigation it follows, with what the query reads of the items it finds, of which the join itself projects the
    /// <see cref="Columns"/>; <c>null</c> for a join made only to filter on them, which leaves the navigation <c>null</c>.
    /// </summary>
    public IncludeNode? Include { get; init; }

    /// <summary>Whether a filter asks if the join finds an item, as <c>r.Customer == null</c> does.</summary>
    public bool IsAskedForItem { get; init; }

    /// <summary>
    /// The field the joined item's Item Version is projected as, read with its columns by a join that fills the navigation.
    /// SharePoint projects <c>owshiddenversion</c> through a join like a Projectable Column, as text, verified against a
    /// live tenant, also through a join from a joined List. It is empty where the join finds no item, for a filter too.
    /// </summary>
    public required string VersionField { get; init; }
}

/// <summary>
/// A column of a joined List, requested as the projected field <see cref="FieldName"/>. Its <see cref="Type"/>, from the
/// joined List's schema, tells the materializer how to read the text SharePoint projects it as.
/// </summary>
internal sealed record ProjectedColumn(ColumnMapping Column, string FieldName, FieldType Type);
