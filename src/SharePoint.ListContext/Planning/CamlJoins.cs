using System.Xml.Linq;
using SharePoint.Lists.Modeling;

namespace SharePoint.Lists.Planning;

/// <summary>
/// The CAML of a Server Join segment: what a step reads from its own List and, through its Server Joins, from the Lists
/// joined to it. The query and an In-Memory Join whose Entity has Lookup Relationships included in turn share it.
/// </summary>
internal static class CamlJoins
{
    /// <summary>
    /// The fields a step reads: its Entity's columns (<paramref name="ownFields"/>), the id in the lookup column of each join from
    /// the step's List, and every projected field: SharePoint returns a projected field only if ViewFields names it too.
    /// </summary>
    public static IReadOnlyList<ViewField> ViewFields(IEnumerable<ViewField> ownFields, IReadOnlyList<ServerJoin> joins) =>
    [
        .. ownFields,
        .. joins.Where(j => j.Parent is null).Select(j => new ViewField(j.Relationship.LookupColumn, ById: true)),
        .. joins.SelectMany(ProjectedFields).Select(f => new ViewField(f.Name)),
    ];

    /// <summary>
    /// The <c>Joins</c> and <c>ProjectedFields</c> elements of the joins, parent first; nothing for no joins. A join that
    /// fills its navigation projects at least the joined item's Item Version, even when a <c>Select</c> reads none of its columns.
    /// </summary>
    public static IEnumerable<XElement> Render(IReadOnlyList<ServerJoin> joins)
    {
        if (joins.Count == 0)
        {
            return [];
        }

        var projected = joins.SelectMany(j => ProjectedFields(j).Select(f => ProjectedField(j, f.Name, f.ShowField))).ToList();
        return projected.Count == 0
            ? [new XElement("Joins", joins.Select(Join))]
            : [new XElement("Joins", joins.Select(Join)), new XElement("ProjectedFields", projected)];
    }

    /// <summary>
    /// A LEFT join, so an item whose lookup is empty is still returned, with a <c>null</c> navigation. A join from a
    /// joined List names that List's alias on its lookup column.
    /// </summary>
    private static XElement Join(ServerJoin join) =>
        new("Join",
            new XAttribute("Type", "LEFT"),
            new XAttribute("ListAlias", join.Alias),
            new XElement("Eq",
                new XElement("FieldRef",
                    join.Parent is null ? null : new XAttribute("List", join.Parent.Alias),
                    new XAttribute("Name", join.Relationship.LookupColumn),
                    new XAttribute("RefType", "Id")),
                new XElement("FieldRef", new XAttribute("List", join.Alias), new XAttribute("Name", EntityModel.KeyColumnName))));

    /// <summary>
    /// The fields a join projects: the joined List's ID first for a join from a joined List, then the joined item's Item
    /// Version if the join fills its navigation, or a filter asks if there is an item, then its Projectable Columns.
    /// </summary>
    private static IEnumerable<(string Name, string ShowField)> ProjectedFields(ServerJoin join) =>
        (join.Parent is null ? [] : new[] { (join.IdField, EntityModel.KeyColumnName) })
            .Concat(join.Selection is not null || join.IsAskedForItem ? [(join.VersionField, EntityModel.VersionColumnName)] : [])
            .Concat(join.Columns.Select(c => (c.FieldName, c.Column.ColumnName)));

    private static XElement ProjectedField(ServerJoin join, string name, string showField) =>
        new("Field",
            new XAttribute("Name", name),
            new XAttribute("Type", "Lookup"),
            new XAttribute("List", join.Alias),
            new XAttribute("ShowField", showField));
}
