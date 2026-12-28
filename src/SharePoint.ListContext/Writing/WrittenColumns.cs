using System.Reflection;
using PnP.Core.Model.SharePoint;
using SharePoint.Lists.Gateway;
using SharePoint.Lists.Modeling;

namespace SharePoint.Lists.Writing;

/// <summary>How a written column's value is sent.</summary>
internal enum WrittenAs
{
    /// <summary>A mapped column's value, under the column's name.</summary>
    Value,

    /// <summary>A lookup's id, from its Relationship's id property, under <c>&lt;Column&gt;Id</c>.</summary>
    LookupId,

    /// <summary>A multi-value lookup's ids, from its Relationship's ids property, under <c>&lt;Column&gt;Id</c>.</summary>
    LookupIds,
}

/// <summary>A column an Add or Update can write, the property its value comes from, and how it is sent.</summary>
internal sealed record WrittenColumn(PropertyInfo Property, string ColumnName, WrittenAs As)
{
    /// <summary>
    /// Whether it is written by the id of an item or a person, or by several, under <c>&lt;Column&gt;Id</c>: a lookup, or a Person column
    /// whose property holds user ids or person values.
    /// </summary>
    /// <param name="found">The column as the List's schema has it; <c>null</c> if the List lacks it.</param>
    public bool IsWrittenById(ColumnSchema? found)
    {
        var type = Property.PropertyType;
        return As is WrittenAs.LookupId or WrittenAs.LookupIds ||
               (found is { Type: FieldType.User } && (PropertyTypes.IsId(type) || PropertyTypes.IsIdList(type) ||
                 typeof(IFieldUserValue).IsAssignableFrom(type) || typeof(IFieldValueCollection).IsAssignableFrom(type)));
    }

    /// <summary>
    /// The other column of the List that has the name this one is written under, <c>&lt;Column&gt;Id</c>, if it is written by id
    /// and there is one; otherwise <c>null</c>.
    /// </summary>
    public string? ColumnWithItsName(ListSchema schema) =>
        IsWrittenById(schema.FindColumn(ColumnName)) ? schema.FindColumn($"{ColumnName}Id")?.InternalName : null;
}

/// <summary>
/// The columns an Add or Update writes: every writable mapped column (a whole change), or only those it names. Two Updates
/// that are one change can be both: every column, of which one of them names some.
/// A whole change leaves out what SharePoint sets itself, so an Entity may map such a column to read it: a system
/// column (<see cref="IsSystemColumn"/>), known from the model alone, and, once the List's schema is known, a column
/// SharePoint marks read-only or computes (<see cref="ColumnSchema.IsWritable"/>). A named one is refused before anything
/// is sent.
/// </summary>
internal sealed class WrittenColumns
{
    private static readonly HashSet<string> SystemColumns =
        new([EntityModel.KeyColumnName, "Created", "Modified", "Author", "Editor"], StringComparer.Ordinal);

    private readonly IReadOnlySet<PropertyInfo> _named;

    private WrittenColumns(bool isWhole, IReadOnlySet<PropertyInfo> named) => (IsWhole, _named) = (isWhole, named);

    /// <summary>Every writable mapped column: what an Add and an Update naming no columns write.</summary>
    public static WrittenColumns Whole { get; } = new(isWhole: true, new HashSet<PropertyInfo>());

    /// <summary>Whether the change writes every writable mapped column, rather than named ones alone.</summary>
    public bool IsWhole { get; }

    /// <summary>Only the named properties, each one of <see cref="Writable"/>'s.</summary>
    public static WrittenColumns Named(IReadOnlySet<PropertyInfo> properties) => new(isWhole: false, properties);

    /// <summary>What two Updates that are one change write: every column if either names none, and what either names is named still.</summary>
    public WrittenColumns And(WrittenColumns other) => new(IsWhole || other.IsWhole, _named.Union(other._named).ToHashSet());

    /// <summary>Whether the change names a property: its column is then written, or the change refused, but it is never left out.</summary>
    public bool Names(PropertyInfo property) => _named.Contains(property);

    /// <summary>
    /// Whether a column is one SharePoint sets itself on every item: the item id, when and by whom the item was created
    /// and last modified. No change writes them, even where SharePoint would take a value (a Person column's id as
    /// <c>AuthorId</c>): an Update sets Modified and Editor to the app. Matched by internal name.
    /// </summary>
    public static bool IsSystemColumn(string columnName) => SystemColumns.Contains(columnName);

    /// <summary>
    /// Every property of an Entity an Update can name: its mapped columns, then the id properties of its lookups, then
    /// the ids properties of its multi-value lookups. Not those the model marks read-only. Two navigations over one lookup column
    /// can share an id property, which is written to it once all the same.
    /// </summary>
    public static IEnumerable<WrittenColumn> Writable(EntityModel model) =>
        model.Columns.Select(c => new WrittenColumn(c.Property, c.ColumnName, WrittenAs.Value))
            .Concat(model.LookupsWithIdProperty.Select(l => new WrittenColumn(l.IdProperty!, l.LookupColumn, WrittenAs.LookupId)))
            .Concat(model.MultiLookupsWithIdProperty.Select(l => new WrittenColumn(l.IdProperty!, l.LookupColumn, WrittenAs.LookupIds)))
            .Where(c => !model.ReadOnlyColumns.Contains(c.ColumnName))
            .Distinct();

    /// <summary>
    /// The other properties that are mapped to a column, of those that <see cref="Writable"/> gives. If there is one, no error may advise to mark the
    /// column with <c>HasReadOnlyColumn</c>: that closes it for them all, and a whole Update would leave out what they hold without a word.
    /// </summary>
    public static IReadOnlyList<WrittenColumn> OthersOn(EntityModel model, WrittenColumn column) =>
        Writable(model).Where(c => c.ColumnName == column.ColumnName && c.Property != column.Property).ToList();

    /// <summary>The columns written, as far as the model tells: a whole change leaves out the system columns.</summary>
    public IEnumerable<WrittenColumn> Of(EntityModel model) =>
        Writable(model).Where(c => Names(c.Property) || (IsWhole && !IsSystemColumn(c.ColumnName)));

    /// <summary>
    /// The columns written, once the List's schema is known: a whole change also leaves out the columns SharePoint marks
    /// read-only or computes. A column missing from the schema is kept, to be refused as missing.
    /// </summary>
    public IEnumerable<WrittenColumn> Of(EntityModel model, ListSchema schema) =>
        Of(model).Where(c => Names(c.Property) || schema.FindColumn(c.ColumnName)?.IsWritable != false);

    /// <summary>Whether the change writes a property, as far as the model tells.</summary>
    public bool Writes(EntityModel model, PropertyInfo property) => Of(model).Any(c => c.Property == property);
}
