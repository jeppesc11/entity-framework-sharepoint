using System.Collections;
using System.Reflection;
using System.Text;
using PnP.Core.Model.SharePoint;
using SharePoint.Lists.Gateway;
using SharePoint.Lists.Querying;

namespace SharePoint.Lists.Modeling;

/// <summary>The built, validated model of a <see cref="ListContext"/> subclass.</summary>
internal sealed class ListModel(IReadOnlyDictionary<Type, EntityModel> entities)
{
    public EntityModel GetEntity(Type clrType) =>
        entities.TryGetValue(clrType, out var entity)
            ? entity
            : throw new InvalidOperationException(
                $"Entity '{clrType.Name}' is not part of the model. Configure it in OnModelCreating with model.Entity<{clrType.Name}>().");

    /// <summary>The Entity that an object is: its own class, or the nearest above it that the model has. <c>null</c> if it has none of them.</summary>
    public EntityModel? EntityOf(object instance)
    {
        for (var type = instance.GetType(); type is not null; type = type.BaseType)
        {
            if (entities.TryGetValue(type, out var entity))
            {
                return entity;
            }
        }

        return null;
    }

    /// <summary>Every Site Role the model places a List in.</summary>
    public IReadOnlySet<string> SiteRoles { get; } =
        entities.Values.Select(e => e.SiteRole).ToHashSet(StringComparer.Ordinal);

    /// <summary>Every Entity in the model.</summary>
    public IEnumerable<EntityModel> Entities => entities.Values;

    /// <summary>Every List the model places in a Site Role.</summary>
    public IReadOnlyList<ListIdentity> ListsIn(string siteRole) =>
        entities.Values
            .Where(e => string.Equals(e.SiteRole, siteRole, StringComparison.Ordinal))
            .Select(e => e.List)
            .Distinct()
            .ToList();
}

/// <summary>An Entity, the List it maps to and the Site Role that List lives in.</summary>
internal sealed class EntityModel(
    Type clrType,
    ListIdentity list,
    string siteRole,
    PropertyInfo idProperty,
    IReadOnlyList<ColumnMapping> columns)
{
    /// <summary>The internal name of the column every Entity's key maps to: the SharePoint item id.</summary>
    public const string KeyColumnName = "ID";

    /// <summary>The internal name of the field holding an item's Item Version, which is also its REST ETag.</summary>
    public const string VersionColumnName = "owshiddenversion";

    /// <summary>The internal name of the column holding the id of an item's content type.</summary>
    public const string ContentTypeColumnName = "ContentTypeId";

    /// <summary>What the content type id of every folder starts with, a document set's too: that of SharePoint's own Folder, which they are all made from.</summary>
    private const string FolderContentType = "0x0120";

    public Type ClrType { get; } = clrType;
    public string Name => ClrType.Name;
    public ListIdentity List { get; } = list;
    public string SiteRole { get; } = siteRole;
    public PropertyInfo IdProperty { get; } = idProperty;

    /// <summary>An instance's item id, from <see cref="IdProperty"/>: 0 for one not yet added.</summary>
    public int IdOf(object instance) => (int)IdProperty.GetValue(instance)!;

    /// <summary>A new instance holding an item's id and nothing else.</summary>
    public object NewInstance(int id)
    {
        var instance = Activator.CreateInstance(ClrType)!;
        IdProperty.SetValue(instance, id);
        return instance;
    }

    /// <summary>Whether an instance holds the content type of a folder. One that has no property for its content type, or holds nothing in it, does not tell.</summary>
    public bool HoldsFolderContentType(object instance) =>
        Columns.Any(c => c.ColumnName == ContentTypeColumnName && c.Property.GetValue(instance) is string id && id.StartsWith(FolderContentType, StringComparison.OrdinalIgnoreCase));

    /// <summary>
    /// The <c>int</c> or <c>int?</c> property mapped with <c>HasVersion</c> to hold the item's Item Version, filled on
    /// read; <c>null</c> if none is. It maps to no column of <see cref="Columns"/>: SharePoint sets the version itself.
    /// </summary>
    public PropertyInfo? VersionProperty { get; init; }

    /// <summary>What a query on the List returns: its items, or its folders too.</summary>
    public ListScope Scope { get; init; }

    /// <summary>
    /// The Optional Columns, by internal name: those some Sites of the Site Role may lack, mapped with
    /// <c>HasOptionalColumn</c>. A lookup column of a Relationship may be one.
    /// </summary>
    public IReadOnlySet<string> OptionalColumns { get; init; } = new HashSet<string>();

    /// <summary>
    /// The columns no change writes, by internal name, since the model marks them with <c>HasReadOnlyColumn</c>. SharePoint
    /// marks others read-only itself (<see cref="ColumnSchema.IsWritable"/>).
    /// </summary>
    public IReadOnlySet<string> ReadOnlyColumns { get; init; } = new HashSet<string>();

    /// <summary>Whether a column is an Optional Column that the List with this schema lacks.</summary>
    public bool Lacks(string columnName, ListSchema schema) =>
        OptionalColumns.Contains(columnName) && schema.FindColumn(columnName) is null;

    /// <summary>The internal name of the column a property maps to, or of the lookup column of a navigation or its id property; <c>null</c> for none.</summary>
    public string? ColumnNameOf(string propertyName) =>
        FindMapping(propertyName)?.ColumnName
        ?? Lookups.FirstOrDefault(l => l.Navigation.Name == propertyName || l.IdProperty?.Name == propertyName)?.LookupColumn;

    /// <summary>The properties that hold what a column does, other than the id of a lookup of one item: of a multi-value lookup its ids, or its items if none does.</summary>
    public IEnumerable<PropertyInfo> PropertiesOf(string columnName) =>
        Columns.Where(column => column.ColumnName == columnName).Select(column => column.Property)
            .Concat(Lookups.Where(lookup => lookup.HoldsSeveral && lookup.LookupColumn == columnName).Select(lookup => lookup.IdProperty ?? lookup.Navigation));

    /// <summary>Whether the List with this schema has every mapped column and lookup column that is not an Optional Column.</summary>
    public bool IsCompleteIn(ListSchema schema) =>
        Columns.Select(c => c.ColumnName)
            .Concat(Lookups.Select(l => l.LookupColumn))
            .All(name => OptionalColumns.Contains(name) || schema.FindColumn(name) is not null);

    /// <summary>Whether a property holds a day of a date-only column, for which the Site's time zone is needed.</summary>
    public bool HasDays { get; } = columns.Any(c => PropertyTypes.IsDay(c.Property.PropertyType));

    /// <summary>What is wrong when SharePoint gives no List for this Entity. It may say the same of one that is not there and of one that the user may not see.</summary>
    public string NoList(Uri site) =>
        $"List {List} of Entity '{Name}' (Site Role {SiteRole}) does not exist on Site {site}, or whoever is signed in may have no access to it.";

    /// <summary>Checks that every property holding a day maps to a date-only column.</summary>
    /// <exception cref="InvalidOperationException">One maps to a column that holds something else, or a time too.</exception>
    public void CheckDays(ListSchema schema, Uri site)
    {
        foreach (var column in Columns)
        {
            if (PropertyTypes.IsDay(column.Property.PropertyType) && schema.FindColumn(column.ColumnName) is { IsDateOnly: false } other)
            {
                throw new InvalidOperationException(NoDays(column, other, site));
            }
        }
    }

    /// <summary>What is wrong with a property that holds a day, mapped to a column that does not.</summary>
    public string NoDays(ColumnMapping column, ColumnSchema schema, Uri site) =>
        $"Property '{Name}.{column.Property.Name}' of type DateOnly maps column '{column.ColumnName}' of List {List} on Site {site}, which " +
        (schema.Type is FieldType.DateTime ? "holds a time as well as a date. Map it to a DateTime." : $"is of type {schema.TypeName}, not a date-only column.");

    /// <summary>Every mapped property except the key and the navigation and lookup id properties of Relationships.</summary>
    public IReadOnlyList<ColumnMapping> Columns { get; } = columns;

    /// <summary>The property with this name and the column it maps to; <c>null</c> if it maps to no column of its own.</summary>
    public ColumnMapping? FindMapping(string propertyName) => Columns.FirstOrDefault(c => c.Property.Name == propertyName);

    /// <summary>The Relationships this Entity's List is the Referencing List of, one per navigation property.</summary>
    public IReadOnlyList<Relationship> Relationships { get; private set; } = [];

    /// <summary>The Relationships that follow a lookup column, to one item or several.</summary>
    public IEnumerable<LookupRelationship> Lookups => Relationships.OfType<LookupRelationship>();

    /// <summary>The lookup columns of this Entity's Lookup Relationships that have an id property, read by every query.</summary>
    public IEnumerable<SingleLookupRelationship> LookupsWithIdProperty =>
        Relationships.OfType<SingleLookupRelationship>().Where(r => r.IdProperty is not null);

    /// <summary>The multi-value lookup columns of this Entity's Relationships that have an ids property, read by every query.</summary>
    public IEnumerable<MultiLookupRelationship> MultiLookupsWithIdProperty =>
        Relationships.OfType<MultiLookupRelationship>().Where(r => r.IdProperty is not null);

    /// <summary>The Lookup Relationship whose id property, e.g. <c>CustomerId</c>, has this name; <c>null</c> if none has.</summary>
    public SingleLookupRelationship? FindLookupByIdProperty(string propertyName) =>
        LookupsWithIdProperty.FirstOrDefault(l => l.IdProperty!.Name == propertyName);

    /// <summary>The multi-value lookup whose ids property, e.g. <c>CategoryIds</c>, has this name; <c>null</c> if none has.</summary>
    public MultiLookupRelationship? FindMultiLookupByIdProperty(string propertyName) =>
        MultiLookupsWithIdProperty.FirstOrDefault(l => l.IdProperty!.Name == propertyName);

    /// <summary>The error for a mapped property whose column is missing from this Entity's List on a Site.</summary>
    public InvalidOperationException NoSuchColumn(ColumnMapping column, Uri site) =>
        new($"Property '{Name}.{column.Property.Name}' maps to column '{column.ColumnName}', " +
            $"but List {List} on Site {site} (Site Role {SiteRole}) has no such column. " +
            $"Map the property to the column's internal name with HasColumnName(e => e.{column.Property.Name}, \"InternalName\")" +
            (KeyOf.FirstOrDefault(relationship => relationship.ReferencedKey.ColumnName == column.ColumnName) is { } relationship
                ? $". Every Site has to have the column, since Logical Relationship '{relationship}' finds its items by it."
                : $" or leave it out with Ignore(e => e.{column.Property.Name}). {OptionalColumnHint(column.Property.Name)}"));

    /// <summary>What to do about a column that this Site lacks and others have, for a message that says it is not there.</summary>
    /// <param name="property">The name of the property that maps to it, or of the navigation or id property of a lookup.</param>
    public static string OptionalColumnHint(string property) => $"If only some Sites have the column, mark it with HasOptionalColumn(e => e.{property}).";

    /// <summary>The Relationship behind a navigation property, or <c>null</c> if the property is not a navigation.</summary>
    public Relationship? FindRelationship(string navigationName) =>
        Relationships.FirstOrDefault(r => r.Navigation.Name == navigationName);

    /// <summary>The Logical Relationships that find this Entity's items by a key. Neither may a Site lack the column of that key, nor the model leave it out.</summary>
    private IReadOnlyList<LogicalRelationship> KeyOf { get; set; } = [];

    /// <summary>Attaches the Relationships once every Entity of the model is built, so they can point at each other.</summary>
    /// <param name="relationships">Those of every Entity in the model.</param>
    internal void SetRelationships(IReadOnlyList<Relationship> relationships)
    {
        Relationships = relationships.Where(relationship => relationship.Referencing == this).ToList();
        KeyOf = relationships.OfType<LogicalRelationship>().Where(relationship => relationship.Referenced == this).ToList();
    }
}

/// <summary>
/// A declared connection from a Referencing Entity to a Referenced Entity, followed through a navigation property.
/// Navigation only goes from the Referencing List to the Referenced List.
/// </summary>
internal abstract class Relationship(EntityModel referencing, PropertyInfo navigation, EntityModel referenced)
{
    public EntityModel Referencing { get; } = referencing;
    public PropertyInfo Navigation { get; } = navigation;
    public EntityModel Referenced { get; } = referenced;

    /// <summary>
    /// The column of the Referenced List whose values the Referencing List holds, by internal name: that of the item id, unless
    /// the Relationship is a Logical one keyed on another.
    /// </summary>
    public virtual string ReferencedColumn => EntityModel.KeyColumnName;

    /// <summary>Why SharePoint cannot join the Referenced List through it, as the log says it; <c>null</c> if it can.</summary>
    public virtual string? NotJoined => null;

    /// <summary>What an Entity's navigation holds; <c>null</c> for nothing, also if its getter throws then.</summary>
    public object? HeldBy(object referencing) => Navigation.TryRead(referencing, out var held) ? held : null;

    /// <summary>Whether an Entity's navigation holds nothing.</summary>
    public virtual bool IsEmpty(object referencing) => HeldBy(referencing) is null;

    public override string ToString() => $"{Referencing.Name}.{Navigation.Name}";
}

/// <summary>A Relationship backed by a SharePoint lookup column on the Referencing List. Both Lists are in one Site Role.</summary>
internal abstract class LookupRelationship(
    EntityModel referencing,
    PropertyInfo navigation,
    EntityModel referenced,
    string lookupColumn,
    PropertyInfo? idProperty)
    : Relationship(referencing, navigation, referenced)
{
    /// <summary>The internal name of the lookup column on the Referencing List.</summary>
    public string LookupColumn { get; } = lookupColumn;

    /// <summary>
    /// The property holding the referenced item's id, e.g. <c>CustomerId</c>, or, where the column holds several, the items' ids,
    /// e.g. <c>CategoryIds</c>, readable without a join; optional.
    /// </summary>
    public PropertyInfo? IdProperty { get; } = idProperty;

    /// <summary>Whether it is backed by a multi-value lookup column, and so followed through a collection navigation.</summary>
    public abstract bool HoldsSeveral { get; }

    /// <summary>
    /// Whether an Entity's id property names what its navigation may be given, or nothing for <c>null</c>. One without an id
    /// property says nothing against it.
    /// </summary>
    public abstract bool PointsAt(object referencing, object? referenced);

    /// <summary>Checks that the Referencing List has the column, and that it is a lookup column of the kind this Relationship follows.</summary>
    /// <param name="schema">The Referencing List's schema.</param>
    /// <param name="site">The Site the List is on.</param>
    /// <exception cref="InvalidOperationException">It is not; the message says how to declare what it is.</exception>
    public abstract void CheckColumn(ListSchema schema, Uri site);
}

/// <summary>A Lookup Relationship to one item, which SharePoint can follow as a Server Join.</summary>
internal sealed class SingleLookupRelationship(
    EntityModel referencing,
    PropertyInfo navigation,
    EntityModel referenced,
    string lookupColumn,
    PropertyInfo? idProperty)
    : LookupRelationship(referencing, navigation, referenced, lookupColumn, idProperty)
{
    public override bool HoldsSeveral => false;

    public override bool PointsAt(object referencing, object? referenced) =>
        IdProperty is null || Equals(IdProperty.GetValue(referencing), referenced is null ? null : Referenced.IdOf(referenced));

    /// <summary>The id an instance of the Referencing Entity holds in its id property; <c>null</c> for none, or if it has no such property.</summary>
    public int? IdOf(object referencing) => IdProperty?.GetValue(referencing) is int and > 0 and var id ? id : null;

    public override void CheckColumn(ListSchema schema, Uri site)
    {
        var column = schema.FindColumn(LookupColumn);
        if (column?.Type != FieldType.Lookup)
        {
            throw new InvalidOperationException(
                $"Lookup Relationship '{this}' follows lookup column '{LookupColumn}', but List {Referencing.List} on Site {site} " +
                $"(Site Role {Referencing.SiteRole}) " +
                (column is null ? "has no such column" : $"has it as a {column.Type} column, not a lookup column") +
                $". Name the lookup column's internal name in HasOne(e => e.{Navigation.Name}).ViaLookup(\"InternalName\")." +
                (column is null ? $" {EntityModel.OptionalColumnHint(Navigation.Name)}" : ""));
        }

        if (column.AllowsMultipleValues)
        {
            throw new InvalidOperationException(
                $"Lookup Relationship '{this}' follows lookup column '{LookupColumn}', but List {Referencing.List} on Site {site} " +
                $"(Site Role {Referencing.SiteRole}) has it as a multi-value lookup column, which cannot back a single navigation. " +
                $"Declare a collection navigation with HasMany(e => e.{Navigation.Name}).ViaLookup(\"{LookupColumn}\").");
        }

        if (column.IsDependentLookup)
        {
            throw new InvalidOperationException(DependentLookup(site));
        }
    }

    /// <summary>What is wrong with following a dependent lookup (<see cref="ColumnSchema.IsDependentLookup"/>), and what to do instead.</summary>
    public string DependentLookup(Uri site) =>
        $"Lookup Relationship '{this}' follows lookup column '{LookupColumn}' of List {Referencing.List} on Site {site}, which only shows " +
        "another column of the item that a lookup column beside it points at, and holds no id. Name that lookup column in " +
        $"HasOne(e => e.{Navigation.Name}).ViaLookup(\"InternalName\").";

    /// <summary>
    /// The id of the item a row references, or <c>null</c> for none. PnP.Core returns an empty lookup as a lookup value with
    /// id -1, and its <c>LookupValue</c> must not be read: on an empty lookup it throws.
    /// </summary>
    /// <param name="row">A row of the Referencing List, or one a Server Join reached that List from.</param>
    /// <param name="field">The field holding the id: the lookup column, or what a Server Join projects the item's own id as.</param>
    /// <param name="site">The Site the List is on.</param>
    public int? IdIn(SharePointRow row, string field, Uri site)
    {
        row.Values.TryGetValue(field, out var value);
        return value switch
        {
            null => null,
            IFieldLookupValue lookup => lookup.LookupId > 0 ? lookup.LookupId : null,
            _ => throw new InvalidOperationException(
                $"Lookup column '{field}' of item {row.Id} in List {Referencing.List} on Site {site} holds a {value.GetType().Name}, " +
                $"not a single lookup value, so Lookup Relationship '{this}' cannot follow it. " +
                "A multi-value lookup column cannot back a single navigation."),
        };
    }
}

/// <summary>
/// A Lookup Relationship to several items. SharePoint refuses a join through one (verified on a tenant), so <c>Include</c> runs it as an
/// In-Memory Join, fetching the referenced items by id.
/// </summary>
internal sealed class MultiLookupRelationship(
    EntityModel referencing,
    PropertyInfo navigation,
    EntityModel referenced,
    string lookupColumn,
    PropertyInfo? idsProperty)
    : LookupRelationship(referencing, navigation, referenced, lookupColumn, idsProperty)
{
    public override bool HoldsSeveral => true;

    public override string NotJoined => "SharePoint cannot join through a lookup with several values";

    /// <summary>Also when its collection has no items, as one the Entity initializes.</summary>
    public override bool IsEmpty(object referencing) => !ItemsOf(HeldBy(referencing)).Any();

    public override bool PointsAt(object referencing, object? referenced) =>
        IdProperty is null || IdsOf(referencing).ToHashSet().SetEquals(ItemsOf(referenced).Select(Referenced.IdOf));

    /// <summary>The ids an instance of the Referencing Entity holds in its ids property: none if that is <c>null</c>, or if it has none.</summary>
    public IEnumerable<int> IdsOf(object referencing) => (IEnumerable<int>?)IdProperty?.GetValue(referencing) ?? [];

    private static IEnumerable<object> ItemsOf(object? collection) => ((IEnumerable?)collection)?.Cast<object>() ?? [];

    public override void CheckColumn(ListSchema schema, Uri site)
    {
        var column = schema.FindColumn(LookupColumn);
        if (column is { Type: FieldType.Lookup, AllowsMultipleValues: true })
        {
            return;
        }

        throw new InvalidOperationException(
            $"Lookup Relationship '{this}' follows multi-value lookup column '{LookupColumn}', but List {Referencing.List} on Site {site} " +
            $"(Site Role {Referencing.SiteRole}) " +
            (column is null ? "has no such column" : $"has it as a {(column.AllowsMultipleValues ? "multi-value" : "single-value")} {column.Type} column") +
            $". Name the multi-value lookup column's internal name in HasMany(e => e.{Navigation.Name}).ViaLookup(\"InternalName\")" +
            column switch
            {
                null => $". {EntityModel.OptionalColumnHint(Navigation.Name)}",
                { Type: FieldType.Lookup } => $", or declare a single-value lookup with HasOne(e => e.{Navigation.Name}).",
                _ => ".",
            });
    }

    /// <summary>
    /// The ids of the items a row references, in the lookup column's order; none if it is empty. PnP.Core returns the column as
    /// a collection of lookup values, leaving out values with id -1. SharePoint has left out any Hidden Reference by then, and no
    /// other way of reading the column returns it (verified on a tenant).
    /// </summary>
    /// <param name="row">A row of the Referencing List.</param>
    /// <param name="site">The Site the List is on.</param>
    /// <returns>A list of its own for every call, which an Entity's ids property may hold.</returns>
    public List<int> IdsIn(SharePointRow row, Uri site)
    {
        row.Values.TryGetValue(LookupColumn, out var value);
        return value switch
        {
            null => [],
            IFieldValueCollection collection => collection.Values
                .OfType<IFieldLookupValue>()
                .Select(lookup => lookup.LookupId)
                .Where(id => id > 0)
                .ToList(),
            _ => throw new InvalidOperationException(
                $"Lookup column '{LookupColumn}' of item {row.Id} in List {Referencing.List} on Site {site} holds a {value.GetType().Name}, " +
                $"not a collection of lookup values, so the multi-value Lookup Relationship '{this}' cannot follow it. " +
                "A single-value lookup column backs a navigation declared with HasOne, not HasMany."),
        };
    }
}

/// <summary>
/// A Relationship declared only in the model: the Referencing Entity's <see cref="ReferencingKey"/> holds the value of
/// the Referenced Entity's <see cref="ReferencedKey"/>, which is unique on the Referenced List. It needs no lookup
/// column and may span Sites, so it is followed as an In-Memory Join.
/// </summary>
internal sealed class LogicalRelationship(
    EntityModel referencing,
    PropertyInfo navigation,
    EntityModel referenced,
    KeyProperty referencingKey,
    KeyProperty referencedKey)
    : Relationship(referencing, navigation, referenced)
{
    /// <summary>The Referencing Entity's property holding the referenced item's key value.</summary>
    public KeyProperty ReferencingKey { get; } = referencingKey;

    /// <summary>The Referenced Entity's property holding the unique key value.</summary>
    public KeyProperty ReferencedKey { get; } = referencedKey;

    public override string ReferencedColumn => ReferencedKey.ColumnName;

    public override string NotJoined => "SharePoint joins only across lookups";
}

/// <summary>A key property of a Logical Relationship and the column it maps to: a mapped column, or <c>ID</c> for the item id.</summary>
internal sealed record KeyProperty(PropertyInfo Property, string ColumnName)
{
    /// <summary>The property and its column, as any mapped column's.</summary>
    public ColumnMapping Mapping { get; } = new(Property, ColumnName);

    /// <summary>The key value an Entity holds, or <c>null</c> if it holds none.</summary>
    public object? ValueOf(object entity) => ValueOrNone(Property.GetValue(entity));

    /// <summary>The key value that SharePoint gives of the column, or <c>null</c> for none. A number that a formula gives is the text that the property has of it.</summary>
    public object? ValueIn(object? value) => ValueOrNone(value is double number && Property.PropertyType == typeof(string) ? NumberColumns.TextOf(number) : value);

    /// <summary>
    /// A key value, or <c>null</c> for none: a text key that is empty, or of only spaces, references nothing. A Person column's is
    /// the user id, which an empty one has as -1.
    /// </summary>
    public static object? ValueOrNone(object? value) =>
        value switch
        {
            string text when KeyComparer.OnEverySite.Equals(text, "") => null,
            IFieldUserValue person => person.LookupId > 0 ? person.LookupId : null,
            _ => value,
        };
}

/// <summary>
/// Compares Logical Relationship keys: text regardless of case, and of what more each of these says; anything else by value. Which texts SharePoint takes for
/// one depends on the language of the Site: an English one does not tell <c>æ</c> from <c>ae</c>, and a Danish one does (verified on a tenant). So none of these
/// is SharePoint's own answer, and where it matters, SharePoint is asked.
/// </summary>
internal sealed class KeyComparer : IEqualityComparer<object>
{
    /// <summary>
    /// Tells which keys are one on every Site, and to a reader too: spaces at the end of a text do not count, nor do characters that nobody sees (verified on a tenant, on Sites in ten
    /// languages).
    /// </summary>
    public static readonly KeyComparer OnEverySite = new(Seen);

    /// <summary>
    /// Tells which keys may be one on some Site. It takes more texts for one than any Site was seen to: those with one compatibility form in Unicode, as
    /// <c>ﬁ</c> and <c>fi</c> have, <c>²</c> and <c>2</c>, or an accent that is a character of its own and one that is not; and <c>æ</c> and <c>ae</c>,
    /// <c>œ</c> and <c>oe</c>, <c>ß</c> and <c>ss</c>, <c>þ</c> and <c>th</c>. But it tells those apart that a reader takes for two, though they differ in <see cref="IgnoredCharacters"/> alone.
    /// </summary>
    public static readonly KeyComparer OnSomeSite = new(Folded);

    /// <summary>
    /// Tells by which keys SharePoint may find an item, on some Site: those that may be one with the item's own but for <see cref="IgnoredCharacters"/>. It finds <c>Mureț</c> by
    /// <c>Mureș</c>, though nobody who points at the one means the other.
    /// </summary>
    public static readonly KeyComparer ButForIgnored = new(text => Folded(IgnoredCharacters.LeaveOut(HasForms(text) ? text.Normalize(NormalizationForm.FormC) : text)));

    /// <summary>
    /// Tells which keys SharePoint need not be asked for twice: those that differ in case alone. It is asked for each other way to write one, since it may tell
    /// them apart. The item with one of them would then be lost without a word.
    /// </summary>
    public static readonly KeyComparer ButForCase = new(text => text);

    /// <summary>Gives a text without what is disregarded of it, except its case.</summary>
    private readonly Func<string, string> _folded;

    private KeyComparer(Func<string, string> folded) => _folded = folded;

    public new bool Equals(object? x, object? y) =>
        x is string left && y is string right ? StringComparer.OrdinalIgnoreCase.Equals(_folded(left), _folded(right)) : object.Equals(x, y);

    public int GetHashCode(object value) =>
        value is string text ? StringComparer.OrdinalIgnoreCase.GetHashCode(_folded(text)) : value.GetHashCode();

    private static string Seen(string text) => IgnoredCharacters.LeaveOutUnseen(text).TrimEnd(' ');

    /// <summary>Whether a text may have other forms in Unicode. .NET has none of a text that is not Unicode, such as one with half an emoji, and throws. No request can carry such a key either.</summary>
    private static bool HasForms(string text) => !Ascii.IsValid(text) && UnsendableText.In(text) is null;

    private static string Folded(string text)
    {
        if (!HasForms(text))
        {
            return Seen(text);
        }

        // Decomposed, so that a letter below is found under an accent too. An application without the data of any culture (InvariantGlobalization) gets the text
        // as it is: there, an item found by a key that differs in more than the letters below fails the query, unless the key that is its own is asked for too.
        return Seen(text).Normalize(NormalizationForm.FormKD)
            .Replace("æ", "ae", StringComparison.OrdinalIgnoreCase)
            .Replace("œ", "oe", StringComparison.OrdinalIgnoreCase)
            .Replace("ß", "ss", StringComparison.OrdinalIgnoreCase)
            .Replace("þ", "th", StringComparison.OrdinalIgnoreCase)
            .TrimEnd(' ');
    }
}

/// <summary>A property mapped to a column, by the column's internal name.</summary>
internal sealed record ColumnMapping(PropertyInfo Property, string ColumnName);
