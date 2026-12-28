using System.Reflection;
using SharePoint.Lists.Gateway;

namespace SharePoint.Lists.Modeling;

/// <summary>
/// Makes the model of one Entity from what is declared of it, and from conventions for what is not. A declaration that says too
/// little, or contradicts itself or the Entity's class, is refused with a message naming the Entity, its List and its Site Role.
/// </summary>
internal sealed class EntityModelFactory
{
    private const string KeyPropertyName = "Id";

    private readonly EntityDeclaration _declaration;
    private readonly Type _type;
    private readonly ListIdentity _list;
    private readonly string _siteRole;
    private readonly List<PropertyInfo> _properties;

    /// <exception cref="InvalidOperationException">The declaration gives the Entity no List, or no Site Role.</exception>
    public EntityModelFactory(EntityDeclaration declaration)
    {
        _declaration = declaration;
        _type = declaration.Type;
        _list = declaration.List ?? throw ModelError("has no List. Map it with ToList(\"Lists/...\") or ToListWithTitle(\"...\")");
        _siteRole = declaration.SiteRole ?? throw ModelError($"(List {_list}) has no Site Role. Place it with InSiteRole(\"...\")");
        _properties = EntityProperties.Of(_type).Where(p => p.CanRead && p.CanWrite).ToList();
    }

    /// <summary>The Entity's List and Site Role, as every message gives them.</summary>
    private string Place => $"(List {_list}, Site Role {_siteRole})";

    /// <summary>The model of the Entity, whose Relationships are linked once every Entity has one (<see cref="RelationshipsOf"/>).</summary>
    /// <exception cref="InvalidOperationException">The declaration cannot be made a model of.</exception>
    public EntityModel Build()
    {
        if (_type.GetConstructor(Type.EmptyTypes) is null)
        {
            throw ModelError($"(List {_list}) needs a public parameterless constructor");
        }

        var idProperty = _properties.SingleOrDefault(p => p.Name == KeyPropertyName && p.PropertyType == typeof(int))
            ?? throw ModelError($"(List {_list}) needs a public 'int {KeyPropertyName}' property with a setter, which may be private, for the SharePoint item id");
        var relationshipProperties = RelationshipProperties();
        var versionProperty = VersionProperty();
        var columns = _properties
            .Where(p => p != idProperty && p != versionProperty && !_declaration.Ignores(p.Name) && !relationshipProperties.Contains(p.Name))
            .Select(p => new ColumnMapping(p, _declaration.ColumnNames.GetValueOrDefault(p.Name, p.Name)))
            .ToList();
        CheckMappings(columns);
        return new EntityModel(_type, _list, _siteRole, idProperty, columns)
        {
            VersionProperty = versionProperty,
            Scope = _declaration.Scope,
            OptionalColumns = OptionalColumns(columns),
            ReadOnlyColumns = MarkedColumns(_declaration.ReadOnly, "HasReadOnlyColumn", columns).Select(c => c.ColumnName).ToHashSet(StringComparer.Ordinal),
        };
    }

    /// <summary>The Entity's Relationships, one per navigation, given the model of every Entity they may point at.</summary>
    /// <exception cref="InvalidOperationException">One points at an Entity it cannot reach.</exception>
    public IReadOnlyList<Relationship> RelationshipsOf(EntityModel entity, IReadOnlyDictionary<Type, EntityModel> entities) =>
        _declaration.Navigations.Select(navigation => RelationshipOf(navigation, entity, entities)).ToList();

    private void CheckMappings(List<ColumnMapping> columns)
    {
        foreach (var name in _declaration.ColumnNames.Keys.Where(name => columns.All(c => c.Property.Name != name)))
        {
            throw new InvalidOperationException(
                $"Property '{_type.Name}.{name}' {Place} is mapped to column '{_declaration.ColumnNames[name]}', " +
                $"but only public properties with a setter, other than '{KeyPropertyName}', can be mapped to a column.");
        }

        foreach (var column in columns.Where(c => !_declaration.ColumnNames.ContainsKey(c.Property.Name) && !PropertyTypes.CanMapByConvention(c.Property.PropertyType)))
        {
            throw new InvalidOperationException(
                $"Property '{_type.Name}.{column.Property.Name}' of type {column.Property.PropertyType.Name} {Place} " +
                $"cannot be mapped to a column by convention. Map it with HasColumnName(e => e.{column.Property.Name}, \"InternalName\") " +
                $"or leave it out with Ignore(e => e.{column.Property.Name}).");
        }
    }

    /// <summary>The internal names of the columns marked with <c>HasOptionalColumn</c>.</summary>
    private HashSet<string> OptionalColumns(List<ColumnMapping> columns)
    {
        var optional = MarkedColumns(_declaration.Optional, "HasOptionalColumn", columns).ToList();
        foreach (var (property, column) in optional.Where(c => !PropertyTypes.CanBeNull(c.Property.PropertyType)))
        {
            throw new InvalidOperationException(
                $"Property '{_type.Name}.{property.Name}' {Place} maps to Optional Column '{column}', so it " +
                $"holds null for a Site without the column, but its type {property.PropertyType.Name} cannot. Make the property nullable.");
        }

        return optional.Select(c => c.ColumnName).ToHashSet(StringComparer.Ordinal);
    }

    /// <summary>
    /// The columns marked with a method such as <c>HasOptionalColumn</c>, by a mapped property, a lookup's navigation or its id
    /// property, each with the property that holds its value.
    /// </summary>
    private IEnumerable<ColumnMapping> MarkedColumns(IReadOnlySet<string> marked, string method, List<ColumnMapping> columns) =>
        marked.Select(name => ColumnBehind(name, columns) ?? throw new InvalidOperationException(
            $"Property '{_type.Name}.{name}' {Place} is marked with {method}, but it maps to no " +
            "column. Name a property mapped to a column, or a navigation over a lookup column or its id property."));

    /// <summary>
    /// The column a name stands for, with the property that holds its value; <c>null</c> if it stands for none. Of two lookups that
    /// share an id property, that names the one declared last.
    /// </summary>
    private ColumnMapping? ColumnBehind(string name, List<ColumnMapping> columns)
    {
        foreach (var navigation in _declaration.Navigations.Reverse())
        {
            if (navigation.Route is not NavigationRoute.ByLookup lookup)
            {
                continue;
            }

            var id = IdPropertyOf(navigation, lookup);
            if (navigation.Property.Name == name || id?.Name == name)
            {
                return new ColumnMapping(id ?? navigation.Property, lookup.Column);
            }
        }

        return columns.FirstOrDefault(c => c.Property.Name == name);
    }

    /// <summary>The property mapped with <c>HasVersion</c>, if any: a public <c>int</c> or <c>int?</c> with a setter, other than the key.</summary>
    private PropertyInfo? VersionProperty()
    {
        if (_declaration.VersionProperty is not { } name)
        {
            return null;
        }

        var property = _properties.SingleOrDefault(p => p.Name == name);
        return property is not null && name != KeyPropertyName && PropertyTypes.WithoutNull(property.PropertyType) == typeof(int)
            ? property
            : throw new InvalidOperationException(
                $"Property '{_type.Name}.{name}' {Place} is mapped with HasVersion to the item's Item Version, " +
                $"but only a public int or int? property with a setter, other than '{KeyPropertyName}', can hold it.");
    }

    /// <summary>
    /// The names of the navigation and lookup id properties, which map to no column of their own. A Logical Relationship's
    /// referencing key is an ordinary mapped column.
    /// </summary>
    private HashSet<string> RelationshipProperties()
    {
        var names = new HashSet<string>(StringComparer.Ordinal);
        foreach (var navigation in _declaration.Navigations)
        {
            CheckNavigation(navigation);
            names.Add(navigation.Property.Name);
            if (navigation.Route is NavigationRoute.ByLookup lookup && IdPropertyOf(navigation, lookup) is { } idProperty)
            {
                names.Add(idProperty.Name);
            }
        }

        return names;
    }

    private void CheckNavigation(NavigationDeclaration navigation)
    {
        var name = $"{_type.Name}.{navigation.Property.Name}";
        if (!_properties.Contains(navigation.Property))
        {
            throw new InvalidOperationException($"Navigation '{name}' {Place} needs a setter, so it can be filled.");
        }

        if (navigation.Route is null)
        {
            throw NoRoute(navigation);
        }

        if (navigation.IsCollection && !navigation.Property.PropertyType.IsAssignableFrom(typeof(List<>).MakeGenericType(navigation.RelatedType)))
        {
            var related = navigation.RelatedType.Name;
            throw new InvalidOperationException(
                $"Collection navigation '{name}' {Place} is of type {navigation.Property.PropertyType.Name}, " +
                $"which cannot hold a List<{related}>. Declare it as List<{related}>, " +
                $"IList<{related}>, IReadOnlyList<{related}> or another type a List<{related}> can be assigned to.");
        }
    }

    /// <summary>The error for a navigation that neither <c>ViaLookup</c> nor <c>ViaKey</c> has been called for.</summary>
    private InvalidOperationException NoRoute(NavigationDeclaration navigation)
    {
        var property = navigation.Property.Name;
        return new InvalidOperationException(
            $"Navigation '{_type.Name}.{property}' {Place} does not say how the Lists are related. " +
            (navigation.IsCollection
                ? $"Declare the multi-value lookup column with HasMany(e => e.{property}).ViaLookup(\"LookupColumn\")."
                : $"Declare the lookup column with HasOne(e => e.{property}).ViaLookup(\"LookupColumn\"), " +
                  $"or the key properties with HasOne(e => e.{property}).ViaKey(e => e.ReferencingKey, r => r.ReferencedKey)."));
    }

    /// <summary>
    /// The property holding what a lookup points at by id: the one named with <c>ViaLookup</c>, else by convention the one named
    /// after the navigation (<see cref="IdPropertyNames"/>), unless something else is said of that.
    /// </summary>
    private PropertyInfo? IdPropertyOf(NavigationDeclaration navigation, NavigationRoute.ByLookup lookup)
    {
        Func<Type, bool> holdsIds = navigation.IsCollection ? PropertyTypes.IsIdList : PropertyTypes.IsId;
        if (lookup.IdProperty is not { } named)
        {
            return IdPropertyNames(navigation)
                .Select(name => _properties.SingleOrDefault(p => p.Name == name && holdsIds(p.PropertyType) && _declaration.LeavesToConvention(name)))
                .FirstOrDefault(p => p is not null);
        }

        return _properties.Contains(named) && holdsIds(named.PropertyType)
            ? named
            : throw new InvalidOperationException(
                $"Lookup {(navigation.IsCollection ? "ids" : "id")} property '{_type.Name}.{named.Name}' of Navigation '{_type.Name}.{navigation.Property.Name}' " +
                $"{Place} must be a public " +
                (navigation.IsCollection
                    ? "property with a setter that can hold a List<int>, e.g. List<int> or IReadOnlyList<int>."
                    : "int or int? property with a setter."));
    }

    /// <summary>
    /// What the id property of a navigation is called by convention: the navigation's name plus <c>Id</c> (e.g.
    /// <c>CustomerId</c>). For a collection its name plus <c>Ids</c>, or, for one named in a regular English plural, its
    /// singular plus <c>Ids</c> (e.g. <c>TagIds</c> for <c>Tags</c>, <c>CategoryIds</c> for <c>Categories</c>).
    /// </summary>
    private static IEnumerable<string> IdPropertyNames(NavigationDeclaration navigation)
    {
        var name = navigation.Property.Name;
        if (!navigation.IsCollection)
        {
            yield return name + KeyPropertyName;
            yield break;
        }

        const string ids = KeyPropertyName + "s";
        yield return name + ids;
        if (name.Length > 3 && name.EndsWith("ies", StringComparison.Ordinal))
        {
            yield return name[..^3] + "y" + ids;
        }
        else if (name.Length > 1 && name.EndsWith('s'))
        {
            yield return name[..^1] + ids;
        }
    }

    private Relationship RelationshipOf(NavigationDeclaration navigation, EntityModel entity, IReadOnlyDictionary<Type, EntityModel> entities)
    {
        if (!entities.TryGetValue(navigation.RelatedType, out var referenced))
        {
            throw new InvalidOperationException(
                $"Navigation '{_type.Name}.{navigation.Property.Name}' {Place} points to Entity '{navigation.RelatedType.Name}', " +
                $"which is not part of the model. Configure it with model.Entity<{navigation.RelatedType.Name}>().ToList(...).InSiteRole(...).");
        }

        return navigation.Route switch
        {
            NavigationRoute.ByLookup lookup => LookupRelationshipOf(navigation, lookup, entity, referenced),
            NavigationRoute.ByKey keys => LogicalRelationshipOf(navigation, keys, entity, referenced),
            _ => throw NoRoute(navigation),
        };
    }

    private LookupRelationship LookupRelationshipOf(NavigationDeclaration navigation, NavigationRoute.ByLookup lookup, EntityModel entity, EntityModel referenced)
    {
        if (!string.Equals(referenced.SiteRole, _siteRole, StringComparison.Ordinal))
        {
            throw new InvalidOperationException(
                $"Lookup Relationship '{_type.Name}.{navigation.Property.Name}' (lookup column '{lookup.Column}') crosses Site Roles: its Referencing List {_list} " +
                $"is in Site Role {_siteRole}, but its Referenced List {referenced.List} (Entity '{referenced.Name}') is in Site Role {referenced.SiteRole}. " +
                "SharePoint follows a lookup column only within one Site; relate the Lists with a Logical Relationship (ViaKey) instead.");
        }

        var idProperty = IdPropertyOf(navigation, lookup);
        return navigation.IsCollection
            ? new MultiLookupRelationship(entity, navigation.Property, referenced, lookup.Column, idProperty)
            : new SingleLookupRelationship(entity, navigation.Property, referenced, lookup.Column, idProperty);
    }

    /// <summary>
    /// Links a navigation declared with <c>ViaKey</c> to its key properties: on either side the item id or a property
    /// mapped to a column, of one key type that CAML can compare.
    /// </summary>
    private LogicalRelationship LogicalRelationshipOf(NavigationDeclaration navigation, NavigationRoute.ByKey keys, EntityModel entity, EntityModel referenced)
    {
        var name = $"{_type.Name}.{navigation.Property.Name}";
        var referencingKey = KeyOf(entity, keys.ReferencingKey, name, "referencing");
        var referencedKey = KeyOf(referenced, keys.ReferencedKey, name, "referenced");

        var keyType = PropertyTypes.WithoutNull(referencingKey.Property.PropertyType);
        if (keyType != PropertyTypes.WithoutNull(referencedKey.Property.PropertyType) || !IsKeyType(keyType))
        {
            throw new InvalidOperationException(
                $"Logical Relationship '{name}' {Place} pairs referencing key " +
                $"'{entity.Name}.{referencingKey.Property.Name}' of type {PropertyTypes.NameOf(referencingKey.Property.PropertyType)} with referenced key " +
                $"'{referenced.Name}.{referencedKey.Property.Name}' of type {PropertyTypes.NameOf(referencedKey.Property.PropertyType)}. " +
                "Both keys must be of the same type, nullable or not: a string or a number.");
        }

        if (WhyNoReferencedKey(referencedKey, referenced) is { } reason)
        {
            throw new InvalidOperationException(
                $"Logical Relationship '{name}' {Place} is keyed on '{referenced.Name}.{referencedKey.Property.Name}', {reason}");
        }

        return new LogicalRelationship(entity, navigation.Property, referenced, referencingKey, referencedKey);
    }

    /// <summary>Why items cannot be told apart by a key; <c>null</c> if they can.</summary>
    private static string? WhyNoReferencedKey(KeyProperty key, EntityModel referenced)
    {
        if (key.ColumnName == EntityModel.ContentTypeColumnName)
        {
            return "a content type, which is no key: many items have the same.";
        }

        return referenced.OptionalColumns.Contains(key.ColumnName)
            ? $"Optional Column '{key.ColumnName}', but the referenced key must exist on every Site."
            : null;
    }

    /// <summary>The key property with this name: the item id, or a property mapped to a column.</summary>
    private static KeyProperty KeyOf(EntityModel entity, string propertyName, string relationship, string side)
    {
        if (propertyName == entity.IdProperty.Name)
        {
            return new KeyProperty(entity.IdProperty, EntityModel.KeyColumnName);
        }

        return entity.FindMapping(propertyName) is { } column
            ? new KeyProperty(column.Property, column.ColumnName)
            : throw new InvalidOperationException(
                $"Logical Relationship '{relationship}' names '{entity.Name}.{propertyName}' as its {side} key, but Entity '{entity.Name}' " +
                $"(List {entity.List}, Site Role {entity.SiteRole}) has no property '{propertyName}' mapped to a column. " +
                $"A key must be '{entity.IdProperty.Name}' or a public property with a setter, mapped to a column: not ignored, and not a navigation or lookup id property.");
    }

    /// <summary>Strings and numbers: the key types CAML compares by value in an <c>In</c>.</summary>
    private static bool IsKeyType(Type type) => type == typeof(string) || PropertyTypes.IsNumber(type);

    private InvalidOperationException ModelError(string problem) => new($"Entity '{_type.Name}' {problem}.");
}
