using System.Reflection;
using SharePoint.Lists.Gateway;

namespace SharePoint.Lists.Modeling;

/// <summary>
/// What a List Context's <c>OnModelCreating</c> says of one Entity, as the public builders record it, a later word on a property
/// taking back an earlier one. <see cref="EntityModelFactory"/> makes the Entity's model of it.
/// </summary>
/// <param name="type">The Entity.</param>
internal sealed class EntityDeclaration(Type type)
{
    private readonly Dictionary<string, string> _columnNames = new(StringComparer.Ordinal);
    private readonly HashSet<string> _ignored = new(StringComparer.Ordinal);
    private readonly HashSet<string> _optional = new(StringComparer.Ordinal);
    private readonly HashSet<string> _readOnly = new(StringComparer.Ordinal);
    private readonly Dictionary<string, NavigationDeclaration> _navigations = new(StringComparer.Ordinal);

    public Type Type { get; } = type;

    public ListIdentity? List { get; set; }

    public string? SiteRole { get; set; }

    public ListScope Scope { get; set; } = ListScope.Items;

    /// <summary>The name of the property mapped to the Item Version; <c>null</c> for none.</summary>
    public string? VersionProperty { get; private set; }

    /// <summary>The internal name of the column each property with one named for it maps to, by the property's name.</summary>
    public IReadOnlyDictionary<string, string> ColumnNames => _columnNames;

    /// <summary>The names of the properties whose columns are marked Optional Columns.</summary>
    public IReadOnlySet<string> Optional => _optional;

    /// <summary>The names of the properties whose columns are marked read-only.</summary>
    public IReadOnlySet<string> ReadOnly => _readOnly;

    public IReadOnlyCollection<NavigationDeclaration> Navigations => _navigations.Values;

    public bool Ignores(string property) => _ignored.Contains(property);

    /// <summary>Whether nothing says what a property is, so that a convention may.</summary>
    public bool LeavesToConvention(string property) =>
        !_columnNames.ContainsKey(property) && !_ignored.Contains(property) && !_navigations.ContainsKey(property);

    public void MapToColumn(string property, string internalName)
    {
        _ignored.Remove(property);
        ForgetVersion(property);
        _columnNames[property] = internalName;
    }

    public void MapToVersion(string property)
    {
        _columnNames.Remove(property);
        _ignored.Remove(property);
        VersionProperty = property;
    }

    public void MarkOptional(string property) => _optional.Add(property);

    public void MarkReadOnly(string property) => _readOnly.Add(property);

    /// <summary>
    /// Leaves a property out, with all that was said of it: also a navigation, or that it holds the id of a lookup, which is then
    /// left to the convention.
    /// </summary>
    public void Ignore(string property)
    {
        _columnNames.Remove(property);
        _optional.Remove(property);
        _readOnly.Remove(property);
        ForgetVersion(property);
        _navigations.Remove(property);
        foreach (var navigation in _navigations.Values)
        {
            if (navigation.Route is NavigationRoute.ByLookup { IdProperty: { } id } lookup && id.Name == property)
            {
                navigation.Route = lookup with { IdProperty = null };
            }
        }

        _ignored.Add(property);
    }

    /// <summary>Declares a property to be a navigation, whose <see cref="NavigationDeclaration.Route"/> is yet to be said.</summary>
    public NavigationDeclaration Navigate(PropertyInfo property, Type relatedType, bool isCollection)
    {
        _columnNames.Remove(property.Name);
        _ignored.Remove(property.Name);
        var navigation = new NavigationDeclaration(property, relatedType, isCollection);
        _navigations[property.Name] = navigation;
        return navigation;
    }

    private void ForgetVersion(string property)
    {
        if (VersionProperty == property)
        {
            VersionProperty = null;
        }
    }
}

/// <summary>A navigation property as declared.</summary>
/// <param name="property">The property.</param>
/// <param name="relatedType">The Entity of the Referenced List.</param>
/// <param name="isCollection">Whether it is a collection, declared with <c>HasMany</c> over a multi-value lookup.</param>
internal sealed class NavigationDeclaration(PropertyInfo property, Type relatedType, bool isCollection)
{
    public PropertyInfo Property { get; } = property;

    public Type RelatedType { get; } = relatedType;

    public bool IsCollection { get; } = isCollection;

    /// <summary>How it reaches the Referenced List; <c>null</c> until <c>ViaLookup</c> or <c>ViaKey</c> has said so.</summary>
    public NavigationRoute? Route { get; set; }
}

/// <summary>How a navigation reaches the Referenced List: by one of the kinds of Relationship.</summary>
internal abstract record NavigationRoute
{
    private NavigationRoute()
    {
    }

    /// <summary>By a lookup column, a Lookup Relationship.</summary>
    /// <param name="Column">The internal name of the lookup column.</param>
    /// <param name="IdProperty">The property named to hold the referenced item's id, or items' ids; <c>null</c> to find it by convention.</param>
    public sealed record ByLookup(string Column, PropertyInfo? IdProperty = null) : NavigationRoute;

    /// <summary>By matching key values, a Logical Relationship.</summary>
    /// <param name="ReferencingKey">The name of the Referencing Entity's key property.</param>
    /// <param name="ReferencedKey">The name of the Referenced Entity's key property.</param>
    public sealed record ByKey(string ReferencingKey, string ReferencedKey) : NavigationRoute;
}
