using System.Linq.Expressions;
using SharePoint.Lists.Modeling;

namespace SharePoint.Lists;

/// <summary>Configures how a navigation property of <typeparamref name="TEntity"/> reaches one item of <typeparamref name="TRelated"/>'s List.</summary>
/// <typeparam name="TEntity">The Entity of the Referencing List.</typeparam>
/// <typeparam name="TRelated">The Entity of the Referenced List.</typeparam>
public sealed class ReferenceNavigationBuilder<TEntity, TRelated>
    where TEntity : class
    where TRelated : class
{
    private readonly EntityTypeBuilder<TEntity> _entity;
    private readonly NavigationDeclaration _navigation;

    internal ReferenceNavigationBuilder(EntityTypeBuilder<TEntity> entity, NavigationDeclaration navigation)
    {
        _entity = entity;
        _navigation = navigation;
    }

    /// <summary>
    /// Declares a Lookup Relationship: the navigation follows the lookup column with this internal name on the
    /// Referencing List, which SharePoint can follow as a Server Join. Both Lists must be in the same Site Role.
    /// A property named like the navigation plus <c>Id</c> (e.g. <c>CustomerId</c>), of type <c>int</c> or <c>int?</c>,
    /// is filled with the referenced item's id, with or without <c>Include</c>.
    /// </summary>
    /// <param name="lookupColumn">The internal name of the lookup column, e.g. <c>Customer</c>.</param>
    public EntityTypeBuilder<TEntity> ViaLookup(string lookupColumn)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(lookupColumn);
        return Via(new NavigationRoute.ByLookup(lookupColumn));
    }

    /// <summary>
    /// Declares a Lookup Relationship like <see cref="ViaLookup(string)"/>, with the property that holds the referenced
    /// item's id named explicitly instead of by convention.
    /// </summary>
    /// <param name="lookupColumn">The internal name of the lookup column, e.g. <c>Customer</c>.</param>
    /// <param name="idProperty">The <c>int</c> or <c>int?</c> property holding the referenced item's id, e.g. <c>r => r.CustomerRef</c>.</param>
    public EntityTypeBuilder<TEntity> ViaLookup(string lookupColumn, Expression<Func<TEntity, int?>> idProperty)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(lookupColumn);
        return Via(new NavigationRoute.ByLookup(lookupColumn, PropertySelector.PropertyOf(idProperty)));
    }

    /// <summary>
    /// Declares a Logical Relationship: the navigation points at the item of <typeparamref name="TRelated"/>'s List whose
    /// <paramref name="referencedKey"/> holds this item's <paramref name="referencingKey"/>. It needs no lookup column and
    /// may span Sites, e.g. from a List on a customer Site to a List on the hub; <c>Include</c> follows it as an In-Memory
    /// Join. Both keys are the item id or properties mapped to columns, of the same string or number type (nullable or
    /// not). The referenced key must be unique on the Referenced List: a key held by two items fails the query. Text is
    /// compared as SharePoint does it: keys that differ only in case or in spaces at the end are one, and so may others be, by the
    /// language of the Site of <typeparamref name="TRelated"/>'s List: an English one takes <c>æ</c> for <c>ae</c>, and a Danish one
    /// does not. Two that differ in characters which count as nothing to SharePoint, such as emojis, are not one. An item whose key is written alike goes before one whose key is not. Should SharePoint find an item by a key
    /// that the library cannot tell to be the same as its own, the query fails too. So it is safest to write a key alike in both Lists.
    /// </summary>
    /// <typeparam name="TReferencingKey">The type of the referencing key.</typeparam>
    /// <typeparam name="TReferencedKey">The type of the referenced key.</typeparam>
    /// <param name="referencingKey">The property of this Entity holding the key value, e.g. <c>e => e.ClientNumber</c>.</param>
    /// <param name="referencedKey">The property of the Referenced Entity holding the unique key value, e.g. <c>c => c.ClientNumber</c>.</param>
    public EntityTypeBuilder<TEntity> ViaKey<TReferencingKey, TReferencedKey>(
        Expression<Func<TEntity, TReferencingKey>> referencingKey,
        Expression<Func<TRelated, TReferencedKey>> referencedKey)
    {
        ArgumentNullException.ThrowIfNull(referencingKey);
        ArgumentNullException.ThrowIfNull(referencedKey);
        return ViaKey(PropertySelector.PropertyOf(referencingKey).Name, PropertySelector.PropertyOf(referencedKey).Name);
    }

    /// <summary>
    /// Declares a Logical Relationship like <see cref="ViaKey{TReferencingKey, TReferencedKey}"/>, with the key
    /// properties named instead of selected.
    /// </summary>
    /// <param name="referencingKey">The name of the property of this Entity holding the key value, e.g. <c>ClientNumber</c>.</param>
    /// <param name="referencedKey">The name of the property of the Referenced Entity holding the unique key value.</param>
    public EntityTypeBuilder<TEntity> ViaKey(string referencingKey, string referencedKey)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(referencingKey);
        ArgumentException.ThrowIfNullOrWhiteSpace(referencedKey);
        return Via(new NavigationRoute.ByKey(referencingKey, referencedKey));
    }

    private EntityTypeBuilder<TEntity> Via(NavigationRoute route)
    {
        _navigation.Route = route;
        return _entity;
    }
}
