using System.Linq.Expressions;
using SharePoint.Lists.Modeling;

namespace SharePoint.Lists;

/// <summary>
/// Configures how a collection navigation property of <typeparamref name="TEntity"/> reaches the items of
/// <typeparamref name="TRelated"/>'s List that a multi-value lookup column points at.
/// </summary>
/// <typeparam name="TEntity">The Entity of the Referencing List.</typeparam>
/// <typeparam name="TRelated">The Entity of the Referenced List.</typeparam>
public sealed class CollectionNavigationBuilder<TEntity, TRelated>
    where TEntity : class
    where TRelated : class
{
    private readonly EntityTypeBuilder<TEntity> _entity;
    private readonly NavigationDeclaration _navigation;

    internal CollectionNavigationBuilder(EntityTypeBuilder<TEntity> entity, NavigationDeclaration navigation)
    {
        _entity = entity;
        _navigation = navigation;
    }

    /// <summary>
    /// Declares a Lookup Relationship over a multi-value lookup column on the Referencing List. Both Lists must be in the
    /// same Site Role. <c>Include</c> loads it as an In-Memory Join: the referenced items are fetched by id once the
    /// query's rows are known. A property named like the navigation plus <c>Ids</c>, or like its singular plus <c>Ids</c>
    /// (e.g. <c>CategoryIds</c> for <c>Categories</c>), that can hold a <c>List&lt;int&gt;</c> is filled with the
    /// referenced items' ids, with or without <c>Include</c>.
    /// </summary>
    /// <remarks>
    /// SharePoint leaves out an item that is in the recycle bin, or on which the column that the lookup shows, mostly <c>Title</c>, is
    /// empty (verified on a tenant), and returns it again when it is restored, or has a value. An Update naming no columns keeps it as
    /// long as the ids are as the List Context read them. Ids that are changed, named in the Update, or of an Entity that the List
    /// Context did not read are written as they are, which removes it from the lookup.
    /// </remarks>
    /// <param name="lookupColumn">The internal name of the multi-value lookup column, e.g. <c>ProductCategories</c>.</param>
    public EntityTypeBuilder<TEntity> ViaLookup(string lookupColumn)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(lookupColumn);
        return Via(new NavigationRoute.ByLookup(lookupColumn));
    }

    /// <summary>
    /// Declares a Lookup Relationship over a multi-value lookup column like <see cref="ViaLookup(string)"/>, with the
    /// property that holds the referenced items' ids named explicitly instead of by convention.
    /// </summary>
    /// <param name="lookupColumn">The internal name of the multi-value lookup column, e.g. <c>ProductCategories</c>.</param>
    /// <param name="idsProperty">The property holding the referenced items' ids, e.g. <c>p => p.CategoryRefs</c>; it must accept a <c>List&lt;int&gt;</c>.</param>
    public EntityTypeBuilder<TEntity> ViaLookup(string lookupColumn, Expression<Func<TEntity, IEnumerable<int>?>> idsProperty)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(lookupColumn);
        return Via(new NavigationRoute.ByLookup(lookupColumn, PropertySelector.PropertyOf(idsProperty)));
    }

    private EntityTypeBuilder<TEntity> Via(NavigationRoute.ByLookup route)
    {
        _navigation.Route = route;
        return _entity;
    }
}
