namespace SharePoint.Lists;

/// <summary>
/// A query whose last operator was an <c>Include</c> of a navigation of type <typeparamref name="TProperty"/>, so a
/// further Relationship of the included Entity can be continued from it.
/// </summary>
/// <typeparam name="TEntity">The Entity the query returns.</typeparam>
/// <typeparam name="TProperty">The type of the navigation included last.</typeparam>
public interface IIncludableQueryable<out TEntity, out TProperty> : IListQueryable<TEntity>
{
}
