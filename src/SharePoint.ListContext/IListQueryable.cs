using System.ComponentModel;

namespace SharePoint.Lists;

/// <summary>Any <see cref="IListQueryable{TEntity}"/>. Use that one: this is only here so that a method of your own can have the name of one of the library's.</summary>
/// <remarks>
/// An application may have written a <c>CountAsync</c> or a <c>ToArrayAsync</c> itself, for an <see cref="IListQueryable{TEntity}"/>. If one of the library's took that too, the call would be
/// ambiguous. So those that came after 0.1.1 take this: the compiler prefers the application's, and either one to those that take any <see cref="IQueryable{T}"/>, as Entity Framework's do.
/// </remarks>
/// <typeparam name="TEntity">What the query returns.</typeparam>
[EditorBrowsable(EditorBrowsableState.Never)]
public interface IListQueryableBase<out TEntity> : IQueryable<TEntity>
{
}

/// <summary>
/// A query over a <see cref="ListSet{TEntity}"/>: what the operators SharePoint can carry out return, and what the ones that
/// run a query (<see cref="ListQueryableExtensions.ToListAsync{TEntity}"/> and the like) are called on. It has a type of its
/// own so they never clash with those of PnP.Core or another library, which are called on any <see cref="IQueryable{T}"/>, in
/// a file that uses both. The common operators that SharePoint has no equivalent of, such as <c>Skip</c>, do not compile, and the error
/// says what to do instead. After any other, such as <c>SkipWhile</c>, a query is a plain <see cref="IQueryable{T}"/> again, which the
/// library's operators do not take.
/// </summary>
/// <typeparam name="TEntity">What the query returns: an Entity, or what a <c>Select</c> makes of it.</typeparam>
public interface IListQueryable<out TEntity> : IListQueryableBase<TEntity>
{
}

/// <summary>A query whose last operator ordered it, so <c>ThenBy</c> can order it further.</summary>
/// <typeparam name="TEntity">What the query returns.</typeparam>
public interface IOrderedListQueryable<out TEntity> : IListQueryable<TEntity>, IOrderedQueryable<TEntity>
{
}
