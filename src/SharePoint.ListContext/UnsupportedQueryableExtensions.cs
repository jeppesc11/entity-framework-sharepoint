using System.ComponentModel;
using System.Linq.Expressions;
using SharePoint.Lists.Querying;

namespace SharePoint.Lists;

/// <summary>
/// The common operators of LINQ and Entity Framework that SharePoint has nothing for. They are here so that the compiler says what to do instead. Otherwise it would
/// take those of .NET and of Entity Framework, which fit any <see cref="IQueryable{T}"/>: they compile, and throw when they run, or do nothing without a word.
/// </summary>
/// <remarks>
/// The compiler prefers these because they take an <see cref="IListQueryable{TEntity}"/>. For that, each has an overload for every one of .NET and of Entity
/// Framework. Those that go on with a query return one, so that a query has this one error, and no other after it.
/// </remarks>
[EditorBrowsable(EditorBrowsableState.Never)]
public static class UnsupportedQueryableExtensions
{
    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Count, error: true)]
    public static int Count<TEntity>(this IListQueryable<TEntity> source) =>
        throw new NotSupportedException(UnsupportedOperators.Count);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Count, error: true)]
    public static int Count<TEntity>(this IListQueryable<TEntity> source, Expression<Func<TEntity, bool>> predicate) =>
        throw new NotSupportedException(UnsupportedOperators.Count);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Count, error: true)]
    public static Task<int> CountAsync<TEntity>(this IListQueryable<TEntity> source, CancellationToken cancellationToken = default) =>
        throw new NotSupportedException(UnsupportedOperators.Count);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Count, error: true)]
    public static Task<int> CountAsync<TEntity>(
        this IListQueryable<TEntity> source,
        Expression<Func<TEntity, bool>> predicate,
        CancellationToken cancellationToken = default) =>
        throw new NotSupportedException(UnsupportedOperators.Count);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Sum, error: true)]
    public static TEntity Sum<TEntity>(this IListQueryable<TEntity> source) =>
        throw new NotSupportedException(UnsupportedOperators.Sum);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Sum, error: true)]
    public static TResult Sum<TEntity, TResult>(this IListQueryable<TEntity> source, Expression<Func<TEntity, TResult>> selector) =>
        throw new NotSupportedException(UnsupportedOperators.Sum);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Sum, error: true)]
    public static Task<TEntity> SumAsync<TEntity>(this IListQueryable<TEntity> source, CancellationToken cancellationToken = default) =>
        throw new NotSupportedException(UnsupportedOperators.Sum);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Sum, error: true)]
    public static Task<TResult> SumAsync<TEntity, TResult>(
        this IListQueryable<TEntity> source,
        Expression<Func<TEntity, TResult>> selector,
        CancellationToken cancellationToken = default) =>
        throw new NotSupportedException(UnsupportedOperators.Sum);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Average, error: true)]
    public static TEntity Average<TEntity>(this IListQueryable<TEntity> source) =>
        throw new NotSupportedException(UnsupportedOperators.Average);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Average, error: true)]
    public static TResult Average<TEntity, TResult>(this IListQueryable<TEntity> source, Expression<Func<TEntity, TResult>> selector) =>
        throw new NotSupportedException(UnsupportedOperators.Average);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Average, error: true)]
    public static Task<TEntity> AverageAsync<TEntity>(this IListQueryable<TEntity> source, CancellationToken cancellationToken = default) =>
        throw new NotSupportedException(UnsupportedOperators.Average);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Average, error: true)]
    public static Task<TResult> AverageAsync<TEntity, TResult>(
        this IListQueryable<TEntity> source,
        Expression<Func<TEntity, TResult>> selector,
        CancellationToken cancellationToken = default) =>
        throw new NotSupportedException(UnsupportedOperators.Average);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Max, error: true)]
    public static TEntity Max<TEntity>(this IListQueryable<TEntity> source) =>
        throw new NotSupportedException(UnsupportedOperators.Max);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Max, error: true)]
    public static TEntity Max<TEntity>(this IListQueryable<TEntity> source, IComparer<TEntity>? comparer) =>
        throw new NotSupportedException(UnsupportedOperators.Max);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Max, error: true)]
    public static TResult Max<TEntity, TResult>(this IListQueryable<TEntity> source, Expression<Func<TEntity, TResult>> selector) =>
        throw new NotSupportedException(UnsupportedOperators.Max);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Max, error: true)]
    public static Task<TEntity> MaxAsync<TEntity>(this IListQueryable<TEntity> source, CancellationToken cancellationToken = default) =>
        throw new NotSupportedException(UnsupportedOperators.Max);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Max, error: true)]
    public static Task<TResult> MaxAsync<TEntity, TResult>(
        this IListQueryable<TEntity> source,
        Expression<Func<TEntity, TResult>> selector,
        CancellationToken cancellationToken = default) =>
        throw new NotSupportedException(UnsupportedOperators.Max);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Min, error: true)]
    public static TEntity Min<TEntity>(this IListQueryable<TEntity> source) =>
        throw new NotSupportedException(UnsupportedOperators.Min);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Min, error: true)]
    public static TEntity Min<TEntity>(this IListQueryable<TEntity> source, IComparer<TEntity>? comparer) =>
        throw new NotSupportedException(UnsupportedOperators.Min);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Min, error: true)]
    public static TResult Min<TEntity, TResult>(this IListQueryable<TEntity> source, Expression<Func<TEntity, TResult>> selector) =>
        throw new NotSupportedException(UnsupportedOperators.Min);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Min, error: true)]
    public static Task<TEntity> MinAsync<TEntity>(this IListQueryable<TEntity> source, CancellationToken cancellationToken = default) =>
        throw new NotSupportedException(UnsupportedOperators.Min);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Min, error: true)]
    public static Task<TResult> MinAsync<TEntity, TResult>(
        this IListQueryable<TEntity> source,
        Expression<Func<TEntity, TResult>> selector,
        CancellationToken cancellationToken = default) =>
        throw new NotSupportedException(UnsupportedOperators.Min);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Last, error: true)]
    public static TEntity Last<TEntity>(this IListQueryable<TEntity> source) =>
        throw new NotSupportedException(UnsupportedOperators.Last);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Last, error: true)]
    public static TEntity Last<TEntity>(this IListQueryable<TEntity> source, Expression<Func<TEntity, bool>> predicate) =>
        throw new NotSupportedException(UnsupportedOperators.Last);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Last, error: true)]
    public static Task<TEntity> LastAsync<TEntity>(this IListQueryable<TEntity> source, CancellationToken cancellationToken = default) =>
        throw new NotSupportedException(UnsupportedOperators.Last);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Last, error: true)]
    public static Task<TEntity> LastAsync<TEntity>(
        this IListQueryable<TEntity> source,
        Expression<Func<TEntity, bool>> predicate,
        CancellationToken cancellationToken = default) =>
        throw new NotSupportedException(UnsupportedOperators.Last);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Last, error: true)]
    public static TEntity? LastOrDefault<TEntity>(this IListQueryable<TEntity> source) =>
        throw new NotSupportedException(UnsupportedOperators.Last);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Last, error: true)]
    public static TEntity LastOrDefault<TEntity>(this IListQueryable<TEntity> source, TEntity defaultValue) =>
        throw new NotSupportedException(UnsupportedOperators.Last);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Last, error: true)]
    public static TEntity? LastOrDefault<TEntity>(this IListQueryable<TEntity> source, Expression<Func<TEntity, bool>> predicate) =>
        throw new NotSupportedException(UnsupportedOperators.Last);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Last, error: true)]
    public static TEntity LastOrDefault<TEntity>(this IListQueryable<TEntity> source, Expression<Func<TEntity, bool>> predicate, TEntity defaultValue) =>
        throw new NotSupportedException(UnsupportedOperators.Last);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Last, error: true)]
    public static Task<TEntity?> LastOrDefaultAsync<TEntity>(this IListQueryable<TEntity> source, CancellationToken cancellationToken = default) =>
        throw new NotSupportedException(UnsupportedOperators.Last);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Last, error: true)]
    public static Task<TEntity?> LastOrDefaultAsync<TEntity>(
        this IListQueryable<TEntity> source,
        Expression<Func<TEntity, bool>> predicate,
        CancellationToken cancellationToken = default) =>
        throw new NotSupportedException(UnsupportedOperators.Last);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Skip, error: true)]
    public static IListQueryable<TEntity> Skip<TEntity>(this IListQueryable<TEntity> source, int count) =>
        throw new NotSupportedException(UnsupportedOperators.Skip);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.GroupBy, error: true)]
    public static IListQueryable<IGrouping<TKey, TEntity>> GroupBy<TEntity, TKey>(
        this IListQueryable<TEntity> source,
        Expression<Func<TEntity, TKey>> keySelector,
        IEqualityComparer<TKey>? comparer = null) =>
        throw new NotSupportedException(UnsupportedOperators.GroupBy);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.GroupBy, error: true)]
    public static IListQueryable<IGrouping<TKey, TElement>> GroupBy<TEntity, TKey, TElement>(
        this IListQueryable<TEntity> source,
        Expression<Func<TEntity, TKey>> keySelector,
        Expression<Func<TEntity, TElement>> elementSelector,
        IEqualityComparer<TKey>? comparer = null) =>
        throw new NotSupportedException(UnsupportedOperators.GroupBy);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.GroupBy, error: true)]
    public static IListQueryable<TResult> GroupBy<TEntity, TKey, TResult>(
        this IListQueryable<TEntity> source,
        Expression<Func<TEntity, TKey>> keySelector,
        Expression<Func<TKey, IEnumerable<TEntity>, TResult>> resultSelector,
        IEqualityComparer<TKey>? comparer = null) =>
        throw new NotSupportedException(UnsupportedOperators.GroupBy);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.GroupBy, error: true)]
    public static IListQueryable<TResult> GroupBy<TEntity, TKey, TElement, TResult>(
        this IListQueryable<TEntity> source,
        Expression<Func<TEntity, TKey>> keySelector,
        Expression<Func<TEntity, TElement>> elementSelector,
        Expression<Func<TKey, IEnumerable<TElement>, TResult>> resultSelector,
        IEqualityComparer<TKey>? comparer = null) =>
        throw new NotSupportedException(UnsupportedOperators.GroupBy);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Join, error: true)]
    public static IListQueryable<TResult> Join<TEntity, TInner, TKey, TResult>(
        this IListQueryable<TEntity> source,
        IEnumerable<TInner> inner,
        Expression<Func<TEntity, TKey>> outerKeySelector,
        Expression<Func<TInner, TKey>> innerKeySelector,
        Expression<Func<TEntity, TInner, TResult>> resultSelector,
        IEqualityComparer<TKey>? comparer = null) =>
        throw new NotSupportedException(UnsupportedOperators.Join);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Distinct, error: true)]
    public static IListQueryable<TEntity> Distinct<TEntity>(this IListQueryable<TEntity> source, IEqualityComparer<TEntity>? comparer = null) =>
        throw new NotSupportedException(UnsupportedOperators.Distinct);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.AsNoTracking, error: true)]
    public static IListQueryable<TEntity> AsNoTracking<TEntity>(this IListQueryable<TEntity> source) =>
        throw new NotSupportedException(UnsupportedOperators.AsNoTracking);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.AsSplitQuery, error: true)]
    public static IListQueryable<TEntity> AsSplitQuery<TEntity>(this IListQueryable<TEntity> source) =>
        throw new NotSupportedException(UnsupportedOperators.AsSplitQuery);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.ExecuteDelete, error: true)]
    public static int ExecuteDelete<TEntity>(this IListQueryable<TEntity> source) =>
        throw new NotSupportedException(UnsupportedOperators.ExecuteDelete);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.ExecuteDelete, error: true)]
    public static Task<int> ExecuteDeleteAsync<TEntity>(this IListQueryable<TEntity> source, CancellationToken cancellationToken = default) =>
        throw new NotSupportedException(UnsupportedOperators.ExecuteDelete);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Include, error: true)]
    public static IListQueryable<TEntity> Include<TEntity>(this IListQueryable<TEntity> source, string navigationPropertyPath) =>
        throw new NotSupportedException(UnsupportedOperators.Include);
}
