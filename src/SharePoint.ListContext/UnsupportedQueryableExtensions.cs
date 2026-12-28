using System.ComponentModel;
using System.Linq.Expressions;
using SharePoint.Lists.Querying;

namespace SharePoint.Lists;

/// <summary>
/// The common operators of LINQ and Entity Framework that SharePoint has nothing for. They are here so that the compiler says what to do instead. Otherwise it would
/// take those of .NET and of Entity Framework, which fit any <see cref="IQueryable{T}"/>: they compile, and throw when they run, or do nothing without a word.
/// </summary>
/// <remarks>
/// The compiler prefers these because they take an <see cref="IListQueryableBase{TEntity}"/>, which is closer to a query than an <see cref="IQueryable{T}"/>. For that, each has an
/// overload for every one of .NET and of Entity Framework. Those that go on with a query return one, so that a query has this one error, and no other after it.
/// </remarks>
[EditorBrowsable(EditorBrowsableState.Never)]
public static class UnsupportedQueryableExtensions
{
    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Count, error: true)]
    public static int Count<TEntity>(this IListQueryableBase<TEntity> source) =>
        throw new NotSupportedException(UnsupportedOperators.Count);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Count, error: true)]
    public static int Count<TEntity>(this IListQueryableBase<TEntity> source, Expression<Func<TEntity, bool>> predicate) =>
        throw new NotSupportedException(UnsupportedOperators.Count);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Count, error: true)]
    public static Task<int> CountAsync<TEntity>(this IListQueryableBase<TEntity> source, CancellationToken cancellationToken = default) =>
        throw new NotSupportedException(UnsupportedOperators.Count);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Count, error: true)]
    public static Task<int> CountAsync<TEntity>(
        this IListQueryableBase<TEntity> source,
        Expression<Func<TEntity, bool>> predicate,
        CancellationToken cancellationToken = default) =>
        throw new NotSupportedException(UnsupportedOperators.Count);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Count, error: true)]
    public static long LongCount<TEntity>(this IListQueryableBase<TEntity> source) =>
        throw new NotSupportedException(UnsupportedOperators.Count);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Count, error: true)]
    public static long LongCount<TEntity>(this IListQueryableBase<TEntity> source, Expression<Func<TEntity, bool>> predicate) =>
        throw new NotSupportedException(UnsupportedOperators.Count);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Count, error: true)]
    public static Task<long> LongCountAsync<TEntity>(this IListQueryableBase<TEntity> source, CancellationToken cancellationToken = default) =>
        throw new NotSupportedException(UnsupportedOperators.Count);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Count, error: true)]
    public static Task<long> LongCountAsync<TEntity>(this IListQueryableBase<TEntity> source, Expression<Func<TEntity, bool>> predicate, CancellationToken cancellationToken = default) =>
        throw new NotSupportedException(UnsupportedOperators.Count);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.All, error: true)]
    public static bool All<TEntity>(this IListQueryableBase<TEntity> source, Expression<Func<TEntity, bool>> predicate) =>
        throw new NotSupportedException(UnsupportedOperators.All);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.All, error: true)]
    public static Task<bool> AllAsync<TEntity>(this IListQueryableBase<TEntity> source, Expression<Func<TEntity, bool>> predicate, CancellationToken cancellationToken = default) =>
        throw new NotSupportedException(UnsupportedOperators.All);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Contains, error: true)]
    public static bool Contains<TEntity>(this IListQueryableBase<TEntity> source, TEntity item) =>
        throw new NotSupportedException(UnsupportedOperators.Contains);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Contains, error: true)]
    public static bool Contains<TEntity>(this IListQueryableBase<TEntity> source, TEntity item, IEqualityComparer<TEntity>? comparer) =>
        throw new NotSupportedException(UnsupportedOperators.Contains);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Contains, error: true)]
    public static Task<bool> ContainsAsync<TEntity>(this IListQueryableBase<TEntity> source, TEntity item, CancellationToken cancellationToken = default) =>
        throw new NotSupportedException(UnsupportedOperators.Contains);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Sum, error: true)]
    public static TEntity Sum<TEntity>(this IListQueryableBase<TEntity> source) =>
        throw new NotSupportedException(UnsupportedOperators.Sum);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Sum, error: true)]
    public static TResult Sum<TEntity, TResult>(this IListQueryableBase<TEntity> source, Expression<Func<TEntity, TResult>> selector) =>
        throw new NotSupportedException(UnsupportedOperators.Sum);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Sum, error: true)]
    public static Task<TEntity> SumAsync<TEntity>(this IListQueryableBase<TEntity> source, CancellationToken cancellationToken = default) =>
        throw new NotSupportedException(UnsupportedOperators.Sum);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Sum, error: true)]
    public static Task<TResult> SumAsync<TEntity, TResult>(
        this IListQueryableBase<TEntity> source,
        Expression<Func<TEntity, TResult>> selector,
        CancellationToken cancellationToken = default) =>
        throw new NotSupportedException(UnsupportedOperators.Sum);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Average, error: true)]
    public static TEntity Average<TEntity>(this IListQueryableBase<TEntity> source) =>
        throw new NotSupportedException(UnsupportedOperators.Average);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Average, error: true)]
    public static TResult Average<TEntity, TResult>(this IListQueryableBase<TEntity> source, Expression<Func<TEntity, TResult>> selector) =>
        throw new NotSupportedException(UnsupportedOperators.Average);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Average, error: true)]
    public static Task<TEntity> AverageAsync<TEntity>(this IListQueryableBase<TEntity> source, CancellationToken cancellationToken = default) =>
        throw new NotSupportedException(UnsupportedOperators.Average);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Average, error: true)]
    public static Task<TResult> AverageAsync<TEntity, TResult>(
        this IListQueryableBase<TEntity> source,
        Expression<Func<TEntity, TResult>> selector,
        CancellationToken cancellationToken = default) =>
        throw new NotSupportedException(UnsupportedOperators.Average);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Max, error: true)]
    public static TEntity Max<TEntity>(this IListQueryableBase<TEntity> source) =>
        throw new NotSupportedException(UnsupportedOperators.Max);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Max, error: true)]
    public static TEntity Max<TEntity>(this IListQueryableBase<TEntity> source, IComparer<TEntity>? comparer) =>
        throw new NotSupportedException(UnsupportedOperators.Max);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Max, error: true)]
    public static TResult Max<TEntity, TResult>(this IListQueryableBase<TEntity> source, Expression<Func<TEntity, TResult>> selector) =>
        throw new NotSupportedException(UnsupportedOperators.Max);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Max, error: true)]
    public static Task<TEntity> MaxAsync<TEntity>(this IListQueryableBase<TEntity> source, CancellationToken cancellationToken = default) =>
        throw new NotSupportedException(UnsupportedOperators.Max);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Max, error: true)]
    public static Task<TResult> MaxAsync<TEntity, TResult>(
        this IListQueryableBase<TEntity> source,
        Expression<Func<TEntity, TResult>> selector,
        CancellationToken cancellationToken = default) =>
        throw new NotSupportedException(UnsupportedOperators.Max);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Min, error: true)]
    public static TEntity Min<TEntity>(this IListQueryableBase<TEntity> source) =>
        throw new NotSupportedException(UnsupportedOperators.Min);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Min, error: true)]
    public static TEntity Min<TEntity>(this IListQueryableBase<TEntity> source, IComparer<TEntity>? comparer) =>
        throw new NotSupportedException(UnsupportedOperators.Min);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Min, error: true)]
    public static TResult Min<TEntity, TResult>(this IListQueryableBase<TEntity> source, Expression<Func<TEntity, TResult>> selector) =>
        throw new NotSupportedException(UnsupportedOperators.Min);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Min, error: true)]
    public static Task<TEntity> MinAsync<TEntity>(this IListQueryableBase<TEntity> source, CancellationToken cancellationToken = default) =>
        throw new NotSupportedException(UnsupportedOperators.Min);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Min, error: true)]
    public static Task<TResult> MinAsync<TEntity, TResult>(
        this IListQueryableBase<TEntity> source,
        Expression<Func<TEntity, TResult>> selector,
        CancellationToken cancellationToken = default) =>
        throw new NotSupportedException(UnsupportedOperators.Min);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Last, error: true)]
    public static TEntity Last<TEntity>(this IListQueryableBase<TEntity> source) =>
        throw new NotSupportedException(UnsupportedOperators.Last);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Last, error: true)]
    public static TEntity Last<TEntity>(this IListQueryableBase<TEntity> source, Expression<Func<TEntity, bool>> predicate) =>
        throw new NotSupportedException(UnsupportedOperators.Last);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Last, error: true)]
    public static Task<TEntity> LastAsync<TEntity>(this IListQueryableBase<TEntity> source, CancellationToken cancellationToken = default) =>
        throw new NotSupportedException(UnsupportedOperators.Last);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Last, error: true)]
    public static Task<TEntity> LastAsync<TEntity>(
        this IListQueryableBase<TEntity> source,
        Expression<Func<TEntity, bool>> predicate,
        CancellationToken cancellationToken = default) =>
        throw new NotSupportedException(UnsupportedOperators.Last);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Last, error: true)]
    public static TEntity? LastOrDefault<TEntity>(this IListQueryableBase<TEntity> source) =>
        throw new NotSupportedException(UnsupportedOperators.Last);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Last, error: true)]
    public static TEntity LastOrDefault<TEntity>(this IListQueryableBase<TEntity> source, TEntity defaultValue) =>
        throw new NotSupportedException(UnsupportedOperators.Last);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Last, error: true)]
    public static TEntity? LastOrDefault<TEntity>(this IListQueryableBase<TEntity> source, Expression<Func<TEntity, bool>> predicate) =>
        throw new NotSupportedException(UnsupportedOperators.Last);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Last, error: true)]
    public static TEntity LastOrDefault<TEntity>(this IListQueryableBase<TEntity> source, Expression<Func<TEntity, bool>> predicate, TEntity defaultValue) =>
        throw new NotSupportedException(UnsupportedOperators.Last);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Last, error: true)]
    public static Task<TEntity?> LastOrDefaultAsync<TEntity>(this IListQueryableBase<TEntity> source, CancellationToken cancellationToken = default) =>
        throw new NotSupportedException(UnsupportedOperators.Last);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Last, error: true)]
    public static Task<TEntity?> LastOrDefaultAsync<TEntity>(
        this IListQueryableBase<TEntity> source,
        Expression<Func<TEntity, bool>> predicate,
        CancellationToken cancellationToken = default) =>
        throw new NotSupportedException(UnsupportedOperators.Last);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.ElementAt, error: true)]
    public static TEntity ElementAt<TEntity>(this IListQueryableBase<TEntity> source, int index) =>
        throw new NotSupportedException(UnsupportedOperators.ElementAt);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.ElementAt, error: true)]
    public static TEntity ElementAt<TEntity>(this IListQueryableBase<TEntity> source, Index index) =>
        throw new NotSupportedException(UnsupportedOperators.ElementAt);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.ElementAt, error: true)]
    public static Task<TEntity> ElementAtAsync<TEntity>(this IListQueryableBase<TEntity> source, int index, CancellationToken cancellationToken = default) =>
        throw new NotSupportedException(UnsupportedOperators.ElementAt);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.ElementAt, error: true)]
    public static TEntity? ElementAtOrDefault<TEntity>(this IListQueryableBase<TEntity> source, int index) =>
        throw new NotSupportedException(UnsupportedOperators.ElementAt);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.ElementAt, error: true)]
    public static TEntity? ElementAtOrDefault<TEntity>(this IListQueryableBase<TEntity> source, Index index) =>
        throw new NotSupportedException(UnsupportedOperators.ElementAt);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.ElementAt, error: true)]
    public static Task<TEntity?> ElementAtOrDefaultAsync<TEntity>(this IListQueryableBase<TEntity> source, int index, CancellationToken cancellationToken = default) =>
        throw new NotSupportedException(UnsupportedOperators.ElementAt);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Skip, error: true)]
    public static IListQueryable<TEntity> Skip<TEntity>(this IListQueryableBase<TEntity> source, int count) =>
        throw new NotSupportedException(UnsupportedOperators.Skip);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.GroupBy, error: true)]
    public static IListQueryable<IGrouping<TKey, TEntity>> GroupBy<TEntity, TKey>(
        this IListQueryableBase<TEntity> source,
        Expression<Func<TEntity, TKey>> keySelector,
        IEqualityComparer<TKey>? comparer = null) =>
        throw new NotSupportedException(UnsupportedOperators.GroupBy);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.GroupBy, error: true)]
    public static IListQueryable<IGrouping<TKey, TElement>> GroupBy<TEntity, TKey, TElement>(
        this IListQueryableBase<TEntity> source,
        Expression<Func<TEntity, TKey>> keySelector,
        Expression<Func<TEntity, TElement>> elementSelector,
        IEqualityComparer<TKey>? comparer = null) =>
        throw new NotSupportedException(UnsupportedOperators.GroupBy);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.GroupBy, error: true)]
    public static IListQueryable<TResult> GroupBy<TEntity, TKey, TResult>(
        this IListQueryableBase<TEntity> source,
        Expression<Func<TEntity, TKey>> keySelector,
        Expression<Func<TKey, IEnumerable<TEntity>, TResult>> resultSelector,
        IEqualityComparer<TKey>? comparer = null) =>
        throw new NotSupportedException(UnsupportedOperators.GroupBy);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.GroupBy, error: true)]
    public static IListQueryable<TResult> GroupBy<TEntity, TKey, TElement, TResult>(
        this IListQueryableBase<TEntity> source,
        Expression<Func<TEntity, TKey>> keySelector,
        Expression<Func<TEntity, TElement>> elementSelector,
        Expression<Func<TKey, IEnumerable<TElement>, TResult>> resultSelector,
        IEqualityComparer<TKey>? comparer = null) =>
        throw new NotSupportedException(UnsupportedOperators.GroupBy);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Join, error: true)]
    public static IListQueryable<TResult> Join<TEntity, TInner, TKey, TResult>(
        this IListQueryableBase<TEntity> source,
        IEnumerable<TInner> inner,
        Expression<Func<TEntity, TKey>> outerKeySelector,
        Expression<Func<TInner, TKey>> innerKeySelector,
        Expression<Func<TEntity, TInner, TResult>> resultSelector,
        IEqualityComparer<TKey>? comparer = null) =>
        throw new NotSupportedException(UnsupportedOperators.Join);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Join, error: true)]
    public static IListQueryable<TResult> LeftJoin<TEntity, TInner, TKey, TResult>(
        this IListQueryableBase<TEntity> source,
        IEnumerable<TInner> inner,
        Expression<Func<TEntity, TKey>> outerKeySelector,
        Expression<Func<TInner, TKey>> innerKeySelector,
        Expression<Func<TEntity, TInner?, TResult>> resultSelector,
        IEqualityComparer<TKey>? comparer = null) =>
        throw new NotSupportedException(UnsupportedOperators.Join);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Join, error: true)]
    public static IListQueryable<TResult> RightJoin<TEntity, TInner, TKey, TResult>(
        this IListQueryableBase<TEntity> source,
        IEnumerable<TInner> inner,
        Expression<Func<TEntity, TKey>> outerKeySelector,
        Expression<Func<TInner, TKey>> innerKeySelector,
        Expression<Func<TEntity?, TInner, TResult>> resultSelector,
        IEqualityComparer<TKey>? comparer = null) =>
        throw new NotSupportedException(UnsupportedOperators.Join);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Join, error: true)]
    public static IUnsupportedGroupJoin<TResult> GroupJoin<TEntity, TInner, TKey, TResult>(
        this IListQueryableBase<TEntity> source,
        IEnumerable<TInner> inner,
        Expression<Func<TEntity, TKey>> outerKeySelector,
        Expression<Func<TInner, TKey>> innerKeySelector,
        Expression<Func<TEntity, IEnumerable<TInner>, TResult>> resultSelector,
        IEqualityComparer<TKey>? comparer = null) =>
        throw new NotSupportedException(UnsupportedOperators.Join);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.SelectMany, error: true)]
    public static IListQueryable<TResult> SelectMany<TEntity, TResult>(
        this IListQueryableBase<TEntity> source,
        Expression<Func<TEntity, IEnumerable<TResult>>> selector) =>
        throw new NotSupportedException(UnsupportedOperators.SelectMany);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.SelectMany, error: true)]
    public static IListQueryable<TResult> SelectMany<TEntity, TResult>(
        this IListQueryableBase<TEntity> source,
        Expression<Func<TEntity, int, IEnumerable<TResult>>> selector) =>
        throw new NotSupportedException(UnsupportedOperators.SelectMany);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.SelectMany, error: true)]
    public static IListQueryable<TResult> SelectMany<TEntity, TCollection, TResult>(
        this IListQueryableBase<TEntity> source,
        Expression<Func<TEntity, IEnumerable<TCollection>>> collectionSelector,
        Expression<Func<TEntity, TCollection, TResult>> resultSelector) =>
        throw new NotSupportedException(UnsupportedOperators.SelectMany);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.SelectMany, error: true)]
    public static IListQueryable<TResult> SelectMany<TEntity, TCollection, TResult>(
        this IListQueryableBase<TEntity> source,
        Expression<Func<TEntity, int, IEnumerable<TCollection>>> collectionSelector,
        Expression<Func<TEntity, TCollection, TResult>> resultSelector) =>
        throw new NotSupportedException(UnsupportedOperators.SelectMany);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Distinct, error: true)]
    public static IListQueryable<TEntity> Distinct<TEntity>(this IListQueryableBase<TEntity> source, IEqualityComparer<TEntity>? comparer = null) =>
        throw new NotSupportedException(UnsupportedOperators.Distinct);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.ToHashSet, error: true)]
    public static Task<HashSet<TEntity>> ToHashSetAsync<TEntity>(this IListQueryableBase<TEntity> source, CancellationToken cancellationToken = default) =>
        throw new NotSupportedException(UnsupportedOperators.ToHashSet);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.ToHashSet, error: true)]
    public static Task<HashSet<TEntity>> ToHashSetAsync<TEntity>(this IListQueryableBase<TEntity> source, IEqualityComparer<TEntity>? comparer, CancellationToken cancellationToken = default) =>
        throw new NotSupportedException(UnsupportedOperators.ToHashSet);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.ForEach, error: true)]
    public static Task ForEachAsync<TEntity>(this IListQueryableBase<TEntity> source, Action<TEntity> action, CancellationToken cancellationToken = default) =>
        throw new NotSupportedException(UnsupportedOperators.ForEach);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Load, error: true)]
    public static void Load<TEntity>(this IListQueryableBase<TEntity> source) =>
        throw new NotSupportedException(UnsupportedOperators.Load);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Load, error: true)]
    public static Task LoadAsync<TEntity>(this IListQueryableBase<TEntity> source, CancellationToken cancellationToken = default) =>
        throw new NotSupportedException(UnsupportedOperators.Load);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.AsNoTracking, error: true)]
    public static IListQueryable<TEntity> AsNoTracking<TEntity>(this IListQueryableBase<TEntity> source) =>
        throw new NotSupportedException(UnsupportedOperators.AsNoTracking);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.AsNoTracking, error: true)]
    public static IListQueryable<TEntity> AsNoTrackingWithIdentityResolution<TEntity>(this IListQueryableBase<TEntity> source) =>
        throw new NotSupportedException(UnsupportedOperators.AsNoTracking);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.AsTracking, error: true)]
    public static IListQueryable<TEntity> AsTracking<TEntity>(this IListQueryableBase<TEntity> source) =>
        throw new NotSupportedException(UnsupportedOperators.AsTracking);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    /// <typeparam name="TEntity">The type of the items.</typeparam>
    /// <typeparam name="TBehavior">Entity Framework Core's <c>QueryTrackingBehavior</c>, which this library does not know.</typeparam>
    /// <param name="source">The query.</param>
    /// <param name="track">Whether to track.</param>
    [Obsolete(UnsupportedOperators.AsTracking, error: true)]
    public static IListQueryable<TEntity> AsTracking<TEntity, TBehavior>(this IListQueryableBase<TEntity> source, TBehavior track) =>
        throw new NotSupportedException(UnsupportedOperators.AsTracking);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.AsSplitQuery, error: true)]
    public static IListQueryable<TEntity> AsSplitQuery<TEntity>(this IListQueryableBase<TEntity> source) =>
        throw new NotSupportedException(UnsupportedOperators.AsSplitQuery);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.AsSplitQuery, error: true)]
    public static IListQueryable<TEntity> AsSingleQuery<TEntity>(this IListQueryableBase<TEntity> source) =>
        throw new NotSupportedException(UnsupportedOperators.AsSplitQuery);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.TagWith, error: true)]
    public static IListQueryable<TEntity> TagWith<TEntity>(this IListQueryableBase<TEntity> source, string tag) =>
        throw new NotSupportedException(UnsupportedOperators.TagWith);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.TagWith, error: true)]
    public static IListQueryable<TEntity> TagWithCallSite<TEntity>(this IListQueryableBase<TEntity> source, string? filePath = null, int lineNumber = 0) =>
        throw new NotSupportedException(UnsupportedOperators.TagWith);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.IgnoreQueryFilters, error: true)]
    public static IListQueryable<TEntity> IgnoreQueryFilters<TEntity>(this IListQueryableBase<TEntity> source) =>
        throw new NotSupportedException(UnsupportedOperators.IgnoreQueryFilters);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.IgnoreQueryFilters, error: true)]
    public static IListQueryable<TEntity> IgnoreQueryFilters<TEntity>(this IListQueryableBase<TEntity> source, IReadOnlyCollection<string> filterKeys) =>
        throw new NotSupportedException(UnsupportedOperators.IgnoreQueryFilters);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.IgnoreAutoIncludes, error: true)]
    public static IListQueryable<TEntity> IgnoreAutoIncludes<TEntity>(this IListQueryableBase<TEntity> source) =>
        throw new NotSupportedException(UnsupportedOperators.IgnoreAutoIncludes);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.ToQueryString, error: true)]
    public static string ToQueryString<TEntity>(this IListQueryableBase<TEntity> source) =>
        throw new NotSupportedException(UnsupportedOperators.ToQueryString);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.ExecuteDelete, error: true)]
    public static int ExecuteDelete<TEntity>(this IListQueryableBase<TEntity> source) =>
        throw new NotSupportedException(UnsupportedOperators.ExecuteDelete);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.ExecuteDelete, error: true)]
    public static Task<int> ExecuteDeleteAsync<TEntity>(this IListQueryableBase<TEntity> source, CancellationToken cancellationToken = default) =>
        throw new NotSupportedException(UnsupportedOperators.ExecuteDelete);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.ExecuteUpdate, error: true)]
    public static int ExecuteUpdate<TEntity>(this IListQueryableBase<TEntity> source, Action<UnsupportedSetters<TEntity>> setPropertyCalls) =>
        throw new NotSupportedException(UnsupportedOperators.ExecuteUpdate);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.ExecuteUpdate, error: true)]
    public static Task<int> ExecuteUpdateAsync<TEntity>(this IListQueryableBase<TEntity> source, Action<UnsupportedSetters<TEntity>> setPropertyCalls, CancellationToken cancellationToken = default) =>
        throw new NotSupportedException(UnsupportedOperators.ExecuteUpdate);

    /// <summary>Not supported: the compiler says what to do instead.</summary>
    [Obsolete(UnsupportedOperators.Include, error: true)]
    public static IListQueryable<TEntity> Include<TEntity>(this IListQueryableBase<TEntity> source, string navigationPropertyPath) =>
        throw new NotSupportedException(UnsupportedOperators.Include);
}

/// <summary>
/// Stands for what <c>GroupJoin</c> would give. A left join in query syntax goes on from there with a <c>from</c>, which here is no error of its own beside that of the join.
/// There is never one.
/// </summary>
/// <typeparam name="TEntity">What the join makes of an item.</typeparam>
[EditorBrowsable(EditorBrowsableState.Never)]
public interface IUnsupportedGroupJoin<TEntity> : IListQueryable<TEntity>
{
    /// <summary>Not supported, as the <c>GroupJoin</c> before it.</summary>
    IListQueryable<TResult> SelectMany<TCollection, TResult>(
        Expression<Func<TEntity, IEnumerable<TCollection>>> collectionSelector,
        Expression<Func<TEntity, TCollection, TResult>> resultSelector);
}

/// <summary>
/// Stands for what Entity Framework Core gives the lambda of <c>ExecuteUpdate</c>, so that the compiler takes the lambda, and can say what to do instead. There is never one.
/// </summary>
/// <typeparam name="TEntity">The type of the items.</typeparam>
[EditorBrowsable(EditorBrowsableState.Never)]
public sealed class UnsupportedSetters<TEntity>
{
    private UnsupportedSetters()
    {
    }

    /// <summary>Not supported, as the <c>ExecuteUpdate</c> around it.</summary>
    public UnsupportedSetters<TEntity> SetProperty<TProperty>(Func<TEntity, TProperty> property, TProperty value) =>
        throw new NotSupportedException(UnsupportedOperators.ExecuteUpdate);

    /// <summary>Not supported, as the <c>ExecuteUpdate</c> around it.</summary>
    public UnsupportedSetters<TEntity> SetProperty<TProperty>(Func<TEntity, TProperty> property, Func<TEntity, TProperty> value) =>
        throw new NotSupportedException(UnsupportedOperators.ExecuteUpdate);
}
