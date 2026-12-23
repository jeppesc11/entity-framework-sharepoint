using System.Reflection;

namespace SharePoint.Lists.Querying;

/// <summary>
/// The library's own operators as they stand in a query's expression tree, where <see cref="QueryTranslator"/> reads them;
/// they are never called. They take any <see cref="IQueryable{T}"/>, unlike the public ones, since that is the type of the
/// calls to <see cref="Queryable"/> before them in the tree.
/// </summary>
internal static class QueryMarkers
{
    public static readonly MethodInfo AllowIncrementalResultsMethod = Method(nameof(AllowIncrementalResults));
    public static readonly MethodInfo WithoutIncrementalResultsMethod = Method(nameof(WithoutIncrementalResults));
    public static readonly MethodInfo IncludeMethod = Method(nameof(Include));
    public static readonly MethodInfo ThenIncludeMethod = Method(nameof(ThenInclude));

    public static IQueryable<TEntity> AllowIncrementalResults<TEntity>(IQueryable<TEntity> source) => throw NeverCalled();

    public static IQueryable<TEntity> WithoutIncrementalResults<TEntity>(IQueryable<TEntity> source) => throw NeverCalled();

    public static IQueryable<TEntity> Include<TEntity, TProperty>(
        IQueryable<TEntity> source, System.Linq.Expressions.Expression<Func<TEntity, TProperty>> navigationPropertyPath) => throw NeverCalled();

    public static IQueryable<TEntity> ThenInclude<TEntity, TPreviousProperty, TProperty>(
        IQueryable<TEntity> source, System.Linq.Expressions.Expression<Func<TPreviousProperty, TProperty>> navigationPropertyPath) => throw NeverCalled();

    private static MethodInfo Method(string name) => typeof(QueryMarkers).GetMethod(name)!;

    private static InvalidOperationException NeverCalled() => new("A query's operators are translated, never called.");
}
