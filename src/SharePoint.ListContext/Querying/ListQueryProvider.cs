using System.Collections;
using System.Linq.Expressions;
using System.Runtime.CompilerServices;
using SharePoint.Lists.Execution;
using SharePoint.Lists.Planning;

namespace SharePoint.Lists.Querying;

/// <summary>
/// The LINQ provider behind every <see cref="ListSet{TEntity}"/>. Building a query is free; translation happens when the
/// query is planned or executed, and anything that cannot be translated throws (ADR 0002).
/// </summary>
internal sealed class ListQueryProvider(ListContext context) : IQueryProvider
{
    private readonly QueryLog _log = new(context.QueryLogger, context.GetType().Name);

    public IQueryable CreateQuery(Expression expression)
    {
        var elementType = expression.Type.GetGenericArguments()[0];
        return (IQueryable)Activator.CreateInstance(
            typeof(ListQueryable<>).MakeGenericType(elementType), this, expression)!;
    }

    public IQueryable<TElement> CreateQuery<TElement>(Expression expression) =>
        new ListQueryable<TElement>(this, expression);

    public object Execute(Expression expression) => throw SynchronousExecutionNotSupported();

    public TResult Execute<TResult>(Expression expression) => throw SynchronousExecutionNotSupported();

    /// <summary>
    /// Translates and plans a query. Translation needs only the model, so an untranslatable query fails before any request;
    /// planning may then load List metadata, never items.
    /// </summary>
    public async Task<QueryPlan> PlanAsync(Expression expression, CancellationToken cancellationToken) =>
        await QueryPlanner.PlanAsync(Translate(expression), context, cancellationToken).ConfigureAwait(false);

    public async Task<List<TEntity>> ToListAsync<TEntity>(Expression expression, CancellationToken cancellationToken) =>
        await ToListAsync<TEntity>(await PlanAsync(expression, cancellationToken).ConfigureAwait(false), cancellationToken).ConfigureAwait(false);

    public Task<List<TEntity>> ToListAsync<TEntity>(QueryPlan plan, CancellationToken cancellationToken) =>
        QueryExecutor.ToListAsync<TEntity>(plan, context.Metadata, context.Gateway, context.ItemVersions, _log.Ran, cancellationToken);

    /// <summary>Whether a query finds an item. It reads nothing of one, so one that its Entity cannot hold is found too.</summary>
    public async Task<bool> AnyAsync(Expression expression, CancellationToken cancellationToken)
    {
        var plan = await QueryPlanner.PlanAsync(Translate(expression).ReadingNothing(), context, cancellationToken).ConfigureAwait(false);
        return (await ToListAsync<object>(plan, cancellationToken).ConfigureAwait(false)).Count > 0;
    }

    /// <summary>Plans and runs the query when enumeration starts, like <see cref="ToListAsync{TEntity}(Expression, CancellationToken)"/> does when awaited.</summary>
    public async IAsyncEnumerable<TEntity> AsAsyncEnumerable<TEntity>(
        Expression expression,
        [EnumeratorCancellation] CancellationToken cancellationToken = default)
    {
        var plan = await PlanAsync(expression, cancellationToken).ConfigureAwait(false);
        await foreach (var entity in QueryExecutor.StreamAsync<TEntity>(plan, context.Metadata, context.Gateway, context.ItemVersions, _log.Ran, cancellationToken)
                           .ConfigureAwait(false))
        {
            yield return entity;
        }
    }

    public static NotSupportedException SynchronousExecutionNotSupported() =>
        new("SharePoint lists are queried asynchronously only. End the query with an async operator such as ToListAsync().");

    private LogicalQuery Translate(Expression expression)
    {
        context.ThrowIfDisposed();
        return QueryTranslator.Translate(context.Model, expression);
    }
}

// Ordered, whether it is or not, because Queryable.OrderBy casts the provider's query to IOrderedQueryable.
internal sealed class ListQueryable<TElement>(ListQueryProvider provider, Expression expression) : IOrderedListQueryable<TElement>
{
    public Type ElementType => typeof(TElement);

    public Expression Expression { get; } = expression;

    public IQueryProvider Provider { get; } = provider;

    public IEnumerator<TElement> GetEnumerator() => throw ListQueryProvider.SynchronousExecutionNotSupported();

    IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();
}

internal sealed class IncludableQueryable<TEntity, TProperty>(IQueryable<TEntity> query) : IIncludableQueryable<TEntity, TProperty>
{
    public Type ElementType => query.ElementType;

    public Expression Expression => query.Expression;

    public IQueryProvider Provider => query.Provider;

    public IEnumerator<TEntity> GetEnumerator() => query.GetEnumerator();

    IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();
}
