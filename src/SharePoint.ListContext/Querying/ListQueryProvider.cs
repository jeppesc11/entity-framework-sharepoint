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
    public IQueryable CreateQuery(Expression expression)
    {
        var elementType = expression.Type.GetGenericArguments()[0];
        return (IQueryable)Activator.CreateInstance(
            typeof(ListQueryable<>).MakeGenericType(elementType), this, expression)!;
    }

    public IQueryable<TElement> CreateQuery<TElement>(Expression expression) =>
        new ListQueryable<TElement>(this, expression);

    public object Execute(Expression expression) => throw OneValueNotSupported(expression);

    public TResult Execute<TResult>(Expression expression) => throw OneValueNotSupported(expression);

    /// <summary>
    /// Translates and plans a query. Translation needs only the model, so an untranslatable query fails before any request;
    /// planning may then load List metadata, never items.
    /// </summary>
    public async Task<QueryPlan> PlanAsync(Expression expression, CancellationToken cancellationToken) =>
        await QueryPlanner.PlanAsync(Translate(expression), context, isToRun: false, cancellationToken).ConfigureAwait(false);

    public async Task<List<TEntity>> ToListAsync<TEntity>(Expression expression, CancellationToken cancellationToken) =>
        (await RunAsync<TEntity>(expression, cancellationToken).ConfigureAwait(false)).Entities;

    /// <summary>Runs a query, and tells how it was planned too.</summary>
    public async Task<(List<TEntity> Entities, QueryPlan Plan)> RunAsync<TEntity>(Expression expression, CancellationToken cancellationToken) =>
        await RunAsync<TEntity>(Translate(expression), cancellationToken).ConfigureAwait(false);

    /// <summary>Whether a query finds an item. It reads nothing of one, so one that its Entity cannot hold is found too.</summary>
    public async Task<bool> AnyAsync(Expression expression, CancellationToken cancellationToken) =>
        (await RunAsync<object>(Translate(expression).WhatDecidesWhetherAny(), cancellationToken).ConfigureAwait(false)).Entities.Count > 0;

    /// <summary>Plans and runs the query when enumeration starts, like <see cref="ToListAsync{TEntity}(Expression, CancellationToken)"/> does when awaited.</summary>
    public async IAsyncEnumerable<TEntity> AsAsyncEnumerable<TEntity>(
        Expression expression,
        [EnumeratorCancellation] CancellationToken cancellationToken = default)
    {
        var running = new LoggedQuery<TEntity>(Translate(expression), context, takeBack: null, cancellationToken);
        await using var _ = running.ConfigureAwait(false);
        while (await running.MoveNextAsync().ConfigureAwait(false))
        {
            yield return running.Current;
        }
    }

    private async Task<(List<TEntity> Entities, QueryPlan Plan)> RunAsync<TEntity>(LogicalQuery query, CancellationToken cancellationToken)
    {
        var entities = new List<TEntity>();
        var running = new LoggedQuery<TEntity>(query, context, entities.Clear, cancellationToken);
        await using var _ = running.ConfigureAwait(false);
        while (await running.MoveNextAsync().ConfigureAwait(false))
        {
            entities.Add(running.Current);
        }

        return (entities, running.Plan!);
    }

    public static NotSupportedException SynchronousExecutionNotSupported() =>
        new("SharePoint lists are queried asynchronously only. End the query with an async operator such as ToListAsync().");

    /// <summary>The refusal of a call that asks for one value at once, such as <c>Count</c>, which has no asynchronous form here, or <c>First</c>, which has.</summary>
    private static NotSupportedException OneValueNotSupported(Expression expression) =>
        expression is MethodCallExpression call && UnsupportedOperators.InsteadOf(call.Method.Name) is not null
            ? QueryTranslator.Untranslatable(call)
            : SynchronousExecutionNotSupported();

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
