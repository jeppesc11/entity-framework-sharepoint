using System.Linq.Expressions;

namespace SharePoint.Lists.Querying;

/// <summary>
/// Finds a query that a <c>Select</c> runs for each item, as <c>o => context.Customers.First(c => c.Id == o.CustomerId)</c> does. The selector runs in memory, where nothing
/// waits for SharePoint, so it would throw as soon as there is an item.
/// </summary>
internal static class QueriesInSelect
{
    /// <summary>
    /// Why a call is refused, and what to write instead; <c>null</c> if it is not. One that goes on with a query runs none. What is asynchronous is for the caller to wait for, and a
    /// method of the application's may do so itself.
    /// </summary>
    public static string? RefusalOf(MethodCallExpression call)
    {
        if (!SelectorPaths.IsOfDotNet(call.Method) || call.Type.IsAssignableTo(typeof(IQueryable)) || call.Type.IsAssignableTo(typeof(Task))
            || SelectorPaths.SourcesOf(call).Select(QueriedBy).FirstOrDefault(one => one is not null) is not { } queried)
        {
            return null;
        }

        return $"The projection runs a query on '{queried.Name}' for each item, in '{SelectorCode.Of(call)}'. A query cannot hold another. Follow a relationship, as in o.Customer!.City, " +
            "or read both Lists, and match them in memory: (await context.Orders.ToListAsync()).ToLookup(o => o.CustomerId).";
    }

    /// <summary>What a query on a List starts from: an Entity, or what a variable that holds a query gives; <c>null</c> for anything else.</summary>
    private static Type? QueriedBy(Expression node) =>
        MemberPath.WithoutCasts(node) switch
        {
            // .NET's own operators give an IQueryable, whatever they go on from.
            MethodCallExpression { Arguments: [var source, ..] } call when call.Type.IsAssignableTo(typeof(IQueryable)) => QueriedBy(source),
            { Type: var type } when QueriedBy(type) is { } queried => queried,

            // A variable of the type IQueryable<T> may hold a query on a List too.
            { Type: var type } held when type.IsAssignableTo(typeof(IQueryable)) && HeldValue.IsHeld(held) && HeldValue.Of(held) is { } query => QueriedBy(query.GetType()),
            _ => null,
        };

    private static Type? QueriedBy(Type type) =>
        type.GetInterfaces().Prepend(type).FirstOrDefault(one => one.IsGenericType && one.GetGenericTypeDefinition() == typeof(IListQueryable<>))?.GetGenericArguments()[0];
}
