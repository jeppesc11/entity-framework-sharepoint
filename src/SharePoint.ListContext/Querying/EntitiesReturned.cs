using System.Diagnostics.CodeAnalysis;
using System.Linq.Expressions;
using SharePoint.Lists.Modeling;

namespace SharePoint.Lists.Querying;

/// <summary>
/// Finds the Entities of a query that its <c>Select</c> returns, as they are or in what it makes, such as <c>o => new { Order = o, o.Customer }</c>. One that
/// it only reads something of, compares, or gives to a method for a text, the caller does not get.
/// </summary>
/// <remarks>
/// It follows them through the steps of a selector, as in <c>let c = o.Customer select new { Order = o, Customer = c }</c>. The types tell what comes out of a step:
/// of an object with an order and a customer in it, a member that can hold a customer gives the customer. They do so too for a method or a delegate, of which nothing
/// else can be seen: it may hand on an order that it gets if what it returns can be one, or hold one.
/// </remarks>
internal sealed class EntitiesReturned : ExpressionVisitor
{
    private readonly SelectorPaths _paths;

    /// <summary>The Entities that each parameter holds, of the lambdas met so far.</summary>
    private readonly Dictionary<ParameterExpression, List<Held>> _given = [];

    /// <summary>The Entities that the expression visited last holds, after those of the expressions beside it.</summary>
    private List<Held> _held = [];

    private EntitiesReturned(SelectorPaths paths) => _paths = paths;

    /// <summary>The navigation paths that lead to the Entities.</summary>
    /// <param name="selector">The selector.</param>
    /// <param name="paths">Tells the expressions in it that yield Entities, once every call in it is entered.</param>
    public static IEnumerable<IReadOnlyList<Relationship>> PathsIn(LambdaExpression selector, SelectorPaths paths)
    {
        var returned = new EntitiesReturned(paths);
        returned._given[selector.Parameters[0]] = [returned.At([])];
        returned.Visit(selector.Body);
        return returned._held.Select(held => held.Path);
    }

    [return: NotNullIfNotNull(nameof(node))]
    public override Expression? Visit(Expression? node)
    {
        if (node is null)
        {
            return null;
        }

        var beside = _held;
        _held = [];
        base.Visit(node);
        if (Makes(node))
        {
            _held = _held.ConvertAll(held => SelectorPaths.Holds(node.Type, held.As) ? held : held with { As = node.Type });
        }

        _held = [.. beside, .. HeldBy(node.Type)];
        return node;
    }

    protected override Expression VisitParameter(ParameterExpression node)
    {
        _held = _given.GetValueOrDefault(node, []);
        return node;
    }

    /// <summary>A member leads to other Entities, or takes something out of what holds some.</summary>
    protected override Expression VisitMember(MemberExpression node)
    {
        if (_paths.To(node) is { } path)
        {
            _held = [At(path)];
            return node;
        }

        Visit(node.Expression);
        _held = _held.ConvertAll(held => SelectorPaths.Holds(node.Type, held.As) ? held : held with { As = held.Entity });
        return node;
    }

    /// <summary>
    /// A lambda gets what the sources hold, or a lambda before it gives. A <c>Select</c> gives what its lambda makes of the items, and not the items. Anything
    /// else may give what it gets.
    /// </summary>
    protected override Expression VisitMethodCall(MethodCallExpression node)
    {
        foreach (var source in SelectorPaths.SourcesOf(node))
        {
            Visit(source);
        }

        foreach (var lambda in SelectorPaths.LambdasOf(node))
        {
            foreach (var parameter in lambda.Parameters)
            {
                _given[parameter] = [.. HeldBy(parameter.Type)];
            }

            if (SelectorPaths.Projects(node) && lambda == SelectorPaths.LambdaIn(node, node.Arguments[^1]))
            {
                _held = [];
            }

            Visit(lambda);
        }

        return node;
    }

    /// <summary>The parameters of a lambda are not in what it gives.</summary>
    protected override Expression VisitLambda<T>(Expression<T> node)
    {
        Visit(node.Body);
        return node;
    }

    /// <summary>Whether an expression makes something with what is in it, or takes that for something else. Either holds it, also if the type does not tell.</summary>
    private static bool Makes(Expression node) =>
        node is NewExpression or MemberInitExpression or ListInitExpression or UnaryExpression { NodeType: ExpressionType.Convert or ExpressionType.TypeAs, Method: null };

    private Held At(IReadOnlyList<Relationship> path) => new(path, _paths.EntityAt(path).ClrType, _paths.EntityAt(path).ClrType);

    /// <summary>Those of the Entities that a value of a type can hold.</summary>
    private IEnumerable<Held> HeldBy(Type type) => _held.Where(held => SelectorPaths.Holds(type, held.As));

    /// <summary>Entities that an expression holds.</summary>
    /// <param name="Path">The navigation path that leads to them.</param>
    /// <param name="Entity">Their class.</param>
    /// <param name="As">What the expression holds: them, or an object of this type with them in it.</param>
    private sealed record Held(IReadOnlyList<Relationship> Path, Type Entity, Type As);
}
