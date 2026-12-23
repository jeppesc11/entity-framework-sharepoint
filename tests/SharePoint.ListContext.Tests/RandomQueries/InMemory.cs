using System.Linq.Expressions;
using SharePoint.Lists.Modeling;

namespace SharePoint.Lists.Tests.RandomQueries;

/// <summary>
/// Turns what a query says into what it means, to be run on Entities in memory. That is what C# does with it, but for three things: what
/// is read through a navigation that leads nowhere is <c>null</c>, as through a LEFT join, or no items where there may be several, except
/// the id that a lookup keeps of an item that is gone, and text is compared regardless of case.
/// </summary>
internal sealed class InMemory(ListModel model, RandomItems items) : ExpressionVisitor
{
    /// <summary>The parameter of the selector that is run; <c>null</c> for a condition.</summary>
    private ParameterExpression? _selectedFrom;

    public Func<T, TResult> Run<T, TResult>(Expression<Func<T, TResult>> query)
    {
        _selectedFrom = typeof(TResult) == typeof(bool) ? null : query.Parameters[0];
        return VisitAndConvert(query, nameof(Run)).Compile();
    }

    protected override Expression VisitMember(MemberExpression node)
    {
        if (node.Expression is not { } from || from is ParameterExpression)
        {
            return node;
        }

        var leadsToSeveral = model.GetEntity(from.Type).FindRelationship(node.Member.Name) is MultiLookupRelationship;
        return OrNull(Visit(from), there => Expression.MakeMemberAccess(there, node.Member), leadsToSeveral);
    }

    /// <summary>
    /// A value read through a navigation and made nullable is <c>null</c> where it leads nowhere, but <c>(int?)x.Office.Id</c> is what
    /// the lookup holds. A selector reads that of the items it selects from, and a condition of any that it is on.
    /// </summary>
    protected override Expression VisitUnary(UnaryExpression node)
    {
        if (node is not { NodeType: ExpressionType.Convert, Operand: MemberExpression { Expression: { } entity and not ParameterExpression } value })
        {
            return base.VisitUnary(node);
        }

        return value.Member.Name == "Id" && entity is MemberExpression { Expression: ParameterExpression from } navigation &&
            (_selectedFrom is null || from == _selectedFrom) &&
            model.GetEntity(from.Type).FindRelationship(navigation.Member.Name) is SingleLookupRelationship lookup
                ? Expression.Call(Expression.Constant(items), nameof(RandomItems.IdIn), null, from, Expression.Constant(lookup))
                : OrNull(Visit(entity), there => node.Update(Expression.MakeMemberAccess(there, value.Member)));
    }

    protected override Expression VisitBinary(BinaryExpression node)
    {
        if (node.Left.Type != typeof(string))
        {
            return base.VisitBinary(node);
        }

        var same = Call(nameof(Same), Visit(node.Left), Visit(node.Right));
        return node.NodeType == ExpressionType.Equal ? same : Expression.Not(same);
    }

    protected override Expression VisitMethodCall(MethodCallExpression node)
    {
        if (node.Object?.Type == typeof(string))
        {
            return Call(node.Method.Name == nameof(StartsWith) ? nameof(StartsWith) : nameof(Contains), Visit(node.Object), node.Arguments[0]);
        }

        return node.Arguments[^1].Type == typeof(string) ? Call(nameof(OneOf), node.Arguments[0], Visit(node.Arguments[1])) : base.VisitMethodCall(node);
    }

    private static ConditionalExpression OrNull(Expression navigation, Func<Expression, Expression> read, bool leadsToSeveral = false)
    {
        var value = read(navigation);
        Expression none = leadsToSeveral
            ? Expression.Convert(Expression.New(typeof(List<>).MakeGenericType(value.Type.GetGenericArguments())), value.Type)
            : Expression.Default(value.Type);
        return Expression.Condition(Expression.ReferenceEqual(navigation, Expression.Constant(null)), none, value);
    }

    private static MethodCallExpression Call(string method, params Expression[] arguments) => Expression.Call(typeof(InMemory), method, null, arguments);

    private static bool Same(string? one, string? other) => string.Equals(one, other, StringComparison.OrdinalIgnoreCase);

    private static bool StartsWith(string? text, string start) => text?.StartsWith(start, StringComparison.OrdinalIgnoreCase) == true;

    private static bool Contains(string? text, string part) => text?.Contains(part, StringComparison.OrdinalIgnoreCase) == true;

    private static bool OneOf(IEnumerable<string?> several, string? text) => several.Contains(text, StringComparer.OrdinalIgnoreCase);
}
