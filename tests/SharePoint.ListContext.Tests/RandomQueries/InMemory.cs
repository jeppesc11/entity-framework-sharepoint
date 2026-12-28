using System.Collections;
using System.Linq.Expressions;
using SharePoint.Lists.Modeling;

namespace SharePoint.Lists.Tests.RandomQueries;

/// <summary>
/// Turns what a query says into what it means, to be run on Entities in memory. That is what C# does with it, but for three things: what
/// is read through a navigation that leads nowhere is <c>null</c>, as through a LEFT join, or no items where there may be several, except
/// the id that a lookup keeps of an item that is gone, and text is compared as SharePoint does.
/// </summary>
/// <remarks>
/// C# knows of no column that is empty where its property cannot be <c>null</c> (<see cref="RandomItems.IsEmpty"/>). Such an item meets what says not:
/// <c>!=</c>, what has a <c>!</c> before it, and a <c>bool</c> that is to be <c>false</c>. It meets nothing else. So it meets both <c>x.IsOpen == false</c> and
/// the opposite, <c>x.IsOpen != false</c>, and a <c>!</c> is taken to the parts of a condition before they are run.
/// </remarks>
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

        if (from is UnaryExpression { NodeType: ExpressionType.Convert, Type.IsInterface: true } shared)
        {
            return Visit(Expression.Property(shared.Operand, node.Member.Name));
        }

        var leadsToSeveral = OwnValueType.Of(from.Type) is null && model.GetEntity(from.Type).FindRelationship(node.Member.Name) is MultiLookupRelationship;
        return OrNull(Visit(from), there => Expression.MakeMemberAccess(there, node.Member), leadsToSeveral);
    }

    /// <summary>
    /// A value read through a navigation and made nullable is <c>null</c> where it leads nowhere, but <c>(int?)x.Office.Id</c> is what
    /// the lookup holds. A selector reads that of the items it selects from, and a condition of any that it is on.
    /// </summary>
    protected override Expression VisitUnary(UnaryExpression node)
    {
        if (node.NodeType == ExpressionType.Not && Negated(node.Operand) is { } negated)
        {
            return Visit(negated);
        }

        // An empty column holds none of the values, as != says of each of them, also of a false.
        if (node is { NodeType: ExpressionType.Not, Operand: MethodCallExpression { Method.Name: nameof(Enumerable.Contains) } isOneOf } &&
            IsEmpty(isOneOf.Arguments[^1]) is { } isEmpty)
        {
            return Expression.Condition(isEmpty, Expression.Constant(true), base.VisitUnary(node));
        }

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
        if (node.Left.Type == typeof(string))
        {
            var same = Call(nameof(Same), Expression.Constant(items.Language), Visit(node.Left), Visit(node.Right));
            return node.NodeType == ExpressionType.Equal ? same : Expression.Not(same);
        }

        var met = base.VisitBinary(node);
        if (node.NodeType is ExpressionType.AndAlso or ExpressionType.OrElse || (IsEmpty(node.Left) ?? IsEmpty(node.Right)) is not { } isEmpty)
        {
            return met;
        }

        // What it compares with is known only when it runs, as it may be what a form holds.
        Expression saysNot = node.NodeType == ExpressionType.NotEqual
            ? Expression.Constant(true)
            : Call(nameof(IsFalse), Expression.Convert(Visit(IsEmpty(node.Left) is null ? node.Left : node.Right), typeof(object)));
        return Expression.Condition(isEmpty, saysNot, met);
    }

    protected override Expression VisitMethodCall(MethodCallExpression node)
    {
        if (node.Object?.Type == typeof(string))
        {
            return Call(node.Method.Name == nameof(StartsWith) ? nameof(StartsWith) : nameof(Contains), Visit(node.Object), node.Arguments[0]);
        }

        if (node.Arguments[^1].Type == typeof(string))
        {
            return Call(nameof(OneOf), Expression.Constant(items.Language), OrEmpty(node.Arguments[0]), Visit(node.Arguments[1]));
        }

        if (node.Arguments[0].Type == typeof(IReadOnlyList<string>))
        {
            return node.Update(null, [OrEmpty(node.Arguments[0]), .. node.Arguments.Skip(1).Select(Visit)!]);
        }

        var met = base.VisitMethodCall(node);
        return node.Method.Name == nameof(Enumerable.Contains) && IsEmpty(node.Arguments[1]) is { } isEmpty
            ? Expression.Condition(isEmpty, Call(nameof(HasFalse), node.Arguments[0]), met)
            : met;
    }

    /// <summary>Several choices, none where the column is empty, though the property is <c>null</c> then.</summary>
    private Expression OrEmpty(Expression several) =>
        several.Type == typeof(IReadOnlyList<string>) ? Expression.Coalesce(Visit(several), Expression.Constant(Array.Empty<string>(), several.Type)) : several;

    /// <summary>The opposite of a condition, with <c>!</c> only before a part of it that has no opposite of its own; <c>null</c> for such a part.</summary>
    private static Expression? Negated(Expression condition) =>
        condition switch
        {
            UnaryExpression { NodeType: ExpressionType.Not } not => not.Operand,
            BinaryExpression { NodeType: ExpressionType.AndAlso } and => Expression.OrElse(Expression.Not(and.Left), Expression.Not(and.Right)),
            BinaryExpression { NodeType: ExpressionType.OrElse } or => Expression.AndAlso(Expression.Not(or.Left), Expression.Not(or.Right)),
            BinaryExpression { NodeType: ExpressionType.Equal } equal => Expression.NotEqual(equal.Left, equal.Right),
            BinaryExpression { NodeType: ExpressionType.NotEqual } other => Expression.Equal(other.Left, other.Right),

            // Of each value in a list that the query holds, not of what the item has several of.
            MethodCallExpression { Method.Name: nameof(Enumerable.Any), Arguments: [not MemberExpression and var values, LambdaExpression one] } any =>
                Expression.Call(typeof(Enumerable), nameof(Enumerable.All), any.Method.GetGenericArguments(), values, Expression.Lambda(Expression.Not(one.Body), one.Parameters)),
            MethodCallExpression { Method.Name: nameof(Enumerable.All), Arguments: [var values, LambdaExpression one] } all =>
                Expression.Call(typeof(Enumerable), nameof(Enumerable.Any), all.Method.GetGenericArguments(), values, Expression.Lambda(Expression.Not(one.Body), one.Parameters)),
            _ => null,
        };

    /// <summary>Whether the column of a property that is read, and that cannot be <c>null</c>, is empty all the same; <c>null</c> for any other expression.</summary>
    private MethodCallExpression? IsEmpty(Expression read) =>
        read switch
        {
            UnaryExpression { NodeType: ExpressionType.Convert } converted => IsEmpty(converted.Operand),
            MemberExpression { Expression: { } entity } member when !PropertyTypes.CanBeNull(member.Type) =>
                Expression.Call(Expression.Constant(items), nameof(RandomItems.IsEmpty), null, Visit(entity), Expression.Constant(member.Member.Name)),
            _ => null,
        };

    private static ConditionalExpression OrNull(Expression navigation, Func<Expression, Expression> read, bool leadsToSeveral = false)
    {
        var value = read(navigation);
        Expression none = leadsToSeveral
            ? Expression.Convert(Expression.New(typeof(List<>).MakeGenericType(value.Type.GetGenericArguments())), value.Type)
            : Expression.Default(value.Type);
        return Expression.Condition(Expression.ReferenceEqual(navigation, Expression.Constant(null)), none, value);
    }

    private static MethodCallExpression Call(string method, params Expression[] arguments) => Expression.Call(typeof(InMemory), method, null, arguments);

    private static bool Same(SharePointText language, string? one, string? other) => language.Equals(one, other);

    private static bool StartsWith(string? text, string start) => text?.StartsWith(start, StringComparison.OrdinalIgnoreCase) == true;

    private static bool Contains(string? text, string part) => text?.Contains(part, StringComparison.OrdinalIgnoreCase) == true;

    private static bool OneOf(SharePointText language, IEnumerable<string?> several, string? text) => several.Contains(text, language);

    private static bool IsFalse(object? value) => value is false;

    private static bool HasFalse(IEnumerable several) => several.Cast<object?>().Any(IsFalse);
}
