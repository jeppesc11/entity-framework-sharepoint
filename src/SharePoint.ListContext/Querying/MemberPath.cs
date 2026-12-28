using System.Linq.Expressions;
using System.Reflection;

namespace SharePoint.Lists.Querying;

/// <summary>The members an expression reads one after another from the parameter of a lambda, such as <c>r.Customer.Title</c>.</summary>
internal static class MemberPath
{
    /// <summary>The members, the first read first; none for the parameter itself, and <c>null</c> for any other expression.</summary>
    public static IReadOnlyList<MemberInfo>? From(Expression expression, ParameterExpression parameter)
    {
        var members = new List<MemberInfo>();
        while (expression is MemberExpression { Expression: { } inner } member)
        {
            members.Add(member.Member);
            expression = WithoutCasts(inner);
        }

        if (expression != parameter)
        {
            return null;
        }

        members.Reverse();
        return members;
    }

    /// <summary>
    /// An item without the casts to an interface that it has, or to a base class. C# adds one wherever a generic method reads an item, unless
    /// <c>class</c> is in its constraint: <c>x.Id</c> is <c>((IHasId)x).Id</c>.
    /// </summary>
    public static Expression WithoutCasts(Expression item)
    {
        while (item is UnaryExpression { NodeType: ExpressionType.Convert, Method: null } cast
            && !cast.Operand.Type.IsValueType
            && cast.Type.IsAssignableFrom(cast.Operand.Type))
        {
            item = cast.Operand;
        }

        return item;
    }
}
