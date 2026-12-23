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
            expression = inner;
        }

        if (expression != parameter)
        {
            return null;
        }

        members.Reverse();
        return members;
    }
}
