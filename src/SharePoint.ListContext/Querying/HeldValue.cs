using System.Linq.Expressions;

namespace SharePoint.Lists.Querying;

/// <summary>What an expression in a <c>Select</c> gives that takes nothing from the items, such as a variable: the same for all of them, and known before the query runs.</summary>
internal static class HeldValue
{
    /// <summary>Whether an expression takes nothing from the items.</summary>
    public static bool IsHeld(Expression node) => !ParameterFinder.IsIn(node);

    /// <summary>
    /// What an expression gives of which <see cref="IsHeld"/> is true; <c>null</c> also for one that throws. A condition may keep the selector from it then, as in
    /// <c>shown != null ? shown.Titles.Count() : 0</c>, and if not, the selector throws the same.
    /// </summary>
    public static object? Of(Expression node)
    {
        try
        {
            return Expression.Lambda<Func<object?>>(Expression.Convert(node, typeof(object))).Compile(preferInterpretation: true)();
        }
        catch (Exception)
        {
            return null;
        }
    }

    /// <summary>Finds a parameter of a lambda, whose value only the items tell.</summary>
    private sealed class ParameterFinder : ExpressionVisitor
    {
        private bool _isFound;

        public static bool IsIn(Expression node)
        {
            var finder = new ParameterFinder();
            finder.Visit(node);
            return finder._isFound;
        }

        protected override Expression VisitParameter(ParameterExpression node)
        {
            _isFound = true;
            return node;
        }
    }
}
