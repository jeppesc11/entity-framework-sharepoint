using System.Linq.Expressions;

namespace SharePoint.Lists.Querying;

/// <summary>A condition that is asked of each value in a list known before the query runs: <c>words.Any(w => o.Title.Contains(w))</c>, and <c>All</c>.</summary>
internal sealed partial class PredicateTranslator
{
    /// <summary>
    /// <c>words.Any(w => o.Title.Contains(w))</c>, the condition on each value joined by <c>Or</c>, or <c>words.All(...)</c>, joined by <c>And</c>. As in C#, no value
    /// after the one that decides is looked at. <c>null</c> for any other call.
    /// </summary>
    private Filter? OfEachValue(MethodCallExpression call, bool negate)
    {
        if (call.Method.DeclaringType != typeof(Enumerable)
            || call.Method.Name is not (nameof(Enumerable.Any) or nameof(Enumerable.All))
            || call.Arguments is not [var source, LambdaExpression { Parameters: [var each] } condition])
        {
            return null;
        }

        var asksAll = call.Method.Name == nameof(Enumerable.All);
        if (KnownCollection(source, isAllFoundByNone: asksAll) is not { } known)
        {
            return null;
        }

        var values = known.Cast<object?>().Select(value => WithValue(each, value)).ToList();

        // De Morgan: !values.Any(a) is values.All(!a), and !values.All(a) is values.Any(!a).
        var isAll = asksAll != negate;
        if (!isAll && values is [var first, ..] && first.EqualIn(condition.Body, negate) is var (column, compared))
        {
            return In(column, [.. values.Select(one => one.TryEvaluate(compared, out var value) ? value : null)], call);
        }

        var (decides, joined) = isAll ? (Filter.Nothing, Filter.Everything) : (Filter.Everything, Filter.Nothing);
        foreach (var one in values)
        {
            var filter = one.Translate(condition.Body, negate);
            if (filter == decides)
            {
                return decides;
            }

            joined = isAll ? Filter.Both(joined, filter) : Filter.Either(joined, filter);
        }

        return joined;
    }

    /// <summary>
    /// The column that a condition, or its negation, asks to equal a value, and that value: asked of many values, <c>ids.Any(id => o.Id == id)</c> is the one condition that
    /// <c>ids.Contains(o.Id)</c> is. <c>null</c> for any other condition, also for one that <see cref="Comparison"/> refuses.
    /// </summary>
    private (FilterColumn Column, Expression Value)? EqualIn(Expression condition, bool negate)
    {
        if (condition is not BinaryExpression comparison
            || comparison.NodeType != (negate ? ExpressionType.NotEqual : ExpressionType.Equal)
            || ItemSideOf(comparison.Left, comparison.Right) is not { } side
            || NavigationOf(side) is not null
            || ByRulesOfAType(comparison) is not null)
        {
            return null;
        }

        return ColumnOf(side) is { HoldsSeveral: false, Kind: not ValueKind.Presence } column
            ? (column, side == comparison.Left ? comparison.Right : comparison.Left)
            : null;
    }

    /// <summary>A translator for a part of the same predicate, in which a parameter stands for a value.</summary>
    private PredicateTranslator WithValue(ParameterExpression parameter, object? value) =>
        new(_entity, _predicate, _values.SetItem(parameter, Expression.Constant(value, parameter.Type)));
}
