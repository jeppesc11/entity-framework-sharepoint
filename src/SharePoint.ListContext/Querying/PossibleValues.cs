using System.Globalization;
using System.Numerics;
using SharePoint.Lists.Modeling;

namespace SharePoint.Lists.Querying;

/// <summary>
/// Compares a column only with what an item can hold in it. An id may be compared with a <c>decimal</c> from a database or a <c>double</c> from JSON, as
/// <c>o.CustomerId == 1.0m</c>. That is the id 1, and is to be asked for as such, and once. No item has the id 1.5, nor one past what an <c>int</c> holds. Nor does any
/// hold a text of no characters: the library reads what a calculated column gives as <c>null</c> then, but SharePoint finds it for <c>""</c>. So it is with a text of spaces or tabs
/// alone, of which SharePoint keeps none: the item reads as <c>null</c>, and is found for <c>" "</c> (each verified on a tenant).
/// </summary>
internal static class PossibleValues
{
    /// <summary>The condition that compares a column with a value: with one that no item holds, <see cref="Filter.Nothing"/> or <see cref="Filter.Everything"/>.</summary>
    public static Filter Compared(ComparisonOperator op, FilterColumn column, object value)
    {
        if (value is string text && text.AsSpan().Trim(" \t").IsEmpty)
        {
            return op is ComparisonOperator.Neq ? Filter.Everything : Filter.Nothing;
        }

        if (!HoldsId(column) || Nearest(value) is not var (floor, beyond))
        {
            return new ComparisonFilter(op, column, value);
        }

        return op switch
        {
            _ when beyond == 0 => new ComparisonFilter(op, column, floor),
            ComparisonOperator.Eq => Filter.Nothing,
            ComparisonOperator.Neq => Filter.Everything,

            // What is less than 5.5 is 5 or less, and what is less than any int is less than the first of them.
            ComparisonOperator.Lt or ComparisonOperator.Leq => new ComparisonFilter(beyond > 0 ? ComparisonOperator.Leq : ComparisonOperator.Lt, column, floor),
            ComparisonOperator.Gt or ComparisonOperator.Geq => new ComparisonFilter(beyond > 0 ? ComparisonOperator.Gt : ComparisonOperator.Geq, column, floor),
            _ => throw new InvalidOperationException($"{op} does not compare numbers."),
        };
    }

    /// <summary>Those of some values that an item can hold in a column.</summary>
    public static List<object> Among(FilterColumn column, IEnumerable<object> values) =>
        [.. values.Select(value => Compared(ComparisonOperator.Eq, column, value)).OfType<ComparisonFilter>().Select(held => held.Value)];

    private static bool HoldsId(FilterColumn column) => column.LookupId || column.Kind is ValueKind.Counter;

    /// <summary>The <c>int</c> at or below a number, or the nearest there is, and on which side of that the number lies; <c>null</c> for what is no number, or not a finite one.</summary>
    private static (int Floor, int Beyond)? Nearest(object value) =>
        value switch
        {
            int id => (id, 0),
            decimal number => Nearest(number),
            double number => double.IsFinite(number) ? Nearest(number) : null,
            float number => float.IsFinite(number) ? Nearest((double)number) : null,
            _ => PropertyTypes.IsWholeNumber(value.GetType()) ? Nearest(Convert.ToDecimal(value, CultureInfo.InvariantCulture)) : null,
        };

    private static (int Floor, int Beyond) Nearest<T>(T number) where T : IFloatingPoint<T>
    {
        var floor = int.CreateSaturating(T.Floor(number));
        return (floor, number.CompareTo(T.CreateChecked(floor)));
    }
}
