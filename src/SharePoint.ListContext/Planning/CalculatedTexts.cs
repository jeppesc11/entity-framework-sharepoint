using System.Globalization;
using SharePoint.Lists.Modeling;
using SharePoint.Lists.Querying;

namespace SharePoint.Lists.Planning;

/// <summary>
/// Conditions on a calculated column of which a property holds the text (<see cref="ValueKind.Calculated"/>). SharePoint keeps each result as what it is, whatever type the column has been
/// given: a text, a number, as <c>=YEAR([Due])</c> gives, and <c>=[Stage]</c> where the stage is empty, a yes or no, or an error. It compares a value with the results of its own type
/// alone, and takes the others neither for equal nor for different. So an application would miss them, though the property reads as the very text that it asks for.
/// </summary>
/// <remarks>
/// A value of the type <c>Calculated</c> is equal to the texts that are the same, and different from everything else, also from a number that reads the same, and from an error. There is no
/// condition for everything but a number, so an item whose formula fails is not found for <c>!= "2.5"</c>. An <c>In</c> goes by the type of its first value. SharePoint looks for a part of a
/// text in texts only. (Each verified on a tenant.)
/// </remarks>
internal static class CalculatedTexts
{
    private static readonly IReadOnlyList<object> YesAndNo = [true, false];

    /// <summary>The same condition for each type that a result may have; <c>null</c> for one that is sent as it is, with a value of the type <c>Calculated</c>.</summary>
    public static Filter? ByType(ComparisonFilter comparison)
    {
        var (column, text) = (comparison.Column, (string)comparison.Value);
        return (comparison.Operator, NumbersIn([text]).ToList()) switch
        {
            (ComparisonOperator.Eq, _) => OneOf(column, [text]),
            (ComparisonOperator.Neq, []) => null,
            (ComparisonOperator.Neq, var numbers) => Filter.AnyOf(
            [
                comparison with { Column = As(column, ValueKind.Text) },
                .. numbers.Select(number => new ComparisonFilter(ComparisonOperator.Neq, As(column, ValueKind.Number), number)),
                EqualToOne(As(column, ValueKind.Boolean), [.. YesAndNo.Except(YesOrNoIn([text]))]),
            ]),
            _ => comparison with { Column = As(column, ValueKind.Text) },
        };
    }

    /// <summary>The condition that a result reads as one of some texts: one for the texts, and one more for the numbers and for a yes or no that read so, if there are any.</summary>
    public static Filter OneOf(FilterColumn column, IReadOnlyList<object> texts) =>
        Filter.AnyOf(
        [
            .. new[] { (ValueKind.Text, texts), (ValueKind.Number, [.. NumbersIn(texts)]), (ValueKind.Boolean, [.. YesOrNoIn(texts)]) }
                .Where(held => held.Item2.Count > 0)
                .Select(held => EqualToOne(As(column, held.Item1), held.Item2)),
        ]);

    private static ColumnFilter EqualToOne(FilterColumn column, IReadOnlyList<object> values) =>
        values.Count == 1 ? new ComparisonFilter(ComparisonOperator.Eq, column, values[0]) : new InFilter(column, values);

    /// <summary>The numbers that read as one of some texts. <c>2.50</c> is none of them, though SharePoint would find <c>2.5</c> for it. Nor is <c>-0</c>, which it gives as <c>0</c>.</summary>
    private static IEnumerable<object> NumbersIn(IEnumerable<object> texts) =>
        from text in texts.Cast<string>()
        let number = double.TryParse(text, CultureInfo.InvariantCulture, out var one) ? one : double.NaN
        where double.IsFinite(number) && NumberColumns.TextOf(number + 0.0).Equals(text.TrimEnd(' '), StringComparison.OrdinalIgnoreCase)
        select (object)number;

    private static IEnumerable<object> YesOrNoIn(IEnumerable<object> texts) =>
        texts.Cast<string>().Select(text => text.TrimEnd(' ')).Where(text => text is "1" or "0").Select(text => (object)(text == "1")).Distinct();

    private static FilterColumn As(FilterColumn column, ValueKind kind) => column with { Kind = kind };
}
