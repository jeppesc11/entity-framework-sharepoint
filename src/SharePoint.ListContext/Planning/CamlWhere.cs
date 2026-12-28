using System.Globalization;
using System.Xml.Linq;
using SharePoint.Lists.Gateway;
using SharePoint.Lists.Modeling;
using SharePoint.Lists.Querying;

namespace SharePoint.Lists.Planning;

/// <summary>Renders a <see cref="Filter"/> as the condition of a CAML <c>Where</c>.</summary>
/// <remarks>
/// <para>
/// SharePoint goes by what a lookup shows to tell whether it is empty, so it takes one that has nothing to show for empty, though it holds
/// an id (<see cref="FilterColumn.MayShowNothing"/>). A filter goes by the id. A lookup is not empty if that is at least 1, and it is
/// empty if SharePoint says so in a view that reads the lookup by its id (<see cref="ReadById"/>). Each is verified on a tenant, also on a
/// List past the list view threshold, where SharePoint answers from the lookup's index.
/// </para>
/// <para>
/// Of a column that holds several ids, SharePoint answers an <c>In</c> by joining the items to the ids they hold. As one of the conditions that
/// must all hold that is right, and past the list view threshold it is the only way: SharePoint refuses an <c>Eq</c> there, and needs no index
/// for the <c>In</c>. Anywhere else it is wrong without an error. Inside an <c>Or</c> it leaves out the items that only the other side finds.
/// Beside another <c>In</c> of its kind it gives some items twice, or, if the view reads a column that holds several values, once, but then
/// no page after the first. Of a column that holds several choices it finds nothing. So there is one such <c>In</c> at most, and an
/// <c>Eq</c> for each value in place of any other. (Each verified on a tenant, on 10 items and on 6,000, to the last page.)
/// </para>
/// </remarks>
internal static class CamlWhere
{
    /// <summary>SharePoint rejects an <c>In</c> with more values than this; longer sets are split and joined with <c>Or</c>.</summary>
    public const int MaxInValues = 500;

    /// <summary>
    /// The most values that one request is made to ask for. In <c>In</c>s that are joined by Or, SharePoint answers 1,500 texts and 2,050 ids of a lookup, also beside 500
    /// conditions, and refuses 1,800 and 2,100 (verified on a tenant).
    /// </summary>
    public const int MostValues = 3 * MaxInValues;

    /// <summary>How many conditions SharePoint takes that are nested each one deeper than the last. It refuses 160 with an error that says something else (verified on a tenant).</summary>
    public const int Deepest = 158;

    /// <summary>How deep conditions are nested as the filter has them.</summary>
    private const int Deep = 100;

    /// <summary>What <see cref="ReadById"/> comes to, as the log says it.</summary>
    public const string OnlyIdOfEmpty = "SharePoint gives only the id of a lookup that the filter asks to be empty";

    /// <summary>As many ids as may each have an <c>Eq</c> of their own: SharePoint takes some 50 ms for each (measured on 6,000 items of a tenant).</summary>
    private const int ManyForEq = 10;

    /// <summary>The condition that two both hold, either of which may be <c>null</c> for none.</summary>
    public static XElement? Both(XElement? one, XElement? other) =>
        one is null || other is null ? one ?? other : new XElement("And", one, other);

    /// <summary>
    /// The same condition, nested in halves if it is nested deeper than SharePoint may take. A chain of conditions nests each one deeper than the last, whoever joins them.
    /// Any other is left as it is, and all keep their order: past the list view threshold SharePoint goes by the first that has an index.
    /// </summary>
    public static XElement? NotTooDeep(XElement? condition) => condition is not null && DepthOf(condition) > Deep ? InHalves(condition) : condition;

    /// <summary>How many conditions are nested in each other by And and Or, beside the outermost.</summary>
    public static int DepthOf(XElement condition) => IsJoined(condition) ? 1 + condition.Elements().Max(DepthOf) : 0;

    private static XElement InHalves(XElement condition)
    {
        if (!IsJoined(condition))
        {
            return condition;
        }

        List<XElement> parts = [.. PartsOf(condition, condition.Name).Select(InHalves)];
        return Joined(parts);

        XElement Joined(List<XElement> some) =>
            some.Count == 1 ? some[0] : new XElement(condition.Name, Joined(some[..(some.Count / 2)]), Joined(some[(some.Count / 2)..]));
    }

    /// <summary>What a chain of And, or of Or, joins, from left to right.</summary>
    private static IEnumerable<XElement> PartsOf(XElement condition, XName join) =>
        condition.Name == join ? condition.Elements().SelectMany(part => PartsOf(part, join)) : [condition];

    private static bool IsJoined(XElement condition) => condition.Name.LocalName is "And" or "Or";

    /// <summary>The condition a whole filter renders as, to go inside <c>Where</c>, on its own or beside a condition on keys.</summary>
    /// <param name="filter">The filter.</param>
    /// <param name="isBesideKeysOfSeveral">Whether those keys are what a column that holds several values holds, and so have the one <c>In</c> of its kind.</param>
    public static XElement Condition(Filter filter, bool isBesideKeysOfSeveral = false)
    {
        // Past the list view threshold SharePoint goes by the one In, so it is the first: as with indexed columns, the caller says what to start with.
        var ofSeveral = filter.Conditions.OfType<InFilter>().Where(held => held.Column.IsOfSeveralIds && held.Values.Count <= MaxInValues).ToList();
        var one = isBesideKeysOfSeveral ? null : ofSeveral.Where(held => held.Values.Count > ManyForEq).MaxBy(held => held.Values.Count) ?? ofSeveral.FirstOrDefault();
        return Rendered(filter);

        XElement Rendered(Filter part) =>
            part switch
            {
                AndFilter and => new XElement("And", Rendered(and.Left), Rendered(and.Right)),
                InFilter held when ReferenceEquals(held, one) => In(held.Column, held.Values),
                _ => ConditionInOr(part),
            };
    }

    /// <summary>The condition a filter renders as where it is part of an <c>Or</c>.</summary>
    public static XElement ConditionInOr(Filter filter) =>
        filter switch
        {
            AndFilter and => new XElement("And", ConditionInOr(and.Left), ConditionInOr(and.Right)),
            OrFilter or => new XElement("Or", ConditionInOr(or.Left), ConditionInOr(or.Right)),
            ComparisonFilter { Column.Kind: ValueKind.Calculated } calculated when CalculatedTexts.ByType(calculated) is { } byType => ConditionInOr(byType),
            InFilter { Column.Kind: ValueKind.Calculated } calculated => ConditionInOr(CalculatedTexts.OneOf(calculated.Column, calculated.Values)),
            ComparisonFilter comparison => new XElement(
                OperatorOf(comparison).ToString(), FieldRef(comparison.Column), Value(comparison.Column, comparison.Value)),
            NullFilter { IsNull: false, Column: { MayShowNothing: true } lookup } => new XElement("Geq", FieldRef(lookup), Id(1)),
            NullFilter isNull => new XElement(isNull.IsNull ? "IsNull" : "IsNotNull", FieldRef(isNull.Column)),
            InFilter { Column.HoldsSeveral: true } several => ConditionInOr(EqualToOne(several.Column, several.Values)),
            InFilter @in => @in.Values
                .Chunk(MaxInValues)
                .Select(chunk => In(@in.Column, chunk))
                .Aggregate((left, right) => new XElement("Or", left, right)),
            _ => throw new InvalidOperationException($"Unknown filter {filter}."),
        };

    /// <summary>
    /// The lookup columns, by internal name, that a view has to read by their id for a filter to find the empty ones. The view then gives
    /// their id in place of what they show (verified on a tenant).
    /// </summary>
    public static IEnumerable<string> ReadById(Filter filter) => filter.Leaves.Where(FindsEmptyLookup).Select(leaf => leaf.Column.ColumnName);

    /// <summary>Whether a condition finds the items whose lookup is empty.</summary>
    public static bool FindsEmptyLookup(ColumnFilter condition) => condition is NullFilter { IsNull: true, Column.MayShowNothing: true };

    /// <summary>
    /// The operator a comparison is sent with. SharePoint keeps whole seconds, and an instant is sent as the second it is in, so
    /// what is before an instant between two seconds is up to and including the first of them, and what is not before it is
    /// after that one. <c>Eq</c> stays: a save drops the fraction too, so an item equals the instant it was saved with.
    /// </summary>
    private static ComparisonOperator OperatorOf(ComparisonFilter comparison) =>
        comparison.Column.Kind is ValueKind.DateTime && InstantOf(comparison.Value).Ticks % TimeSpan.TicksPerSecond != 0
            ? comparison.Operator switch
            {
                ComparisonOperator.Lt => ComparisonOperator.Leq,
                ComparisonOperator.Geq => ComparisonOperator.Gt,
                var same => same,
            }
            : comparison.Operator;

    /// <summary>The condition that a column holds one of some keys: one <c>In</c>, or for more than one takes, or keys of several types, several joined by <c>Or</c>.</summary>
    public static XElement OneOf(FilterColumn column, IReadOnlyCollection<object> keys) =>
        keys.Count <= MaxInValues && column.Kind is not ValueKind.Calculated ? In(column, keys) : ConditionInOr(new InFilter(column, [.. keys]));

    /// <summary>
    /// One <c>In</c> of at most <see cref="MaxInValues"/> values; the caller chunks longer sets. On content types it is an
    /// <c>Eq</c> for each instead: SharePoint finds nothing for an <c>In</c> on them, without an error (verified on a tenant).
    /// </summary>
    /// <remarks>
    /// Lookup ids are typed <c>Integer</c>, not <c>Lookup</c>: on a List past the list view threshold SharePoint answers an
    /// <c>In</c> of <c>Lookup</c> values with no items and no error, though an <c>Eq</c> of the same value matches (seen on
    /// Project Charlie, 2026-12-21). Below the threshold both types match.
    /// </remarks>
    public static XElement In(FilterColumn column, IEnumerable<object> values) =>
        column.ColumnName == EntityModel.ContentTypeColumnName
            ? ConditionInOr(EqualToOne(column, values))
            : new("In", FieldRef(column), new XElement("Values", values.Select(value => column.LookupId ? Id(value) : Value(column, value))));

    /// <summary>What an <c>In</c> says, with an <c>Eq</c> for each value.</summary>
    private static Filter EqualToOne(FilterColumn column, IEnumerable<object> values) =>
        Filter.AnyOf([.. values.Distinct().Select(value => new ComparisonFilter(ComparisonOperator.Eq, column, value))]);

    public static XElement FieldRef(FilterColumn column) =>
        column.Via is not null
            ? throw new InvalidOperationException(
                $"Column '{column.ColumnName}' of {column.Via.Referenced.Name} was not resolved to a projected field of a Server Join.")
            : CamlView.FieldRef(column.ColumnName, byId: column.LookupId);

    private static XElement Id(object id) => new("Value", new XAttribute("Type", "Integer"), Convert.ToString(id, CultureInfo.InvariantCulture));

    private static XElement Value(FilterColumn column, object value) =>
        column.Kind switch
        {
            ValueKind.Boolean => new XElement("Value", new XAttribute("Type", "Boolean"), (bool)value ? "1" : "0"),
            ValueKind.Presence => throw new InvalidOperationException($"Column '{column.ColumnName}' cannot be compared with a value."),
            ValueKind.Day => throw new InvalidOperationException($"The days column '{column.ColumnName}' is compared with were not turned into instants."),
            ValueKind.DateTime => new XElement("Value",
                new XAttribute("Type", "DateTime"),
                new XAttribute("IncludeTimeValue", "TRUE"),
                new XAttribute("StorageTZ", "TRUE"),
                Instants.TextOf(InstantOf(value))),
            _ => new XElement("Value",
                new XAttribute("Type", column.Kind.ToString()),
                value is string text ? Text(text) : Convert.ToString(value, CultureInfo.InvariantCulture)),
        };

    /// <summary>
    /// A text as a value has it. One of white space alone goes as CDATA: SharePoint's XML reader passes over any other, and takes the value for an empty one (verified on a tenant).
    /// </summary>
    private static XText Text(string text) => UnsendableText.IsWhiteSpace(text) ? new XCData(text) : new XText(text);

    /// <summary>The instant a value names. A <see cref="DateTimeKind.Unspecified"/> one names none, and was refused when the filter was translated.</summary>
    private static DateTime InstantOf(object value) =>
        Instants.Of(value) ?? throw new InvalidOperationException("A date that a filter compares with names no instant.");
}
