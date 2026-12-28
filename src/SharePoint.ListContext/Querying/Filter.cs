using SharePoint.Lists.Modeling;

namespace SharePoint.Lists.Querying;

/// <summary>
/// A server-side filter on an Entity's columns, and on the columns of Entities it references through a Relationship:
/// the logical form of a CAML <c>Where</c>.
/// </summary>
internal abstract record Filter
{
    /// <summary>The conditions on one column each that the filter is made of.</summary>
    public IEnumerable<ColumnFilter> Leaves =>
        PartsJoinedBy(_ => true).SelectMany<Filter, ColumnFilter>(part => part switch
        {
            AnyItemFilter any => any.Condition.Leaves,
            ColumnFilter leaf => [leaf],
            _ => throw new InvalidOperationException($"Unknown filter {part}."),
        });

    /// <summary>Every column the filter applies to.</summary>
    public IEnumerable<FilterColumn> Columns => Leaves.Select(leaf => leaf.Column);

    /// <summary>The conditions that must all hold: those joined by <c>And</c> at the top of the filter, or the filter itself.</summary>
    public IEnumerable<Filter> Conditions => PartsJoinedBy(joined => joined is AndFilter);

    /// <summary>The conditions of which one must hold: those joined by <c>Or</c> at the top of the filter, or the filter itself.</summary>
    public IEnumerable<Filter> Alternatives => PartsJoinedBy(joined => joined is OrFilter);

    /// <summary>
    /// The parts of the filter, from left to right, taken apart at the top wherever they are <paramref name="joined"/> so. It keeps a stack of its own: a loop that adds
    /// a <c>Where</c> for each of many values nests each one deeper than the last, and to go down into them one by one would use up the thread's.
    /// </summary>
    private IEnumerable<Filter> PartsJoinedBy(Func<JoinedFilter, bool> joined)
    {
        var rest = new Stack<Filter>([this]);
        while (rest.TryPop(out var part))
        {
            if (part is JoinedFilter two && joined(two))
            {
                rest.Push(two.Right);
                rest.Push(two.Left);
            }
            else
            {
                yield return part;
            }
        }
    }

    /// <summary>The same filter with every column replaced by <paramref name="map"/>.</summary>
    public Filter MapColumns(Func<FilterColumn, FilterColumn> map) => MapLeaves(leaf => leaf with { Column = map(leaf.Column) });

    /// <summary>The same filter with each of its <see cref="Leaves"/> replaced by <paramref name="map"/>.</summary>
    public Filter MapLeaves(Func<ColumnFilter, Filter> map) =>
        this switch
        {
            AndFilter and => new AndFilter(and.Left.MapLeaves(map), and.Right.MapLeaves(map)),
            OrFilter or => new OrFilter(or.Left.MapLeaves(map), or.Right.MapLeaves(map)),
            AnyItemFilter any => any with { Condition = any.Condition.MapLeaves(map) },
            ColumnFilter leaf => map(leaf),
            _ => throw new InvalidOperationException($"Unknown filter {this}."),
        };

    /// <summary>
    /// Whether the filter itself says that all it matches meet some condition: it has one that <paramref name="isOne"/> knows among those
    /// joined by <c>And</c>, and in both sides of an <c>Or</c>.
    /// </summary>
    public bool Implies(Func<ColumnFilter, bool> isOne) =>
        this switch
        {
            AndFilter and => and.Left.Implies(isOne) || and.Right.Implies(isOne),
            OrFilter or => or.Left.Implies(isOne) && or.Right.Implies(isOne),
            AnyItemFilter => false, // It says nothing of the item itself.
            ColumnFilter leaf => isOne(leaf),
            _ => throw new InvalidOperationException($"Unknown filter {this}."),
        };

    /// <summary>What no item meets, as every one has an id: the condition that an empty collection holds a column.</summary>
    public static readonly Filter Nothing = new NullFilter(FilterColumn.Id, IsNull: true);

    /// <summary>What every item meets: the condition that a column holds none of the values in an empty collection.</summary>
    public static readonly Filter Everything = new NullFilter(FilterColumn.Id, IsNull: false);

    /// <summary>
    /// What two conditions both match. One that matches nothing, or everything, is not kept: it would be a condition on the query's own List,
    /// beside which one that needs a Reverse Walk is refused.
    /// </summary>
    public static Filter Both(Filter left, Filter right)
    {
        if (left == Nothing || right == Nothing)
        {
            return Nothing;
        }

        if (left == Everything)
        {
            return right;
        }

        return right == Everything ? left : new AndFilter(left, right);
    }

    /// <summary>
    /// What either of two conditions matches. Two on the same multi-value lookup become one: past the list view threshold SharePoint answers whether
    /// it holds one of some ids, but refuses an <c>Or</c> (verified on a tenant), and one Reverse Walk finds the items that meet either.
    /// </summary>
    public static Filter Either(Filter left, Filter right)
    {
        if (left == Everything || right == Everything)
        {
            return Everything;
        }

        if (left == Nothing)
        {
            return right;
        }

        if (right == Nothing)
        {
            return left;
        }

        return (left, right) switch
        {
            (InFilter one, InFilter other) when one.Column.HoldsSeveral && one.Column == other.Column =>
                one with { Values = [.. one.Values.Union(other.Values)] },
            (AnyItemFilter one, AnyItemFilter other) when one.Lookup == other.Lookup =>
                one with { Condition = new OrFilter(one.Condition, other.Condition) },
            _ => new OrFilter(left, right),
        };
    }

    /// <summary>A filter matching what any of at least one filter matches, nested as little as possible.</summary>
    public static Filter AnyOf(IReadOnlyList<Filter> filters) => Joined(filters, (left, right) => new OrFilter(left, right));

    /// <summary>A filter matching what each of at least one filter matches, nested as little as possible.</summary>
    public static Filter AllOf(IReadOnlyList<Filter> filters) => Joined(filters, (left, right) => new AndFilter(left, right));

    private static Filter Joined(IReadOnlyList<Filter> filters, Func<Filter, Filter, Filter> join) =>
        filters.Count == 1
            ? filters[0]
            : join(Joined([.. filters.Take(filters.Count / 2)], join), Joined([.. filters.Skip(filters.Count / 2)], join));
}

/// <summary>Two filters, joined.</summary>
internal abstract record JoinedFilter(Filter Left, Filter Right) : Filter;

internal sealed record AndFilter(Filter Left, Filter Right) : JoinedFilter(Left, Right);

internal sealed record OrFilter(Filter Left, Filter Right) : JoinedFilter(Left, Right);

/// <summary>
/// Matches items whose multi-value lookup references an item that meets a condition, as <c>p.Topics.Any(t => t.Title == "AI")</c> asks.
/// One and the same item has to meet all of it, so two of these joined by <c>And</c> are not one: another item may meet the other.
/// SharePoint cannot evaluate it in the query. The planner takes it to the Referenced List, as a Reverse Walk.
/// </summary>
/// <param name="Lookup">The multi-value lookup.</param>
/// <param name="Condition">What the item meets, on columns reached <see cref="FilterColumn.Via"/> the lookup.</param>
internal sealed record AnyItemFilter(MultiLookupRelationship Lookup, Filter Condition) : Filter;

internal enum ComparisonOperator
{
    Eq,
    Neq,
    Lt,
    Leq,
    Gt,
    Geq,
    Contains,
    BeginsWith,
}

/// <summary>A condition on one column.</summary>
internal abstract record ColumnFilter(FilterColumn Column) : Filter
{
    /// <summary>The values that it compares the column with; none for one that asks whether the column is empty.</summary>
    public IReadOnlyList<object> ComparedWith() =>
        this switch
        {
            ComparisonFilter one => [one.Value],
            InFilter some => some.Values,
            _ => [],
        };
}

/// <summary>Compares a column with a value known when the query is planned.</summary>
internal sealed record ComparisonFilter(ComparisonOperator Operator, FilterColumn Column, object Value) : ColumnFilter(Column);

/// <summary>Matches items whose column is empty (<paramref name="IsNull"/>) or not empty.</summary>
internal sealed record NullFilter(FilterColumn Column, bool IsNull) : ColumnFilter(Column);

/// <summary>Matches items whose column holds one of the values (never empty, never containing null).</summary>
internal sealed record InFilter(FilterColumn Column, IReadOnlyList<object> Values) : ColumnFilter(Column);

/// <summary>How a value is typed in CAML.</summary>
internal enum ValueKind
{
    Counter,
    Text,
    Number,
    Boolean,
    DateTime,

    /// <summary>
    /// A date-only column's value, a <see cref="DateOnly"/>. The planner turns a condition on it into one on the instants of
    /// the days it means in the Site's time zone: CAML never sees it.
    /// </summary>
    Day,

    /// <summary>A Choice column's value: the choice text, which an enum property holds as the member of that name.</summary>
    Choice,

    /// <summary>A lookup column's value: its id with <see cref="FilterColumn.LookupId"/>, otherwise its text.</summary>
    Lookup,

    /// <summary>
    /// What the formula of a calculated column gives, as the text that a property has of it, whatever it is to SharePoint. Only the planner knows of one, by the List's schema, and
    /// <see cref="Planning.CalculatedTexts"/> says how to ask for it.
    /// </summary>
    Calculated,

    /// <summary>
    /// The value of a column that can only be asked whether it is empty: a hyperlink, managed metadata, a person or lookup read as
    /// a field value. SharePoint tells for each, for a lookup by its id (<see cref="FilterColumn.MayShowNothing"/>; verified on a tenant).
    /// </summary>
    Presence,
}

/// <summary>Lookups of one item, each followed from the Entity that the one before it leads to.</summary>
/// <param name="Before">Those before the last; <c>null</c> for none.</param>
/// <param name="Last">The last.</param>
internal sealed record LookupPath(LookupPath? Before, SingleLookupRelationship Last)
{
    /// <summary>The lookups, the first first.</summary>
    public IEnumerable<SingleLookupRelationship> Lookups => [.. Before?.Lookups ?? [], Last];
}

/// <summary>A column a filter applies to, by internal name, with the CAML type of its values.</summary>
internal sealed record FilterColumn(string ColumnName, ValueKind Kind)
{
    /// <summary>The item id column.</summary>
    public static FilterColumn Id { get; } = new(EntityModel.KeyColumnName, ValueKind.Counter);

    /// <summary>
    /// A lookup column compared by the id it holds, which it keeps when the item is deleted or in the recycle bin. Whether there is an
    /// item is for <see cref="ItemOf"/>.
    /// </summary>
    public static FilterColumn LookupIdOf(SingleLookupRelationship lookup) => new(lookup.LookupColumn, ValueKind.Lookup) { LookupId = true };

    /// <summary>A multi-value lookup column compared by the ids of the items it references.</summary>
    public static FilterColumn LookupIdsOf(MultiLookupRelationship lookup) =>
        new(lookup.LookupColumn, ValueKind.Lookup) { LookupId = true, HoldsSeveral = true };

    /// <summary>The item a Relationship leads to, by its id on its own List: empty where the Relationship leads to none.</summary>
    public static FilterColumn ItemOf(Relationship relationship) => Id with { Via = relationship };

    /// <summary>
    /// Whether the column may be empty on an item, as any may but the id. A property that cannot be <c>null</c> does not say otherwise: not even of
    /// a required column does SharePoint see to it that every item holds a value (verified on a tenant).
    /// </summary>
    public bool CanBeEmpty => this != Id;

    /// <summary>
    /// Whether the column holds several values. It is not compared with one, but asked whether it holds one of some
    /// (an <see cref="InFilter"/>, however few), or none at all: <c>Neq</c> finds the items that do not hold the value (verified on a tenant, also
    /// that a choice is not found in a longer one).
    /// </summary>
    public bool HoldsSeveral { get; init; }

    /// <summary>
    /// Whether the column is a lookup or Person column compared by the id of the item or user it references (<c>LookupId="TRUE"</c>).
    /// </summary>
    public bool LookupId { get; init; }

    /// <summary>Whether the column holds the ids of several items or users, which SharePoint has a way of its own to be asked for.</summary>
    public bool IsOfSeveralIds => HoldsSeveral && LookupId;

    /// <summary>
    /// Whether <c>Neq</c> finds the items where the column is empty too, as it does for ids and for a column that holds several values.
    /// Of any other column it leaves them out (each verified on a tenant).
    /// </summary>
    public bool NeqFindsEmpty => LookupId || HoldsSeveral;

    /// <summary>
    /// Whether SharePoint can take the column for empty although it holds an id: a lookup of one item, which has nothing to show while
    /// the item is deleted, in the recycle bin or empty in the column that the lookup shows, mostly <c>Title</c>. A Person column always
    /// has a name to show, also of someone who is removed from the Site (each verified on a tenant).
    /// </summary>
    public bool MayShowNothing => LookupId && !HoldsSeveral && !MayBeUserId;

    /// <summary>
    /// The Relationship whose Referenced List holds the column, from the filtered Entity, or from the one that the lookups
    /// <see cref="Before"/> it lead to; <c>null</c> for a column of the filtered Entity's own List. Before the filter is rendered, the
    /// planner resolves such a column to the field a Server Join projects it as, or moves the condition to a Reverse Walk on the
    /// Referenced List.
    /// </summary>
    public Relationship? Via { get; init; }

    /// <summary>
    /// The lookups that are followed before <see cref="Via"/>, for a column more than one Relationship away; <c>null</c> for any other. Such a column is
    /// always filtered through Server Joins.
    /// </summary>
    public LookupPath? Before { get; init; }

    /// <summary>The Relationships that lead to the column from the filtered Entity, the first first; none for one of its own List.</summary>
    public IEnumerable<Relationship> Followed => Via is null ? [] : [.. Before?.Lookups ?? [], Via];

    /// <summary>
    /// The Referenced Entity's mapped column, for a column reached <see cref="Via"/> a Relationship; <c>null</c> for the item
    /// itself (<see cref="ItemOf"/>), and for the id of one of its lookups, which no Server Join projects.
    /// </summary>
    public ColumnMapping? RelatedColumn { get; init; }

    /// <summary>The enum type of the property a <see cref="ValueKind.Choice"/> column maps to; <c>null</c> for any other column.</summary>
    public Type? EnumType { get; init; }

    /// <summary>
    /// Whether the property that the filter reads is a <c>bool</c>. That has no <c>null</c> for an empty column, so all that is not <c>true</c> is
    /// <c>false</c>, and <c>!o.Done</c> asks for the items where the column is empty too. Of a <c>bool?</c> it does not, as in C#.
    /// </summary>
    public bool IsBool { get; init; }

    /// <summary>
    /// Whether the property the column maps to is an <c>int</c>, which holds a user id when the column is a Person column:
    /// the planner then compares it by id (<see cref="LookupId"/>), not as a number.
    /// </summary>
    public bool MayBeUserId { get; init; }

    /// <summary>
    /// Whether the property the column maps to can hold a lookup's value, among others: the planner then asks by id
    /// (<see cref="LookupId"/>) whether the column is empty, if it is a lookup.
    /// </summary>
    public bool MayBeLookup { get; init; }
}
