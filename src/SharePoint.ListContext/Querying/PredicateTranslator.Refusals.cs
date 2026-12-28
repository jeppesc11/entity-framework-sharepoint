using System.Linq.Expressions;
using SharePoint.Lists.Modeling;

namespace SharePoint.Lists.Querying;

/// <summary>What to write instead of a part of a predicate that CAML has nothing for: what is ordinary in Entity Framework is told by its form.</summary>
internal sealed partial class PredicateTranslator
{
    private const string IgnoresCase = "SharePoint ignores case: leave the StringComparison out, and ";

    private const string CannotNegateText = $"CAML cannot negate Contains or BeginsWith; {InMemory}";

    private const string InMemory = "read the items, and filter in memory, e.g. (await query.ToListAsync()).Where(...)";

    /// <summary>The error for a condition that is no comparison, nor any of the calls that CAML has something for.</summary>
    private NotSupportedException NoEquivalent(Expression condition, bool negate) =>
        Untranslatable(condition, (condition is MethodCallExpression call ? InsteadOfCall(call, negate) : InsteadOfValue(condition)) ?? $"CAML has no equivalent; {InMemory}");

    /// <summary>The error for a comparison of what is not a column with a value.</summary>
    private NotSupportedException NoColumn(BinaryExpression comparison, bool negate)
    {
        var instead = ItemSideOf(comparison.Left, comparison.Right) is { } side ? InsteadOfComparedWithBool(comparison, side, negate) ?? InsteadOfValue(side) : null;
        return Untranslatable(comparison, instead ?? $"CAML can only compare a column of the Entity, or of an Entity it references, with a value; {InMemory}");
    }

    /// <summary>The error for <c>o.Total &lt; limit</c> with a limit that is <c>null</c>, as one is that a user left empty.</summary>
    private NotSupportedException WithoutLimit(BinaryExpression comparison, bool negate)
    {
        var limit = ReadsItem(comparison.Left) ? comparison.Right : comparison.Left;
        if (IsOfAList(limit))
        {
            return Untranslatable(comparison, "one of the values that it is compared with is null; leave it out of the list");
        }

        var symbol = comparison.NodeType switch
        {
            ExpressionType.LessThan => "<",
            ExpressionType.LessThanOrEqual => "<=",
            ExpressionType.GreaterThan => ">",
            _ => ">=",
        };
        var written = $"{Written(comparison.Left)} {symbol} {Written(comparison.Right)}";
        return Untranslatable(comparison,
            $"what it is compared with is null; leave the condition out, as in {Written(limit)} == null || {(negate ? $"!({written})" : written)}");
    }

    /// <summary>Whether a value is one of a list that <c>Any</c> or <c>All</c> goes through. To leave out the condition on it would have <c>Any</c> find every item.</summary>
    private static bool IsOfAList(Expression value) => ParameterFinder.IsIn(value, known: []);

    /// <summary>The one of two expressions that reads the item; <c>null</c> if both do, or none.</summary>
    private Expression? ItemSideOf(Expression left, Expression right) =>
        (ReadsItem(left), ReadsItem(right)) switch
        {
            (true, false) => left,
            (false, true) => right,
            _ => null,
        };

    /// <summary>
    /// <c>o.DueDate.HasValue == false</c>, or <c>!o.Paid == true</c> of a <c>bool?</c>: a condition that is compared with <c>true</c> or <c>false</c>. <c>null</c> for any other
    /// comparison.
    /// </summary>
    /// <exception cref="NotSupportedException">The condition is refused by itself too. What is said of that is what helps.</exception>
    private string? InsteadOfComparedWithBool(BinaryExpression comparison, Expression condition, bool negate)
    {
        if (comparison.NodeType is not (ExpressionType.Equal or ExpressionType.NotEqual)
            || !TryEvaluate(condition == comparison.Left ? comparison.Right : comparison.Left, out var value)
            || value is not bool met)
        {
            return null;
        }

        var (asked, isEqual) = (StripConversions(condition), comparison.NodeType == ExpressionType.Equal);
        if (asked is UnaryExpression { NodeType: ExpressionType.Not, Operand: var column } && asked.Type == typeof(bool?) && ColumnOf(column) is not null)
        {
            return $"write {Written(column)} {(isEqual ? "==" : "!=")} {(met ? "false" : "true")}";
        }

        if (asked.Type != typeof(bool))
        {
            return null;
        }

        var isToFail = met != isEqual;
        _ = Translate(asked, isToFail != negate);
        return $"write {(isToFail ? "!" : "")}{Written(asked)}";
    }

    /// <summary>What to write instead of a call; <c>null</c> for one that only memory has an answer to.</summary>
    private string? InsteadOfCall(MethodCallExpression call, bool negate)
    {
        if (EqualsIn(call) is var (left, right))
        {
            return InsteadOfEquals(call, left, right);
        }

        switch (call.Method.Name)
        {
            case nameof(string.Contains) or nameof(string.StartsWith) when call.Method.DeclaringType == typeof(string):
                return negate ? CannotNegateText : InsteadOfValue(call.Object!);

            case nameof(string.IsNullOrEmpty) or nameof(string.IsNullOrWhiteSpace) when call.Method.DeclaringType == typeof(string):
                return InsteadOfValue(call.Arguments[0]) ?? InsteadOfBlankText(call.Arguments[0], negate);

            // With a comparer, or it would be read as the condition that a column holds one of some values.
            case nameof(Enumerable.Contains) when call.Method.DeclaringType is { } type && (type == typeof(Enumerable) || type == typeof(MemoryExtensions))
                && call.Arguments is [var source, var item, _]:
                return InsteadOfItem(item)
                    ?? $"{(item.Type == typeof(string) ? "SharePoint ignores case" : "SharePoint compares by rules of its own")}: leave the comparer out, " +
                       $"and write {Written(UnwrapSpan(source))}.Contains({Written(item)})";

            default:
                return InsteadOfValue(call);
        }
    }

    /// <summary>What to write instead of <c>string.IsNullOrWhiteSpace(o.Title)</c>; <c>null</c> for a text that is no column.</summary>
    private string? InsteadOfBlankText(Expression text, bool negate) =>
        ColumnOf(text) is not null
            ? $"CAML has nothing for a text of spaces alone; to ask whether there is any text, write {(negate ? "!" : "")}string.IsNullOrEmpty({Written(text)})"
            : null;

    /// <summary>The two sides of <c>a.Equals(b)</c> or <c>Equals(a, b)</c>, of texts also with a <see cref="StringComparison"/>; <c>null</c> for any other call.</summary>
    private static (Expression Left, Expression Right)? EqualsIn(MethodCallExpression call)
    {
        if (call.Method.Name != nameof(Equals) || call.Type != typeof(bool))
        {
            return null;
        }

        IReadOnlyList<Expression> compared = call.Object is { } instance ? [instance, .. call.Arguments] : call.Arguments;
        var isOwn = call.Object is null && call.Method.DeclaringType is { } type && type != typeof(object) && type != typeof(string);
        return !isOwn && (compared.Count == 2 || (compared.Count == 3 && compared[2].Type == typeof(StringComparison))) ? (compared[0], compared[1]) : null;
    }

    private string? InsteadOfEquals(MethodCallExpression call, Expression left, Expression right)
    {
        (left, right) = (WithoutBoxing(left), WithoutBoxing(right));
        if (ItemSideOf(left, right) is not { } side)
        {
            return null;
        }

        if (NavigationOf(side) is { } navigation)
        {
            return $"SharePoint compares ids, not items; write {IdBehind(navigation)} == id";
        }

        if (InsteadOfValue(side) is { } instead)
        {
            return instead;
        }

        return ColumnOf(side) is { HoldsSeveral: false }
            ? $"{(call.Arguments[^1].Type == typeof(StringComparison) ? IgnoresCase : "")}write {Written(left)} == {Written(right)}"
            : null;
    }

    /// <summary>What to look for in a list instead of what is no column; <c>null</c> for what only memory has an answer to.</summary>
    private string? InsteadOfItem(Expression item) =>
        NavigationOf(item) is { } navigation
            ? $"SharePoint compares ids, not items; find the ids first, and write ids.Contains({IdBehind(navigation)})"
            : InsteadOfValue(item);

    /// <summary>What to write instead of a value worked out from a column; <c>null</c> for one that only memory has an answer to.</summary>
    private string? InsteadOfValue(Expression value)
    {
        var cast = StripConversions(value);
        value = WithoutConversions(value);
        return value switch
        {
            ConditionalExpression => "write it with && and ||, as in text == null || o.Title == text",
            BinaryExpression { NodeType: ExpressionType.Coalesce } coalesce when ColumnOf(coalesce.Left) is not null => InsteadOfFilledIn(coalesce.Left, coalesce.Right),
            MethodCallExpression { Method.Name: nameof(Nullable<int>.GetValueOrDefault), Object: { } nullable } filledIn when ColumnOf(nullable) is not null =>
                InsteadOfFilledIn(nullable, filledIn.Arguments is [var other] ? other : Expression.Default(filledIn.Type)),
            MethodCallExpression { Object: { } text, Method.Name: var name } when ChangesCase(name) && text.Type == typeof(string) && ColumnOf(text) is not null =>
                $"SharePoint ignores case: leave {name} out, and ask of {Written(text)} itself",
            _ when CountedIn(value) is { } counted && ColumnOf(counted) is { HoldsSeveral: true } =>
                $"SharePoint only tells whether there are any, with {Written(counted)}!.Any(); for how many there are, {InMemory}",
            _ when IsReckonedFromDate(value) =>
                $"SharePoint compares a date as it is: work out the dates first, as in o.DueDate >= from && o.DueDate < to. For what no two dates tell, such as a month of any year, {InMemory}",

            _ when IsOfAQuery(value) =>
                "a query cannot run inside another: filter by the relationship, as in o.Customer!.City == \"Aarhus\", or run it first with ToListAsync, and write " +
                "ids.Contains(...) with the ids that it finds",

            // (int)o.Total == 5 finds 5.5 too.
            _ when cast != value && ColumnOf(value) is not null =>
                $"a cast to {PropertyTypes.CodeOf(PropertyTypes.WithoutNull(cast.Type))} may change which items match; ask of {Written(value)} itself",
            _ => null,
        };
    }

    private static bool ChangesCase(string method) =>
        method is nameof(string.ToLower) or nameof(string.ToUpper) or nameof(string.ToLowerInvariant) or nameof(string.ToUpperInvariant);

    /// <summary>What to write instead of a column with a value for where it is empty. As a condition, that value says whether an empty one is found.</summary>
    private string InsteadOfFilledIn(Expression column, Expression whereEmpty)
    {
        var written = Written(column);
        return PropertyTypes.WithoutNull(column.Type) == typeof(bool) && TryEvaluate(whereEmpty, out var value) && value is bool found
            ? $"write {written} {(found ? "!= false" : "== true")}"
            : $"an empty column has no value in SharePoint; ask of {written} itself, and add || {written} == null if an empty one is to be found too";
    }

    /// <summary>The collection behind <c>collection.Count</c>, <c>array.Length</c> or <c>collection.Count()</c>; <c>null</c> for any other expression.</summary>
    private static Expression? CountedIn(Expression value) =>
        value switch
        {
            MemberExpression { Member.Name: nameof(ICollection<int>.Count) } count => count.Expression,
            UnaryExpression { NodeType: ExpressionType.ArrayLength } length => length.Operand,
            MethodCallExpression { Method.Name: nameof(Enumerable.Count), Arguments: [var source] } => source,
            _ => null,
        };

    /// <summary>Whether a value is a part of a date in a column, such as its year, or is reckoned from one, such as three days later.</summary>
    private bool IsReckonedFromDate(Expression value)
    {
        IEnumerable<Expression?> from = WithoutConversions(value) switch
        {
            MemberExpression member => [member.Expression],
            MethodCallExpression { Object: null } call => [.. call.Arguments],
            MethodCallExpression call => [call.Object],
            BinaryExpression { NodeType: ExpressionType.Add or ExpressionType.Subtract } sum => [ItemSideOf(sum.Left, sum.Right)],
            _ => [],
        };
        return from.OfType<Expression>().Any(date => (IsDate(date.Type) && ColumnOf(date) is not null) || IsReckonedFromDate(date));
    }

    /// <summary>
    /// Whether a value is what a query of its own finds, as <c>context.Customers.Any(c => c.Id == o.CustomerId)</c> is: one that starts from no collection of the item.
    /// </summary>
    private bool IsOfAQuery(Expression value)
    {
        for (var from = value; from is not null;)
        {
            if (typeof(IQueryable).IsAssignableFrom(from.Type) && !ReadsItem(from))
            {
                return true;
            }

            from = WithoutConversions(from) switch
            {
                MemberExpression member => member.Expression,
                MethodCallExpression call => call.Object ?? call.Arguments.FirstOrDefault(),
                _ => null,
            };
        }

        return false;
    }

    private static bool IsDate(Type type)
    {
        type = PropertyTypes.WithoutNull(type);
        return type == typeof(DateTime) || type == typeof(DateTimeOffset) || type == typeof(DateOnly);
    }

    /// <summary>How the filter reads the id behind a navigation of its Entity.</summary>
    private string IdBehind(Relationship navigation) => SeveralRelationships.IdBehind(navigation, _parameter.Name ?? "i");

    /// <summary>
    /// An expression as C# has it, so that it can be copied: with <c>!</c> after what may be <c>null</c>, and a variable by its name. What this does not know it writes
    /// as .NET does.
    /// </summary>
    private string Written(Expression expression)
    {
        expression = WithoutConversions(expression);
        return expression switch
        {
            MemberExpression { Expression: null or ConstantExpression } variable => variable.Member.Name,
            MemberExpression { Expression: { } of } member => $"{Written(of)}{Dot(of, member.Member.Name)}{member.Member.Name}",
            MethodCallExpression { Object: null, Method.Name: nameof(string.IsNullOrEmpty), Arguments: [var text] } => $"string.IsNullOrEmpty({Written(text)})",
            MethodCallExpression { Object: { } of } call =>
                $"{Written(of)}{Dot(of, call.Method.Name)}{call.Method.Name}({string.Join(", ", call.Arguments.Where(a => a.Type != typeof(StringComparison)).Select(Written))})",
            ConstantExpression { Value: bool condition } => condition ? "true" : "false",
            ConstantExpression { Value: char character } => $"'{character}'",
            ConstantExpression { Value: Enum member } when Enum.IsDefined(member.GetType(), member) => $"{member.GetType().Name}.{member}",
            _ => ExpressionText.Of(expression),
        };

        string Dot(Expression of, string member) =>
            WithoutConversions(of) != _parameter && ReadsItem(of) && (!of.Type.IsValueType || member == nameof(Nullable<int>.Value)) ? "!." : ".";
    }

    /// <summary>What the compiler makes an <c>object</c> of, as <c>Equals(object, object)</c> takes it; any other expression as it is.</summary>
    private static Expression WithoutBoxing(Expression expression) =>
        expression is UnaryExpression { NodeType: ExpressionType.Convert } boxed && boxed.Type == typeof(object) ? boxed.Operand : expression;

    private static Expression WithoutConversions(Expression expression)
    {
        while (expression is UnaryExpression { NodeType: ExpressionType.Convert or ExpressionType.ConvertChecked } convert)
        {
            expression = convert.Operand;
        }

        return expression;
    }
}
