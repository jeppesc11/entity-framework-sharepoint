using System.Collections;
using System.Collections.Immutable;
using System.Diagnostics.CodeAnalysis;
using System.Linq.Expressions;
using System.Reflection;
using System.Runtime.CompilerServices;
using System.Runtime.ExceptionServices;
using SharePoint.Lists.Gateway;
using SharePoint.Lists.Modeling;
using SharePoint.Lists.Planning;

namespace SharePoint.Lists.Querying;

/// <summary>
/// Turns a <c>Where</c> predicate on an Entity's own columns, its lookup ids, and the columns of the Entities its
/// Relationships reference into a <see cref="Filter"/>. Anything CAML cannot express
/// throws: a predicate is never evaluated in memory (ADR 0002).
/// </summary>
internal sealed partial class PredicateTranslator
{
    private readonly EntityModel _entity;
    private readonly LambdaExpression _predicate;
    private readonly ParameterExpression _parameter;

    /// <summary>
    /// The parameters of the conditions around the one that is translated which stand for a value known before the query runs, as <c>w</c> does in
    /// <c>words.Any(w => ...)</c>, each with its value. The condition itself keeps them, since the errors show it, and a word that somebody searches for may be personal.
    /// </summary>
    private readonly ImmutableDictionary<ParameterExpression, ConstantExpression> _values;

    private PredicateTranslator(EntityModel entity, LambdaExpression predicate, ImmutableDictionary<ParameterExpression, ConstantExpression> values)
    {
        _entity = entity;
        _predicate = predicate;
        _parameter = predicate.Parameters[0];
        _values = values;
    }

    /// <summary>The filter that a predicate means; <c>null</c> for one that every item meets.</summary>
    public static Filter? Translate(EntityModel entity, LambdaExpression predicate) =>
        Translate(entity, predicate, ImmutableDictionary<ParameterExpression, ConstantExpression>.Empty);

    private static Filter? Translate(EntityModel entity, LambdaExpression predicate, ImmutableDictionary<ParameterExpression, ConstantExpression> values)
    {
        var translator = new PredicateTranslator(entity, predicate, values);
        try
        {
            new MultiLookupFinder(translator).Visit(predicate.Body);
            var filter = translator.Translate(predicate.Body, negate: false);
            UnsendableText.ThrowIfIn(entity, filter);
            NotFiniteNumbers.ThrowIfIn(entity, filter);
            return filter == Filter.Everything ? null : filter;
        }
        catch (Exception failure)
            when (failure is InsufficientExecutionStackException or NotSupportedException && PartsIn(predicate.Body) is > ConditionLimit.Most and var parts)
        {
            // Also in place of what is wrong with one part: that message quotes the filter, which is as long, and with the part mended there are still too many.
            throw ConditionLimit.Passed(entity, parts);
        }
    }

    /// <summary>
    /// The error for a filter that reads a collection navigation over a multi-value lookup in a way SharePoint cannot be asked: otherwise than
    /// <see cref="HoldsAny"/> and <see cref="LeadsToOne"/> do, or of an Entity that the filtered one references.
    /// </summary>
    /// <param name="multiLookup">The multi-value lookup.</param>
    /// <param name="before">The navigations that the filter follows to the Entity it is of; none if that is the filtered one.</param>
    private NotSupportedException ThroughMultiLookup(MultiLookupRelationship multiLookup, IReadOnlyList<Relationship> before)
    {
        var (navigation, referencing) = (multiLookup.Navigation.Name, multiLookup.Referencing.Name);
        return new($"The filter '{ExpressionText.Of(_predicate)}' on Entity '{_entity.Name}' reads '{multiLookup}', which follows multi-value lookup " +
            $"column '{multiLookup.LookupColumn}'. " +
            (before.Count == 0
                ? $"SharePoint can only be asked whether it references any item, with {navigation}.Any(), or one that meets a condition, as in " +
                  $"{navigation}.Any(i => i.{multiLookup.Referenced.IdProperty.Name} == id). "
                : $"SharePoint can only be asked for the items that the lookups of '{_entity.Name}' itself reference. " +
                  (before.Count > 1
                      ? $"Instead, {SeveralRelationships.Instead(before[0])}. "
                      : (multiLookup.IdProperty is { } ids ? $"Filter on the ids it holds, as in {before[0].Navigation.Name}.{ids.Name}.Contains(id), or query " : "Query ") +
                        $"{referencing} first, and filter on the ids found. ")) +
            "Filters are never evaluated in memory.");
    }

    /// <summary>Finds any member chain from the parameter that passes through a multi-value lookup's navigation where no filter can use it.</summary>
    private sealed class MultiLookupFinder(PredicateTranslator translator) : Finder
    {
        protected override Expression VisitMember(MemberExpression node)
        {
            var navigations = translator.NavigationsIn(node).ToList();
            return navigations.OfType<MultiLookupRelationship>().FirstOrDefault() is { } multiLookup
                ? throw translator.ThroughMultiLookup(multiLookup, navigations[..navigations.IndexOf(multiLookup)])
                : base.VisitMember(node);
        }

        /// <summary>The one way to use it: <see cref="HoldsAny"/> and <see cref="LeadsToOne"/> translate these.</summary>
        protected override Expression VisitMethodCall(MethodCallExpression node) =>
            AnyIn(node) is { } any && translator.NavigationOf(any.Source) is MultiLookupRelationship ? node : base.VisitMethodCall(node);
    }

    /// <summary>
    /// Translates a boolean expression, or its negation when <paramref name="negate"/> is set: CAML has no <c>Not</c>,
    /// so negation is pushed down to the leaves (De Morgan, inverted comparisons, IsNull/IsNotNull).
    /// </summary>
    /// <exception cref="InsufficientExecutionStackException">It is nested deeper than the stack is. To go on would end the process.</exception>
    private Filter Translate(Expression expression, bool negate)
    {
        RuntimeHelpers.EnsureSufficientExecutionStack();
        return expression switch
        {
            UnaryExpression { NodeType: ExpressionType.Not } not when not.Type == typeof(bool) => Translate(not.Operand, !negate),
            BinaryExpression logical when JoinOf(logical) is not null => Logical(logical, negate),
            _ when Known(expression, negate) is { } known => known,
            BinaryExpression binary when Comparisons.ContainsKey(binary.NodeType) => Comparison(binary, negate),
            MemberExpression { Member.Name: nameof(Nullable<int>.HasValue) } hasValue
                when hasValue.Expression is { } nullable && Nullable.GetUnderlyingType(nullable.Type) is not null
                && ColumnOf(nullable) is { } column =>
                new NullFilter(column, IsNull: negate),
            _ when ColumnOf(expression) is { Kind: ValueKind.Boolean } column => Compare(ComparisonOperator.Eq, column, !negate, expression, negated: false),
            MethodCallExpression call => Method(call, negate),
            _ => throw NoEquivalent(expression, negate),
        };
    }

    /// <summary>A method call, by the first of these that recognises it.</summary>
    private Filter Method(MethodCallExpression call, bool negate) =>
        TextMatch(call, negate)
        ?? NoText(call, negate)
        ?? Contains(call, negate)
        ?? HoldsAny(call, negate)
        ?? LeadsToOne(call, negate)
        ?? HoldsOneOf(call, negate)
        ?? OfEachValue(call, negate)
        ?? throw NoEquivalent(call, negate);

    /// <summary><c>t.Title.Contains("a")</c> or <c>t.Title.StartsWith("a")</c>, or either with a <c>char</c>; <c>null</c> for any other call.</summary>
    private Filter? TextMatch(MethodCallExpression call, bool negate)
    {
        if (call.Method.DeclaringType != typeof(string)
            || call.Method.Name is not (nameof(string.Contains) or nameof(string.StartsWith))
            || call is not { Object: { } target, Arguments: [var argument, ..] arguments }
            || (argument.Type != typeof(string) && argument.Type != typeof(char))
            || ColumnOf(target) is not { } column)
        {
            return null;
        }

        if (negate)
        {
            throw Untranslatable(call, CannotNegateText);
        }

        if (arguments.Count > 1)
        {
            throw Untranslatable(call, $"{IgnoresCase}write {Written(target)}!.{call.Method.Name}({Written(argument)})");
        }

        if (!TryEvaluate(argument, out var sought))
        {
            throw Untranslatable(call, $"the text to look for must be a value known before the query runs; {InMemory}");
        }

        if (sought?.ToString() is not { } text)
        {
            if (IsOfAList(argument))
            {
                throw Untranslatable(call, "one of the texts to look for is null; leave it out of the list");
            }

            throw Untranslatable(call,
                $"the text to look for is null; leave the condition out, as in text == null || {Written(target)}!.{call.Method.Name}(text)");
        }

        if (column.ColumnName == EntityModel.ContentTypeColumnName && call.Method.Name == nameof(string.Contains))
        {
            throw Untranslatable(call, "SharePoint refuses Contains on a content type; use StartsWith, or == with the id it has on the List");
        }

        // In C#, and in Entity Framework, every text has the empty one in it. SharePoint finds it in none (verified on a tenant).
        if (text.Length == 0)
        {
            return new NullFilter(column, IsNull: false);
        }

        return new ComparisonFilter(call.Method.Name == nameof(string.StartsWith) ? ComparisonOperator.BeginsWith : ComparisonOperator.Contains, column, text);
    }

    /// <summary>
    /// <c>string.IsNullOrEmpty(t.Title)</c>, which is <c>t.Title == null || t.Title == ""</c>. No item is read with the latter (<see cref="PossibleValues"/>).
    /// <c>null</c> for any other call.
    /// </summary>
    private Filter? NoText(MethodCallExpression call, bool negate)
    {
        if (call.Method.DeclaringType != typeof(string)
            || call is not { Method.Name: nameof(string.IsNullOrEmpty), Arguments: [var text] }
            || ColumnOf(text) is null)
        {
            return null;
        }

        var isNull = Expression.Equal(text, Expression.Constant(null, typeof(string)));
        return Translate(Expression.OrElse(isNull, Expression.Equal(text, Expression.Constant(""))), negate);
    }

    /// <summary>
    /// <c>source.Contains(item)</c>, by the first of these that recognises it. The call is read once for both, since that may evaluate a comparer.
    /// <c>null</c> for any other call.
    /// </summary>
    private Filter? Contains(MethodCallExpression call, bool negate) =>
        ContainsIn(call) is { } contains ? HoldsOne(call, contains, negate) ?? OneOf(call, contains, negate) : null;

    /// <summary><c>t.TagIds.Contains(id)</c>: whether a column holding several values holds one. <c>null</c> for any other call.</summary>
    private Filter? HoldsOne(MethodCallExpression call, (Expression Source, Expression Item) contains, bool negate)
    {
        if (SeveralIn(contains.Source) is not { } column)
        {
            return null;
        }

        return TryEvaluate(contains.Item, out var one) && one is not null
            ? Holds(column, [one], call, negate)
            : throw Untranslatable(call, "the value to look for must be known before the query runs, not null");
    }

    /// <summary><c>t.TagIds.Any()</c> or <c>t.Tags.Any()</c>: whether a column holding several values holds any. <c>null</c> for any other call.</summary>
    private NullFilter? HoldsAny(MethodCallExpression call, bool negate)
    {
        if (AnyIn(call) is not { Condition: null } any)
        {
            return null;
        }

        var column = NavigationOf(any.Source) is MultiLookupRelationship lookup ? FilterColumn.LookupIdsOf(lookup) : ColumnOf(any.Source);
        return column is { HoldsSeveral: true } ? new NullFilter(column, IsNull: negate) : null;
    }

    /// <summary>
    /// <c>t.Tags.Any(tag => tag.Title == "a")</c>: whether a multi-value lookup references an item that meets a condition. One on the item's id
    /// alone is asked of the ids that the lookup holds. <c>null</c> for any other call.
    /// </summary>
    private Filter? LeadsToOne(MethodCallExpression call, bool negate)
    {
        if (AnyIn(call) is not { Condition: { } condition } any || NavigationOf(any.Source) is not MultiLookupRelationship lookup)
        {
            return null;
        }

        var ids = FilterColumn.LookupIdsOf(lookup);
        if (Translate(lookup.Referenced, condition, _values) is not { } onItem)
        {
            return new NullFilter(ids, IsNull: negate);
        }

        if (IdsIn(onItem) is { } known)
        {
            return Holds(ids, known, call, negate);
        }

        ConditionLimit.ThrowIfPassed(lookup.Referenced, onItem);
        if (negate)
        {
            throw Untranslatable(call,
                "SharePoint cannot be asked for the items that lead to none; find the ids of those that meet the condition first, and use " +
                $"!{lookup.Navigation.Name}.Any(i => ids.Contains(i.{lookup.Referenced.IdProperty.Name}))");
        }

        return onItem.Columns.Any(column => column.Via is not null)
            ? throw TooFar(call, lookup)
            : new AnyItemFilter(lookup, onItem.MapColumns(column => column with { Via = lookup }));
    }

    /// <summary>The ids that a condition on an item asks it to have one of; <c>null</c> if it asks for anything else.</summary>
    private static IReadOnlyList<object>? IdsIn(Filter condition) =>
        InAny(condition.Alternatives, part => part switch
        {
            ComparisonFilter { Operator: ComparisonOperator.Eq } one when one.Column == FilterColumn.Id => [one.Value],
            InFilter some when some.Column == FilterColumn.Id => some.Values,
            _ => part == Filter.Nothing ? [] : null,
        });

    /// <summary>The different values that some parts have between them; <c>null</c> if one of the parts has none to give.</summary>
    private static List<object>? InAny<T>(IEnumerable<T> parts, Func<T, IReadOnlyList<object>?> valuesOf)
    {
        var all = new List<object>();
        foreach (var part in parts)
        {
            if (valuesOf(part) is not { } values)
            {
                return null;
            }

            all.AddRange(values);
        }

        return [.. all.Distinct()];
    }

    /// <summary>
    /// <c>t.TagIds.Any(id => ids.Contains(id))</c> or <c>ids.Any(id => t.TagIds.Contains(id))</c>: whether a column holding several values
    /// holds one of some known before the query runs. <c>null</c> for any other call.
    /// </summary>
    private Filter? HoldsOneOf(MethodCallExpression call, bool negate)
    {
        if (AnyIn(call) is not { Condition: { Parameters: [var one] } condition } any)
        {
            return null;
        }

        if (SeveralIn(any.Source) is { } column)
        {
            return ValuesFor(one, condition.Body, isAllFoundByNone: negate) is { } values
                ? Holds(column, values, call, negate)
                : throw Untranslatable(call,
                    $"column '{column.ColumnName}' holds several values, and SharePoint can only be asked whether it holds one of some, " +
                    $"as in Any({one.Name} => values.Contains({one.Name}))");
        }

        return condition.Body is MethodCallExpression held
            && ContainsIn(held) is { } contains
            && StripConversions(contains.Item) == one
            && SeveralIn(contains.Source) is { } asked
            && KnownValues(any.Source, isAllFoundByNone: negate) is { } known
                ? Holds(asked, known, call, negate)
                : null;
    }

    /// <summary>
    /// The column behind an expression that holds several values, each of which can be asked for: not terms, nor what lookups show, of which SharePoint is only asked whether
    /// there are any. <c>null</c> for any other expression.
    /// </summary>
    private FilterColumn? SeveralIn(Expression expression) =>
        ColumnOf(expression) is { HoldsSeveral: true, Kind: not ValueKind.Presence } column ? column : null;

    /// <summary>The values that a condition asks one value of a column to be one of; <c>null</c> if it asks for anything else.</summary>
    private IReadOnlyList<object>? ValuesFor(ParameterExpression one, Expression condition, bool isAllFoundByNone) =>
        condition switch
        {
            BinaryExpression chain when JoinOf(chain) == ExpressionType.OrElse => InAny(PartsOf(chain), part => ValuesFor(one, part, isAllFoundByNone)),
            BinaryExpression { NodeType: ExpressionType.Equal } equal when ByRulesOfAType(equal) is { } refused && refused.Compared == one =>
                throw Untranslatable(equal, refused.Reason),
            BinaryExpression { NodeType: ExpressionType.Equal } equal when StripConversions(equal.Left) == one => KnownValue(equal.Right),
            BinaryExpression { NodeType: ExpressionType.Equal } equal when StripConversions(equal.Right) == one => KnownValue(equal.Left),
            MethodCallExpression call when ContainsIn(call) is { } contains && StripConversions(contains.Item) == one => KnownValues(contains.Source, isAllFoundByNone),
            _ => null,
        };

    /// <summary>A value known before the query runs, or none for <c>null</c>, which no column holds; <c>null</c> for any other expression.</summary>
    private IReadOnlyList<object>? KnownValue(Expression expression)
    {
        if (!TryEvaluate(expression, out var value))
        {
            return null;
        }

        return value is null ? [] : [value];
    }

    /// <summary>The different values, but for <c>null</c>, of a collection known before the query runs; <c>null</c> for any other expression.</summary>
    private IReadOnlyList<object>? KnownValues(Expression expression, bool isAllFoundByNone) =>
        KnownCollection(expression, isAllFoundByNone) is { } values ? [.. values.OfType<object>().Distinct()] : null;

    /// <summary>A collection known before the query runs; <c>null</c> for any other expression.</summary>
    /// <param name="expression">The expression.</param>
    /// <param name="isAllFoundByNone">Whether an empty collection finds every item, as it does with <c>All</c>, or after a <c>!</c>, or none.</param>
    /// <exception cref="NotSupportedException">It is <c>null</c> itself. What is meant by that, only the application knows.</exception>
    private IEnumerable? KnownCollection(Expression expression, bool isAllFoundByNone)
    {
        if (!TryEvaluate(expression, out var collection))
        {
            return null;
        }

        var list = Written(expression);
        return collection is null
            ? throw Untranslatable(expression,
                $"the list {list} is null; " +
                (isAllFoundByNone ? "give an empty list to find every item" : $"write {list} == null || ... where that is to find every item, or give an empty list to find none"))
            : collection as IEnumerable;
    }

    /// <summary>The condition that a column holding several values holds one of those given or, negated, none of them.</summary>
    private Filter Holds(FilterColumn column, IReadOnlyList<object> values, Expression expression, bool negate)
    {
        foreach (var value in values)
        {
            ThrowIfNoText(column, value, expression);
            ThrowIfRounded(column, value, expression);
        }

        values = PossibleValues.Among(column, values);
        if (values.Count == 0)
        {
            return negate ? Filter.Everything : Filter.Nothing;
        }

        return negate
            ? Filter.AllOf([.. values.Select(value => new ComparisonFilter(ComparisonOperator.Neq, column, value))])
            : new InFilter(column, values);
    }

    /// <summary>
    /// The collection of <c>source.Any()</c>, and the condition of <c>source.Any(item => ...)</c>. <c>null</c> for any other call, also for one
    /// whose condition is a delegate, which does not tell what it asks.
    /// </summary>
    private static (Expression Source, LambdaExpression? Condition)? AnyIn(MethodCallExpression call)
    {
        if (call.Method.DeclaringType != typeof(Enumerable) || call.Method.Name != nameof(Enumerable.Any))
        {
            return null;
        }

        return call.Arguments switch
        {
            [var source] => (source, null),
            [var source, LambdaExpression condition] => (source, condition),
            _ => null,
        };
    }

    /// <summary><c>ids.Contains(t.Id)</c>: whether a column holds one of the values known before the query runs. <c>null</c> for any other call.</summary>
    private Filter? OneOf(MethodCallExpression call, (Expression Source, Expression Item) contains, bool negate)
    {
        if (KnownCollection(contains.Source, isAllFoundByNone: negate) is not { } values)
        {
            return null;
        }

        if (NavigationOf(contains.Item) is not null || ColumnOf(contains.Item) is not { } column)
        {
            throw Untranslatable(call, InsteadOfItem(contains.Item) ?? $"CAML can only look for a column of the Entity, or of an Entity it references, in a list; {InMemory}");
        }

        return negate
            ? NoneOf(column, values.Cast<object?>(), call)
            : In(column, values.Cast<object?>().ToList(), call);
    }

    /// <summary>
    /// The condition that a column holds none of some values, as CAML cannot negate an <c>In</c>: what a <c>Where</c> with <c>!=</c> for each comes to.
    /// </summary>
    private Filter NoneOf(FilterColumn column, IEnumerable<object?> values, Expression expression) =>
        values.Select(value => Compare(ComparisonOperator.Neq, column, value, expression, negated: true)).Distinct().Aggregate(Filter.Everything, Filter.Both);

    /// <summary>
    /// The collection and the item of <c>source.Contains(item)</c>, whichever method the compiler bound it to: an instance
    /// <c>Contains</c>, <c>Enumerable.Contains</c>, or <c>MemoryExtensions.Contains</c>, which C# 14 binds for arrays. <c>null</c>
    /// for any other call.
    /// </summary>
    private (Expression Source, Expression Item)? ContainsIn(MethodCallExpression call)
    {
        if (call.Method.Name != nameof(Enumerable.Contains))
        {
            return null;
        }

        if (call is { Object: { } instance, Arguments: [var instanceItem] } && TakesAnItem(call.Method, instance.Type))
        {
            return (instance, instanceItem);
        }

        if (call.Method.DeclaringType == typeof(Enumerable) && call.Arguments is [var enumerable, var enumerableItem])
        {
            return (enumerable, enumerableItem);
        }

        if (call.Method.DeclaringType == typeof(MemoryExtensions)
            && call.Arguments is [var span, var spanItem, ..] rest
            && (rest.Count == 2 || (TryEvaluate(rest[2], out var comparer) && comparer is null)))
        {
            return (UnwrapSpan(span), spanItem);
        }

        return null;
    }

    /// <summary>
    /// Whether the <c>Contains</c> of a collection takes one of its items. That of an <c>ILookup</c>, a <c>KeyedCollection</c> or
    /// an <c>IDictionary</c> takes a key, and to send their items for the keys would find nothing, without an error.
    /// </summary>
    private static bool TakesAnItem(MethodInfo contains, Type collection)
    {
        if (collection == typeof(string) || typeof(IDictionary).IsAssignableFrom(collection))
        {
            return false;
        }

        // A collection whose type does not say what its items are, such as an ArrayList, takes one all the same.
        var items = collection.GetInterfaces().Append(collection)
            .Where(type => type.IsGenericType && type.GetGenericTypeDefinition() == typeof(IEnumerable<>))
            .Select(type => type.GetGenericArguments()[0])
            .ToList();
        return items.Count == 0 || items.Contains(contains.GetParameters()[0].ParameterType);
    }

    /// <summary>The array behind an implicit conversion to a span; a span itself cannot be evaluated.</summary>
    private static Expression UnwrapSpan(Expression span) =>
        span switch
        {
            MethodCallExpression { Method.Name: "op_Implicit", Arguments: [var array] } => array,
            UnaryExpression { NodeType: ExpressionType.Convert, Method.Name: "op_Implicit" } convert => convert.Operand,
            _ => span,
        };

    private Filter In(FilterColumn column, IReadOnlyList<object?> values, Expression expression)
    {
        if ((column.HoldsSeveral || column.Kind == ValueKind.Presence) && values.Any(v => v is not null))
        {
            throw Untranslatable(expression, $"column '{column.ColumnName}' {(column.HoldsSeveral ? "holds several values" : "can only be compared with null")}");
        }

        var present = PossibleValues.Among(column, values.Where(v => v is not null).SelectMany(v => ChoicesOrValue(column, v!, expression))).Distinct().ToList();
        var hasNull = values.Contains(null);

        if (present.Count == 0)
        {
            return hasNull ? new NullFilter(column, IsNull: true) : Filter.Nothing;
        }

        var @in = new InFilter(column, present);
        if (hasNull)
        {
            return new OrFilter(new NullFilter(column, IsNull: true), @in);
        }

        return present.Contains(false) ? OrEmpty(@in, column) : @in;
    }

    /// <summary>
    /// A chain of <c>&amp;&amp;</c> or <c>||</c>, read from left to right as C# reads it. What comes after a part that decides is never evaluated, since
    /// <c>form.City</c> means nothing where <c>form</c> is <c>null</c>. Nor is any part evaluated twice: it may give another answer the second time.
    /// One of <c>&amp;</c> or <c>|</c> is read in the same way, though C# throws where a part fails after one that decides: what it asks for is as plain.
    /// </summary>
    private Filter Logical(BinaryExpression chain, bool negate)
    {
        // De Morgan: !(a && b) is !a || !b, and !(a || b) is !a && !b.
        var isAnd = (JoinOf(chain) == ExpressionType.AndAlso) != negate;
        var (decides, joined) = isAnd ? (Filter.Nothing, Filter.Everything) : (Filter.Everything, Filter.Nothing);
        ExceptionDispatchInfo? failed = null;
        foreach (var part in PartsOf(chain))
        {
            // Where a part fails, C# throws. Here a guard to the right of it may still decide: what o.Title.Contains(text) || text == null asks for is plain.
            if (failed is not null && ReadsItem(part))
            {
                continue;
            }

            try
            {
                var filter = Translate(part, negate);
                if (filter == decides)
                {
                    return decides;
                }

                joined = isAnd ? Filter.Both(joined, filter) : Filter.Either(joined, filter);
            }
            catch (Exception failure)
            {
                // Whatever failed, the query cannot run unless a guard decides. The first is what C# throws.
                failed ??= ExceptionDispatchInfo.Capture(failure);
            }
        }

        failed?.Throw();
        return joined;
    }

    /// <summary>
    /// What two conditions are joined by: <see cref="ExpressionType.AndAlso"/>, also for <c>a &amp; b</c>, or <see cref="ExpressionType.OrElse"/>, also for <c>a | b</c>.
    /// <c>null</c> for any other expression, such as an <c>&amp;</c> of two numbers, or one that a type of the application's defines.
    /// </summary>
    private static ExpressionType? JoinOf(BinaryExpression expression) =>
        expression switch
        {
            { NodeType: ExpressionType.AndAlso or ExpressionType.OrElse } => expression.NodeType,
            { NodeType: ExpressionType.And, Method: null } when expression.Type == typeof(bool) => ExpressionType.AndAlso,
            { NodeType: ExpressionType.Or, Method: null } when expression.Type == typeof(bool) => ExpressionType.OrElse,
            _ => null,
        };

    /// <summary>
    /// The parts of a chain, from left to right: <c>a</c>, <c>b</c> and <c>c</c> of <c>a || b || c</c>, which C# takes for <c>(a || b) || c</c>, and of <c>a || (b || c)</c>.
    /// </summary>
    private static IEnumerable<Expression> PartsOf(BinaryExpression chain)
    {
        var join = JoinOf(chain);
        var rest = new Stack<Expression>([chain]);
        while (rest.TryPop(out var part))
        {
            if (part is BinaryExpression joined && (join is null ? joined.NodeType == chain.NodeType : JoinOf(joined) == join))
            {
                rest.Push(joined.Right);
                rest.Push(joined.Left);
            }
            else
            {
                yield return part;
            }
        }
    }

    /// <summary>How many parts an expression has that <c>&amp;&amp;</c>, <c>||</c>, <c>&amp;</c> and <c>|</c> join, however deep they are nested, also inside an <c>Any</c>.</summary>
    private static int PartsIn(Expression expression)
    {
        var parts = 0;
        var rest = new Stack<Expression>([expression]);
        while (rest.TryPop(out var part))
        {
            switch (part)
            {
                case BinaryExpression joined when JoinOf(joined) is not null:
                    rest.Push(joined.Right);
                    rest.Push(joined.Left);
                    break;
                case UnaryExpression { NodeType: ExpressionType.Not } not:
                    rest.Push(not.Operand);
                    break;
                case MethodCallExpression { Arguments: [_, LambdaExpression condition] }:
                    rest.Push(condition.Body);
                    break;
                default:
                    parts++;
                    break;
            }
        }

        return parts;
    }

    /// <summary>
    /// A condition that does not depend on the item, such as <c>city == null</c> in <c>city == null || o.City == city</c>: every item meets it, or none
    /// does. <c>null</c> for any other.
    /// </summary>
    private Filter? Known(Expression condition, bool negate)
    {
        if (!TryEvaluate(condition, out var met))
        {
            return null;
        }

        return (bool)met! != negate ? Filter.Everything : Filter.Nothing;
    }

    private static readonly Dictionary<ExpressionType, ComparisonOperator> Comparisons = new()
    {
        [ExpressionType.Equal] = ComparisonOperator.Eq,
        [ExpressionType.NotEqual] = ComparisonOperator.Neq,
        [ExpressionType.LessThan] = ComparisonOperator.Lt,
        [ExpressionType.LessThanOrEqual] = ComparisonOperator.Leq,
        [ExpressionType.GreaterThan] = ComparisonOperator.Gt,
        [ExpressionType.GreaterThanOrEqual] = ComparisonOperator.Geq,
    };

    private Filter Comparison(BinaryExpression binary, bool negate)
    {
        var op = Comparisons[binary.NodeType];
        if (negate)
        {
            op = Invert(op);
        }

        if ((NavigationOf(binary.Left) ?? NavigationOf(binary.Right)) is { } navigation)
        {
            return NavigationComparison(binary, op, navigation);
        }

        if (ByRulesOfAType(binary) is { } refused && ColumnOf(refused.Compared) is not null)
        {
            throw Untranslatable(binary, refused.Reason);
        }

        if (ColumnOf(binary.Left) is { } left && TryEvaluate(binary.Right, out var value))
        {
            return Compare(op, left, value, binary, negate);
        }

        if (ColumnOf(binary.Right) is { } right && TryEvaluate(binary.Left, out value))
        {
            return Compare(Flip(op), right, value, binary, negate);
        }

        throw NoColumn(binary, negate);
    }

    /// <summary>
    /// What is compared with a value by the rules of another type than that of the column, and why that is refused. The type has an operator for it, as
    /// <c>StringValues</c> has an <c>==</c> with a <c>string</c>, or C# converts what is compared to the type. Either may do anything, such as take a value
    /// for <c>null</c>. <c>null</c> for any other comparison.
    /// </summary>
    private (Expression Compared, string Reason)? ByRulesOfAType(BinaryExpression comparison)
    {
        var (compared, value) = ReadsItem(comparison.Left) ? (comparison.Left, comparison.Right) : (comparison.Right, comparison.Left);
        if (ReadsItem(value))
        {
            return null;
        }

        var type = OperatorBetweenTwoTypes(comparison)?.DeclaringType;
        while (compared is UnaryExpression { NodeType: ExpressionType.Convert or ExpressionType.ConvertChecked } convert)
        {
            // Some of C#'s own conversions are methods too, such as that of an int to a decimal.
            if (convert.Method?.Name == "op_Implicit" && !IsLossless(convert.Operand.Type, convert.Type))
            {
                type ??= PropertyTypes.WithoutNull(convert.Type);
            }

            compared = convert.Operand;
        }

        return type is null
            ? null
            : (compared,
                $"C# compares these by the rules of type {PropertyTypes.NameOf(type)} itself, which SharePoint cannot follow; compare with a value of the column's own " +
                $"type, for example by putting it in a variable of type {PropertyTypes.NameOf(PropertyTypes.WithoutNull(compared.Type))}? first");
    }

    /// <summary>
    /// The operator of a comparison between two different types; <c>null</c> for any other. C# has none of its own: it converts one side to the type of the
    /// other first.
    /// </summary>
    private static MethodInfo? OperatorBetweenTwoTypes(BinaryExpression comparison) =>
        comparison.Method is { } method && method.GetParameters() is [var left, var right] && left.ParameterType != right.ParameterType ? method : null;

    /// <summary>The Relationship behind a navigation of the Entity being filtered, such as <c>r.Customer</c>; <c>null</c> for any other expression.</summary>
    private Relationship? NavigationOf(Expression expression) =>
        MemberPath.From(MemberPath.WithoutCasts(expression), _parameter) is [PropertyInfo navigation]
            ? _entity.FindRelationship(navigation.Name)
            : null;

    /// <summary>
    /// <c>r.Customer == null</c>: whether the lookup leads to an item, as an <c>Include</c> of it would. Nothing else compares with a
    /// navigation.
    /// </summary>
    private Filter NavigationComparison(BinaryExpression binary, ComparisonOperator op, Relationship navigation)
    {
        var other = NavigationOf(binary.Left) is null ? binary.Left : binary.Right;
        if (op is not (ComparisonOperator.Eq or ComparisonOperator.Neq)
            || OperatorBetweenTwoTypes(binary) is not null
            || !TryEvaluate(other, out var value)
            || value is not null)
        {
            throw Untranslatable(binary,
                $"a navigation can only be compared with null; compare its id instead, e.g. r.{navigation.Navigation.Name}.{navigation.Referenced.IdProperty.Name} == id");
        }

        return navigation is SingleLookupRelationship lookup
            ? new NullFilter(FilterColumn.ItemOf(lookup), IsNull: op == ComparisonOperator.Eq)
            : throw Untranslatable(binary,
                $"SharePoint cannot tell whether an item has the key that Logical Relationship '{navigation}' follows; a condition on one of its " +
                $"columns, e.g. r.{navigation.Navigation.Name}!.Title == \"...\", finds only items that lead to one");
    }

    private Filter Compare(ComparisonOperator op, FilterColumn column, object? value, Expression expression, bool negated)
    {
        if (value is null)
        {
            return op switch
            {
                ComparisonOperator.Eq => new NullFilter(column, IsNull: true),
                ComparisonOperator.Neq => new NullFilter(column, IsNull: false),
                _ => throw WithoutLimit((BinaryExpression)expression, negated),
            };
        }

        if (column.Kind == ValueKind.Presence)
        {
            throw Untranslatable(expression, $"column '{column.ColumnName}' can only be compared with null, which tells whether it is empty");
        }

        if (column.HoldsSeveral)
        {
            throw Untranslatable(expression, $"column '{column.ColumnName}' holds several values; ask whether it holds one with Contains(value), or any with Any()");
        }

        if (column.Kind == ValueKind.Choice && op is not (ComparisonOperator.Eq or ComparisonOperator.Neq))
        {
            throw Untranslatable(expression,
                $"SharePoint compares the choices of column '{column.ColumnName}' as text, not in the order of enum {column.EnumType!.Name}'s members; " +
                "compare with == or !=, or use Contains on a local collection of the members you want");
        }

        var compared = ChoicesOrValue(column, value, expression);
        if (op is ComparisonOperator.Eq)
        {
            Filter equal = compared is [var one] ? PossibleValues.Compared(op, column, one) : new InFilter(column, compared);
            return value is false ? OrEmpty(equal, column) : equal;
        }

        var comparison = Filter.AllOf([.. compared.Select(one => PossibleValues.Compared(op, column, one))]);

        // In C# 'x != v' and a negated '<', '>' etc. are true for null, but few CAML comparisons match an empty column.
        var leavesOutEmpty = op is ComparisonOperator.Neq ? !column.NeqFindsEmpty : negated;
        return column.CanBeEmpty && leavesOutEmpty
            ? Filter.Either(comparison, new NullFilter(column, IsNull: true))
            : comparison;
    }

    /// <summary>
    /// The condition that a column holds <c>false</c>, or one of some values with <c>false</c> among them, which also finds the items where the column is empty
    /// if it is read as a <c>bool</c> (<see cref="FilterColumn.IsBool"/>). A related item has to be there: as in Entity Framework, <c>!o.Customer.Active</c>
    /// does not find the orders without a customer, though <c>!=</c> does.
    /// </summary>
    private static Filter OrEmpty(Filter isFalse, FilterColumn column)
    {
        if (!column.IsBool)
        {
            return isFalse;
        }

        var orEmpty = new OrFilter(isFalse, new NullFilter(column, IsNull: true));
        return column.Via is { } relationship
            ? new AndFilter(orEmpty, new NullFilter(FilterColumn.ItemOf(relationship), IsNull: false))
            : orEmpty;
    }

    /// <summary>
    /// The value a column is compared with: for a Choice column, each name of the enum member (<see cref="EnumChoices"/>), which the materializer maps
    /// the choice of that name to. The C# compiler compares enums as numbers, so the value may arrive as one, also of a wider
    /// type than the enum's; a number that is no member's matches no choice, so it throws rather than sending a number. A
    /// <see cref="DateTime"/> that does not say which instant it is throws too, as a save refuses it. Any other is given as the instant it names: .NET takes noon here
    /// and noon in UTC for the same, and would leave one of them out of a list.
    /// </summary>
    private IReadOnlyList<object> ChoicesOrValue(FilterColumn column, object value, Expression expression)
    {
        if (value is DateTime { Kind: DateTimeKind.Unspecified })
        {
            throw Untranslatable(expression,
                $"column '{column.ColumnName}' is compared with a date whose Kind is DateTimeKind.Unspecified, so it could be any of several instants and is " +
                "never guessed at; give it Kind Utc or Local, e.g. with DateTime.SpecifyKind, or map a date-only column to a DateOnly");
        }

        if (column.Kind != ValueKind.Choice)
        {
            ThrowIfNoText(column, value, expression);
            ThrowIfRounded(column, value, expression);
            return [Instants.Of(value) ?? value];
        }

        var enumType = column.EnumType!;
        return EnumChoices.NamesOf(enumType, value).ToList() is [_, ..] names
            ? names
            : throw Untranslatable(expression, $"column '{column.ColumnName}' is compared with a value that is not a member of enum {enumType.Name}, so it matches no choice");
    }

    /// <summary>
    /// Refuses an object of another type than <c>string</c> for a column that holds text: C# compares any two objects, and does not go by what the object prints itself as.
    /// </summary>
    private void ThrowIfNoText(FilterColumn column, object value, Expression expression)
    {
        if (column.Kind == ValueKind.Text && value is not string)
        {
            throw Untranslatable(expression,
                $"column '{column.ColumnName}' holds text, and is compared with an object of type {PropertyTypes.NameOf(value.GetType())}; compare it with a string");
        }
    }

    /// <summary>
    /// Refuses a large number that C# compares a column of whole numbers with as a <c>float</c>. It makes a <c>float</c> of the column's number for that, which rounds it:
    /// 16,777,217 equals <c>16_777_216f</c> there, and in SharePoint it does not. A <c>float</c> holds every whole number before that one, and no property holds one past a
    /// <c>ulong</c>'s, so a smaller number and a larger one find the same either way.
    /// </summary>
    private void ThrowIfRounded(FilterColumn column, object value, Expression expression)
    {
        var size = value switch
        {
            float number => Math.Abs(number),
            double number => Math.Abs(number),
            _ => 0,
        };
        if (size is >= 16_777_216 and <= ulong.MaxValue && MayRound(expression, _values.Keys))
        {
            throw Untranslatable(expression,
                $"C# makes a float of column '{column.ColumnName}' here, which rounds whole numbers past 16,777,216, so it finds other items than SharePoint; " +
                "compare with a double instead, as in o.Total > (double)limit");
        }
    }

    private static ComparisonOperator Invert(ComparisonOperator op) =>
        op switch
        {
            ComparisonOperator.Eq => ComparisonOperator.Neq,
            ComparisonOperator.Neq => ComparisonOperator.Eq,
            ComparisonOperator.Lt => ComparisonOperator.Geq,
            ComparisonOperator.Leq => ComparisonOperator.Gt,
            ComparisonOperator.Gt => ComparisonOperator.Leq,
            ComparisonOperator.Geq => ComparisonOperator.Lt,
            _ => throw new InvalidOperationException($"{op} has no inverse."),
        };

    private static ComparisonOperator Flip(ComparisonOperator op) =>
        op switch
        {
            ComparisonOperator.Lt => ComparisonOperator.Gt,
            ComparisonOperator.Leq => ComparisonOperator.Geq,
            ComparisonOperator.Gt => ComparisonOperator.Lt,
            ComparisonOperator.Geq => ComparisonOperator.Leq,
            _ => op,
        };

    /// <summary>
    /// The column behind a mapped property of the Entity being filtered, or of one it references, type conversions aside;
    /// <c>null</c> for any other expression.
    /// </summary>
    private FilterColumn? ColumnOf(Expression expression)
    {
        expression = WhatIsStored(expression);
        if (MemberPath.From(expression, _parameter) is not { } members)
        {
            return null;
        }

        var followed = NavigationsIn(expression).ToList();
        return members switch
        {
            [PropertyInfo property] => Column(property),

            // r.Customer.Title, or r.Customer.Country.Title: a column of the Entity that the last navigation references.
            [.., PropertyInfo related] when followed.Count == members.Count - 1 => RelatedColumn(followed, related) ?? throw TooFar(expression, followed[0]),

            // r.Customer.Country, whether it is there: that takes two Relationships too, though it reads no column by the second.
            [_, ..] when followed.Count == members.Count => throw TooFar(expression, followed[0]),
            _ => null,
        };
    }

    /// <summary>
    /// A column of the Entity that some navigations lead to, one after another. If there are several, <c>null</c> for any that no Server Join can filter on, as far
    /// as the types of the properties tell. The planner refuses the others, by the schema of the List.
    /// </summary>
    private FilterColumn? RelatedColumn(IReadOnlyList<Relationship> path, PropertyInfo property)
    {
        if (path.Count == 1)
        {
            return RelatedColumn(path[0], property);
        }

        return path.All(step => step is SingleLookupRelationship) && RelatedColumn(path[^1], property) is { Kind: ValueKind.Text, HoldsSeveral: false } column
            ? column with { Before = path.SkipLast(1).Cast<SingleLookupRelationship>().Aggregate((LookupPath?)null, (before, lookup) => new LookupPath(before, lookup)) }
            : null;
    }

    /// <summary>The error for a part that follows more than one Relationship, where the library does not.</summary>
    private NotSupportedException TooFar(Expression part, Relationship first) =>
        Untranslatable(part, $"{SeveralRelationships.Limit}; {SeveralRelationships.Instead(first)}");

    /// <summary>The navigations a member chain such as <c>r.Account.Region.Title</c> follows from the Entity being filtered, in order.</summary>
    private IEnumerable<Relationship> NavigationsIn(Expression expression)
    {
        var entity = _entity;
        foreach (var member in MemberPath.From(expression, _parameter) ?? [])
        {
            if (entity.FindRelationship(member.Name) is not { } relationship)
            {
                yield break;
            }

            yield return relationship;
            entity = relationship.Referenced;
        }
    }

    /// <summary>
    /// A column of the Entity a navigation of the filtered Entity references. Over a Lookup Relationship its id is the one the
    /// lookup column holds. Any other column the planner either resolves to the field a Server Join projects it as, or
    /// filters in a Reverse Walk on the Referenced List. Through a LEFT join the column is empty also when nothing is
    /// referenced.
    /// </summary>
    private FilterColumn RelatedColumn(Relationship relationship, PropertyInfo property)
    {
        var referenced = relationship.Referenced;
        var name = $"{referenced.Name}.{property.Name}";
        if (property.Name == referenced.IdProperty.Name)
        {
            return relationship is SingleLookupRelationship lookup ? FilterColumn.LookupIdOf(lookup) : FilterColumn.ItemOf(relationship);
        }

        // The id of one of the Referenced Entity's own lookups: no Server Join projects it.
        if (referenced.FindLookupByIdProperty(property.Name) is { } relatedLookup)
        {
            return FilterColumn.LookupIdOf(relatedLookup) with { Via = relationship };
        }

        if (referenced.FindMultiLookupByIdProperty(property.Name) is { } relatedLookups)
        {
            return FilterColumn.LookupIdsOf(relatedLookups) with { Via = relationship };
        }

        var mapping = referenced.FindMapping(property.Name)
            ?? throw new NotSupportedException(
                $"The filter '{ExpressionText.Of(_predicate)}' on Entity '{_entity.Name}' uses property '{name}', which is not mapped to a column of List {referenced.List}.");

        return MappedColumn(mapping, property, name) with { Via = relationship, RelatedColumn = mapping };
    }

    private FilterColumn Column(PropertyInfo property)
    {
        if (property.Name == _entity.IdProperty.Name)
        {
            return FilterColumn.Id;
        }

        if (_entity.FindLookupByIdProperty(property.Name) is { } lookup)
        {
            return FilterColumn.LookupIdOf(lookup);
        }

        if (_entity.FindMultiLookupByIdProperty(property.Name) is { } lookups)
        {
            return FilterColumn.LookupIdsOf(lookups);
        }

        var mapping = _entity.FindMapping(property.Name)
            ?? throw new NotSupportedException(
                $"The filter '{ExpressionText.Of(_predicate)}' on Entity '{_entity.Name}' uses property '{_entity.Name}.{property.Name}', which is not mapped to a column of List {_entity.List}.");

        return MappedColumn(mapping, property, $"{_entity.Name}.{property.Name}");
    }

    /// <summary>A mapped column, typed for CAML by its property's type: an enum property's column is a Choice column.</summary>
    /// <param name="mapping">The column, and the Entity's property.</param>
    /// <param name="read">The property that the filter reads. It may be an interface's, which can show a <c>bool?</c> as a <c>bool</c>.</param>
    /// <param name="name">What to call it in a message.</param>
    private FilterColumn MappedColumn(ColumnMapping mapping, PropertyInfo read, string name)
    {
        var type = mapping.Property.PropertyType;
        var underlying = PropertyTypes.WithoutNull(type);
        if (underlying.IsEnum)
        {
            return new FilterColumn(mapping.ColumnName, ValueKind.Choice) { EnumType = underlying };
        }

        // People by user id, compared as lookups are, and choices, compared as text.
        if (PropertyTypes.IsIdList(type))
        {
            return new FilterColumn(mapping.ColumnName, ValueKind.Lookup) { LookupId = true, HoldsSeveral = true };
        }

        if (PropertyTypes.IsTextList(type))
        {
            return new FilterColumn(mapping.ColumnName, ValueKind.Text) { HoldsSeveral = true };
        }

        // Several lookups, or people, are asked by their ids whether there are any, as a list of the ids is.
        if (OwnValueType.Of(type) is { IsSeveral: true } own)
        {
            return new FilterColumn(mapping.ColumnName, ValueKind.Presence) { HoldsSeveral = true, LookupId = own.Held == typeof(LookupItemValue) };
        }

        if (PropertyTypes.IsFieldValue(type))
        {
            return new FilterColumn(mapping.ColumnName, ValueKind.Presence) { MayBeLookup = PropertyTypes.CanHoldLookupValue(type) };
        }

        var kind = KindOf(underlying)
            ?? throw new NotSupportedException(
                $"The filter '{ExpressionText.Of(_predicate)}' on Entity '{_entity.Name}' filters on property '{name}' of type {type.Name}, " +
                "which cannot be compared in CAML.");
        return new FilterColumn(mapping.ColumnName, kind) { MayBeUserId = underlying == typeof(int), IsBool = read.PropertyType == typeof(bool) };
    }

    private static ValueKind? KindOf(Type type) =>
        Type.GetTypeCode(type) switch
        {
            TypeCode.String => ValueKind.Text,
            TypeCode.Boolean => ValueKind.Boolean,
            TypeCode.DateTime => ValueKind.DateTime,
            _ when PropertyTypes.IsNumber(type) => ValueKind.Number,
            _ when type == typeof(DateTimeOffset) => ValueKind.DateTime,
            _ when type == typeof(DateOnly) => ValueKind.Day,
            _ => null,
        };

    /// <summary>
    /// Removes conversions that keep every value intact (nullable lifting, implicit numeric widening), so the column
    /// is compared as stored. A narrowing cast such as <c>(int)r.Cost</c> changes which items match, so it stays and
    /// the predicate fails to translate. One to a <c>float</c> rounds only large whole numbers (<see cref="ThrowIfRounded"/>).
    /// </summary>
    internal static Expression StripConversions(Expression expression)
    {
        while (expression is UnaryExpression { NodeType: ExpressionType.Convert or ExpressionType.ConvertChecked } convert
            && IsLossless(convert.Operand.Type, convert.Type))
        {
            expression = convert.Operand;
        }

        return expression;
    }

    /// <summary>The property itself, behind conversions that keep every value of it, and behind the <c>Value</c> of a nullable one: <c>r.Cost.Value</c> is the column.</summary>
    internal static Expression WhatIsStored(Expression expression)
    {
        expression = StripConversions(expression);
        while (expression is MemberExpression { Member.Name: nameof(Nullable<int>.Value), Expression: { } nullable } && Nullable.GetUnderlyingType(nullable.Type) is not null)
        {
            expression = StripConversions(nullable);
        }

        return expression;
    }

    /// <summary>
    /// Whether an expression makes a <c>float</c> of a number of the item that may have too many digits for one, as C# itself does for <c>o.Quantity > 1.5f</c>.
    /// </summary>
    /// <param name="expression">The expression.</param>
    /// <param name="known">The parameters whose value is known.</param>
    internal static bool MayRound(Expression expression, IEnumerable<ParameterExpression> known) => RoundingFinder.IsIn(expression, known);

    private static bool IsLossless(Type from, Type to)
    {
        from = PropertyTypes.WithoutNull(from);
        to = PropertyTypes.WithoutNull(to);
        if (from == to)
        {
            return true;
        }

        if (to.IsEnum)
        {
            return false;
        }

        // An enum compared as a number, as the C# compiler compares enums, those of a byte or a short as an int: the value is mapped back to the member.
        if (from.IsEnum)
        {
            return IsLossless(Enum.GetUnderlyingType(from), to);
        }

        // The C# implicit numeric conversions.
        return (Type.GetTypeCode(from), Type.GetTypeCode(to)) switch
        {
            (TypeCode.SByte, TypeCode.Int16 or TypeCode.Int32 or TypeCode.Int64) => true,
            (TypeCode.Byte, TypeCode.Int16 or TypeCode.UInt16 or TypeCode.Int32 or TypeCode.UInt32 or TypeCode.Int64 or TypeCode.UInt64) => true,
            (TypeCode.Int16, TypeCode.Int32 or TypeCode.Int64) => true,
            (TypeCode.UInt16, TypeCode.Int32 or TypeCode.UInt32 or TypeCode.Int64 or TypeCode.UInt64) => true,
            (TypeCode.Int32, TypeCode.Int64) => true,
            (TypeCode.UInt32, TypeCode.Int64 or TypeCode.UInt64) => true,
            (_, TypeCode.Single or TypeCode.Double or TypeCode.Decimal) when PropertyTypes.IsWholeNumber(from) => true,
            (TypeCode.Single, TypeCode.Double) => true,
            _ => false,
        };
    }

    /// <summary>Whether an expression reads the Entity, or an item it leads to, so that its value is not known before the query runs.</summary>
    private bool ReadsItem(Expression expression) => ParameterFinder.IsIn(expression, _values.Keys);

    /// <summary>Evaluates a part of the predicate that does not depend on the Entity, or on an item it leads to, such as a captured variable.</summary>
    private bool TryEvaluate(Expression expression, out object? value)
    {
        // Nor has a span on its own a value, such as that of a text: it cannot be an object.
        if (ReadsItem(expression) || expression.Type.IsByRefLike)
        {
            value = null;
            return false;
        }

        if (!_values.IsEmpty)
        {
            expression = new ValueFiller(_values).Visit(expression);
        }

        // To interpret what runs once takes less time than to compile it, but .NET's interpreter cannot handle a span.
        value = expression is ConstantExpression constant
            ? constant.Value
            : Expression.Lambda<Func<object?>>(Expression.Convert(expression, typeof(object))).Compile(preferInterpretation: !SpanFinder.IsIn(expression))();
        return true;
    }

    private NotSupportedException Untranslatable(Expression part, string reason) =>
        new($"The filter '{ExpressionText.Of(_predicate)}' on Entity '{_entity.Name}' cannot be translated to a SharePoint query: " +
            $"'{ExpressionText.Of(part)}' cannot be translated ({reason}). The library never evaluates a filter in memory by itself.");

    /// <summary>
    /// Looks through an expression that may have thousands of parts: through those of a chain one after another, and not from each into the next, which would use up the stack.
    /// </summary>
    private abstract class Finder : ExpressionVisitor
    {
        public override Expression? Visit(Expression? node)
        {
            RuntimeHelpers.EnsureSufficientExecutionStack();
            return base.Visit(node);
        }

        protected override Expression VisitBinary(BinaryExpression node)
        {
            foreach (var part in PartsOf(node))
            {
                Visit(part);
            }

            return node;
        }
    }

    /// <summary>Finds a parameter of a lambda around an expression, whose value only the items tell.</summary>
    private sealed class ParameterFinder : Finder
    {
        /// <summary>The parameters of the lambdas in the expression itself, and those whose value is known.</summary>
        private readonly HashSet<ParameterExpression> _own = [];
        private bool _found;

        /// <param name="expression">The expression.</param>
        /// <param name="known">The parameters whose value is known.</param>
        public static bool IsIn(Expression expression, IEnumerable<ParameterExpression> known)
        {
            var finder = new ParameterFinder();
            finder._own.UnionWith(known);
            finder.Visit(expression);
            return finder._found;
        }

        protected override Expression VisitLambda<T>(Expression<T> node)
        {
            _own.UnionWith(node.Parameters);
            return base.VisitLambda(node);
        }

        protected override Expression VisitParameter(ParameterExpression node)
        {
            _found |= !_own.Contains(node);
            return node;
        }
    }

    /// <summary>Finds a <c>float</c> that is made of a whole number of the item, of a type with more than the 24 binary digits that a <c>float</c> has.</summary>
    private sealed class RoundingFinder(IEnumerable<ParameterExpression> known) : Finder
    {
        private bool _found;

        public static bool IsIn(Expression expression, IEnumerable<ParameterExpression> known)
        {
            var finder = new RoundingFinder(known);
            finder.Visit(expression);
            return finder._found;
        }

        protected override Expression VisitUnary(UnaryExpression node)
        {
            _found |= node.NodeType is ExpressionType.Convert or ExpressionType.ConvertChecked
                && PropertyTypes.WithoutNull(node.Type) == typeof(float)
                && Type.GetTypeCode(PropertyTypes.WithoutNull(node.Operand.Type)) is TypeCode.Int32 or TypeCode.UInt32 or TypeCode.Int64 or TypeCode.UInt64
                && ParameterFinder.IsIn(node.Operand, known);
            return base.VisitUnary(node);
        }
    }

    /// <summary>Puts the values of the parameters that have one in their place.</summary>
    private sealed class ValueFiller(ImmutableDictionary<ParameterExpression, ConstantExpression> values) : ExpressionVisitor
    {
        protected override Expression VisitParameter(ParameterExpression node) => values.GetValueOrDefault(node) ?? (Expression)node;
    }

    /// <summary>Finds a span, which C# 14 makes of an array for <c>Contains</c>, <c>SequenceEqual</c> and any other method that takes one.</summary>
    private sealed class SpanFinder : ExpressionVisitor
    {
        private bool _found;

        public static bool IsIn(Expression expression)
        {
            var finder = new SpanFinder();
            finder.Visit(expression);
            return finder._found;
        }

        [return: NotNullIfNotNull(nameof(node))]
        public override Expression? Visit(Expression? node)
        {
            _found |= node?.Type.IsByRefLike == true;
            return base.Visit(node);
        }
    }
}
