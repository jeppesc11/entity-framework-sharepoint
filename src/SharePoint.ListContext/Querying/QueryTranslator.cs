using System.Linq.Expressions;
using System.Reflection;
using SharePoint.Lists.Modeling;
using SharePoint.Lists.Planning;

namespace SharePoint.Lists.Querying;

/// <summary>The logical query a LINQ expression tree describes, before any strategy is chosen.</summary>
internal sealed record LogicalQuery(EntityModel Root)
{
    /// <summary>
    /// The filter on the root Entity's columns and on the columns of the Entities it references, or <c>null</c> for none.
    /// </summary>
    public Filter? Filter { get; init; }

    /// <summary>The sort keys, most significant first.</summary>
    public IReadOnlyList<Ordering> Orderings { get; init; } = [];

    /// <summary>
    /// The sort keys that SharePoint is not asked for, since the answer does not depend on them (<see cref="WhatDecidesWhetherAny"/>). One that only a
    /// schema tells is wrong is refused all the same.
    /// </summary>
    public IReadOnlyList<Ordering> OrderingsLeftOut { get; init; } = [];

    /// <summary>All that the query is to be ordered by, whether SharePoint is asked for it or not: <c>AnyAsync</c> would pass a query that <c>ToListAsync</c> refuses.</summary>
    public IReadOnlyList<Ordering> OrderingsSaid => [.. Orderings, .. OrderingsLeftOut];

    /// <summary>The most rows the query returns, or <c>null</c> for no limit.</summary>
    public int? RowLimit { get; init; }

    /// <summary>
    /// Whether the query allows incremental results, as set by <c>AllowIncrementalResults()</c> or
    /// <c>WithoutIncrementalResults()</c>, or <c>null</c> to use the List Context's default.
    /// </summary>
    public bool? AllowIncrementalResults { get; init; }

    /// <summary>What it reads of its own items: everything, unless a <c>Select</c> reads less.</summary>
    public Selection Selection { get; init; } = Selection.Whole(Root);

    /// <summary>The navigations to load along with each item: a tree, as <c>ThenInclude</c> continues from an included Entity.</summary>
    public IReadOnlyList<IncludeNode> Includes { get; init; } = [];

    /// <summary>
    /// The <c>Select</c> selector, run on each materialized item once its navigations are filled, the ids of the root's
    /// <see cref="Selection.NavigationIds"/> in its row, and where the navigations lead that are not filled (<see cref="IncludeNode.IsFilled"/>), or
    /// <c>null</c> to return the items themselves. Reading a member of a navigation that is <c>null</c> yields <c>null</c>.
    /// </summary>
    public LambdaExpression? Projection { get; init; }

    /// <summary>The Entities whose Lists it may read: its own, and those that its includes, its <c>Select</c> and its filter lead to.</summary>
    public IEnumerable<EntityModel> Entities =>
        Includes.SelectMany(include => include.Entities)
            .Concat((Filter?.Columns ?? []).SelectMany(column => column.Followed).Select(relationship => relationship.Referenced))
            .Prepend(Root)
            .Distinct();

    /// <summary>The query that finds an item if this one does: in no order, reading nothing of it but the id, nor of what it leads to.</summary>
    public LogicalQuery WhatDecidesWhetherAny() =>
        this with { Orderings = [], OrderingsLeftOut = Orderings, Selection = Selection.Nothing(Root), Includes = [], Projection = null };
}

/// <summary>One included navigation, and the navigations included from its Entity in turn.</summary>
internal sealed record IncludeNode(Relationship Relationship)
{
    /// <summary>What the query reads of the items it leads to: everything, unless a <c>Select</c> reads less by this navigation.</summary>
    public Selection Selection { get; init; } = Selection.Whole(Relationship.Referenced);

    /// <summary>
    /// Whether the Entities it goes on from get the items it leads to. Not if a <c>Select</c> only reads something of those: the caller, who may get the
    /// Entities, did not ask for them.
    /// </summary>
    public bool IsFilled { get; init; } = true;

    public IReadOnlyList<IncludeNode> Children { get; init; } = [];

    /// <summary>The Entity it leads to, and those that are included from there.</summary>
    public IEnumerable<EntityModel> Entities => Children.SelectMany(child => child.Entities).Prepend(Relationship.Referenced);
}

/// <summary>One sort key.</summary>
/// <param name="ColumnName">The column, by internal name.</param>
/// <param name="Property">The property that the query names. Another may be on the same column, which SharePoint would not order as its values are.</param>
/// <param name="Descending">Its direction.</param>
internal sealed record Ordering(string ColumnName, PropertyInfo Property, bool Descending);

/// <summary>Turns a LINQ expression tree into a <see cref="LogicalQuery"/>. Anything it does not recognise throws.</summary>
internal static class QueryTranslator
{
    public static LogicalQuery Translate(ListModel model, Expression expression) =>
        expression switch
        {
            ConstantExpression { Value: IQueryable root } when IsListSet(root) =>
                new LogicalQuery(model.GetEntity(root.ElementType)),
            MethodCallExpression call when call.Method.DeclaringType == typeof(Queryable) =>
                TranslateOperator(model, call),
            MethodCallExpression call when IsIncrementalResultsOption(call, out var allow) =>
                TranslateIncrementalResultsOption(model, call, allow),
            MethodCallExpression call when IsInclude(call) => TranslateInclude(model, call).Query,
            MethodCallExpression call => throw Untranslatable(call),
            _ => throw new NotSupportedException(
                $"The expression '{ExpressionText.Of(expression)}' cannot be translated to a SharePoint query."),
        };

    private static LogicalQuery TranslateOperator(ListModel model, MethodCallExpression call)
    {
        switch (call.Method.Name)
        {
            case nameof(Queryable.OrderBy) or nameof(Queryable.OrderByDescending) when call.Arguments.Count == 2:
            {
                // Like Entity Framework, a later OrderBy replaces any earlier ordering.
                var source = Source(model, call);
                return source with { Orderings = [OrderingOf(source, call)] };
            }

            case nameof(Queryable.ThenBy) or nameof(Queryable.ThenByDescending) when call.Arguments.Count == 2:
            {
                var source = Source(model, call);
                return source with { Orderings = [.. source.Orderings, OrderingOf(source, call)] };
            }

            case nameof(Queryable.Take) when call.Arguments[1].Type == typeof(int):
            {
                var source = Source(model, call);
                var count = Math.Max(0, Evaluate<int>(call.Arguments[1]));
                return source with { RowLimit = source.RowLimit is { } limit ? Math.Min(limit, count) : count };
            }

            case nameof(Queryable.Where) when PredicateOf(call) is not null:
                return TranslateWheres(model, call);

            // The overload whose selector also takes the index has no meaning for SharePoint items.
            case nameof(Queryable.Select) when StripQuotes(call.Arguments[1]) is LambdaExpression { Parameters.Count: 1 } selector:
            {
                var source = Source(model, call);
                if (source.Projection is not null)
                {
                    throw LetBefore(call, source) ?? new NotSupportedException(
                        $"A second 'Select' on Entity '{source.Root.Name}' cannot be translated to a SharePoint query. " +
                        "Project everything the query returns in one Select.");
                }

                return ProjectionTranslator.Translate(source, selector);
            }

            default:
                throw Untranslatable(call);
        }
    }

    /// <summary>
    /// Translates a <c>Where</c> with those directly before it. A loop may have added thousands, so they are taken one after another: to go from each to the one before it
    /// would use up the stack.
    /// </summary>
    private static LogicalQuery TranslateWheres(ListModel model, MethodCallExpression last)
    {
        var predicates = new Stack<LambdaExpression>();
        var first = last;
        for (var call = last; call is not null && PredicateOf(call) is { } predicate; call = call.Arguments[0] as MethodCallExpression)
        {
            predicates.Push(predicate);
            first = call;
        }

        // Source() also rejects a Where after Take: filtering the first n rows has no CAML equivalent.
        var query = Source(model, first);
        foreach (var predicate in predicates)
        {
            // As after && in one Where: what comes after a part that decides is never evaluated.
            if (query.Filter == Filter.Nothing)
            {
                break;
            }

            var filter = PredicateTranslator.Translate(query.Root, predicate);
            query = query with { Filter = query.Filter is null || filter is null ? query.Filter ?? filter : Filter.Both(query.Filter, filter) };
        }

        if (query.Filter is { } all)
        {
            ConditionLimit.ThrowIfPassed(query.Root, all);
        }

        return query;
    }

    /// <summary>
    /// The condition of a <c>Where</c>; <c>null</c> for any other operator, and for the overload whose condition also takes the index, which has no CAML equivalent.
    /// </summary>
    private static LambdaExpression? PredicateOf(MethodCallExpression call) =>
        call.Method.DeclaringType == typeof(Queryable) && call.Method.Name == nameof(Queryable.Where)
        && StripQuotes(call.Arguments[1]) is LambdaExpression { Parameters.Count: 1 } predicate
            ? predicate
            : null;

    private static bool IsIncrementalResultsOption(MethodCallExpression call, out bool allow)
    {
        var method = call.Method.IsGenericMethod ? call.Method.GetGenericMethodDefinition() : call.Method;
        allow = method == QueryMarkers.AllowIncrementalResultsMethod;
        return allow || method == QueryMarkers.WithoutIncrementalResultsMethod;
    }

    /// <summary>
    /// <c>AllowIncrementalResults()</c> and <c>WithoutIncrementalResults()</c> apply to the whole query wherever they
    /// appear, so unlike operators they may follow <c>Take</c>. The outermost one wins.
    /// </summary>
    private static LogicalQuery TranslateIncrementalResultsOption(ListModel model, MethodCallExpression call, bool allow) =>
        Translate(model, call.Arguments[0]) with { AllowIncrementalResults = allow };

    /// <summary>
    /// Adds the navigation path an <c>Include</c> or <c>ThenInclude</c> ends in to the include tree, and returns that path
    /// so a following <c>ThenInclude</c> continues from it. Including a path twice includes it once.
    /// </summary>
    private static (LogicalQuery Query, IReadOnlyList<Relationship> Path) TranslateInclude(ListModel model, MethodCallExpression call)
    {
        var selector = (LambdaExpression)StripQuotes(call.Arguments[1]);
        var (source, parentPath) = IncludedFrom(model, call);
        var entity = parentPath.Count == 0 ? source.Root : parentPath[^1].Referenced;
        var relationship = NavigationOf(entity, selector)
            ?? throw new NotSupportedException(
                $"'{ExpressionText.Of(selector)}' in '{call.Method.Name}' on Entity '{entity.Name}' is not a navigation property of '{entity.Name}'. " +
                (InsteadOfIncluding(entity, call.Method.Name, selector) ??
                $"{call.Method.Name} a navigation declared with HasOne(...).ViaLookup(...), HasOne(...).ViaKey(...) or HasMany(...).ViaLookup(...), " +
                "e.g. Include(e => e.Customer)."));

        IReadOnlyList<Relationship> path = [.. parentPath, relationship];
        return (source with { Includes = WithPath(source.Includes, path) }, path);
    }

    /// <summary>
    /// What to write instead of an <c>Include</c> of more than a navigation, as Entity Framework has it: of several one after another, or of some of the items of one.
    /// <c>null</c> for a selector of anything else.
    /// </summary>
    private static string? InsteadOfIncluding(EntityModel entity, string @operator, LambdaExpression selector)
    {
        var (item, body) = (selector.Parameters[0], selector.Body);
        while (body is MethodCallExpression { Arguments: [var source, ..] })
        {
            body = source;
        }

        if (MemberPath.From(MemberPath.WithoutCasts(body), item) is not { Count: > 0 } members)
        {
            return null;
        }

        var (includes, from, name) = (new List<string>(), entity, item.Name);
        foreach (var member in members)
        {
            if (from.FindRelationship(member.Name) is not { } relationship)
            {
                return null;
            }

            var (method, notNull) = includes.Count == 0 ? (@operator, "") : (nameof(QueryMarkers.ThenInclude), "!");
            includes.Add($"{method}({name} => {name}{notNull}.{member.Name})");
            (from, name) = (relationship.Referenced, relationship.Referenced.Name[..1].ToLowerInvariant());
        }

        var all = string.Join(".", includes);
        return body == selector.Body
            ? $"Include one after another: {all}."
            : $"Include them all, with {all}, or filter them in a Select, as in " +
              $"Select({item.Name} => new {{ {members[^1].Name} = {item.Name}.{string.Join("!.", members.Select(m => m.Name))}!.Where(...).ToList() }}).";
    }

    /// <summary>The query an <c>Include</c> or <c>ThenInclude</c> adds to, and the path it continues, which is empty for an <c>Include</c>.</summary>
    private static (LogicalQuery Query, IReadOnlyList<Relationship> Path) IncludedFrom(ListModel model, MethodCallExpression call)
    {
        if (call.Method.Name == nameof(QueryMarkers.Include))
        {
            // Include neither filters nor orders, so unlike other operators it may follow Take.
            var source = Translate(model, call.Arguments[0]);
            return source.Projection is null ? (source, []) : throw AfterSelect(call.Method.Name, source);
        }

        return call.Arguments[0] is MethodCallExpression previous && IsInclude(previous)
            ? TranslateInclude(model, previous)
            : throw new NotSupportedException($"'ThenInclude' must directly follow 'Include' or 'ThenInclude', not '{ExpressionText.Of(call.Arguments[0])}'.");
    }

    private static bool IsInclude(MethodCallExpression call) =>
        call.Method.DeclaringType == typeof(QueryMarkers) && call.Method.Name is nameof(QueryMarkers.Include) or nameof(QueryMarkers.ThenInclude);

    /// <summary>The include tree with a navigation path added, sharing the nodes it already has.</summary>
    private static IReadOnlyList<IncludeNode> WithPath(IReadOnlyList<IncludeNode> nodes, IReadOnlyList<Relationship> path)
    {
        if (path.Count == 0)
        {
            return nodes;
        }

        var rest = path.Skip(1).ToList();
        var existing = nodes.FirstOrDefault(n => n.Relationship == path[0]);
        return existing is null
            ? [.. nodes, new IncludeNode(path[0]) { Children = WithPath([], rest) }]
            : nodes.Select(n => n == existing ? n with { Children = WithPath(n.Children, rest) } : n).ToList();
    }

    /// <summary>The Relationship behind a selector such as <c>r => r.Customer</c>, or <c>null</c> if it selects anything else.</summary>
    private static Relationship? NavigationOf(EntityModel entity, LambdaExpression selector) =>
        MemberPath.From(selector.Body, selector.Parameters[0]) is [var navigation] ? entity.FindRelationship(navigation.Name) : null;

    /// <summary>Translates the operator's source and checks that the operator may follow it in one CAML query.</summary>
    private static LogicalQuery Source(ListModel model, MethodCallExpression call)
    {
        var source = Translate(model, call.Arguments[0]);
        if (source.Projection is not null && call.Method.Name is not (nameof(Queryable.Take) or nameof(Queryable.Select)))
        {
            throw LetBefore(call, source) ?? AfterSelect(call.Method.Name, source);
        }

        // Select neither filters nor orders, so it may follow Take.
        if (source.RowLimit is not null && call.Method.Name is not (nameof(Queryable.Take) or nameof(Queryable.Select)))
        {
            throw new NotSupportedException(
                $"The LINQ operator '{call.Method.Name}' after 'Take' on Entity '{source.Root.Name}' cannot be translated to a SharePoint query, " +
                $"because SharePoint applies the row limit last. Move '{call.Method.Name}' before 'Take'.");
        }

        return source;
    }

    /// <summary>
    /// An operator after <c>Select</c> works on the projected values, which SharePoint never sees: only <c>Take</c> may
    /// follow it.
    /// </summary>
    private static NotSupportedException AfterSelect(string @operator, LogicalQuery source) =>
        new($"The LINQ operator '{@operator}' after 'Select' on Entity '{source.Root.Name}' cannot be translated to a SharePoint query, " +
            $"because it would work on the projected values rather than on the List's items. Move '{@operator}' before 'Select'.");

    /// <summary>
    /// The refusal of a <c>let</c>. C# makes a <c>Select</c> of it, which takes the item on beside the value, so what comes after it is refused, and not what the developer has
    /// written. <c>null</c> if the operator does not come after one.
    /// </summary>
    private static NotSupportedException? LetBefore(MethodCallExpression call, LogicalQuery source) =>
        StripQuotes(call.Arguments[^1]) is LambdaExpression { Parameters: [var carried, ..] } && SelectorCode.CarriesVariables(carried)
        && call.Arguments[0] is MethodCallExpression { Arguments: [_, var selector] }
        && StripQuotes(selector) is LambdaExpression { Body: NewExpression { Members: [_, var let], Arguments: [_, var value] } }
            ? new($"'let {let.Name} = {SelectorCode.Of(value)}' in a query on Entity '{source.Root.Name}' cannot be translated to a SharePoint query. " +
                $"Write '{SelectorCode.Of(value)}' where '{let.Name}' is used.")
            : null;

    /// <summary>The refusal of a condition that a method such as <c>AnyAsync</c> is given on a query with a <c>Select</c>; <c>null</c> for a query without.</summary>
    /// <param name="source">The query.</param>
    /// <param name="method">The method.</param>
    public static NotSupportedException? ConditionAfterSelect(Expression source, string method)
    {
        for (var call = source as MethodCallExpression; call is not null; call = call.Arguments[0] as MethodCallExpression)
        {
            if (call.Method.DeclaringType == typeof(Queryable) && call.Method.Name == nameof(Queryable.Select))
            {
                return new($"'{method}' with a condition after 'Select' on Entity '{EntityName(call)}' cannot be translated to a SharePoint query, " +
                    "because it would work on the projected values rather than on the List's items. Give the condition to a 'Where' before 'Select'.");
            }
        }

        return null;
    }

    /// <summary>What to do instead of an ordering that SharePoint does not have.</summary>
    private const string InMemory = "Order the items in memory once the query has run, e.g. (await query.ToListAsync()).OrderBy(...).";

    private static Ordering OrderingOf(LogicalQuery source, MethodCallExpression call)
    {
        var keySelector = (LambdaExpression)StripQuotes(call.Arguments[1]);
        var (column, property) = ColumnOf(source.Root, keySelector)
            ?? throw new NotSupportedException(
                $"The key '{ExpressionText.Of(keySelector)}' of '{call.Method.Name}' on Entity '{source.Root.Name}' cannot be translated to a SharePoint query, " +
                $"which orders only by columns of the List itself, and not by the id that a lookup holds. {InMemory}");

        var descending = call.Method.Name is nameof(Queryable.OrderByDescending) or nameof(Queryable.ThenByDescending);
        return new Ordering(column, property, descending);
    }

    /// <summary>
    /// The internal column name and the property that a key selector such as <c>r => r.Title</c> reads, or <c>null</c> if it reads anything else, such as
    /// a cast that changes values, <c>(int)r.Cost</c>, which SharePoint cannot order by.
    /// </summary>
    private static (string Name, PropertyInfo Property)? ColumnOf(EntityModel entity, LambdaExpression selector)
    {
        // Boxing, as in a key selector typed Func<T, object>, orders as the value itself does.
        var body = selector.Body is UnaryExpression { NodeType: ExpressionType.Convert } boxed && boxed.Type == typeof(object)
            ? boxed.Operand
            : selector.Body;
        if (MemberPath.From(PredicateTranslator.WhatIsStored(body), selector.Parameters[0]) is not [var member])
        {
            return null;
        }

        // To C#, two that a float rounds to the same are equal, and the next key decides. SharePoint goes by the numbers themselves.
        if (PredicateTranslator.MayRound(body, known: []))
        {
            return null;
        }

        if (member.Name == entity.IdProperty.Name)
        {
            return (EntityModel.KeyColumnName, entity.IdProperty);
        }

        if (entity.FindMapping(member.Name) is not { } column)
        {
            return null;
        }

        return OrderingRefusal(entity, column) is { } refusal ? throw refusal : (column.ColumnName, column.Property);
    }

    /// <summary>
    /// The refusal of an ordering SharePoint would do otherwise than by the property's values, or that no one has verified: it is
    /// never silently wrong (ADR 0002). <c>null</c> for a column to order by.
    /// </summary>
    private static NotSupportedException? OrderingRefusal(EntityModel entity, ColumnMapping column)
    {
        if (PropertyTypes.IsIdList(column.Property.PropertyType))
        {
            return PersonOrdering(entity, column);
        }

        if (column.ColumnName == EntityModel.ContentTypeColumnName)
        {
            // How SharePoint orders content types is not verified.
            return Unorderable(entity, column, ", a content type,", why: "");
        }

        if (PropertyTypes.IsTextList(column.Property.PropertyType))
        {
            // How SharePoint orders several choices is not verified.
            return Unorderable(entity, column, $", the choices of MultiChoice column '{column.ColumnName}',", why: ": a list of choices has no order");
        }

        if (OwnValueType.Of(column.Property.PropertyType) is { IsSeveral: true })
        {
            // Nor how it orders several terms, or several lookups.
            return Unorderable(entity, column, "", why: ": a list of values has no order");
        }

        var type = PropertyTypes.WithoutNull(column.Property.PropertyType);
        return type.IsEnum
            ? Unorderable(entity, column, $" of enum type {type.Name}",
                why: $": SharePoint sorts column '{column.ColumnName}' by its choice text, not in the order of the enum's members")
            : null;
    }

    /// <summary>The refusal to order by user ids: SharePoint sorts a Person column by the people's display names.</summary>
    public static NotSupportedException PersonOrdering(EntityModel entity, ColumnMapping column) =>
        Unorderable(entity, column, "", why: $": SharePoint sorts Person column '{column.ColumnName}' by display name, not by user id");

    /// <summary>The refusal to order by a column with multiple lines of text.</summary>
    public static NotSupportedException LinesOrdering(EntityModel entity, ColumnMapping column) =>
        Unorderable(entity, column, "", why: $": SharePoint does not sort by column '{column.ColumnName}', which holds multiple lines of text");

    /// <param name="entity">The Entity.</param>
    /// <param name="column">The column ordered by.</param>
    /// <param name="what">What the property holds, to go after its name.</param>
    /// <param name="why">Why it cannot be ordered by, to end the sentence.</param>
    private static NotSupportedException Unorderable(EntityModel entity, ColumnMapping column, string what, string why) =>
        new($"Ordering by '{entity.Name}.{column.Property.Name}'{what} cannot be translated to a SharePoint query{why}. " +
            InMemory);

    private static T Evaluate<T>(Expression expression) =>
        expression is ConstantExpression { Value: T value }
            ? value
            : Expression.Lambda<Func<T>>(expression).Compile()();

    private static Expression StripQuotes(Expression expression)
    {
        while (expression is UnaryExpression { NodeType: ExpressionType.Quote } quote)
        {
            expression = quote.Operand;
        }

        return expression;
    }

    /// <summary>The refusal of an operator, with what to do instead if it is a common one.</summary>
    public static NotSupportedException Untranslatable(MethodCallExpression call)
    {
        var refusal = $"The LINQ operator '{call.Method.Name}' on Entity '{EntityName(call)}' cannot be translated to a SharePoint query.";
        return new NotSupportedException(UnsupportedOperators.InsteadOf(call.Method.Name) is { } instead ? $"{refusal} {instead}" : refusal);
    }

    private static bool IsListSet(IQueryable queryable) =>
        queryable.GetType().IsGenericType && queryable.GetType().GetGenericTypeDefinition() == typeof(ListSet<>);

    private static string EntityName(MethodCallExpression call)
    {
        Expression? source = call;
        while (source is MethodCallExpression { Arguments.Count: > 0 } inner)
        {
            source = inner.Arguments[0];
        }

        return source?.Type is { IsGenericType: true } type ? type.GetGenericArguments()[0].Name : call.Type.Name;
    }
}
