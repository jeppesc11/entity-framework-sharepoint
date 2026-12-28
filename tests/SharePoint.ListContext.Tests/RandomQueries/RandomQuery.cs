using System.Globalization;
using System.Linq.Expressions;
using System.Reflection;
using PnP.Core.Model.SharePoint;
using SharePoint.Lists.Modeling;
using SharePoint.Lists.Querying;

namespace SharePoint.Lists.Tests.RandomQueries;

/// <summary>
/// The parts of a query, made at random for a model: what it filters by, orders by, includes and selects. It compares with values the
/// items hold, so that it finds some of them.
/// </summary>
/// <param name="model">The model.</param>
/// <param name="items">The items to query.</param>
/// <param name="random">What it is made from.</param>
/// <param name="isWide">
/// Whether it follows every lookup, so that a few includes pass SharePoint's lookup column threshold. Else it follows a few navigations
/// of each Entity, whatever their kind, so that its paths often meet.
/// </param>
/// <param name="describe">A method of the application's, that reads all that an Entity holds.</param>
internal sealed class RandomQuery(ListModel model, RandomItems items, Random random, bool isWide, Func<object?, string> describe)
{
    /// <summary>How many navigations away a selector reads something: one is what most selectors do.</summary>
    private static readonly int[] Steps = [0, 1, 1, 2, 3];

    private static readonly ExpressionType[] Equalities = [ExpressionType.Equal, ExpressionType.NotEqual];

    private static readonly ExpressionType[] Inequalities =
        [ExpressionType.LessThan, ExpressionType.LessThanOrEqual, ExpressionType.GreaterThan, ExpressionType.GreaterThanOrEqual];

    /// <summary>How long a list in a filter now and then is: longer than SharePoint lets conditions be nested, and longer than an In, or two of them, may be.</summary>
    private static readonly int[] Long = [100, 170, 240, 500, 501, 700, 1000, 1300, 1600];

    /// <summary>
    /// Whether a list may be so long that the query is several requests. In what order the items of those come, nothing says, so it is not for one that depends on it.
    /// </summary>
    public bool MayHaveLongLists { get; set; }

    /// <summary>The navigations it follows of each Entity, of those that lead to one item.</summary>
    private readonly Dictionary<EntityModel, List<Relationship>> _singles = model.Entities.ToDictionary(entity => entity, entity => FollowedOf(entity, random, isWide));

    /// <summary>The properties an Entity holds a value of its own in: its id, its columns with one value, and the ids of what its lookups point at.</summary>
    public static IReadOnlyList<PropertyInfo> ValuesOf(EntityModel entity) =>
        [entity.IdProperty, .. entity.Columns.Select(column => column.Property).Except(SeveralShownOf(entity)).Except(SeveralHeldBy(entity)), .. entity.LookupsWithIdProperty.Select(lookup => lookup.IdProperty!)];

    /// <summary>The properties that hold what the lookups of an Entity with several values show.</summary>
    public static IEnumerable<PropertyInfo> SeveralShownOf(EntityModel entity) =>
        entity.Columns.Select(column => column.Property).Where(property => RandomItems.HoldsSeveralShown(property.PropertyType));

    /// <summary>The properties that hold several choices, or the ids of several people.</summary>
    public static IEnumerable<PropertyInfo> SeveralHeldBy(EntityModel entity) =>
        entity.Columns.Select(column => column.Property).Where(property => RandomItems.HoldsSeveral(property.PropertyType));

    /// <summary>
    /// A condition of many parts, all on one lookup or on what it leads to: whether there is an item, which it is, and what it holds. The library finds the related items
    /// first for some of these, and then the items that lead to them, for each of which the lookup has to say enough.
    /// </summary>
    public Expression<Func<T, bool>> ConditionOnOneLookup<T>()
    {
        var parameter = Expression.Parameter(typeof(T), "x");
        var entity = model.GetEntity(typeof(T));
        var lookups = LookupsOf(entity).ToList();
        return Expression.Lambda<Func<T, bool>>(
            lookups.Count == 0 ? Condition(parameter, entity, depth: 2) : OnOneLookup(parameter, random.Pick(lookups), random.Next(1, 4), mayAskIfThere: true), parameter);
    }

    public Expression<Func<T, bool>> Condition<T>()
    {
        var parameter = Expression.Parameter(typeof(T), "x");
        return Expression.Lambda<Func<T, bool>>(Condition(parameter, model.GetEntity(typeof(T)), depth: 2), parameter);
    }

    /// <summary>A selector of a few things, each of them read as <see cref="Read"/> does.</summary>
    public Expression<Func<T, object?[]>> Selector<T>()
    {
        var parameter = Expression.Parameter(typeof(T), "x");
        var read = Enumerable.Range(0, random.Next(1, 7)).Select(_ => Expression.Convert(Read(parameter, model.GetEntity(typeof(T))), typeof(object))).ToList();
        return Expression.Lambda<Func<T, object?[]>>(Expression.NewArrayInit(typeof(object), read), parameter);
    }

    /// <summary>Up to two columns to order by, and whether down.</summary>
    public IReadOnlyList<(PropertyInfo Property, bool Descending)> Orderings(EntityModel entity)
    {
        // Not a calculated column: SharePoint has the texts that it gives before the numbers, and the property has both as text.
        var sorted = entity.Columns.Where(column => IsOrdered(column) || RandomItems.TypeOf(column) is FieldType.Text).Select(column => column.Property).ToList();
        return Enumerable.Range(0, random.Next(3)).Select(_ => random.Pick(sorted)).Distinct().Select(property => (property, random.Next(2) == 0)).ToList();
    }

    /// <summary>A path to include: up to three navigations, each of which leads to one item or to several. Empty for an Entity without any.</summary>
    public IReadOnlyList<Relationship> Path(EntityModel entity)
    {
        var path = new List<Relationship>();
        for (var steps = random.Next(1, 4); steps > 0; steps--)
        {
            var several = random.Next(4) == 0 ? SeveralOf(entity) : null;
            if (several is null && _singles[entity].Count == 0)
            {
                break;
            }

            path.Add(several ?? random.Pick(_singles[entity]));
            entity = path[^1].Referenced;
        }

        return path;
    }

    private static List<Relationship> FollowedOf(EntityModel entity, Random random, bool isWide) =>
        isWide
            ? [.. entity.Relationships.OfType<SingleLookupRelationship>()]
            : [.. entity.Relationships.Where(relationship => relationship is not MultiLookupRelationship).OrderBy(_ => random.Next()).Take(random.Next(1, 4))];

    /// <summary>The navigation of an Entity that leads to several items, if it has one.</summary>
    private static MultiLookupRelationship? SeveralOf(EntityModel entity) => entity.Relationships.OfType<MultiLookupRelationship>().FirstOrDefault();

    /// <summary>Whether a column holds what one can be before another of: a number or an instant, but no person.</summary>
    private static bool IsOrdered(ColumnMapping column) => RandomItems.TypeOf(column) is FieldType.Number or FieldType.Currency or FieldType.DateTime;

    /// <summary>Comparisons put together with and, or and not.</summary>
    private Expression Condition(Expression from, EntityModel entity, int depth)
    {
        if (depth == 0 || random.Next(2) == 0)
        {
            return Comparison(from, entity);
        }

        var one = Condition(from, entity, depth - 1);
        return random.Next(8) switch
        {
            0 => Expression.Not(one),
            1 or 2 => Expression.AndAlso(one, Condition(from, entity, depth - 1)),
            3 => WithKnown(one),
            4 => Guarded(() => Condition(from, entity, depth - 1)),
            5 => OfEachValue(from, entity),
            _ => Expression.OrElse(one, Condition(from, entity, depth - 1)),
        };
    }

    /// <summary>With one that no item decides, as of a search whose field was left empty: stage == null || x.Stage == stage.</summary>
    private BinaryExpression WithKnown(Expression condition)
    {
        Expression known = Expression.MakeBinary(random.Pick(Equalities), Expression.Constant(random.Next(2) == 0 ? null : "a", typeof(string)), Expression.Constant(null, typeof(string)));
        var (one, other) = random.Next(2) == 0 ? (known, condition) : (condition, known);
        return random.Next(2) == 0 ? Expression.AndAlso(one, other) : Expression.OrElse(one, other);
    }

    /// <summary>
    /// As of a search whose form may not be there: form == null || x.Stage == form.Stage || x.City == form.City, or form != null with the others joined to it by and.
    /// Something may come before the guard. All that comes after it compares with what the form holds, so without one it throws when it is evaluated.
    /// </summary>
    private Expression Guarded(Func<Expression> condition)
    {
        var (isAnd, search) = (random.Next(2) == 0, new Search(hasForm: random.Next(2) == 0));
        var before = Enumerable.Range(0, random.Next(2)).Select(_ => condition());
        var guard = Expression.MakeBinary(isAnd ? ExpressionType.NotEqual : ExpressionType.Equal, search.Form, Expression.Constant(null, typeof(Form)));
        var after = Enumerable.Range(0, random.Next(1, 4)).Select(_ => search.Visit(condition()));
        return before.Append(guard).Concat(after).Aggregate((all, next) => isAnd ? Expression.AndAlso(all, next) : Expression.OrElse(all, next));
    }

    /// <summary>
    /// As of a search for several words, or for one of several forms: words.Any(w => x.Title.Contains(w)), or forms.All(f => x.Stage == f.Stage || x.Office.City == f.City).
    /// </summary>
    private MethodCallExpression OfEachValue(Expression from, EntityModel entity)
    {
        var each = Expression.Parameter(typeof(Form), "f");
        var forms = Enumerable.Range(0, random.Next(4)).Select(_ => new Form()).ToArray();
        var condition = One();
        if (random.Next(2) == 0)
        {
            condition = random.Next(2) == 0 ? Expression.AndAlso(condition, One()) : Expression.OrElse(condition, One());
        }

        return Expression.Call(
            typeof(Enumerable), random.Next(3) == 0 ? nameof(Enumerable.All) : nameof(Enumerable.Any), [typeof(Form)], Expression.Constant(forms), Expression.Lambda(condition, each));

        Expression One()
        {
            var (read, of) = random.Next(3) == 0 && _singles[entity] is { Count: > 0 } singles && random.Pick(singles) is { } related
                ? (Expression.Property(from, related.Navigation), related.Referenced)
                : (from, entity);
            var property = random.Pick([.. ValuesOf(of).Where(property => !PropertyTypes.IsFieldValue(property.PropertyType))]);
            var value = Value(read, property);
            var held = forms.Select(_ => property.GetValue(random.Pick(items.Of(of)))).ToList();
            var isPart = value.Type == typeof(string) && random.Next(2) == 0 && !held.Exists(IsNumber);
            foreach (var (form, one) in forms.Zip(held))
            {
                form.Values.Add(isPart ? ((string?)one ?? "a").Trim()[..1] : one);
            }

            var asked = Expression.Call(each, nameof(Form.Value), [value.Type], Expression.Constant(forms.Select(form => form.Values.Count).FirstOrDefault(1) - 1));
            if (isPart)
            {
                return Expression.Call(value, random.Next(2) == 0 ? nameof(string.StartsWith) : nameof(string.Contains), null, asked);
            }

            // C# compares enums by their numbers.
            return PropertyTypes.WithoutNull(value.Type).IsEnum
                ? Expression.MakeBinary(random.Pick(Equalities), Expression.Convert(value, typeof(int?)), Expression.Convert(asked, typeof(int?)))
                : Expression.MakeBinary(random.Pick(Equalities), value, asked);
        }
    }

    private sealed class Form
    {
        public List<object?> Values { get; } = [];

        public T Value<T>(int at) => (T)Values[at]!;
    }

    /// <summary>Has conditions compare with what its form holds, whether there is one or not.</summary>
    private sealed class Search(bool hasForm) : ExpressionVisitor
    {
        private readonly Form _filledIn = new();

        public ConstantExpression Form => Expression.Constant(hasForm ? _filledIn : null, typeof(Form));

        protected override Expression VisitConstant(ConstantExpression node)
        {
            _filledIn.Values.Add(node.Value);
            return Expression.Call(Form, nameof(_filledIn.Value), [node.Type], Expression.Constant(_filledIn.Values.Count - 1));
        }
    }

    /// <summary>What the item of a lookup holds and which it is, in one condition: x.Office.Capacity > 5 || ids.Contains(x.OfficeId).</summary>
    private Expression OnOneLookup(Expression from, SingleLookupRelationship lookup, int depth, bool mayAskIfThere = false)
    {
        if (mayAskIfThere && random.Next(6) == 0)
        {
            return depth == 0 ? WithNull(Expression.Property(from, lookup.Navigation)) : Expression.Not(OnOneLookup(from, lookup, depth - 1, mayAskIfThere));
        }

        if (depth == 0)
        {
            var id = lookup.IdProperty is { } own && random.Next(2) == 0
                ? (Expression)Expression.Property(from, own)
                : Expression.Convert(Expression.Property(Expression.Property(from, lookup.Navigation), lookup.Referenced.IdProperty), typeof(int?));
            return random.Next(4) switch
            {
                0 or 1 => Related(from, lookup),
                2 => ComparedAsAnother(random.Pick(random.Next(4) == 0 ? Inequalities : Equalities), id, AnId()),
                _ => OneOf([AnId(), AnId()], id),
            };
        }

        var (one, other) = (OnOneLookup(from, lookup, depth - 1, mayAskIfThere), OnOneLookup(from, lookup, random.Next(depth), mayAskIfThere));
        return random.Next(3) == 0 ? Expression.AndAlso(one, other) : Expression.OrElse(one, other);

        int? AnId() => IdFor(lookup, items.HighestIdOf(lookup.Referenced));
    }

    /// <summary>
    /// Whether a value is one of some that may be, which now and then are many: then the others are such as no item holds. Its type may be another, which holds the same values,
    /// as ids do that come from a database or from JSON.
    /// </summary>
    private MethodCallExpression OneOf(IReadOnlyList<object?> some, Expression value)
    {
        if (MayHaveLongLists && random.Next(20) == 0 && UnheldLike(value.Type) is { } unheld)
        {
            some = [.. some, .. Enumerable.Range(some.Count, random.Pick(Long)).Select(unheld)];
        }

        var type = OtherTypeFor(value.Type);
        var several = Array.CreateInstance(type, some.Count);
        some.Select(one => As(type, one)).ToArray().CopyTo(several, 0);
        return Expression.Call(typeof(Enumerable), nameof(Enumerable.Contains), [type], Expression.Constant(several), type == value.Type ? value : Expression.Convert(value, type));
    }

    /// <summary>Makes values of a type that no item holds, each different; <c>null</c> for a type that has none, or few.</summary>
    private static Func<int, object?>? UnheldLike(Type type) =>
        PropertyTypes.WithoutNull(type) switch
        {
            var text when text == typeof(string) => i => $"none {i}",
            var id when id == typeof(int) => i => 1000 + i,
            var number when number == typeof(double) || number == typeof(decimal) => i => Convert.ChangeType(1000 + i, number, CultureInfo.InvariantCulture),
            var day when day == typeof(DateOnly) => i => new DateOnly(2030, 1, 1).AddDays(i + (i / 7)),
            _ => null,
        };

    /// <summary>For an <c>int</c>, now and then another type that a cast makes of it without a loss, and otherwise the type itself.</summary>
    private Type OtherTypeFor(Type type) =>
        PropertyTypes.IsId(type) && random.Next(6) == 0
            ? type == typeof(int) ? random.Pick([typeof(long), typeof(double), typeof(decimal)]) : random.Pick([typeof(long?), typeof(double?), typeof(decimal?)])
            : type;

    private static object? As(Type type, object? value) =>
        value is null || PropertyTypes.WithoutNull(type) == value.GetType() ? value : Convert.ChangeType(value, PropertyTypes.WithoutNull(type), CultureInfo.InvariantCulture);

    /// <summary>A comparison of an <c>int</c> with one, now and then as one of another type, and then maybe with a number that has a fraction.</summary>
    private BinaryExpression ComparedAsAnother(ExpressionType comparison, Expression held, int? value)
    {
        var type = OtherTypeFor(held.Type);
        if (type == held.Type)
        {
            return Compared(comparison, held, Expression.Constant(value, type));
        }

        var hasFraction = PropertyTypes.WithoutNull(type) != typeof(long) && random.Next(3) == 0;
        return Compared(comparison, Expression.Convert(held, type), Expression.Constant(As(type, hasFraction ? value + 0.5m : value), type));
    }

    /// <summary>An id to look for in a lookup: mostly one that some item holds there, as any other finds little.</summary>
    private int IdFor(LookupRelationship lookup, int highest)
    {
        var held = items.Of(lookup.Referencing).SelectMany(entity => items.IdsIn(entity, lookup)).ToList();
        return held.Count > 0 && random.Next(4) > 0 ? random.Pick(held) : random.Next(1, highest + 1);
    }

    /// <summary>A comparison of what an item holds with a value, which now and then stands on the left: 5 &lt; x.Capacity for x.Capacity > 5.</summary>
    private BinaryExpression Compared(ExpressionType comparison, Expression held, Expression value) =>
        random.Next(3) > 0
            ? Expression.MakeBinary(comparison, held, value)
            : Expression.MakeBinary(
                comparison switch
                {
                    ExpressionType.LessThan => ExpressionType.GreaterThan,
                    ExpressionType.LessThanOrEqual => ExpressionType.GreaterThanOrEqual,
                    ExpressionType.GreaterThan => ExpressionType.LessThan,
                    ExpressionType.GreaterThanOrEqual => ExpressionType.LessThanOrEqual,
                    _ => comparison,
                },
                value,
                held);

    private Expression Comparison(Expression from, EntityModel entity)
    {
        // Only one that follows a lookup can be compared with null.
        var (singles, lookups) = (_singles[entity], _singles[entity].OfType<SingleLookupRelationship>().ToList());
        switch (random.Next(10))
        {
            case 0 when lookups.Count > 0:
                var asked = random.Pick(lookups);
                return WithNull(Expression.Property(from, asked.IdProperty is { } id && random.Next(2) == 0 ? id : asked.Navigation));

            case 1 when SeveralOf(entity) is { IdProperty: { } ids } holding:
                return random.Next(4) == 0 && SeveralShownOf(entity).FirstOrDefault() is { } shown
                    ? Expression.Call(typeof(Enumerable), nameof(Enumerable.Any), [typeof(LookupItemValue)], Expression.Property(from, shown))
                    : OneOfSeveral(Expression.Property(from, ids), holding);

            case 8 when SeveralHeldBy(entity).FirstOrDefault() is { } choicesOrPeople:
                return OneOfSeveral(from, entity, choicesOrPeople);

            case 6 when SeveralOf(entity) is { } several:
                return AnyOfSeveral(Expression.Property(from, several.Navigation), several.Referenced);

            // As a careful caller has it: x.Office != null && x.Office.City == "a", or x.Office == null || x.Office.City == "a".
            case 2 when lookups.Count > 0:
                var lookup = random.Pick(lookups);
                var (none, there) = (Expression.Constant(null, lookup.Referenced.ClrType), Related(from, lookup));
                return random.Next(2) == 0
                    ? Expression.AndAlso(Expression.NotEqual(Expression.Property(from, lookup.Navigation), none), there)
                    : Expression.OrElse(Expression.Equal(Expression.Property(from, lookup.Navigation), none), there);

            case 7 when lookups.Any(lookup => LookupsOf(lookup.Referenced).Any()):
                return FurtherRelated(from, random.Pick([.. lookups.Where(lookup => LookupsOf(lookup.Referenced).Any())]));

            case 3 or 4 when singles.Count > 0:
                return Related(from, random.Pick(singles));

            case 5 when lookups.Count > 0:
                return OnOneLookup(from, random.Pick(lookups), random.Next(1, 3));

            default:
                return Comparison(from, entity, random.Pick(ValuesOf(entity)));
        }
    }

    /// <summary>Whether several ids hold one, or one of some, or any at all.</summary>
    private MethodCallExpression OneOfSeveral(Expression ids, MultiLookupRelationship lookup) => OneOfSeveral(ids, () => IdFor(lookup, items.HighestIdOf(lookup.Referenced)));

    /// <summary>The same of several choices, or people.</summary>
    private MethodCallExpression OneOfSeveral(Expression from, EntityModel entity, PropertyInfo several)
    {
        var column = entity.Columns.Single(column => column.Property == several);
        return PropertyTypes.IsIdList(several.PropertyType)
            ? OneOfSeveral(Expression.Property(from, several), () => random.Next(1, 6))
            : OneOfSeveral(Expression.Property(from, several), () => $"{column.ColumnName} {random.Next(1, 6)}");
    }

    private MethodCallExpression OneOfSeveral<T>(Expression several, Func<T> value)
    {
        var one = Expression.Parameter(typeof(T), "one");
        return random.Next(4) switch
        {
            0 => Call(nameof(Enumerable.Any), several),
            1 => Call(nameof(Enumerable.Contains), several, Expression.Constant(value(), typeof(T))),
            2 => Call(nameof(Enumerable.Any), several, Expression.Lambda<Func<T, bool>>(Call(nameof(Enumerable.Contains), Some(), one), one)),
            _ => Call(nameof(Enumerable.Any), Some(), Expression.Lambda<Func<T, bool>>(Call(nameof(Enumerable.Contains), several, one), one)),
        };

        ConstantExpression Some()
        {
            var some = Enumerable.Range(0, random.Next(4)).Select(_ => value());
            return Expression.Constant((MayHaveLongLists && random.Next(20) == 0 ? some.Concat(Enumerable.Range(0, random.Pick(Long)).Select(UnheldLike(typeof(T))!).Cast<T>()) : some).ToArray());
        }

        static MethodCallExpression Call(string method, params Expression[] arguments) => Expression.Call(typeof(Enumerable), method, [typeof(T)], arguments);
    }

    /// <summary>Whether a navigation leads to several items one of which meets a condition on the values it holds itself, or to any at all.</summary>
    private MethodCallExpression AnyOfSeveral(Expression navigation, EntityModel entity)
    {
        if (random.Next(5) == 0)
        {
            return Expression.Call(typeof(Enumerable), nameof(Enumerable.Any), [entity.ClrType], navigation);
        }

        var item = Expression.Parameter(entity.ClrType, "i");
        var condition = Comparison(item, entity, random.Pick(ValuesOf(entity)));
        if (random.Next(3) == 0)
        {
            var other = Comparison(item, entity, random.Pick(ValuesOf(entity)));
            condition = random.Next(2) == 0 ? Expression.AndAlso(condition, other) : Expression.OrElse(condition, other);
        }
        else if (random.Next(4) == 0)
        {
            condition = Guarded(() => Comparison(item, entity, random.Pick(ValuesOf(entity))));
        }
        else if (random.Next(4) == 0)
        {
            condition = OfEachValue(item, entity);
        }

        return Expression.Call(typeof(Enumerable), nameof(Enumerable.Any), [entity.ClrType], navigation, Expression.Lambda(condition, item));
    }

    /// <summary>A comparison of a property of the Entity a Relationship leads to.</summary>
    private Expression Related(Expression from, Relationship related) =>
        Comparison(Expression.Property(from, related.Navigation), related.Referenced, random.Pick(ValuesOf(related.Referenced)));

    /// <summary>
    /// A comparison of a property two or three lookups away, mostly of one that a join filters by. A few of the others have the library refuse the query.
    /// </summary>
    private Expression FurtherRelated(Expression from, SingleLookupRelationship lookup)
    {
        for (var steps = random.Next(1, 3); steps > 0 && LookupsOf(lookup.Referenced).ToList() is { Count: > 0 } next; steps--)
        {
            (from, lookup) = (Expression.Property(from, lookup.Navigation), random.Pick(next));
        }

        var texts = lookup.Referenced.Columns.Where(column => RandomItems.TypeOf(column) is FieldType.Text).Select(column => column.Property).ToList();
        return random.Next(20) == 0
            ? Related(from, lookup)
            : Comparison(Expression.Property(from, lookup.Navigation), lookup.Referenced, random.Pick(texts));
    }

    private IEnumerable<SingleLookupRelationship> LookupsOf(EntityModel entity) => _singles[entity].OfType<SingleLookupRelationship>();

    /// <summary>A comparison of a property with a value that some item holds in it.</summary>
    private Expression Comparison(Expression from, EntityModel entity, PropertyInfo property)
    {
        // As a condition that is shared between Entities reads it.
        var isShared = property.Name == nameof(ITitled.Title) && random.Next(5) == 0;
        var value = isShared ? Expression.Property(Expression.Convert(from, typeof(ITitled)), nameof(ITitled.Title)) : Value(from, property);
        if (PropertyTypes.IsFieldValue(value.Type))
        {
            return WithNull(value);
        }

        // A bool is a condition by itself.
        if (value.Type == typeof(bool) && random.Next(2) == 0)
        {
            return value;
        }

        var held = Enumerable.Range(0, random.Next(1, 5)).Select(_ => property.GetValue(random.Pick(items.Of(entity)))).ToArray();
        if (property.PropertyType == typeof(string) && random.Next(12) == 0)
        {
            held[0] = random.Pick(Blank);
        }

        if (random.Next(4) == 0)
        {
            var isOneOf = OneOf(held, value);
            return random.Next(2) == 0 ? isOneOf : Expression.Not(isOneOf);
        }

        var isOrdered = property == entity.IdProperty || entity.FindLookupByIdProperty(property.Name) is not null
            || entity.Columns.Any(column => column.Property == property && IsOrdered(column));
        return held[0] switch
        {
            null => WithNull(value),
            string text when random.Next(2) == 0 && !IsNumber(text) =>
                WithPart(value, Blank.Contains(text) || random.Next(12) == 0 ? " " : text),

            // C# compares enums by their numbers.
            Enum choice => Compared(
                random.Pick(Equalities), Expression.Convert(value, typeof(int?)), Expression.Constant(Convert.ToInt32(choice, CultureInfo.InvariantCulture), typeof(int?))),

            // SharePoint keeps whole seconds, but a query may ask for what is before or after a part of one.
            DateTime instant when random.Next(2) == 0 => Compared(
                random.Pick(Inequalities), value, Expression.Constant(instant.AddMilliseconds(random.Next(4) == 0 ? 500 : 0), value.Type)),
            int number => ComparedAsAnother(random.Pick(isOrdered && random.Next(2) == 0 ? Inequalities : Equalities), value, number),
            var one => Compared(random.Pick(isOrdered && random.Next(2) == 0 ? Inequalities : Equalities), value, Expression.Constant(one, value.Type)),
        };
    }

    /// <summary>Whether a formula has given a number, which a property has as text. SharePoint does not look for a part of it, as the guide says.</summary>
    private static bool IsNumber(object? held) => held is string text && double.TryParse(text, CultureInfo.InvariantCulture, out _);

    private BinaryExpression WithNull(Expression value) => Compared(random.Pick(Equalities), value, Expression.Constant(null, value.Type));

    /// <summary>Texts of white space that no item is read as, but that a search box may hold.</summary>
    private static readonly string[] Blank = [" ", " \t"];

    private MethodCallExpression WithPart(Expression text, string held)
    {
        if (held == " ")
        {
            return Expression.Call(text, random.Next(4) == 0 ? nameof(string.StartsWith) : nameof(string.Contains), null, Expression.Constant(held));
        }

        held = held.TrimEnd(); // Or the part may be nothing but spaces, and then nothing at all.
        var at = random.Next(1, held.Length);
        return random.Next(2) == 0
            ? Expression.Call(text, nameof(string.StartsWith), null, Expression.Constant(held[..at].Trim()))
            : Expression.Call(text, nameof(string.Contains), null, Expression.Constant(held[at..].Trim()));
    }

    /// <summary>
    /// What a selector reads, some navigations away: a value, the id of what they lead to, whether they lead on, or an Entity whole,
    /// or several, or any of these of each of several, or of the first. Each is fetched in a way of its own, and is as likely as the others.
    /// </summary>
    private Expression Read(Expression from, EntityModel entity)
    {
        for (var steps = random.Pick(Steps); steps > 0 && _singles[entity].Count > 0; steps--)
        {
            var next = random.Pick(_singles[entity]);
            (from, entity) = (Expression.Property(from, next.Navigation), next.Referenced);
        }

        if (random.Next(4) == 0 && SeveralOf(entity) is { } goneOnFrom)
        {
            var alike = _singles[entity].Where(single => single.Referenced == goneOnFrom.Referenced).ToList();
            var several = Expression.Property(from, goneOnFrom.Navigation);
            return alike.Count > 0 && random.Next(3) == 0
                ? Expression.Call(typeof(Enumerable), nameof(Enumerable.Contains), [goneOnFrom.Referenced.ClrType], several, Expression.Property(from, random.Pick(alike).Navigation))
                : ReadOfSeveral(several, goneOnFrom.Referenced);
        }

        return random.Next(4) switch
        {
            0 => Value(from, entity.IdProperty),
            1 when _singles[entity] is { Count: > 0 } singles => WithNull(Expression.Property(from, random.Pick(singles).Navigation)),

            // The query's own Entity more rarely: then every column of it is read, whatever else the selector names.
            2 when from is not ParameterExpression || random.Next(2) == 0 => from,
            2 when SeveralOf(entity) is { } several => Expression.Property(from, several.Navigation),
            3 when SeveralOf(entity) is { IdProperty: { } ids } && random.Next(4) == 0 => Expression.Property(from, random.Pick([ids, .. SeveralShownOf(entity)])),
            3 when random.Next(4) == 0 && SeveralHeldBy(entity).FirstOrDefault() is { } held => Expression.Property(from, held),
            _ => PartOf(Value(from, random.Pick(ValuesOf(entity)))),
        };
    }

    /// <summary>A part of a value in one of the library's own types, such as the address of a hyperlink, or the value as it is. Any other value is as it is.</summary>
    private Expression PartOf(Expression value) =>
        OwnValueType.Of(value.Type) is not null && random.Next(2) == 0 ? Value(value, random.Pick(value.Type.GetProperties())) : value;

    /// <summary>
    /// What a selector reads of several items: something of each, or of the first, how many of them lack a value, how many different ones they lead
    /// to, what a method of the application's makes of each, which a query cannot see, or something of one of the two that an operator puts together.
    /// </summary>
    private Expression ReadOfSeveral(Expression several, EntityModel entity)
    {
        var (item, type) = (Expression.Parameter(entity.ClrType, "i"), entity.ClrType);
        switch (random.Next(11))
        {
            case 0 or 1:
                return Read(Expression.Call(typeof(Enumerable), nameof(Enumerable.FirstOrDefault), [type], several), entity);

            case 2:
                var nullable = RandomItems.OwnColumnsOf(entity).Select(column => column.Property).Where(property => PropertyTypes.CanBeNull(property.PropertyType)).ToList();
                return Expression.Call(typeof(Enumerable), nameof(Enumerable.Count), [type], several, Expression.Lambda(WithNull(Expression.Property(item, random.Pick(nullable))), item));

            case 3 or 4 when _singles[entity].Count > 0:
                var next = random.Pick(_singles[entity]);
                var led = Expression.Call(typeof(Enumerable), nameof(Enumerable.Select), [type, next.Referenced.ClrType], several, Expression.Lambda(Expression.Property(item, next.Navigation), item));
                var different = Expression.Call(typeof(Enumerable), nameof(Enumerable.Distinct), [next.Referenced.ClrType], led);
                return Expression.Call(typeof(Enumerable), nameof(Enumerable.Count), [next.Referenced.ClrType], different);

            case 5:
                var unseen = describe.Method.CreateDelegate(typeof(Func<,>).MakeGenericType(type, typeof(string)), describe.Target);
                return Expression.Call(typeof(Enumerable), nameof(Enumerable.Select), [type, typeof(string)], several, Expression.Constant(unseen));

            // The two have the same class, so that does not tell which of them something is read of.
            case 6 when _singles[entity].Count > 0 && SeveralOf(entity) is { } more:
                var gone = Expression.Parameter(more.Referenced.ClrType, "n");
                var goOn = Expression.Lambda(typeof(Func<,>).MakeGenericType(type, typeof(IEnumerable<>).MakeGenericType(gone.Type)), Expression.Property(item, more.Navigation), item);
                return ReadOfTwo(nameof(Enumerable.SelectMany), gone.Type, several, goOn, (Expression.Parameter(type, "i"), entity), (gone, more.Referenced));

            // Nothing is read of a key that is not there: C# would throw.
            case 7 when _singles[entity] is { Count: > 0 } singles && random.Pick(singles) is var by && _singles[by.Referenced].Count > 0:
                var (navigation, one) = (Expression.Property(item, by.Navigation), Expression.Parameter(type, "i"));
                var isThere = Expression.Lambda(Expression.NotEqual(Expression.Property(one, by.Navigation), Expression.Constant(null, by.Referenced.ClrType)), one);
                var there = Expression.Call(typeof(Enumerable), nameof(Enumerable.Where), [type], several, isThere);
                var (key, items) = (Expression.Parameter(by.Referenced.ClrType, "k"), Expression.Parameter(typeof(IEnumerable<>).MakeGenericType(type), "s"));
                return ReadOfTwo(nameof(Enumerable.GroupBy), key.Type, there, Expression.Lambda(navigation, item), (key, by.Referenced), (items, null));

            default:
                var read = Read(item, entity);
                return Expression.Call(typeof(Enumerable), nameof(Enumerable.Select), [type, read.Type], several, Expression.Lambda(read, item));
        }
    }

    /// <summary>What a last lambda of an operator reads by a navigation of one of the two that it gets, of which the second may be a group.</summary>
    private MethodCallExpression ReadOfTwo(
        string method, Type between, Expression several, LambdaExpression goOn, (ParameterExpression Item, EntityModel Entity) first, (ParameterExpression Item, EntityModel? Entity) second)
    {
        var (from, entity) = random.Next(2) == 0 && second.Entity is { } other && _singles[other].Count > 0 ? (second.Item, other) : first;
        var next = random.Pick(_singles[entity]);
        var read = Value(Expression.Property(from, next.Navigation), random.Pick(ValuesOf(next.Referenced)));
        return Expression.Call(typeof(Enumerable), method, [goOn.Parameters[0].Type, between, read.Type], several, goOn, Expression.Lambda(read, first.Item, second.Item));
    }

    /// <summary>A property as one reads it: made nullable where it is read through a navigation, which may lead nowhere.</summary>
    private static Expression Value(Expression from, PropertyInfo property)
    {
        var value = Expression.Property(from, property);
        return from is ParameterExpression || PropertyTypes.CanBeNull(property.PropertyType)
            ? value
            : Expression.Convert(value, typeof(Nullable<>).MakeGenericType(property.PropertyType));
    }
}

/// <summary>Adds the parts of a <see cref="RandomQuery"/> that have no expression of their own to a query, or to Entities in memory.</summary>
internal static class RandomQueryExtensions
{
    public static IListQueryable<T> By<T>(this IListQueryable<T> query, IReadOnlyList<(PropertyInfo Property, bool Descending)> orderings)
    {
        var expression = query.Expression;
        for (var i = 0; i < orderings.Count; i++)
        {
            var (property, descending) = orderings[i];
            var method = (i == 0 ? nameof(Queryable.OrderBy) : nameof(Queryable.ThenBy)) + (descending ? "Descending" : "");
            var parameter = Expression.Parameter(typeof(T), "x");
            var key = Expression.Lambda(Expression.Property(parameter, property), parameter);
            expression = Expression.Call(typeof(Queryable), method, [typeof(T), property.PropertyType], expression, Expression.Quote(key));
        }

        return (IListQueryable<T>)query.Provider.CreateQuery<T>(expression);
    }

    /// <summary>
    /// Orders Entities, of which <paramref name="id"/> gives the id, as SharePoint does on a Site in <paramref name="language"/>: by id where the orderings
    /// do not tell.
    /// </summary>
    public static IEnumerable<T> By<T>(
        this IEnumerable<T> entities, IReadOnlyList<(PropertyInfo Property, bool Descending)> orderings, Func<T, int> id, SharePointText language)
    {
        var order = new FieldOrder(language);
        var ordered = entities.OrderBy(_ => 0);
        foreach (var (property, descending) in orderings)
        {
            ordered = descending
                ? ordered.ThenByDescending(entity => property.GetValue(entity), order)
                : ordered.ThenBy(entity => property.GetValue(entity), order);
        }

        return ordered.ThenBy(id);
    }

    /// <summary>Includes what a path leads to: its first navigation with <c>Include</c>, and the others with <c>ThenInclude</c>.</summary>
    public static IListQueryable<T> Include<T>(this IListQueryable<T> query, IReadOnlyList<Relationship> path)
    {
        var expression = query.Expression;
        Type? included = null;
        foreach (var relationship in path)
        {
            var navigation = relationship.Navigation;
            var parameter = Expression.Parameter(included ?? typeof(T), "x");
            var method = included is null
                ? QueryMarkers.IncludeMethod.MakeGenericMethod(typeof(T), navigation.PropertyType)
                : QueryMarkers.ThenIncludeMethod.MakeGenericMethod(typeof(T), included, navigation.PropertyType);
            expression = Expression.Call(method, expression, Expression.Quote(Expression.Lambda(Expression.Property(parameter, navigation), parameter)));
            included = relationship.Referenced.ClrType;
        }

        return (IListQueryable<T>)query.Provider.CreateQuery<T>(expression);
    }
}

/// <summary>The order SharePoint sorts the values of a column in: empty ones first, and text as <see cref="SharePointText"/> compares it.</summary>
internal sealed class FieldOrder(SharePointText language) : IComparer<object?>
{
    public int Compare(object? x, object? y) =>
        x is string left && y is string right ? language.Compare(left, right) : Comparer<object>.Default.Compare(x, y);
}
