using System.Linq.Expressions;
using System.Reflection;
using SharePoint.Lists.Modeling;

namespace SharePoint.Lists.Querying;

/// <summary>
/// Tells which Entities the expressions in a <c>Select</c> selector yield, by the navigation path that leads to them from the query's own. An
/// expression yields Entities if it is one, as <c>p.Topics.First()</c> is, or a sequence of them, as <c>p.Topics.Where(...)</c> is.
/// </summary>
/// <param name="root">The Entity that the selector selects from.</param>
/// <param name="parameter">The selector's parameter.</param>
internal sealed class SelectorPaths(EntityModel root, ParameterExpression parameter)
{
    /// <summary>The operators whose result holds no Entities but those of their one source, whatever it takes them as.</summary>
    private static readonly HashSet<string> Passing =
    [
        nameof(Enumerable.AsEnumerable), nameof(Queryable.AsQueryable), nameof(Enumerable.Cast), nameof(Enumerable.OfType), nameof(Enumerable.ToList), nameof(Enumerable.ToArray), nameof(Enumerable.ToHashSet),
        nameof(Enumerable.Where), nameof(Enumerable.Distinct), nameof(Enumerable.DistinctBy), nameof(Enumerable.Reverse), nameof(Enumerable.Chunk),
        nameof(Enumerable.OrderBy), nameof(Enumerable.OrderByDescending), nameof(Enumerable.ThenBy), nameof(Enumerable.ThenByDescending),
        nameof(Enumerable.Take), nameof(Enumerable.TakeLast), nameof(Enumerable.TakeWhile), nameof(Enumerable.Skip), nameof(Enumerable.SkipLast), nameof(Enumerable.SkipWhile),
        nameof(Enumerable.First), nameof(Enumerable.FirstOrDefault), nameof(Enumerable.Last), nameof(Enumerable.LastOrDefault), nameof(Enumerable.Single),
        nameof(Enumerable.SingleOrDefault), nameof(Enumerable.ElementAt), nameof(Enumerable.ElementAtOrDefault), nameof(Enumerable.MinBy), nameof(Enumerable.MaxBy),
    ];

    /// <summary>The operators that look for an Entity among others, which may have come by another path.</summary>
    private static readonly HashSet<string> Looking = [nameof(Enumerable.Contains), nameof(Enumerable.SequenceEqual)];

    /// <summary>The operators that tell the Entities of their source apart.</summary>
    private static readonly HashSet<string> Distinguishing = [nameof(Enumerable.Distinct), nameof(Enumerable.ToHashSet)];

    /// <summary>What each parameter of a lambda on Entities of the query stands for: some of those a path leads to, or <c>null</c> where that is not known.</summary>
    private readonly Dictionary<ParameterExpression, IReadOnlyList<Relationship>?> _items = [];

    /// <summary>The Entities that any path can lead to, by their class.</summary>
    private readonly Dictionary<Type, EntityModel> _reachable = Reachable(root);

    /// <summary>The Entity that a path leads to.</summary>
    public EntityModel EntityAt(IReadOnlyList<Relationship> path) => path.Count == 0 ? root : path[^1].Referenced;

    /// <summary>
    /// The path to the Entities that an expression yields, empty for the query's own; <c>null</c> for one that yields none, or none of which the
    /// path is known.
    /// </summary>
    public IReadOnlyList<Relationship>? To(Expression expression) =>
        expression switch
        {
            ParameterExpression one => one == parameter ? [] : _items.GetValueOrDefault(one),
            MemberExpression { Expression: { } entity } member =>
                ToOne(entity) is { } path && EntityAt(path).FindRelationship(member.Member.Name) is { } relationship ? [.. path, relationship] : null,
            UnaryExpression { NodeType: ExpressionType.Convert or ExpressionType.TypeAs } converted => To(converted.Operand),
            MethodCallExpression call => Through(call),
            _ => null,
        };

    /// <summary>The path to the one Entity that an expression is; <c>null</c> also for a sequence of them.</summary>
    public IReadOnlyList<Relationship>? ToOne(Expression expression) =>
        To(expression) is { } path && expression.Type.IsAssignableFrom(EntityAt(path).ClrType) ? path : null;

    /// <summary>
    /// The Relationship that a member follows from an Entity of the query to which no path is known, so that it is not known what to fetch;
    /// <c>null</c> for any other member. An Entity from elsewhere, such as a captured list, holds what it holds. One that is taken as a base class or an
    /// interface may be of any class that has it.
    /// </summary>
    public Relationship? FollowedFromUnknown(MemberExpression member) =>
        member.Expression is { } entity && To(entity) is null &&
        _reachable.Values.Where(model => entity.Type.IsAssignableFrom(model.ClrType)).Select(model => model.FindRelationship(member.Member.Name))
            .FirstOrDefault(relationship => relationship is not null) is { } followed && IsOfQuery(entity)
            ? followed
            : null;

    /// <summary>Notes what the parameters of the lambdas in a call stand for. It has to be done before what is in them is asked for.</summary>
    public void Enter(MethodCallExpression call)
    {
        var sources = SourcesOf(call).ToList();
        var known = sources.Select(To).OfType<IReadOnlyList<Relationship>>().ToList();
        var isOfQuery = known.Count > 0 || sources.Exists(IsOfQuery);
        var isNeverRun = sources is [var only] && HoldsNone(only);
        foreach (var one in LambdasOf(call).SelectMany(lambda => lambda.Parameters))
        {
            if (isNeverRun)
            {
                _items[one] = To(sources[0]);
            }
            else if (known is [var path] && Holds(one.Type, EntityAt(path).ClrType))
            {
                _items[one] = path;
            }
            else if (isOfQuery)
            {
                _items[one] = null;
            }
        }
    }

    /// <summary>Whether a parameter stands for something of the query: its own item, or what a lambda on something that the selector reads is given.</summary>
    public bool IsOfQuery(ParameterExpression one) => one == parameter || _items.ContainsKey(one);

    /// <summary>Whether a value of a type may hold Entities of the query.</summary>
    public bool MayHoldEntities(Type type) => _reachable.Keys.Any(entity => Holds(type, entity));

    /// <summary>
    /// Whether the lambdas in a call of an operator tell all that it reads of the Entities it is given, once the call is entered. If not, it may read
    /// anything of them: by a delegate or a comparer of the application's, in a lambda that gets Entities of which the path is not known, as those
    /// of two collections in a <c>Zip</c>, or by comparing the Entities themselves. An item is one instance only among those read whole, and its
    /// class may compare by any value it holds.
    /// </summary>
    public bool TellsWhatIsRead(MethodCallExpression call) =>
        !Looking.Contains(call.Method.Name)
        && !(Distinguishing.Contains(call.Method.Name) && SourcesOf(call).Any(source => To(source) is { } path && ComparesByValue(EntityAt(path).ClrType)))
        && !SourcesOf(call).Any(argument => To(argument) is null && MayHoldEntities(argument.Type))
        && LambdasOf(call).SelectMany(lambda => lambda.Parameters).All(one => _items.GetValueOrDefault(one) is not null || !MayHoldEntities(one.Type));

    /// <summary>Whether a value of a type can be an instance of a class, or hold some: as a sequence, or as anything else made with it as a type argument.</summary>
    public static bool Holds(Type type, Type entity)
    {
        var (seen, next) = (new HashSet<Type>(), new Stack<Type>([type]));
        while (next.TryPop(out var held))
        {
            if (held.IsAssignableFrom(entity))
            {
                return true;
            }

            // A type may be a sequence of itself.
            var inside = held.GetInterfaces().Prepend(held).SelectMany(one => one.GetGenericArguments());
            foreach (var argument in inside.Where(seen.Add))
            {
                next.Push(argument);
            }
        }

        return false;
    }

    /// <summary>What a call takes its Entities from: the object it is called on and its arguments, but for lambdas.</summary>
    public static IEnumerable<Expression> SourcesOf(MethodCallExpression call) =>
        (call.Object is { } instance ? call.Arguments.Prepend(instance) : call.Arguments).Where(argument => LambdaIn(call, argument) is null);

    /// <summary>The lambdas that a call is given.</summary>
    public static IEnumerable<LambdaExpression> LambdasOf(MethodCallExpression call) => call.Arguments.Select(argument => LambdaIn(call, argument)).OfType<LambdaExpression>();

    /// <summary>Whether a method is one of LINQ's operators, on items in memory or, after <c>AsQueryable</c>, on a query over them.</summary>
    public static bool IsOperator(MethodInfo method) => method.DeclaringType == typeof(Enumerable) || method.DeclaringType == typeof(Queryable);

    /// <summary>Whether a call is of a method whose lambda says what its result holds, as in <c>p.Topics.Select(t => t.Area)</c>.</summary>
    public static bool Projects(MethodCallExpression call) =>
        IsOperator(call.Method) && call.Method.Name is nameof(Enumerable.Select) or nameof(Enumerable.SelectMany);

    /// <summary>
    /// The lambda that an argument of a call is; <c>null</c> for any other argument. An operator on a query is given it quoted, and runs it as the one on items in
    /// memory does. What a method of the application's does with a quoted lambda is not known: it may read a name from it, and never run it.
    /// </summary>
    public static LambdaExpression? LambdaIn(MethodCallExpression call, Expression argument) =>
        argument is UnaryExpression { NodeType: ExpressionType.Quote } quoted && IsOperator(call.Method) ? quoted.Operand as LambdaExpression : argument as LambdaExpression;

    private IReadOnlyList<Relationship>? Through(MethodCallExpression call)
    {
        if (Projects(call))
        {
            Enter(call);
            return call.Arguments is [_, var selector] && LambdaIn(call, selector) is { } lambda ? To(lambda.Body) : null;
        }

        // The groups of a GroupBy hold the items too, unless it takes a further lambda to say what they hold. p.Topics[0] is a call of get_Item.
        var passes = IsOperator(call.Method)
            ? Passing.Contains(call.Method.Name) || (call.Method.Name == nameof(Enumerable.GroupBy) && call.Arguments.Count == 2)
            : call is { Object: not null, Method.Name: "get_Item" };
        return passes ? To(call.Object ?? call.Arguments[0]) : null;
    }

    /// <summary>Whether no Entity that a path leads to fits the type of the expression, as after an <c>OfType</c> of another class, so that it yields none.</summary>
    private bool HoldsNone(Expression expression) => To(expression) is { } path && !Holds(expression.Type, EntityAt(path).ClrType);

    /// <summary>Whether what an expression yields comes from the query, whatever the way.</summary>
    private bool IsOfQuery(Expression expression)
    {
        var finder = new QueryFinder(this);
        finder.Visit(expression);
        return finder.IsFound;
    }

    /// <summary>Whether the instances of a class are equal by what they hold, as those of a record are, and not only if they are the same one.</summary>
    private static bool ComparesByValue(Type entity) =>
        entity.GetMethod(nameof(Equals), [typeof(object)])!.DeclaringType != typeof(object) || entity.IsAssignableTo(typeof(IEquatable<>).MakeGenericType(entity));

    private static Dictionary<Type, EntityModel> Reachable(EntityModel root)
    {
        var reached = new Dictionary<Type, EntityModel> { [root.ClrType] = root };
        var next = new Queue<EntityModel>([root]);
        while (next.TryDequeue(out var entity))
        {
            foreach (var referenced in entity.Relationships.Select(relationship => relationship.Referenced).Where(referenced => reached.TryAdd(referenced.ClrType, referenced)))
            {
                next.Enqueue(referenced);
            }
        }

        return reached;
    }

    /// <summary>
    /// Finds the selector's parameter, or an item of the query, in what an expression is made from. A lambda that yields no Entity, such as a
    /// condition, only chooses among those that are there.
    /// </summary>
    private sealed class QueryFinder(SelectorPaths paths) : ExpressionVisitor
    {
        public bool IsFound { get; private set; }

        public override Expression? Visit(Expression? node) => node is null || paths.HoldsNone(node) ? node : base.Visit(node);

        protected override Expression VisitParameter(ParameterExpression node)
        {
            IsFound |= paths._items.ContainsKey(node) || paths.To(node) is not null;
            return node;
        }

        protected override Expression VisitLambda<T>(Expression<T> node)
        {
            if (paths.MayHoldEntities(node.Body.Type))
            {
                Visit(node.Body);
            }

            return node;
        }
    }
}
