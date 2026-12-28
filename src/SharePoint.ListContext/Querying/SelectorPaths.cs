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
    /// <summary>The operators whose result holds no Entities but those of their one source, whatever it takes them as, unless they are given a default of the query.</summary>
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

    /// <summary>
    /// What makes the objects of an anonymous type that a parameter of a lambda stands for. C# has one take the variables of a query expression on after a <c>let</c> or a
    /// second <c>from</c>.
    /// </summary>
    private readonly Dictionary<ParameterExpression, NewExpression> _made = [];

    /// <summary>The Entities that any path can lead to, by their class.</summary>
    private readonly Dictionary<Type, EntityModel> _reachable = Reachable(root);

    /// <summary>The Entity that a path leads to.</summary>
    public EntityModel EntityAt(IReadOnlyList<Relationship> path) => path.Count == 0 ? root : path[^1].Referenced;

    /// <summary>The Entity that an expression is one of, by the path to it or else by its class; <c>null</c> if it is none.</summary>
    public EntityModel? EntityOf(Expression expression) => ToOne(expression) is { } path ? EntityAt(path) : _reachable.GetValueOrDefault(expression.Type);

    /// <summary>
    /// The path to the Entities that an expression yields, empty for the query's own; <c>null</c> for one that yields none, or none of which the
    /// path is known.
    /// </summary>
    public IReadOnlyList<Relationship>? To(Expression expression) =>
        expression switch
        {
            ParameterExpression one => one == parameter ? [] : _items.GetValueOrDefault(one),
            MemberExpression member when PutInto(member) is { } put => To(put),
            MemberExpression { Expression: { } entity } member =>
                ToOne(entity) is { } path && EntityAt(path).FindRelationship(member.Member.Name) is { } relationship ? [.. path, relationship] : null,
            UnaryExpression { NodeType: ExpressionType.Convert or ExpressionType.TypeAs } converted => To(converted.Operand),
            MethodCallExpression call => Through(call),
            _ => null,
        };

    /// <summary>The path to the one Entity that an expression is; <c>null</c> also for a sequence of them.</summary>
    public IReadOnlyList<Relationship>? ToOne(Expression expression) =>
        To(expression) is { } path && expression.Type.IsAssignableFrom(EntityAt(path).ClrType) ? path : null;

    /// <summary>The navigation that a member of an Entity is; <c>null</c> for any other member, also for one of an anonymous type that an Entity was put into.</summary>
    public Relationship? NavigationOf(MemberExpression member) => PutInto(member) is null && To(member) is [.., var navigation] ? navigation : null;

    /// <summary>
    /// The Relationship that a member follows from an Entity of the query to which no path is known, so that it is not known what to fetch;
    /// <c>null</c> for any other member. An Entity from elsewhere, such as a captured list, holds what it holds. One that is taken as a base class or an
    /// interface may be of any class that has it.
    /// </summary>
    public Relationship? FollowedFromUnknown(MemberExpression member) =>
        member.Expression is { } entity && To(entity) is null &&
        _reachable.Values.Where(model => entity.Type.IsAssignableFrom(model.ClrType)).Select(model => model.FindRelationship(member.Member.Name))
            .FirstOrDefault(relationship => relationship is not null) is { } followed && BringsEntity(entity)
            ? followed
            : null;

    /// <summary>Notes what the parameters of all lambdas in the selector stand for, once. It has to be done before what is in them is asked for.</summary>
    /// <param name="body">What the selector gives.</param>
    public void NoteAll(Expression body) => new Noting(this).Visit(body);

    /// <summary>Whether a parameter stands for something of the query: its own item, or what a lambda on something that the selector reads is given.</summary>
    public bool IsOfQuery(ParameterExpression one) => one == parameter || _items.ContainsKey(one);

    /// <summary>Whether a value of a type may hold Entities of the query.</summary>
    public bool MayHoldEntities(Type type) => _reachable.Keys.Any(entity => Holds(type, entity));

    /// <summary>
    /// Whether the lambdas in a call of an operator tell all that it reads of the Entities it is given, once its parameters are noted. If not, it may read
    /// anything of them: by a delegate or a comparer of the application's, in a lambda that gets Entities of which the path is not known, as those
    /// of two collections in a <c>Zip</c>, or by comparing the Entities themselves. An item is one instance only among those read whole, and its
    /// class may compare by any value it holds.
    /// </summary>
    public bool TellsWhatIsRead(MethodCallExpression call) =>
        !Looking.Contains(call.Method.Name)
        && !(Distinguishing.Contains(call.Method.Name) && SourcesOf(call).Any(source => To(source) is { } path && IsEqualByValue(EntityAt(path).ClrType)))
        && !SourcesOf(call).Any(argument => To(argument) is null && MayHoldEntities(argument.Type))
        && LambdasOf(call).SelectMany(lambda => lambda.Parameters).All(one => _items.GetValueOrDefault(one) is not null || !MayHoldEntities(one.Type));

    /// <summary>The Entity that a type says it is, or holds, as <c>List&lt;Topic&gt;</c> does; <c>null</c> for one that does not say, as <c>object</c>.</summary>
    public EntityModel? EntityIn(Type type) =>
        HeldIn(type).Where(held => held != typeof(object)).SelectMany(held => _reachable.Values.Where(entity => held.IsAssignableFrom(entity.ClrType))).FirstOrDefault();

    /// <summary>Whether a value of a type may hold Entities of a class whose instances are equal by what they hold.</summary>
    public bool ComparesByValue(Type type) => _reachable.Keys.Any(entity => Holds(type, entity) && IsEqualByValue(entity));

    /// <summary>
    /// The Entity that a call reads something of, by a lambda that a method makes from the item, as in <c>Where(IsIn(p.Region))</c>: what it reads cannot be told before the
    /// query runs. <c>null</c> if the call has none such, or if the Entity has no navigation that it may go by.
    /// </summary>
    public EntityModel? ReadUnseen(MethodCallExpression call, Expression lambda) =>
        lambda.Type.IsAssignableTo(typeof(LambdaExpression)) && IsOfQuery(lambda) && SourcesOf(call).Any(source => source != lambda && BringsEntity(source))
            ? _reachable.Values.FirstOrDefault(entity => entity.Relationships.Count > 0 && Holds(lambda.Type, entity.ClrType))
            : null;

    /// <summary>Whether a value of a type can be an instance of a class, or hold some: as a sequence, or as anything else made with it as a type argument.</summary>
    public static bool Holds(Type type, Type entity) => HeldIn(type).Any(held => held.IsAssignableFrom(entity));

    /// <summary>A type, and what it holds as its type arguments say.</summary>
    private static IEnumerable<Type> HeldIn(Type type)
    {
        var (seen, next) = (new HashSet<Type>(), new Stack<Type>([type]));
        while (next.TryPop(out var held))
        {
            yield return held;

            // A type may be a sequence of itself.
            var inside = held.GetInterfaces().Prepend(held).SelectMany(one => one.GetGenericArguments());
            foreach (var argument in inside.Where(seen.Add))
            {
                next.Push(argument);
            }
        }
    }

    /// <summary>What a call takes its Entities from: the object it is called on and its arguments, but for lambdas.</summary>
    public static IEnumerable<Expression> SourcesOf(MethodCallExpression call) =>
        (call.Object is { } instance ? call.Arguments.Prepend(instance) : call.Arguments).Where(argument => LambdaIn(argument) is null);

    /// <summary>The lambdas that a call is given.</summary>
    public static IEnumerable<LambdaExpression> LambdasOf(MethodCallExpression call) => call.Arguments.Select(LambdaIn).OfType<LambdaExpression>();

    /// <summary>Whether a method is one of LINQ's operators, on items in memory or, after <c>AsQueryable</c>, on a query over them.</summary>
    public static bool IsOperator(MethodInfo method) => method.DeclaringType == typeof(Enumerable) || method.DeclaringType == typeof(Queryable);

    /// <summary>Whether a method is one of .NET's, of which it is known how it takes what is missing.</summary>
    public static bool IsOfDotNet(MethodInfo method) =>
        method.DeclaringType?.Namespace is { } name && (name == nameof(System) || name.StartsWith("System.", StringComparison.Ordinal));

    /// <summary>Whether a call is of a method whose lambda says what its result holds, as in <c>p.Topics.Select(t => t.Area)</c>.</summary>
    public static bool Projects(MethodCallExpression call) =>
        IsOperator(call.Method) && call.Method.Name is nameof(Enumerable.Select) or nameof(Enumerable.SelectMany);

    /// <summary>
    /// The lambda that an argument of a call is; <c>null</c> for any other argument. An operator on a query is given it quoted, and runs it as the one on items in
    /// memory does.
    /// </summary>
    public static LambdaExpression? LambdaIn(Expression argument) =>
        argument is UnaryExpression { NodeType: ExpressionType.Quote } quoted ? quoted.Operand as LambdaExpression : argument as LambdaExpression;

    private IReadOnlyList<Relationship>? Through(MethodCallExpression call)
    {
        if (Projects(call))
        {
            return call.Arguments is [_, var selector] && LambdaIn(selector) is { } lambda ? To(lambda.Body) : null;
        }

        // The groups of a GroupBy hold the items too, unless it takes a further lambda to say what they hold. p.Topics[0] is a call of get_Item.
        var passes = IsOperator(call.Method)
            ? Passing.Contains(call.Method.Name) || (call.Method.Name == nameof(Enumerable.GroupBy) && call.Arguments.Count == 2)
            : call is { Object: not null, Method.Name: "get_Item" };
        return passes && !HasDefaultOfQuery(call) ? To(call.Object ?? call.Arguments[0]) : null;
    }

    /// <summary>What a member of an anonymous type was given where that was made; <c>null</c> for any other member.</summary>
    private Expression? PutInto(MemberExpression member) =>
        member.Expression is { } from && MakerOf(from) is { Members: { } members, Arguments: var given } && members.IndexOf(member.Member) is >= 0 and var at ? given[at] : null;

    /// <summary>What makes the objects of an anonymous type that an expression yields; <c>null</c> if it yields none, or if that is not known.</summary>
    private NewExpression? MakerOf(Expression expression) =>
        expression switch
        {
            NewExpression { Members: not null } made => made,
            ParameterExpression one => _made.GetValueOrDefault(one),
            MemberExpression member => PutInto(member) is { } put ? MakerOf(put) : null,
            MethodCallExpression call when Projects(call) || (IsOperator(call.Method) && call.Method.Name is nameof(Enumerable.Join) or nameof(Enumerable.GroupJoin)) =>
                LambdasOf(call).LastOrDefault() is { } result ? MakerOf(result.Body) : null,
            MethodCallExpression call when IsOperator(call.Method) && Passing.Contains(call.Method.Name) && !HasDefaultOfQuery(call) => MakerOf(call.Arguments[0]),
            _ => null,
        };

    /// <summary>Whether a call gives an Entity of the query where it finds none, as <c>p.Topics.FirstOrDefault(p.MainTopic)</c> does, which came by another path.</summary>
    private bool HasDefaultOfQuery(MethodCallExpression call) =>
        call.Method.Name is nameof(Enumerable.FirstOrDefault) or nameof(Enumerable.LastOrDefault) or nameof(Enumerable.SingleOrDefault)
        && call.Arguments.Skip(1).Any(argument => argument.Type == call.Type && BringsEntity(argument));

    /// <summary>Whether no Entity that a path leads to fits the type of the expression, as after an <c>OfType</c> of another class, so that it yields none.</summary>
    private bool HoldsNone(Expression expression) => To(expression) is { } path && !Holds(expression.Type, EntityAt(path).ClrType);

    /// <summary>Whether what an expression yields comes from the query, whatever the way.</summary>
    public bool IsOfQuery(Expression expression) => QueryFinder.IsIn(expression, this, isForEntities: false);

    /// <summary>
    /// Whether an Entity that an expression yields may be one of the query. A number or a text brings none along, such as the key by which something is looked up in a
    /// dictionary of the application's.
    /// </summary>
    public bool BringsEntity(Expression expression) => QueryFinder.IsIn(expression, this, isForEntities: true);

    /// <summary>Whether the instances of a class are equal by what they hold, as those of a record are, and not only if they are the same one.</summary>
    private static bool IsEqualByValue(Type entity) =>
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

    /// <summary>What an operator gives a parameter of a lambda, or a sequence of it; <c>null</c> where that is not one expression.</summary>
    /// <param name="call">The call of the operator.</param>
    /// <param name="lambda">The lambda, which it is called with.</param>
    /// <param name="at">Which of the parameters.</param>
    private static Expression? GivenTo(MethodCallExpression call, LambdaExpression lambda, int at)
    {
        var (source, arguments) = (call.Object ?? call.Arguments[0], call.Arguments);
        return call.Method.Name switch
        {
            nameof(Enumerable.SelectMany) when lambda == LambdaAt(2) => at == 0 ? source : LambdaAt(1)?.Body,

            // The key, and the items or what a lambda before it makes of them.
            nameof(Enumerable.GroupBy) when lambda.Parameters.Count == 2 && at == 0 => LambdaAt(1)?.Body,
            nameof(Enumerable.GroupBy) when lambda.Parameters.Count == 2 => lambda == LambdaAt(2) ? source : LambdaAt(2)?.Body,
            nameof(Enumerable.Zip) => arguments[at],

            // The key of the one, the key of the other, and what is made of both. The last three are not in every .NET.
            nameof(Enumerable.Join) or nameof(Enumerable.GroupJoin) or "LeftJoin" or "RightJoin" or "FullJoin" =>
                lambda == LambdaAt(2) || (lambda != LambdaAt(3) && at == 0) ? source : arguments[1],
            nameof(Enumerable.Aggregate) or "AggregateBy" when lambda.Parameters.Count == 2 => at == 1 ? source : null,

            // What has been added up so far, a key, or an item of either of two.
            nameof(Enumerable.Aggregate) or nameof(Enumerable.UnionBy) => null,
            "AggregateBy" when lambda != LambdaAt(1) => null,
            _ => at == 0 ? source : null,
        };

        LambdaExpression? LambdaAt(int argument) => argument < arguments.Count ? LambdaIn(arguments[argument]) : null;
    }

    /// <summary>
    /// Goes through a selector from the outside in, and notes what the parameters of a lambda stand for before it goes on into that. To tell it later, for each
    /// expression that asks, would go through all before it again every time.
    /// </summary>
    private sealed class Noting(SelectorPaths paths) : ExpressionVisitor
    {
        protected override Expression VisitMethodCall(MethodCallExpression node)
        {
            var sources = SourcesOf(node).ToList();
            sources.ForEach(source => Visit(source));
            var comesFromQuery = sources.Exists(paths.IsOfQuery);

            // A method of the application's can give no Entities but those that it gets, which may all be of one source.
            var theOnly = sources.Where(source => paths.To(source) is not null).ToList() is [var only] ? only : null;
            foreach (var lambda in LambdasOf(node))
            {
                for (var at = 0; at < lambda.Parameters.Count; at++)
                {
                    if (comesFromQuery)
                    {
                        Note(lambda.Parameters[at], IsOperator(node.Method) ? GivenTo(node, lambda, at) : theOnly);
                    }
                }

                Visit(lambda.Body);
            }

            return node;
        }

        /// <summary>Notes what a parameter stands for, unless that is not of the query, as an item of a list of the application's.</summary>
        /// <param name="one">The parameter.</param>
        /// <param name="given">What holds what the parameter gets; <c>null</c> if that cannot be told.</param>
        private void Note(ParameterExpression one, Expression? given)
        {
            if (given is not null && paths.MakerOf(given) is { } maker)
            {
                paths._made[one] = maker;
            }

            if (given is null)
            {
                paths._items[one] = null;
            }
            else if (IsEntity(one.Type) ? paths.BringsEntity(given) : paths.IsOfQuery(given))
            {
                var path = paths.To(given);

                // The lambda is never run where the one source holds none that fits it.
                paths._items[one] = path is not null && (Holds(one.Type, paths.EntityAt(path).ClrType) || paths.HoldsNone(given)) ? path : null;
            }
        }

        private bool IsEntity(Type type) => type != typeof(object) && paths._reachable.Keys.Any(type.IsAssignableFrom);
    }

    /// <summary>
    /// Finds the selector's parameter, or an item of the query, in what an expression is made from. A lambda that yields no Entity, such as a
    /// condition, only chooses among those that are there.
    /// </summary>
    private sealed class QueryFinder(SelectorPaths paths, bool isForEntities) : ExpressionVisitor
    {
        private bool _isFound;

        public static bool IsIn(Expression expression, SelectorPaths paths, bool isForEntities)
        {
            var finder = new QueryFinder(paths, isForEntities);
            finder.Visit(expression);
            return finder._isFound;
        }

        public override Expression? Visit(Expression? node) =>
            node is null || _isFound || paths.HoldsNone(node) || (isForEntities && IsPlain(node.Type)) ? node : base.Visit(node);

        protected override Expression VisitParameter(ParameterExpression node)
        {
            _isFound |= paths._items.ContainsKey(node) || paths.To(node) is not null;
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

        private bool IsPlain(Type type) => (type.IsValueType || type == typeof(string)) && !paths.MayHoldEntities(type);
    }
}
