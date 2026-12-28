using System.Collections;
using System.Linq.Expressions;

namespace SharePoint.Lists.Querying;

/// <summary>
/// Finds where a <c>Select</c> compares an Entity of the query with one from elsewhere, such as one that the application has read before. A query makes instances of its own, so C#
/// would never find them the same, also where it is the same item.
/// </summary>
/// <param name="paths">Tells what comes from the query.</param>
internal sealed class ComparedEntities(SelectorPaths paths)
{
    /// <summary>The methods of .NET's that look for an Entity, or compare some with others.</summary>
    private static readonly HashSet<string> Comparing =
    [
        nameof(Equals), nameof(ReferenceEquals), nameof(Enumerable.Contains), nameof(List<int>.IndexOf), nameof(Enumerable.SequenceEqual), nameof(Enumerable.Except),
        nameof(Enumerable.Intersect), nameof(Enumerable.Union), nameof(HashSet<int>.Overlaps), nameof(HashSet<int>.SetEquals), nameof(HashSet<int>.IsSubsetOf),
        nameof(HashSet<int>.IsSupersetOf),
    ];

    /// <summary>Those that look something up by a key. What they are given besides, to return where there is none, is not compared.</summary>
    private static readonly HashSet<string> LookingUp =
        [nameof(Dictionary<int, int>.ContainsKey), nameof(Dictionary<int, int>.TryGetValue), nameof(CollectionExtensions.GetValueOrDefault), "get_Item"];

    /// <summary>The operators that match the items of two sources by a key, which a lambda gives of each. The last three are not in every .NET.</summary>
    private static readonly HashSet<string> Joining = [nameof(Enumerable.Join), nameof(Enumerable.GroupJoin), "LeftJoin", "RightJoin", "FullJoin"];

    /// <summary>Why a comparison is refused, and what to write instead; <c>null</c> if it is not. A class with an operator of its own says itself what is the same.</summary>
    public string? RefusalOf(BinaryExpression comparison) =>
        comparison is { NodeType: ExpressionType.Equal or ExpressionType.NotEqual, Method: null } ? RefusalOf(comparison, [comparison.Left, comparison.Right]) : null;

    /// <summary>Why a call is refused, and what to write instead; <c>null</c> if it is not. A comparer of the application's says itself what is the same, and so does a class that compares by what it holds.</summary>
    public string? RefusalOf(MethodCallExpression call)
    {
        var compared = ComparedBy(call).Select(WithoutCasts).ToList();
        if (!SelectorPaths.IsOfDotNet(call.Method) || (call.Method.Name != nameof(ReferenceEquals) && compared.Exists(one => paths.ComparesByValue(one.Type))))
        {
            return null;
        }

        return RefusalOf(call, compared) is { } reason && !HasComparer(call) ? reason : null;
    }

    /// <summary>What a method compares; nothing if it compares none.</summary>
    private static IEnumerable<Expression> ComparedBy(MethodCallExpression call) => call.Method.Name switch
    {
        var name when Comparing.Contains(name) => SelectorPaths.SourcesOf(call),
        var name when LookingUp.Contains(name) => SelectorPaths.SourcesOf(call).Take(2),
        var name when Joining.Contains(name) => SelectorPaths.LambdasOf(call).Take(2).Select(key => key.Body),
        _ => [],
    };

    private string? RefusalOf(Expression comparison, IEnumerable<Expression> compared)
    {
        var all = compared.Select(WithoutCasts).ToList();
        if (all.Find(IsOnlyOfQuery) is not { } own || !all.Exists(IsFromElsewhere))
        {
            return null;
        }

        var (code, entity) = (SelectorCode.Of(own), paths.To(own) is { } path ? paths.EntityAt(path) : paths.EntityIn(own.Type)!);
        var id = entity.IdProperty.Name;
        return $"The projection compares '{code}' with an Entity which is not of the query, in '{SelectorCode.Of(comparison)}'. A query makes instances of its own, so they are never the " +
            $"same one, even for the same item. Compare the ids, as in {(own.Type.IsAssignableFrom(entity.ClrType) ? $"{code}.{id} == id" : $"{code}.Any(x => x.{id} == id)")}.";
    }

    /// <summary>Whether an expression yields Entities of the query, and none that the selector puts in the place of one that is not there, as with <c>??</c>.</summary>
    private bool IsOnlyOfQuery(Expression node) => paths.EntityIn(node.Type) is not null && paths.BringsEntity(node) && !ElsewhereFinder.IsIn(node, paths);

    /// <summary>Whether an expression yields Entities that are not of the query. A variable that holds <c>null</c> yields none.</summary>
    private bool IsFromElsewhere(Expression node) =>
        (node.Type == typeof(object) || paths.EntityIn(node.Type) is not null) && !paths.BringsEntity(node) && !IsNull(node);

    /// <summary>An expression as it was before it was taken as another type. C# takes an array as a <c>ReadOnlySpan</c> to look for something in it.</summary>
    private static Expression WithoutCasts(Expression node) =>
        MemberPath.WithoutCasts(node) is var cast && cast is MethodCallExpression { Method: { Name: "op_Implicit", ReturnType.IsByRefLike: true }, Arguments: [var span] } ? WithoutCasts(span) : cast;

    /// <summary>Whether a call goes by a comparer of the application's: one that it is given, or that the set or the dictionary was made with that it looks in.</summary>
    private static bool HasComparer(MethodCallExpression call)
    {
        if (SelectorPaths.SourcesOf(call).Any(IsComparerOfApplication))
        {
            return true;
        }

        // An operator on several sources, such as Except, goes by none that they were made with.
        if (call.Object is null && call.Method.Name != nameof(Enumerable.Contains) && !LookingUp.Contains(call.Method.Name))
        {
            return false;
        }

        var among = WithoutCasts(call.Object ?? call.Arguments[0]);
        return ParameterFinder.IsIn(among)
            ? among is MethodCallExpression made && made.Arguments.Any(IsComparerOfApplication)
            : ValueOf(among) is IEnumerable collection && ComparerOf(collection) is { } comparer && !IsOfDotNet(comparer);
    }

    private static bool IsComparerOfApplication(Expression argument) =>
        IsComparer(argument.Type) && (ParameterFinder.IsIn(argument) || (ValueOf(argument) is { } comparer && !IsOfDotNet(comparer)));

    /// <summary>What a set or a dictionary compares its keys by; <c>null</c> for any other collection.</summary>
    private static object? ComparerOf(IEnumerable collection) =>
        (collection.GetType().GetProperty("Comparer") ?? collection.GetType().GetProperty("KeyComparer"))?.GetValue(collection);

    /// <summary>Whether a comparer is the one that .NET takes where it is given none.</summary>
    private static bool IsOfDotNet(object comparer) =>
        EqualityComparersOf(comparer.GetType()).Any(one => comparer.Equals(typeof(EqualityComparer<>).MakeGenericType(one.GetGenericArguments()).GetProperty(nameof(EqualityComparer<int>.Default))!.GetValue(null)));

    private static bool IsComparer(Type type) => EqualityComparersOf(type).Any();

    private static IEnumerable<Type> EqualityComparersOf(Type type) =>
        type.GetInterfaces().Prepend(type).Where(one => one.IsGenericType && one.GetGenericTypeDefinition() == typeof(IEqualityComparer<>));

    /// <summary>Whether an expression is <c>null</c>, as far as can be told before the query runs.</summary>
    private static bool IsNull(Expression node) => !ParameterFinder.IsIn(node) && ValueOf(node) is null;

    /// <summary>What an expression gives that takes nothing from the items.</summary>
    private static object? ValueOf(Expression node) => Expression.Lambda<Func<object?>>(Expression.Convert(node, typeof(object))).Compile(preferInterpretation: true)();

    /// <summary>Finds what is not of the query among the Entities that an expression may yield.</summary>
    private sealed class ElsewhereFinder(SelectorPaths paths) : ExpressionVisitor
    {
        private bool _isFound;

        public static bool IsIn(Expression node, SelectorPaths paths)
        {
            var finder = new ElsewhereFinder(paths);
            finder.Visit(node);
            return finder._isFound;
        }

        public override Expression? Visit(Expression? node)
        {
            if (node is null or ConstantExpression { Value: null } or DefaultExpression)
            {
                return node;
            }

            // What a method of the application's returns may be anything.
            _isFound |= node is InvocationExpression || (node is MethodCallExpression call && !SelectorPaths.IsOfDotNet(call.Method))
                || (paths.EntityIn(node.Type) is not null && !paths.BringsEntity(node));
            return _isFound ? node : base.Visit(node);
        }

        /// <summary>One that yields no Entity only chooses.</summary>
        protected override Expression VisitLambda<T>(Expression<T> node)
        {
            if (paths.EntityIn(node.Body.Type) is not null)
            {
                Visit(node.Body);
            }

            return node;
        }
    }

    /// <summary>Finds a parameter of a lambda, whose value only the items tell.</summary>
    private sealed class ParameterFinder : ExpressionVisitor
    {
        private bool _isFound;

        public static bool IsIn(Expression node)
        {
            var finder = new ParameterFinder();
            finder.Visit(node);
            return finder._isFound;
        }

        protected override Expression VisitParameter(ParameterExpression node)
        {
            _isFound = true;
            return node;
        }
    }
}
