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
        [nameof(Equals), nameof(Enumerable.Contains), nameof(List<int>.IndexOf), nameof(Enumerable.SequenceEqual), nameof(Enumerable.Except), nameof(Enumerable.Intersect)];

    /// <summary>Why a comparison is refused, and what to write instead; <c>null</c> if it is not. A class with an operator of its own says itself what is the same.</summary>
    public string? RefusalOf(BinaryExpression comparison) =>
        comparison is { NodeType: ExpressionType.Equal or ExpressionType.NotEqual, Method: null } ? RefusalOf(comparison, [comparison.Left, comparison.Right]) : null;

    /// <summary>Why a call is refused, and what to write instead; <c>null</c> if it is not. A comparer of the application's says itself what is the same, and so does a class that compares by what it holds.</summary>
    public string? RefusalOf(MethodCallExpression call)
    {
        var compared = SelectorPaths.SourcesOf(call).ToList();
        return Comparing.Contains(call.Method.Name) && SelectorPaths.IsOfDotNet(call.Method) && !compared.Exists(one => IsComparer(one.Type) || paths.ComparesByValue(MemberPath.WithoutCasts(one).Type))
            ? RefusalOf(call, compared)
            : null;
    }

    private string? RefusalOf(Expression comparison, IEnumerable<Expression> compared)
    {
        var all = compared.Select(MemberPath.WithoutCasts).ToList();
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

    private static bool IsComparer(Type type) => type.GetInterfaces().Prepend(type).Any(one => one.IsGenericType && one.GetGenericTypeDefinition() == typeof(IEqualityComparer<>));

    /// <summary>Whether an expression is <c>null</c>, as far as can be told before the query runs.</summary>
    private static bool IsNull(Expression node) =>
        !ParameterFinder.IsIn(node) && Expression.Lambda<Func<object?>>(Expression.Convert(node, typeof(object))).Compile(preferInterpretation: true)() is null;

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
