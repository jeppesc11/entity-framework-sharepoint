using System.Linq.Expressions;
using System.Reflection;
using SharePoint.Lists.Modeling;
using SharePoint.Lists.Planning;

namespace SharePoint.Lists.Tests.RandomQueries;

/// <summary>
/// Holds what a query with a <c>Select</c> reads against the names in its selector. What that says by one navigation, such as <c>Office.City</c>, is to
/// be read by that one, and not by another that leads to the same List. It knows the selectors that a <see cref="RandomQuery"/> makes, and works the
/// names out by itself, since the library may be wrong in how it does.
/// </summary>
internal sealed class NamedReads : ExpressionVisitor
{
    private readonly EntityModel _root;
    private readonly Dictionary<ParameterExpression, string> _items = [];

    /// <summary>What it names: values, such as <c>Office.City</c>, and the navigations to them.</summary>
    private readonly HashSet<string> _named = [""];

    /// <summary>The navigations to Entities that it returns, or passes on to what may read anything of them. Nothing is said here of what goes on from those.</summary>
    private readonly HashSet<string> _whole = [];

    /// <summary>Those of them that lead to Entities it returns.</summary>
    private readonly HashSet<string> _returned = [];

    /// <summary>Whether what is visited is given to a method, which returns something else.</summary>
    private bool _isPassedOn;

    private NamedReads(EntityModel root, LambdaExpression expression)
    {
        _root = root;
        _items[expression.Parameters[0]] = "";
        Visit(expression.Body);
    }

    /// <summary>
    /// The paths whose last navigation is filled on the Entities that it goes on from: one that is included from Entities the selector returns or passes on, and one
    /// that leads from Entities it returns to others it returns.
    /// </summary>
    /// <param name="root">The Entity that is selected from.</param>
    /// <param name="selector">The selector.</param>
    /// <param name="included">The paths that the query includes.</param>
    public static IReadOnlyList<IReadOnlyList<Relationship>> Filled(EntityModel root, LambdaExpression selector, IReadOnlyList<IReadOnlyList<Relationship>> included)
    {
        var selected = new NamedReads(root, selector);
        var filled = selected._returned.Where(path => path.Length > 0).Select(selected.To).Where(path => selected._returned.Contains(NameOf(path.SkipLast(1)))).ToList();
        var whole = selected._whole.ToHashSet();
        foreach (var path in included.SelectMany(path => Enumerable.Range(1, path.Count).Select(count => path.Take(count).ToList())))
        {
            if (whole.Contains(NameOf(path.SkipLast(1))))
            {
                whole.Add(NameOf(path));
                filled.Add(path);
            }
        }

        return filled;
    }

    /// <summary>Checks that a plan reads nothing that its selector does not name, nor its condition where a join is filtered by it.</summary>
    public static void Check(QueryPlan plan, LambdaExpression selector, LambdaExpression? condition)
    {
        var selected = new NamedReads(plan.Root, selector);
        var filtered = condition is null ? null : new NamedReads(plan.Root, condition);
        var fetched = plan.Keyed.SelectMany(step => step.Selection.Properties.Select(property => (Path: step.Navigation, Property: property)));
        var own = plan.Query?.Selection.Properties.Select(property => (Path: "", Property: property)) ?? [];
        Assert.All(own.Concat(fetched), read => Assert.True(
            selected.Allows(read.Path, read.Property), $"The plan reads {read.Property.Name} by '{read.Path}', which the selector does not.\n{plan}"));

        var joined = plan.Steps.SelectMany(step => step.Joins).SelectMany(join => join.Columns.Select(column => (Path: join.Navigation, column.Column.Property)));
        Assert.All(joined, read => Assert.True(
            selected.Allows(read.Path, read.Property) || filtered?._named.Contains(Name(read.Path, read.Property.Name)) == true,
            $"The plan joins {read.Property.Name} by '{read.Path}', which the selector does not read.\n{plan}"));
    }

    public override Expression? Visit(Expression? node)
    {
        // An Entity, or several, of which nothing is read by a member.
        if (node is not null and not ConstantExpression && PathOf(node) is { } path && IsOfEntities(node.Type))
        {
            Add(path);
            _whole.Add(path);
            if (!_isPassedOn)
            {
                _returned.Add(path);
            }

            return node;
        }

        return base.Visit(node);
    }

    protected override Expression VisitMember(MemberExpression node)
    {
        if (node.Expression is UnaryExpression { NodeType: ExpressionType.Convert, Type.IsInterface: true } shared)
        {
            return Visit(Expression.Property(shared.Operand, node.Member.Name))!;
        }

        if (PathOf(node) is not { } path)
        {
            return base.VisitMember(node);
        }

        Add(path);
        return node;
    }

    protected override Expression VisitBinary(BinaryExpression node)
    {
        var (value, other) = node.Left is ConstantExpression ? (node.Right, node.Left) : (node.Left, node.Right);
        if (other is not ConstantExpression { Value: null } || PathOf(value) is not { } compared)
        {
            return base.VisitBinary(node);
        }

        Add(compared);
        return node;
    }

    protected override Expression VisitMethodCall(MethodCallExpression node)
    {
        if (node is { Method.Name: nameof(Enumerable.SelectMany) or nameof(Enumerable.GroupBy), Arguments: [var sources, LambdaExpression goOn, LambdaExpression ofTwo] })
        {
            VisitTwo(PathOf(sources)!, sources, goOn, ofTwo, isKeyFirst: node.Method.Name == nameof(Enumerable.GroupBy));
            return node;
        }

        // Only a lambda tells what is read of each item, and Count reads nothing of them itself.
        if (node.Method.Name is not (nameof(Enumerable.Count) or nameof(Enumerable.Select) or nameof(Enumerable.Any) or nameof(Enumerable.Where)) ||
            node.Arguments is [_, not LambdaExpression] || PathOf(node.Arguments[0]) is not { } source)
        {
            // It gives a text of each of them, or whether one is among others.
            var wasPassedOn = _isPassedOn;
            _isPassedOn = true;
            base.VisitMethodCall(node);
            _isPassedOn = wasPassedOn;
            return node;
        }

        Add(source);
        foreach (var lambda in node.Arguments.OfType<LambdaExpression>())
        {
            _items[lambda.Parameters[0]] = source;
            Visit(lambda.Body);
        }

        return node;
    }

    /// <summary>What the first lambda goes on to is given to the last one whole.</summary>
    private void VisitTwo(string source, Expression sources, LambdaExpression goOn, LambdaExpression ofTwo, bool isKeyFirst)
    {
        Add(source);
        if (sources is MethodCallExpression filtered)
        {
            VisitMethodCall(filtered);
        }

        _items[goOn.Parameters[0]] = source;
        var next = PathOf(goOn.Body)!;
        Add(next);
        _whole.Add(next);
        (_items[ofTwo.Parameters[0]], _items[ofTwo.Parameters[1]]) = isKeyFirst ? (next, source) : (source, next);
        Visit(ofTwo.Body);
    }

    private static string Name(string path, string member) => path.Length == 0 ? member : $"{path}.{member}";

    private static string NameOf(IEnumerable<Relationship> path) => string.Join('.', path.Select(relationship => relationship.Navigation.Name));

    /// <summary>The Relationships that a path of navigations follows.</summary>
    private List<Relationship> To(string path)
    {
        var (entity, followed) = (_root, new List<Relationship>());
        foreach (var navigation in path.Split('.', StringSplitOptions.RemoveEmptyEntries))
        {
            followed.Add(entity.FindRelationship(navigation)!);
            entity = followed[^1].Referenced;
        }

        return followed;
    }

    /// <summary>The name of what an expression reads, or leads to; <c>null</c> if it has none.</summary>
    private string? PathOf(Expression expression)
    {
        switch (expression)
        {
            case ParameterExpression item:
                return _items.GetValueOrDefault(item);
            case UnaryExpression { NodeType: ExpressionType.Convert } converted:
                return PathOf(converted.Operand);
            case MemberExpression { Expression: { } from } member:
                return PathOf(from) is { } path ? Name(path, member.Member.Name) : null;
            case MethodCallExpression { Method.Name: nameof(Enumerable.FirstOrDefault) or nameof(Enumerable.Distinct) or nameof(Enumerable.Where) } call:
                return PathOf(call.Arguments[0]);
            case MethodCallExpression { Method.Name: nameof(Enumerable.Select), Arguments: [var items, LambdaExpression selector] } when PathOf(items) is { } source:
                _items[selector.Parameters[0]] = source;
                return IsOfEntities(selector.Body.Type) ? PathOf(selector.Body) : null;
            default:
                return null;
        }
    }

    private void Add(string path)
    {
        for (var end = path.Length; end >= 0; end = end == 0 ? -1 : Math.Max(path.LastIndexOf('.', end - 1), 0))
        {
            _named.Add(path[..end]);
        }
    }

    /// <summary>Whether a property is named by a path, or is what a navigation that is named goes by.</summary>
    private bool Allows(string path, PropertyInfo property)
    {
        if (_whole.Any(whole => whole.Length == 0 || path == whole || path.StartsWith($"{whole}.", StringComparison.Ordinal)) || _named.Contains(Name(path, property.Name)))
        {
            return true;
        }

        var by = To(path).LastOrDefault();
        var entity = by?.Referenced ?? _root;
        return property == (by as LogicalRelationship)?.ReferencedKey.Property || entity.Relationships.Where(next => _named.Contains(Name(path, next.Navigation.Name))).Any(next => next switch
        {
            LogicalRelationship logical => logical.ReferencingKey.Property == property,
            MultiLookupRelationship several => (several.IdProperty ?? several.Navigation) == property,

            // Of the items a query starts from, x.Office.Id is what the lookup holds.
            SingleLookupRelationship lookup => path.Length == 0 && (lookup.IdProperty ?? lookup.Navigation) == property && _named.Contains(Name(next.Navigation.Name, "Id")),
            _ => false,
        });
    }

    private bool IsOfEntities(Type type) =>
        Entities().Any(entity => entity.IsAssignableTo(type) ? type != typeof(object) : typeof(IEnumerable<>).MakeGenericType(entity).IsAssignableFrom(type));

    /// <summary>The classes of the Entities that any navigation leads to.</summary>
    private HashSet<Type> Entities()
    {
        var (classes, next) = (new HashSet<Type>(), new Stack<EntityModel>([_root]));
        while (next.TryPop(out var entity))
        {
            foreach (var referenced in classes.Add(entity.ClrType) ? entity.Relationships.Select(relationship => relationship.Referenced) : [])
            {
                next.Push(referenced);
            }
        }

        return classes;
    }
}
