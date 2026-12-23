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

    private NamedReads(EntityModel root, LambdaExpression expression)
    {
        _root = root;
        _items[expression.Parameters[0]] = "";
        Visit(expression.Body);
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
            return node;
        }

        return base.Visit(node);
    }

    protected override Expression VisitMember(MemberExpression node)
    {
        if (PathOf(node) is not { } path)
        {
            return base.VisitMember(node);
        }

        Add(path);
        return node;
    }

    protected override Expression VisitBinary(BinaryExpression node)
    {
        if (node.Right is not ConstantExpression { Value: null } || PathOf(node.Left) is not { } compared)
        {
            return base.VisitBinary(node);
        }

        Add(compared);
        return node;
    }

    protected override Expression VisitMethodCall(MethodCallExpression node)
    {
        // Only a lambda tells what is read of each item, and Count reads nothing of them itself.
        if (node.Method.Name is not (nameof(Enumerable.Count) or nameof(Enumerable.Select) or nameof(Enumerable.Any)) ||
            node.Arguments is [_, not LambdaExpression] || PathOf(node.Arguments[0]) is not { } source)
        {
            return base.VisitMethodCall(node);
        }

        Add(source);
        foreach (var lambda in node.Arguments.OfType<LambdaExpression>())
        {
            _items[lambda.Parameters[0]] = source;
            Visit(lambda.Body);
        }

        return node;
    }

    private static string Name(string path, string member) => path.Length == 0 ? member : $"{path}.{member}";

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
            case MethodCallExpression { Method.Name: nameof(Enumerable.FirstOrDefault) or nameof(Enumerable.Distinct) } call:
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

        var (entity, by) = (_root, (Relationship?)null);
        foreach (var navigation in path.Split('.', StringSplitOptions.RemoveEmptyEntries))
        {
            by = entity.FindRelationship(navigation)!;
            entity = by.Referenced;
        }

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
