using System.Linq.Expressions;
using System.Reflection;
using SharePoint.Lists.Modeling;

namespace SharePoint.Lists.Querying;

/// <summary>
/// Has the List Context remember every Entity that a <c>Select</c> makes itself, as <c>o => new Order { Id = o.Id, Stage = o.Stage }</c> does:
/// as the item whose id it is given, and as read only partly. It holds what the selector gave it, and nothing where the item has more, so an
/// Update must not send it whole.
/// </summary>
/// <param name="model">The model, which tells an Entity from any other class.</param>
/// <param name="versions">What the List Context remembers of the instances it gave.</param>
internal sealed class EntitiesMade(ListModel model, ItemVersions versions) : ExpressionVisitor
{
    private static readonly MethodInfo Remember = typeof(EntitiesMade).GetMethod(nameof(Remembered), BindingFlags.NonPublic | BindingFlags.Static)!;

    protected override Expression VisitMemberInit(MemberInitExpression node)
    {
        var made = base.VisitMemberInit(node);
        return model.Entities.FirstOrDefault(entity => entity.ClrType.IsAssignableFrom(node.Type)) is { } entity
            ? Expression.Call(Remember.MakeGenericMethod(node.Type), Expression.Constant(versions), Expression.Constant(entity), made)
            : made;
    }

    private static TEntity Remembered<TEntity>(ItemVersions versions, EntityModel entity, TEntity made)
        where TEntity : class
    {
        versions.RecordMade(entity, made);
        return made;
    }
}
