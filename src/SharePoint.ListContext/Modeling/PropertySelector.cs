using System.Linq.Expressions;
using System.Reflection;
using SharePoint.Lists.Querying;

namespace SharePoint.Lists.Modeling;

/// <summary>Reads which property of an Entity a selector such as <c>e => e.Title</c> names.</summary>
internal static class PropertySelector
{
    /// <exception cref="ArgumentException">It selects anything but a property of the Entity itself.</exception>
    public static PropertyInfo PropertyOf(LambdaExpression selector)
    {
        ArgumentNullException.ThrowIfNull(selector);
        var entity = selector.Parameters[0].Type;
        var body = selector.Body is UnaryExpression { NodeType: ExpressionType.Convert } convert ? convert.Operand : selector.Body;
        if (body is not MemberExpression { Member: PropertyInfo property, Expression: ParameterExpression })
        {
            throw new ArgumentException($"'{ExpressionText.Of(selector)}' must select a property of Entity '{entity.Name}', e.g. e => e.Title.", nameof(selector));
        }

        // An inherited property is another PropertyInfo read through the base class, as the selector holds it, than through the Entity.
        return EntityProperties.Of(entity).FirstOrDefault(own => own.Name == property.Name) ?? property;
    }
}
