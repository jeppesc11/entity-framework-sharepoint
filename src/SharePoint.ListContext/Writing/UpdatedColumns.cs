using System.Linq.Expressions;
using System.Reflection;
using SharePoint.Lists.Modeling;

namespace SharePoint.Lists.Writing;

/// <summary>
/// The columns an Add or Update names, e.g. <c>t => new { t.Title, t.Amount }</c> or <c>t => t.Title</c>: the mapped properties
/// it sends, read from the selector when the change is registered.
/// </summary>
internal static class UpdatedColumns
{
    /// <exception cref="ArgumentException">The selector names anything but mapped columns, or nothing.</exception>
    public static WrittenColumns Of(ChangeKind kind, EntityModel model, LambdaExpression columns)
    {
        var parameter = columns.Parameters[0];
        var body = columns.Body is UnaryExpression { NodeType: ExpressionType.Convert or ExpressionType.ConvertChecked } convert
            ? convert.Operand
            : columns.Body;
        IReadOnlyList<Expression> named = body is NewExpression { Members: not null } anonymous ? anonymous.Arguments : [body];

        var properties = new HashSet<PropertyInfo>();
        foreach (var expression in named)
        {
            if (expression is not MemberExpression { Member: PropertyInfo property } member || member.Expression != parameter)
            {
                throw Refused(kind, model, columns,
                    $"'{expression}' is not a property of the {model.Name}. Name each column as a property, e.g. " +
                    $"{parameter.Name} => new {{ {parameter.Name}.Title }}; the values sent are the Entity's own.");
            }

            properties.Add(Writable(kind, model, property, columns));
        }

        if (properties.Count == 0)
        {
            throw Refused(kind, model, columns, "It names no column.");
        }

        return WrittenColumns.Named(properties);
    }

    /// <summary>
    /// The model's own property for a named one, matched by name: a property declared on a base class is a different
    /// <see cref="PropertyInfo"/> when read through the base than through the Entity's type.
    /// </summary>
    private static PropertyInfo Writable(ChangeKind kind, EntityModel model, PropertyInfo property, LambdaExpression columns) =>
        WrittenColumns.Writable(model).FirstOrDefault(c => c.Property.Name == property.Name)?.Property
        ?? throw Refused(kind, model, columns, $"'{model.Name}.{property.Name}' {WhyNotWritten(kind, model, property.Name)}");

    /// <summary>Why no change writes a property, as the end of a sentence that starts with its name.</summary>
    private static string WhyNotWritten(ChangeKind kind, EntityModel model, string property)
    {
        if (property == model.IdProperty.Name)
        {
            return $"is the item's id, which {(kind == ChangeKind.Add ? "SharePoint gives it" : "says which item to update")}; it is never written.";
        }

        if (property == model.VersionProperty?.Name)
        {
            return $"holds the Item Version, which {(kind == ChangeKind.Add ? "a new item has none of" : "the Update sends as If-Match")}; SharePoint sets it, it is never written.";
        }

        if (model.ColumnNameOf(property) is { } column && model.ReadOnlyColumns.Contains(column))
        {
            return $"maps column '{column}', which the model marks read-only with HasReadOnlyColumn.";
        }

        return model.FindRelationship(property) is { } relationship
            ? $"is a navigation, and navigations are never saved{IdPropertyHint(relationship)}."
            : $"is not mapped to a column of List {model.List}.";
    }

    private static string IdPropertyHint(Relationship relationship) =>
        relationship switch
        {
            SingleLookupRelationship { IdProperty: { } id } => $": name its id property '{id.Name}' instead",
            MultiLookupRelationship { IdProperty: { } ids } => $": name its ids property '{ids.Name}' instead",
            _ => "",
        };

    private static ArgumentException Refused(ChangeKind kind, EntityModel model, LambdaExpression columns, string reason) =>
        new($"{kind} of {model.Name} names the columns to send as {columns}, which the library cannot send: {reason}", nameof(columns));
}
