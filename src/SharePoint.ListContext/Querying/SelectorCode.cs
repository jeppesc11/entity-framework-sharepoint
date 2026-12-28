using System.Linq.Expressions;
using System.Runtime.CompilerServices;
using SharePoint.Lists.Modeling;

namespace SharePoint.Lists.Querying;

/// <summary>
/// Writes a part of a <c>Select</c> selector for an error, which has code to copy from it: as the developer has it, where .NET prints what the compiler made of that, such as
/// <c>Convert(o.Count.Value, Decimal)</c> of a cast, <c>IIF(a, b, c)</c> of <c>a ? b : c</c>, and an object of its own around a variable. An object is shown by its type
/// (<see cref="ExpressionText"/>).
/// </summary>
internal sealed class SelectorCode : ExpressionVisitor
{
    /// <summary>What the compiler calls the object that takes the variables of a query expression on after a <c>let</c> or a second <c>from</c>.</summary>
    private const string CarriesOn = "<>h__TransparentIdentifier";

    private SelectorCode()
    {
    }

    public static string Of(Expression part) => new SelectorCode().Text(part);

    /// <summary>Whether an expression is a variable of a query expression, which the compiler reads of an object of its own.</summary>
    public static bool IsVariableOfQuery(MemberExpression member) => member.Expression switch
    {
        ParameterExpression carrying => CarriesVariables(carrying),
        MemberExpression carrying => carrying.Member.Name.StartsWith(CarriesOn, StringComparison.Ordinal),
        _ => false,
    };

    /// <summary>Whether a parameter is the object that takes the variables of a query expression on.</summary>
    public static bool CarriesVariables(ParameterExpression one) => one.Name?.StartsWith(CarriesOn, StringComparison.Ordinal) == true;

    protected override Expression VisitUnary(UnaryExpression node)
    {
        switch (node.NodeType)
        {
            case ExpressionType.Convert or ExpressionType.ConvertChecked:
                var isNullable = Nullable.GetUnderlyingType(node.Type) is not null;
                return Written(node, $"({PropertyTypes.CodeOf(PropertyTypes.WithoutNull(node.Type))}{(isNullable ? "?" : "")}){Text(node.Operand)}");
            case ExpressionType.Not:
                return Written(node, $"{(PropertyTypes.WithoutNull(node.Type) == typeof(bool) ? "!" : "~")}{Text(node.Operand)}");
            case ExpressionType.ArrayLength:
                return Written(node, $"{Text(Enclosed(node.Operand)!)}.Length");
            default:
                return base.VisitUnary(node);
        }
    }

    protected override Expression VisitBinary(BinaryExpression node) =>
        node.NodeType is ExpressionType.AndAlso or ExpressionType.OrElse
            ? Written(node, $"({Text(node.Left)} {(node.NodeType == ExpressionType.AndAlso ? "&&" : "||")} {Text(node.Right)})")
            : base.VisitBinary(node);

    protected override Expression VisitConditional(ConditionalExpression node) => Written(node, $"({Text(node.Test)} ? {Text(node.IfTrue)} : {Text(node.IfFalse)})");

    protected override Expression VisitConstant(ConstantExpression node) =>
        node.Value switch
        {
            bool yes => Written(node, yes ? "true" : "false"),
            char one => Written(node, $"'{one}'"),
            _ => node,
        };

    protected override Expression VisitMember(MemberExpression node)
    {
        var isVariable = IsVariableOfQuery(node) || (node.Expression is ConstantExpression { Type: var type } && type.IsDefined(typeof(CompilerGeneratedAttribute), inherit: false));
        return isVariable ? Written(node, node.Member.Name) : node.Update(Enclosed(node.Expression));
    }

    /// <summary>.NET prints a static method without its class.</summary>
    protected override Expression VisitMethodCall(MethodCallExpression node)
    {
        if (node is { Object: { } on, Method: { Name: "get_Item", IsSpecialName: true } })
        {
            return Written(node, $"{Text(Enclosed(on)!)}[{string.Join(", ", node.Arguments.Select(Text))}]");
        }

        // C# writes it where it takes an array as a span.
        if (node is { Object: null, Method: { Name: "op_Implicit", IsSpecialName: true }, Arguments: [var taken] })
        {
            return Written(node, Text(Enclosed(taken)!));
        }

        var isExtension = node.Method.IsDefined(typeof(ExtensionAttribute), inherit: false);
        var arguments = node.Arguments.Select((argument, i) => isExtension && i == 0 ? Enclosed(argument)! : Visit(argument));
        var call = node.Update(Enclosed(node.Object), arguments);
        return node.Object is null && !isExtension ? Written(node, $"{node.Method.DeclaringType?.Name}.{ExpressionText.Of(call)}") : call;
    }

    /// <summary>What a <c>.</c> comes after.</summary>
    private Expression? Enclosed(Expression? node) =>
        node is UnaryExpression { NodeType: ExpressionType.Convert or ExpressionType.ConvertChecked or ExpressionType.Not } ? Written(node, $"({Text(node)})") : Visit(node);

    private string Text(Expression node) => ExpressionText.Of(Visit(node));

    /// <summary>An expression shows a parameter by its name, which may be anything.</summary>
    private static ParameterExpression Written(Expression node, string code) => Expression.Parameter(node.Type, code);
}
