using System.Linq.Expressions;
using System.Runtime.CompilerServices;

namespace SharePoint.Lists.Querying;

/// <summary>
/// Writes out the lambdas that a <c>Select</c> gives an operator by a variable, a property or a method that holds one, as in
/// <c>s => s.Orders.AsQueryable().Where(isOpen)</c>, as Entity Framework does. What they read of the items can then be told as if they were written there.
/// </summary>
internal sealed class HeldLambdas : ExpressionVisitor
{
    private readonly Dictionary<ParameterExpression, ParameterExpression> _renewed = [];

    /// <summary>How many times a parameter was met. An expression that adds none has the same value for every item.</summary>
    private int _met;

    private HeldLambdas()
    {
    }

    public static LambdaExpression WrittenOut(LambdaExpression selector) => (LambdaExpression)new HeldLambdas().Visit(selector);

    protected override Expression VisitMethodCall(MethodCallExpression node)
    {
        var call = (MethodCallExpression)base.VisitMethodCall(node);
        return SelectorPaths.IsOperator(call.Method) ? call.Update(call.Object, call.Arguments.Select(WrittenOut)) : call;
    }

    /// <summary>One lambda may be used in several places, where its parameter stands for other items. So each place gets parameters of its own.</summary>
    protected override Expression VisitLambda<T>(Expression<T> node)
    {
        foreach (var one in node.Parameters)
        {
            _renewed[one] = Expression.Parameter(one.Type, one.Name);
        }

        return node.Update(Visit(node.Body), node.Parameters.Select(one => _renewed[one]));
    }

    protected override Expression VisitParameter(ParameterExpression node)
    {
        _met++;
        return _renewed.GetValueOrDefault(node, node);
    }

    private Expression WrittenOut(Expression argument)
    {
        if (argument.NodeType == ExpressionType.Quote || !argument.Type.IsAssignableTo(typeof(LambdaExpression)))
        {
            return argument;
        }

        var met = _met;
        Visit(argument);
        if (_met != met || Expression.Lambda<Func<LambdaExpression?>>(argument).Compile(preferInterpretation: true)() is not { } held)
        {
            return argument;
        }

        // One that holds itself has no end, and would end the process.
        RuntimeHelpers.EnsureSufficientExecutionStack();
        return Visit(Expression.Quote(held));
    }
}
