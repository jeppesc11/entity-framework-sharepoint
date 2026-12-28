using Microsoft.CodeAnalysis;
using Microsoft.CodeAnalysis.FlowAnalysis;
using Microsoft.CodeAnalysis.Operations;

namespace SharePoint.Lists.Analyzers;

/// <summary>The functions that a member has: itself, and the lambdas and the local functions in it.</summary>
internal static class Functions
{
    /// <summary>A function, and all those in it, however deep.</summary>
    public static IEnumerable<ControlFlowGraph> In(ControlFlowGraph function)
    {
        var lambdas = function.Blocks
            .SelectMany(block => block.BranchValue is { } last ? block.Operations.Add(last) : block.Operations)
            .SelectMany(operation => operation.DescendantsAndSelf())
            .OfType<IFlowAnonymousFunctionOperation>()
            .Select(lambda => function.GetAnonymousFunctionControlFlowGraph(lambda));
        var locals = function.LocalFunctions.Select(local => function.GetLocalFunctionControlFlowGraph(local));
        return new[] { function }.Concat(lambdas.Concat(locals).SelectMany(In));
    }

    /// <summary>What a lambda or a local function uses of the variables that it does not have itself.</summary>
    public static SharedVariables SharedIn(IOperation member)
    {
        var uses = member.Descendants()
            .Where(operation => VariableOf(operation) is { } variable && IsElsewhere(operation, variable) && !IsCompared(operation))
            .ToLookup(use => PropertyOf(use) is null);
        return new SharedVariables(
            new HashSet<ISymbol>(uses[true].Select(use => VariableOf(use)!), SymbolEqualityComparer.Default),
            uses[false].Where(use => !IsCompared(use.Parent!)).Select(use => (VariableOf(use)!, PropertyOf(use)!.Name)).ToList());
    }

    private static bool IsElsewhere(IOperation use, ISymbol variable) =>
        FunctionOf(use) is { } function && !SymbolEqualityComparer.Default.Equals(function, variable.ContainingSymbol);

    /// <summary>The property of the application's that a variable is used to go to, if it is.</summary>
    private static IPropertySymbol? PropertyOf(IOperation use) =>
        use.Parent is IPropertyReferenceOperation { Property: var property } && !HoldingTypes.IsDotNet(property) ? property : null;

    /// <summary>Whether a value is only compared, as in the filter of a query.</summary>
    private static bool IsCompared(IOperation value)
    {
        while (value.Parent is IConversionOperation conversion)
        {
            value = conversion;
        }

        return value.Parent is IBinaryOperation { OperatorKind: BinaryOperatorKind.Equals or BinaryOperatorKind.NotEquals };
    }

    private static ISymbol? VariableOf(IOperation operation) =>
        operation switch
        {
            ILocalReferenceOperation reference => reference.Local,
            IParameterReferenceOperation reference => reference.Parameter,
            _ => null,
        };

    /// <summary>The lambda or the local function that an operation is in; <c>null</c> if it is in neither.</summary>
    private static ISymbol? FunctionOf(IOperation operation)
    {
        for (var outer = operation.Parent; outer is not null; outer = outer.Parent)
        {
            switch (outer)
            {
                case IAnonymousFunctionOperation lambda:
                    return lambda.Symbol;
                case ILocalFunctionOperation local:
                    return local.Symbol;
            }
        }

        return null;
    }
}
