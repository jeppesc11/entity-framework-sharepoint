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

    /// <summary>The variables that a lambda or a local function uses and does not have itself, other than to go to a property of the item in it.</summary>
    public static ISet<ISymbol> SharedIn(IOperation member) =>
        new HashSet<ISymbol>(
            member.Descendants()
                .Where(operation => VariableOf(operation) is { } variable && IsUsedElsewhere(operation, variable))
                .Select(operation => VariableOf(operation)!),
            SymbolEqualityComparer.Default);

    private static bool IsUsedElsewhere(IOperation use, ISymbol variable) =>
        FunctionOf(use) is { } function
        && !SymbolEqualityComparer.Default.Equals(function, variable.ContainingSymbol)
        && (use.Parent is not IPropertyReferenceOperation { Property: var property } || HoldingTypes.IsDotNet(property));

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
