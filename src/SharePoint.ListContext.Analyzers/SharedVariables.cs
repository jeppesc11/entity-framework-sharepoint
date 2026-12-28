using Microsoft.CodeAnalysis;

namespace SharePoint.Lists.Analyzers;

/// <summary>What the functions in a member have of each other's variables. They may use it at any time.</summary>
/// <param name="Whole">The variables that are used whole.</param>
/// <param name="Properties">The variables of which a property is used, with that.</param>
internal sealed record SharedVariables(ISet<ISymbol> Whole, IReadOnlyList<(ISymbol Variable, string Property)> Properties);
