using Microsoft.CodeAnalysis;
using Microsoft.CodeAnalysis.CSharp.Syntax;

namespace SharePoint.Lists.Analyzers;

/// <summary>
/// The properties that are never saved: those that SharePoint fills in itself, and those that the application's model says so of, as <c>model.Entity&lt;Order>().Ignore(o => o.IsLate)</c>
/// does. An Update of those would change nothing. They are known by their names, so that no code has to be bound for it, and are looked for only once there is something to report.
/// </summary>
internal sealed class UnsavedProperties(Compilation application)
{
    /// <summary>What an Update leaves out, and refuses if it is named.</summary>
    private static readonly IReadOnlyList<string> FilledInBySharePoint = ["Created", "Modified", "Author", "Editor"];

    /// <summary>The names of the Entities and of the properties. No Entity is named if the call does not show which it is for.</summary>
    private readonly Lazy<HashSet<(string? Entity, string Property)>> _named =
        new(() => new(application.SyntaxTrees.SelectMany(file => file.GetRoot().DescendantNodes()).OfType<InvocationExpressionSyntax>().Select(NamedIn).OfType<(string?, string)>()));

    public bool Has(ITypeSymbol entity, string property) =>
        FilledInBySharePoint.Contains(property) || _named.Value.Contains((entity.Name, property)) || _named.Value.Contains((null, property));

    private static (string?, string)? NamedIn(InvocationExpressionSyntax call) =>
        call is
        {
            Expression: MemberAccessExpressionSyntax { Name.Identifier.ValueText: "Ignore" or "HasReadOnlyColumn" or "HasVersion", Expression: var entity },
            ArgumentList.Arguments: { Count: 1 } arguments,
        }
        && arguments[0].Expression is LambdaExpressionSyntax { ExpressionBody: MemberAccessExpressionSyntax property }
            ? (EntityIn(entity), property.Name.Identifier.ValueText)
            : null;

    /// <summary>The Entity in <c>model.Entity&lt;Order>()</c>, whatever else is said of it before; <c>null</c> in a helper that is for any, as <c>model.Entity&lt;T>()</c> is.</summary>
    private static string? EntityIn(ExpressionSyntax entity) =>
        entity.DescendantNodesAndSelf().OfType<GenericNameSyntax>().FirstOrDefault(name => name.Identifier.ValueText == "Entity")?.TypeArgumentList.Arguments[0] switch
        {
            SimpleNameSyntax name when IsTypeParameter(name) => null,
            SimpleNameSyntax name => name.Identifier.ValueText,
            QualifiedNameSyntax name => name.Right.Identifier.ValueText,
            _ => null,
        };

    private static bool IsTypeParameter(SimpleNameSyntax type) =>
        type.Ancestors()
            .Select(outer => outer switch
            {
                MethodDeclarationSyntax method => method.TypeParameterList,
                LocalFunctionStatementSyntax local => local.TypeParameterList,
                TypeDeclarationSyntax around => around.TypeParameterList,
                _ => null,
            })
            .Any(list => list?.Parameters.Any(parameter => parameter.Identifier.ValueText == type.Identifier.ValueText) is true);
}
