using Microsoft.CodeAnalysis;

namespace SharePoint.Lists.Analyzers;

/// <summary>The library's types, as the application that is compiled knows them, and what their members do.</summary>
internal sealed class LibraryTypes
{
    private readonly INamedTypeSymbol _listContext;
    private readonly INamedTypeSymbol _listSet;
    private readonly INamedTypeSymbol _listQueryable;

    private LibraryTypes(INamedTypeSymbol listContext, INamedTypeSymbol listSet, INamedTypeSymbol listQueryable)
    {
        _listContext = listContext;
        _listSet = listSet;
        _listQueryable = listQueryable;
    }

    /// <summary>The library's types, or <c>null</c> if the application does not have the library.</summary>
    public static LibraryTypes? In(Compilation compilation) =>
        compilation.GetTypeByMetadataName("SharePoint.Lists.ListContext") is { } listContext
        && compilation.GetTypeByMetadataName("SharePoint.Lists.ListSet`1") is { } listSet
        && compilation.GetTypeByMetadataName("SharePoint.Lists.IListQueryable`1") is { } listQueryable
            ? new LibraryTypes(listContext, listSet, listQueryable)
            : null;

    /// <summary>Whether a method is <c>SaveChangesAsync</c>, or overrides it.</summary>
    public bool IsSave(IMethodSymbol method)
    {
        while (method.OverriddenMethod is { } overridden)
        {
            method = overridden;
        }

        return method.Name == "SaveChangesAsync" && IsSame(method.ContainingType, _listContext);
    }

    /// <summary>Whether a method or a type is one of the library's.</summary>
    public bool IsOwn(ISymbol symbol) => IsSame(symbol.ContainingAssembly, _listContext.ContainingAssembly);

    /// <summary>The Entity of a <c>ListSet</c>, or <c>null</c> if the type is no <c>ListSet</c>.</summary>
    public ITypeSymbol? EntityOf(ITypeSymbol? type) =>
        type is INamedTypeSymbol named && IsSame(named.OriginalDefinition, _listSet) ? named.TypeArguments[0] : null;

    /// <summary>Whether a type is a query on a List.</summary>
    public bool IsQuery(ITypeSymbol type) => type.AllInterfaces.Concat([type]).Any(one => IsSame(one.OriginalDefinition, _listQueryable));

    /// <summary>
    /// Whether a property of an Entity can be a column. One that is not public cannot, and nor can the related item: they are never saved, so no Update is missing if they are set, as
    /// to show them.
    /// </summary>
    public bool CanBeColumn(IPropertySymbol property) =>
        property is { DeclaredAccessibility: Accessibility.Public, IsIndexer: false } && !HoldingTypes.IsDotNet(property) && !HasEntity(property.Type);

    /// <summary>Whether a method makes the answer to a web request. It gets an item to show it, and registers nothing.</summary>
    public static bool IsAnswer(IMethodSymbol method) =>
        method.ContainingNamespace.ToDisplayString() is "Microsoft.AspNetCore.Http" or "Microsoft.AspNetCore.Mvc";

    /// <summary>Whether a method writes to a log, .NET's own or one that .NET makes of the application's method.</summary>
    public static bool IsLog(IMethodSymbol method) =>
        method.ContainingNamespace.ToDisplayString() is "Microsoft.Extensions.Logging" || method.GetAttributes().Any(attribute => attribute.AttributeClass?.Name == "LoggerMessageAttribute");

    /// <summary>Whether a type is a class of the application's, or a list of those. The value of a column is of a class of .NET's, PnP.Core's or the library's own.</summary>
    private bool HasEntity(ITypeSymbol type) =>
        type switch
        {
            IArrayTypeSymbol array => HasEntity(array.ElementType),
            INamedTypeSymbol { IsGenericType: true } generic when HoldingTypes.IsDotNet(generic) => generic.TypeArguments.Any(HasEntity),
            { TypeKind: TypeKind.Class or TypeKind.Interface } => !HoldingTypes.IsDotNet(type) && !HoldingTypes.IsFrom(type, "PnP") && !IsOwn(type),
            _ => false,
        };

    private static bool IsSame(ISymbol symbol, ISymbol other) => SymbolEqualityComparer.Default.Equals(symbol, other);
}
