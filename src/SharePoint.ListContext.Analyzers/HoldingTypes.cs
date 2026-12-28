using Microsoft.CodeAnalysis;

namespace SharePoint.Lists.Analyzers;

/// <summary>Tells which types can hold an item. When in doubt, they can.</summary>
internal static class HoldingTypes
{
    /// <summary>Whether a value of a type can be an item, or hold one, as a list, its enumerator and the task that reads it do.</summary>
    public static bool CanHold(ITypeSymbol? type, ITypeSymbol entity, Compilation compilation) =>
        type switch
        {
            null or { SpecialType: SpecialType.System_Void or SpecialType.System_String } => false,
            IArrayTypeSymbol array => CanHold(array.ElementType, entity, compilation),
            INamedTypeSymbol { IsGenericType: true } generic => InGeneric(generic, entity, compilation),
            { IsValueType: true } => false,

            // Which class a type parameter is shows only when the code runs.
            { TypeKind: TypeKind.TypeParameter } => true,
            _ when entity.TypeKind is TypeKind.TypeParameter => true,

            // A type of .NET's own that does not say what it holds, such as IEnumerator, can hold anything.
            _ => IsDotNet(type) || IsRelated(type, entity, compilation),
        };

    /// <summary>Whether an Entity has a property itself. A class that derives from it, as one for a page does, may have more.</summary>
    public static bool HasProperty(ITypeSymbol entity, IPropertySymbol property, Compilation compilation) => IsAlways(entity, property.ContainingType, compilation);

    /// <summary>Whether a type or a member is one of .NET's own.</summary>
    public static bool IsDotNet(ISymbol symbol) => IsFrom(symbol, "System");

    /// <summary>
    /// Whether a method of .NET's may keep a value in something of this type that it is called on, or gets. It keeps none if it only
    /// looks for it, or makes a query, nor in a text, a number or a culture.
    /// </summary>
    public static bool CanKeep(IMethodSymbol method, ITypeSymbol? type) =>
        method.Name is not ("Compare" or "Contains" or "ContainsKey" or "Equals" or "IndexOf" or "TryGetValue")
        && method.ContainingNamespace.ToDisplayString() is not "System.Linq"
        && type is { TypeKind: not TypeKind.Delegate, SpecialType: not SpecialType.System_String } and ({ IsReferenceType: true } or { SpecialType: SpecialType.None, IsReadOnly: false })
        && !type.AllInterfaces.Any(one => one.Name == "IFormatProvider" && IsDotNet(one));

    /// <summary>Whether a type or a member is in a namespace whose name starts with this.</summary>
    public static bool IsFrom(ISymbol symbol, string first)
    {
        var name = symbol.ContainingNamespace;
        while (name is { ContainingNamespace: { IsGlobalNamespace: false } outer })
        {
            name = outer;
        }

        return name?.Name == first;
    }

    private static bool InGeneric(INamedTypeSymbol type, ITypeSymbol entity, Compilation compilation) =>
        type.TypeArguments.Any(argument => CanHold(argument, entity, compilation))
        || CanHold(type.ContainingType, entity, compilation)
        || IsRelated(type, entity, compilation);

    /// <summary>Whether an item can be this type too: the Entity, a class or an interface that it has, or a class that has it.</summary>
    private static bool IsRelated(ITypeSymbol type, ITypeSymbol entity, Compilation compilation) =>
        IsAlways(entity, type, compilation) || IsAlways(type, entity, compilation);

    /// <summary>Whether whatever is of one type is of another too.</summary>
    private static bool IsAlways(ITypeSymbol type, ITypeSymbol other, Compilation compilation) =>
        compilation.ClassifyCommonConversion(type, other) is { IsImplicit: true, IsUserDefined: false };
}
