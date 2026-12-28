using System.Reflection;

namespace SharePoint.Lists.Modeling;

/// <summary>The public properties of an Entity's class as C# sees them: one for each name, its own or inherited.</summary>
internal static class EntityProperties
{
    /// <summary>Every property, in the order reflection gives them, but indexers.</summary>
    /// <remarks>
    /// Where a class declares a name again with <c>new</c> as another type, reflection gives the property it hides as well, which
    /// is left out. An inherited property comes as its own class has it, since reflection leaves a private setter out of what it gives
    /// through another.
    /// </remarks>
    public static IEnumerable<PropertyInfo> Of(Type entity) =>
        entity.GetProperties(BindingFlags.Public | BindingFlags.Instance)
            .Where(property => property.GetIndexParameters().Length == 0)
            .Select(AsDeclared)
            .GroupBy(property => property.Name)
            .Select(named => named.Aggregate((one, other) => one.DeclaringType!.IsSubclassOf(other.DeclaringType!) ? one : other));

    private static PropertyInfo AsDeclared(PropertyInfo property) =>
        property.DeclaringType!.GetProperty(
            property.Name, BindingFlags.Public | BindingFlags.Instance | BindingFlags.DeclaredOnly, binder: null, property.PropertyType, Type.EmptyTypes, modifiers: null)!;
}
