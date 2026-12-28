using System.Reflection;

namespace SharePoint.Lists.Modeling;

/// <summary>Finds the getter and the setter of a property that a class inherits.</summary>
internal static class PropertyAccessors
{
    /// <summary>
    /// The property as the class that declares it has it. Reflection leaves a private setter out of what it gives through a class that inherits the property.
    /// </summary>
    /// <param name="property">A public property that is no indexer.</param>
    public static PropertyInfo WithItsAccessors(this PropertyInfo property) => DeclaredBy(property.DeclaringType!, property)!;

    private static PropertyInfo? DeclaredBy(Type type, PropertyInfo property) =>
        type.GetProperty(
            property.Name, BindingFlags.Public | BindingFlags.Instance | BindingFlags.DeclaredOnly, binder: null, property.PropertyType, Type.EmptyTypes, modifiers: null);
}
