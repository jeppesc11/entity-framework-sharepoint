using System.Reflection;

namespace SharePoint.Lists.Modeling;

/// <summary>Finds the getter and the setter of a property that a class inherits.</summary>
internal static class PropertyAccessors
{
    /// <summary>
    /// The property as the nearest class has it that gives it both a getter and a setter; as its own class has it if none does. Reflection leaves a private setter out
    /// of what it gives through a class that inherits the property, and gives an override only the accessors that it overrides. A property that is read and set as a
    /// base class has it still runs what overrides it.
    /// </summary>
    /// <param name="property">A public property that is no indexer.</param>
    public static PropertyInfo WithItsAccessors(this PropertyInfo property)
    {
        var own = DeclaredBy(property.DeclaringType!, property)!;
        return Overridden(own).Prepend(own).FirstOrDefault(declared => declared.CanRead && declared.CanWrite) ?? own;
    }

    /// <summary>What a property overrides, the nearest first. A property above the one that says <c>virtual</c> is another one, which that hides.</summary>
    private static IEnumerable<PropertyInfo> Overridden(PropertyInfo property)
    {
        var first = property.GetAccessors(nonPublic: true)[0].GetBaseDefinition().DeclaringType!;
        for (var type = property.DeclaringType!; type != first; type = type.BaseType!)
        {
            if (DeclaredBy(type.BaseType!, property) is { } overridden)
            {
                yield return overridden;
            }
        }
    }

    private static PropertyInfo? DeclaredBy(Type type, PropertyInfo property) =>
        type.GetProperty(
            property.Name, BindingFlags.Public | BindingFlags.Instance | BindingFlags.DeclaredOnly, binder: null, property.PropertyType, Type.EmptyTypes, modifiers: null);
}
