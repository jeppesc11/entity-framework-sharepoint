using System.Collections;
using System.Reflection;

namespace SharePoint.Lists.Modeling;

/// <summary>
/// Gives a property of an Entity what a query has read, where the Entity may have been given the same before, or what goes with it. A class may keep an id and its navigation in
/// step in their setters, so that setting the one writes or empties the other. A property that holds the value already is therefore left alone: setting it again would only take
/// away what the query has read into the other.
/// </summary>
internal static class HeldValues
{
    /// <summary>Sets a property, unless it holds the value already.</summary>
    /// <param name="property">The property.</param>
    /// <param name="instance">The Entity.</param>
    /// <param name="value">What a query has read: a column's value, a related Entity, or a list of either.</param>
    public static void SetUnlessHeld(this PropertyInfo property, object instance, object? value)
    {
        if (!Holds(property, instance, value))
        {
            property.SetValue(instance, value);
        }
    }

    /// <summary>Reads a property, unless its getter throws. That of a navigation may do so while it is empty, as Entity Framework's documentation has it.</summary>
    /// <param name="property">The property.</param>
    /// <param name="instance">The Entity.</param>
    /// <param name="held">What it holds; <c>null</c> also if the getter throws.</param>
    public static bool TryRead(this PropertyInfo property, object instance, out object? held)
    {
        try
        {
            held = property.GetValue(instance);
            return true;
        }
        catch (TargetInvocationException)
        {
            held = null;
            return false;
        }
    }

    private static bool Holds(PropertyInfo property, object instance, object? value) => property.TryRead(instance, out var held) && IsSame(held, value);

    /// <summary>
    /// Whether the two are the same value. Entities are the same as one instance only, whatever their class takes for equal. Dates count as another value if they are
    /// the same moment told in another way, which is not what their own <c>Equals</c> says.
    /// </summary>
    private static bool IsSame(object? held, object? value) => (held, value) switch
    {
        (DateTime left, DateTime right) => left == right && left.Kind == right.Kind,
        (DateTimeOffset left, DateTimeOffset right) => left.EqualsExact(right),
        (ValueType or string, _) => held.Equals(value),
        (IEnumerable left, IList right) => AreSame(left, right),
        ({ } own, _) when OwnValueType.Of(own.GetType()) is not null => own.Equals(value),
        _ => ReferenceEquals(held, value),
    };

    private static bool AreSame(IEnumerable held, IList values)
    {
        var count = 0;
        foreach (var item in held)
        {
            if (count == values.Count || !IsSame(item, values[count]))
            {
                return false;
            }

            count++;
        }

        return count == values.Count;
    }
}
