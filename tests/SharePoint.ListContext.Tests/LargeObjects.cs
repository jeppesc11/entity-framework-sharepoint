using System.Reflection;

namespace SharePoint.Lists.Tests;

/// <summary>
/// The texts and arrays of a million or more that an object holds, itself or by way of others. That tells what is kept, where the memory that the process takes does not: other tests take some of
/// it too, and .NET lends each thread the arrays that answers are read with, and takes them back only after a while.
/// </summary>
internal static class LargeObjects
{
    private const int Large = 1_000_000;

    /// <summary>
    /// What an asynchronous method of .NET 11's own waits with; <c>null</c> on an older .NET, which has a class for each method instead. .NET gives neither the type of one nor what it holds.
    /// </summary>
    private static readonly Type? Continuation = typeof(object).Assembly.GetType("System.Runtime.CompilerServices.Continuation");

    /// <summary>The way to each of them, by the types that lead there.</summary>
    public static IReadOnlyList<string> HeldBy(object root)
    {
        var found = new List<string>();
        var seen = new HashSet<object>(ReferenceEqualityComparer.Instance);
        var left = new Queue<Held>([new Held(root, By: null)]);
        while (left.TryDequeue(out var next))
        {
            if (!seen.Add(next.Value))
            {
                continue;
            }

            if (next.Value is string { Length: >= Large } or Array { Length: >= Large })
            {
                found.Add(next.Way);
            }

            foreach (var held in In(next.Value))
            {
                left.Enqueue(new Held(held, next));
            }
        }

        return found;
    }

    /// <summary>What an object holds itself. What .NET knows of types and code is left out: the whole program hangs together by that.</summary>
    private static IEnumerable<object> In(object value) =>
        value switch
        {
            string or Pointer or MemberInfo or Assembly or Module => [],
            _ when Continuation?.IsInstanceOfType(value) is true => [],
            _ when value.GetType().IsPrimitive => [],
            Array array => array.GetType().GetElementType()!.IsPrimitive ? [] : array.Cast<object?>().OfType<object>(),
            _ => FieldsOf(value.GetType()).Select(field => field.GetValue(value)).OfType<object>(),
        };

    /// <summary>With those of the classes that it derives from: .NET gives the private ones of each class alone.</summary>
    private static IEnumerable<FieldInfo> FieldsOf(Type type)
    {
        for (var declaring = type; declaring is not null; declaring = declaring.BaseType)
        {
            foreach (var field in declaring.GetFields(BindingFlags.Instance | BindingFlags.Public | BindingFlags.NonPublic | BindingFlags.DeclaredOnly))
            {
                yield return field;
            }
        }
    }

    private sealed record Held(object Value, Held? By)
    {
        public string Way => By is null ? Value.GetType().Name : $"{By.Way} > {Value.GetType().Name}";
    }
}
