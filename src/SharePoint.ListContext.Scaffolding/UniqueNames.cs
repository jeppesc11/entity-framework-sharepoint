using System.Globalization;

namespace SharePoint.Lists.Scaffolding;

/// <summary>A name something in the generated code should have.</summary>
/// <param name="Wanted">The name, a C# identifier.</param>
/// <param name="Origin">
/// What it comes from, e.g. a column's internal name: it decides who gets a name several want, so it must be the same each
/// time the Lists are scaffolded. An origin that is itself the name comes first, the others in ordinal order.
/// </param>
/// <param name="What">What it is the name of, as a warning says it, e.g. <c>column 'Due_x0020_Date' ('Due Date')</c>.</param>
internal readonly record struct WantedName(string Wanted, string Origin, string What);

/// <summary>A name a scope has already.</summary>
/// <param name="Name">The name.</param>
/// <param name="What">What has it, as a warning says it, e.g. <c>the item's id</c>.</param>
internal readonly record struct TakenName(string Name, string What);

/// <summary>The name something got.</summary>
/// <param name="Name">The name.</param>
/// <param name="WhyNumbered">
/// A sentence saying what has the name that was wanted; <c>null</c> if it is this. It belongs in a warning: when a new column
/// takes a name, code using that name goes on compiling, with another column's values.
/// </param>
internal readonly record struct GivenName(string Name, string? WhyNumbered);

/// <summary>Gives everything that shares a scope, e.g. the properties of one Entity, a name of its own.</summary>
internal static class UniqueNames
{
    /// <summary>
    /// The names given, in the order of <paramref name="names"/>. Which one each gets does not depend on that order: the
    /// first origin gets the name itself, and the next ones the name with a number, which is never a name another wanted.
    /// Names that differ by case only count as the same: their files would be, on Windows, and they are easily mistaken.
    /// </summary>
    /// <param name="names">What the names should be, whatever they are for: columns, navigations, Lists of several Site Roles.</param>
    /// <param name="taken">The names the scope has already.</param>
    public static IReadOnlyList<GivenName> Of(IReadOnlyList<WantedName> names, IEnumerable<TakenName> taken)
    {
        var used = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        foreach (var (name, what) in taken)
        {
            used.TryAdd(name, $"{name} is {what}");
        }

        var given = new GivenName[names.Count];
        var ordered = Enumerable.Range(0, names.Count)
            .OrderBy(i => names[i].Origin == names[i].Wanted ? 0 : 1)
            .ThenBy(i => names[i].Origin, StringComparer.Ordinal)
            .ThenBy(i => names[i].Wanted, StringComparer.Ordinal)
            .ToList();
        var numbered = ordered.Where(i => !TryGive(i, names[i].Wanted, whyNumbered: null)).ToList();
        foreach (var i in numbered)
        {
            var whyNumbered = $"It is not called {names[i].Wanted}, since {used[names[i].Wanted]}.";

            // Digits after digits would read as another number.
            var stem = char.IsDigit(names[i].Wanted[^1]) ? $"{names[i].Wanted}_" : names[i].Wanted;
            var number = 2;
            while (!TryGive(i, string.Create(CultureInfo.InvariantCulture, $"{stem}{number}"), whyNumbered))
            {
                number++;
            }
        }

        return given;

        bool TryGive(int i, string name, string? whyNumbered)
        {
            given[i] = new GivenName(name, whyNumbered);
            return used.TryAdd(name, $"{name} is {names[i].What}");
        }
    }
}
