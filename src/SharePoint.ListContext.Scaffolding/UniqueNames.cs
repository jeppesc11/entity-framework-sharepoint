using System.Globalization;

namespace SharePoint.Lists.Scaffolding;

/// <summary>A name something in the generated code should have.</summary>
/// <param name="Wanted">The name, a C# identifier.</param>
/// <param name="Origin">
/// What it comes from, e.g. a column's internal name: it decides who gets a name several want, so it must be the same each
/// time the Lists are scaffolded. An origin that is itself the name comes first, the others in ordinal order.
/// </param>
/// <param name="What">What it is the name of, as a warning says it, e.g. <c>column 'Due_x0020_Date' ('Due Date')</c>.</param>
/// <param name="Earlier">
/// The names it has in the files that were generated earlier, of which it keeps the first; empty if it is new. It has several only where List Contexts of one
/// folder call the class of a List differently.
/// </param>
internal readonly record struct WantedName(string Wanted, string Origin, string What, IReadOnlyList<string> Earlier)
{
    /// <summary>Whether the command asks for this name, so that nothing else can have it.</summary>
    public bool IsAsked { get; init; }
}

/// <summary>A name a scope has already, or had in the files that were generated earlier.</summary>
/// <param name="Name">The name.</param>
/// <param name="What">What has it, as a warning says it, e.g. <c>the item's id</c>.</param>
internal readonly record struct TakenName(string Name, string What);

/// <summary>The name something got.</summary>
/// <param name="Name">The name.</param>
/// <param name="Remarks">
/// What a warning has to say of it, one sentence each: what has the name without the number, if it got one, and what it stood for in the files that were
/// generated earlier, if that was something else. Code that uses the name then goes on compiling, with another column's values.
/// </param>
internal readonly record struct GivenName(string Name, IReadOnlyList<string> Remarks);

/// <summary>Gives everything that shares a scope, e.g. the properties of one Entity, a name of its own.</summary>
internal sealed class UniqueNames
{
    private readonly IReadOnlyList<WantedName> _names;
    private readonly string?[] _given;

    /// <summary>The places of the names, in the order in which they get theirs.</summary>
    private readonly IReadOnlyList<int> _order;

    /// <summary>What has each name that is used, as a clause that a sentence can end with.</summary>
    private readonly Dictionary<string, string> _used = new(StringComparer.OrdinalIgnoreCase);

    private UniqueNames(IReadOnlyList<WantedName> names)
    {
        _names = names;
        _given = new string?[names.Count];
        _order = Enumerable.Range(0, names.Count)
            .OrderBy(i => names[i].Origin == names[i].Wanted ? 0 : 1)
            .ThenBy(i => names[i].Origin, StringComparer.Ordinal)
            .ThenBy(i => names[i].Wanted, StringComparer.Ordinal)
            .ToList();
    }

    /// <summary>
    /// The names given, in the order of <paramref name="names"/>. Which one each gets does not depend on that order. What is asked for is given, and what has a
    /// name already keeps it. Of the others, the first origin gets the name itself, and the next ones the name with a number, which is never a name another
    /// wanted. Names that differ by case only count as the same: their files would be, on Windows, and they are easily mistaken.
    /// </summary>
    /// <param name="names">What the names should be, whatever they are for: columns, navigations, Lists of several Site Roles.</param>
    /// <param name="taken">The names the scope has already, which nothing can get.</param>
    /// <param name="reserved">The names that nothing new can get, but only what asks for one or has it already.</param>
    /// <param name="earlier">What the names of the scope stand for in the files that were generated earlier.</param>
    public static IReadOnlyList<GivenName> Of(
        IReadOnlyList<WantedName> names, IEnumerable<TakenName> taken, IEnumerable<TakenName> reserved, IEnumerable<TakenName> earlier)
    {
        var scope = new UniqueNames(names);
        scope.Take(taken);
        scope.GiveEach(name => name.IsAsked ? name.Wanted : null);
        scope.GiveEach(name => name.Earlier is [var first, ..] ? first : null);
        scope.Take(reserved);
        scope.GiveEach(name => name.Wanted);
        scope.NumberTheRest();

        var before = earlier.ToLookup(e => e.Name, e => e.What, StringComparer.OrdinalIgnoreCase);
        return names.Zip(scope._given, (name, given) => new GivenName(given!, scope.RemarksOn(name, given!, before[given!]))).ToList();
    }

    private void Take(IEnumerable<TakenName> names)
    {
        foreach (var (name, what) in names)
        {
            _used.TryAdd(name, $"{name} is {what}");
        }
    }

    /// <summary>Gives everything that has none yet the name it claims, if that is free.</summary>
    /// <param name="claimed">What it claims; <c>null</c> for nothing.</param>
    private void GiveEach(Func<WantedName, string?> claimed)
    {
        foreach (var i in _order.Where(i => _given[i] is null))
        {
            TryGive(i, claimed(_names[i]));
        }
    }

    private void NumberTheRest()
    {
        foreach (var i in _order.Where(i => _given[i] is null))
        {
            var number = 2;
            while (!TryGive(i, string.Create(CultureInfo.InvariantCulture, $"{Stem(_names[i].Wanted)}{number}")))
            {
                number++;
            }
        }
    }

    private bool TryGive(int i, string? name)
    {
        if (name is null || !_used.TryAdd(name, $"{name} is {_names[i].What}"))
        {
            return false;
        }

        _given[i] = name;
        return true;
    }

    /// <summary>What a warning has to say of a name: see <see cref="GivenName"/>.</summary>
    /// <param name="name">What it was given to.</param>
    /// <param name="given">The name.</param>
    /// <param name="before">What it stands for in the files that were generated earlier; empty if it is not in them.</param>
    private IReadOnlyList<string> RemarksOn(WantedName name, string given, IEnumerable<string> before)
    {
        var remarks = new List<string>();
        if (IsNumbered(given, name.Wanted) && _used.TryGetValue(name.Wanted, out var user))
        {
            remarks.Add($"It is not called {name.Wanted}, since {user}.");
        }

        if (!name.Earlier.Contains(given, StringComparer.OrdinalIgnoreCase) && before.FirstOrDefault() is { } other)
        {
            remarks.Add($"Before, it stood for {other}: check the code that uses it, which may still compile.");
        }

        return remarks;
    }

    /// <summary>What a number is put after. Digits after digits would read as another number.</summary>
    private static string Stem(string wanted) => char.IsDigit(wanted[^1]) ? $"{wanted}_" : wanted;

    private static bool IsNumbered(string name, string wanted) =>
        name.StartsWith(Stem(wanted), StringComparison.Ordinal) && name[Stem(wanted).Length..] is { Length: > 0 } number && number.All(char.IsAsciiDigit);
}
