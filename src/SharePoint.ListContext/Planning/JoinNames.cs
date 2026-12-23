using System.Globalization;
using System.Text.RegularExpressions;
using SharePoint.Lists.Gateway;

namespace SharePoint.Lists.Planning;

/// <summary>
/// The names of the Server Joins and projected fields of one step, each different from every other. SharePoint refuses a view
/// with two of the same name, or with a field named like any column of the step's own List, mapped or not. Of two names that
/// differ only in case it gives both fields the same value, without an error (each verified on a tenant).
/// </summary>
/// <param name="list">The schema of the step's own List.</param>
internal sealed partial class JoinNames(ListSchema list)
{
    private readonly HashSet<string> _aliases = new(StringComparer.OrdinalIgnoreCase);
    private readonly HashSet<string> _fields = new(list.Columns.Select(c => c.InternalName), StringComparer.OrdinalIgnoreCase);

    /// <summary>
    /// The alias of the List a navigation joins: the navigation's name, after the alias of the join it continues, with a number if
    /// another join has it, as one can: a navigation <c>Owner_Office</c> reads like the path <c>Owner.Office</c>.
    /// </summary>
    /// <param name="parent">The alias of the join it continues; <c>null</c> for one from the step's own List.</param>
    /// <param name="navigation">The navigation's name.</param>
    public string Alias(string? parent, string navigation) =>
        Unused(parent is null ? Ascii(navigation) : $"{parent}_{Ascii(navigation)}", _aliases);

    /// <summary>
    /// The name a joined List's column is projected under, with a number if another field, or a column of the step's List, has it.
    /// </summary>
    /// <param name="alias">The joined List's alias.</param>
    /// <param name="columnName">The column's internal name.</param>
    public string Field(string alias, string columnName) => Unused($"{alias}_{columnName}", _fields);

    private static string Unused(string wanted, HashSet<string> used)
    {
        var name = wanted;
        for (var number = 2; !used.Add(name); number++)
        {
            name = string.Create(CultureInfo.InvariantCulture, $"{wanted}_{number}");
        }

        return name;
    }

    /// <summary>
    /// A name with every letter outside ASCII as SharePoint's own internal names have it: <c>Køber</c> as <c>K_x00f8_ber</c>, since
    /// it refuses a projected field with any other letter in its name (verified on a tenant). A name that is written
    /// like that already gets its underscore escaped, <c>K_x005f_x00f8_ber</c>, so no two names become the same.
    /// </summary>
    private static string Ascii(string name) =>
        string.Concat(StartOfEscape().Replace(name, "_x005f_").Select(c => char.IsAscii(c) ? c.ToString() : string.Create(CultureInfo.InvariantCulture, $"_x{(int)c:x4}_")));

    /// <summary>The underscore of what reads as an escaped letter, also where the underscore after it comes from escaping the next letter.</summary>
    [GeneratedRegex(@"_(?=x[0-9a-fA-F]{4}(_|[^\x00-\x7F]))", RegexOptions.CultureInvariant)]
    private static partial Regex StartOfEscape();
}
