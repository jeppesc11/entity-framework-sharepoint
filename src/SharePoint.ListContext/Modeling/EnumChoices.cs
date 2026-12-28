using System.Globalization;

namespace SharePoint.Lists.Modeling;

/// <summary>
/// Which choices of a Choice column an enum's member stands for: those of its names. There are two for one that keeps the name of a choice from before it was renamed, as in
/// <c>enum Step { New = 1, Planned = 1 }</c>, since items may still hold that.
/// </summary>
internal static class EnumChoices
{
    /// <summary>Every name of the member with a value; none if no member has it.</summary>
    /// <param name="enumType">The enum.</param>
    /// <param name="value">The value, as the enum or as a number of any type.</param>
    public static IEnumerable<string> NamesOf(Type enumType, object value)
    {
        // The members are made what the value is, as C# does it. The other way, a byte would keep 2 of 258.
        return Enum.GetNames(enumType).Where(name => value.Equals(Convert.ChangeType(Enum.Parse(enumType, name), value.GetType(), CultureInfo.InvariantCulture)));
    }

    /// <summary>The name to save a member as. .NET has one for each, which may be that of a choice that the column no longer has.</summary>
    /// <param name="member">The member.</param>
    /// <param name="choices">The choices of the column; <c>null</c> where they are not known.</param>
    public static string NameToSave(Enum member, IReadOnlyList<string>? choices)
    {
        var name = $"{member}";
        return choices is null || choices.Contains(name, StringComparer.Ordinal)
            ? name
            : NamesOf(member.GetType(), member).FirstOrDefault(other => choices.Contains(other, StringComparer.Ordinal)) ?? name;
    }
}
