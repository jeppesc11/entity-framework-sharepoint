using System.Globalization;
using System.Text;

namespace SharePoint.Lists.Modeling;

/// <summary>
/// The characters that count as nothing when SharePoint compares two texts: <c>x</c>, the character and <c>x</c> is one text with <c>xx</c>. Among them are every emoji and the Romanian
/// <c>ș</c> and <c>ț</c>. So a query for <c>Mureș</c> also finds <c>Mureț</c> and <c>Mure</c>, which a reader takes for three.
/// </summary>
/// <remarks>
/// Verified on a tenant, on an English and a Danish Site, and Sites in eight more languages ignore the same ones. Asked for were U+00A0 to U+045F, U+1D00 to U+1DBF, U+1E00 to U+218F, U+2460 to
/// U+2473, U+FB00 to U+FB06 and U+FF01 to U+FF5E, and some characters that take two <c>char</c>s. There may be more among the others.
/// </remarks>
internal static class IgnoredCharacters
{
    private static readonly IReadOnlyList<(char First, char Last)> Ranges =
    [
        ('\u01F6', '\u01F9'), ('\u0218', '\u024F'), ('\u02A9', '\u02AF'), ('\u02DF', '\u02DF'), ('\u02EA', '\u02FF'), ('\u0349', '\u036F'), ('\u0373', '\u0373'), ('\u0376', '\u0377'),
        ('\u037B', '\u037D'), ('\u037F', '\u037F'), ('\u0387', '\u0387'), ('\u03CF', '\u03CF'), ('\u03D7', '\u03D9'), ('\u03F3', '\u0400'), ('\u040D', '\u040D'), ('\u0450', '\u0450'),
        ('\u045D', '\u045D'), ('\u1D00', '\u1DBF'), ('\u1E9B', '\u1E9F'), ('\u1EFA', '\u1EFF'), ('\u200D', '\u200F'), ('\u202A', '\u202F'), ('\u2047', '\u2064'), ('\u2066', '\u206F'),
        ('\u2071', '\u2071'), ('\u2090', '\u209C'), ('\u20AD', '\u20BF'), ('\u2139', '\u2152'), ('\u2183', '\u218B'),
        ('\uD800', '\uDFFF'), // Either half of whatever takes two.
    ];

    /// <summary>A text without any of them, which is as much of it as SharePoint compares.</summary>
    public static string LeaveOut(string text) => Without(text, Has);

    /// <summary>
    /// A text without those of them that nobody sees, such as the marks for the direction of writing and the joiners, which come along when a text is copied from Outlook or Excel. To a
    /// reader too, it is the same text.
    /// </summary>
    public static string LeaveOutUnseen(string text) => Without(text, character => Has(character) && char.GetUnicodeCategory(character) == UnicodeCategory.Format);

    private static bool Has(char character) => Ranges.Any(range => character >= range.First && character <= range.Last);

    private static string Without(string text, Func<char, bool> isLeftOut) =>
        Ascii.IsValid(text) || !text.Any(isLeftOut) ? text : string.Concat(text.Where(character => !isLeftOut(character)));
}
