using System.Text.RegularExpressions;

namespace SharePoint.Lists.Tool;

/// <summary>Makes text from SharePoint, Microsoft Entra ID or an exception safe to print.</summary>
internal static partial class SafeText
{
    /// <summary>
    /// The text without anything that looks like an access token. No message is known to hold one; this keeps it that way
    /// for the messages the tool did not write itself. Control characters, which could steer the terminal, become spaces.
    /// </summary>
    public static string Of(string text) =>
        ControlCharacter().Replace(Token().Replace(text, "[token removed]"), " ");

    [GeneratedRegex(@"\beyJ[\w-]+(\.[\w-]*)+|(?<=\bbearer\s+)\S+", RegexOptions.IgnoreCase)]
    private static partial Regex Token();

    [GeneratedRegex(@"[\p{Cc}-[\r\n]]")]
    private static partial Regex ControlCharacter();
}
