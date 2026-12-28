using System.Text.RegularExpressions;

namespace SharePoint.Lists.Tool;

/// <summary>Makes text from SharePoint, Microsoft Entra ID or an exception safe to print.</summary>
internal static partial class SafeText
{
    /// <summary>
    /// The text without anything that looks like an access token. No message is known to hold one; this keeps it that way
    /// for the messages the tool did not write itself. Control characters, which could steer the terminal, become spaces, but for line breaks.
    /// </summary>
    public static string Of(string text) =>
        ControlCharacter().Replace(Token().Replace(text, "[token removed]"), " ");

    /// <summary>
    /// The text as <see cref="Of"/> gives it, on one line: a name from SharePoint may hold a line break, and what follows it would look like a message of its own.
    /// </summary>
    public static string OnOneLine(string text) => LineBreaks().Replace(Of(text), " ");

    /// <summary>After "bearer" comes a token only if it is as long as one. A shorter word can be from a name, as in <c>Lists/Bearer bonds</c>.</summary>
    [GeneratedRegex(@"\beyJ[\w-]+(\.[\w-]*)+|(?<=\bbearer\s+)\S{20,}", RegexOptions.IgnoreCase)]
    private static partial Regex Token();

    [GeneratedRegex(@"[\p{Cc}-[\r\n]]")]
    private static partial Regex ControlCharacter();

    [GeneratedRegex(@"[\r\n\p{Zl}\p{Zp}]+")]
    private static partial Regex LineBreaks();
}
