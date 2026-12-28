using System.Text;
using System.Text.RegularExpressions;

namespace SharePoint.Lists.Scaffolding;

/// <summary>
/// Reads which members the developer's own part of a class has, in a file that was not generated: nothing that is generated beside it can be called the same, or the class does not
/// build. It knows only as much of C# as that takes, and where it finds a name too many, a property gets a number that it did not need.
/// </summary>
internal static partial class DeveloperPart
{
    /// <summary>The members in every part of a class that the file has, each with the class. Those of a class inside it are none of its own.</summary>
    /// <param name="file">The file's text.</param>
    public static IEnumerable<(string Class, string Member)> MembersIn(string file)
    {
        var code = NotCode().Replace(file, " ");
        return PartialClass().Matches(code).SelectMany(
            part => DeclarationsIn(code, part.Index + part.Length).Select(NameOf).OfType<string>(),
            (part, member) => (part.Groups["name"].Value, member));
    }

    /// <summary>
    /// The declarations between the braces of a class, without what is between braces of their own. What follows such a brace is one too, as the value in <c>{ get; } = 1;</c> is,
    /// which declares nothing.
    /// </summary>
    /// <param name="code">The file without comments and texts.</param>
    /// <param name="open">Where the class has its opening brace, or after it.</param>
    private static IEnumerable<string> DeclarationsIn(string code, int open)
    {
        var declaration = new StringBuilder();
        var depth = 1;
        foreach (var c in code.Skip(open).TakeWhile(_ => depth > 0))
        {
            depth -= c == '}' ? 1 : 0;
            if (depth == 1 && c is not '}')
            {
                declaration.Append(c);
            }

            depth += c == '{' ? 1 : 0;
            if (depth == 1 && c is ';' or '}')
            {
                yield return declaration.ToString();
                declaration.Clear();
            }
        }
    }

    /// <summary>What a declaration declares; <c>null</c> for nothing that a generated name could be, which never begins with a small letter from a to z.</summary>
    private static string? NameOf(string declaration)
    {
        var text = Attributes().Replace(declaration, "").TrimStart();
        if (text.StartsWith('='))
        {
            return null;
        }

        var name = Named().Matches(text).Select(m => m.Groups["name"].Value).FirstOrDefault(CSharpText.IsIdentifier);
        return name is null || char.IsAsciiLetterLower(name[0]) ? null : name;
    }

    /// <summary>Comments, lines for the preprocessor, texts and characters, in which a brace or a name is none.</summary>
    [GeneratedRegex(
        """"
        //[^\n]* | /\*.*?\*/ | ^[ \t]*\#[^\n]* |
        (?<raw>"{3,}).*?\k<raw>"* | (@\$?|\$@)"([^"]|"")*" | "([^"\\\n]|\\.)*" | '([^'\\\n]|\\.)*'
        """",
        RegexOptions.Singleline | RegexOptions.Multiline | RegexOptions.IgnorePatternWhitespace | RegexOptions.ExplicitCapture | RegexOptions.CultureInvariant)]
    private static partial Regex NotCode();

    [GeneratedRegex($@"\bpartial\s+class\s+(?<name>{CSharpText.NamePattern})[^{{;]*\{{", RegexOptions.CultureInvariant)]
    private static partial Regex PartialClass();

    [GeneratedRegex(@"^(\s*\[[^\]]*\])+", RegexOptions.CultureInvariant)]
    private static partial Regex Attributes();

    /// <summary>A name, and what can follow the one that is declared: a body, a value, parameters, a base class, or nothing.</summary>
    [GeneratedRegex($@"(?<name>{CSharpText.NamePattern})\s*(<[^<>(){{}}=;]*>\s*)?([{{=;(]|:(?!:))", RegexOptions.CultureInvariant)]
    private static partial Regex Named();
}
