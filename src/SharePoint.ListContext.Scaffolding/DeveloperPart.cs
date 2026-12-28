using System.Text;
using System.Text.RegularExpressions;

namespace SharePoint.Lists.Scaffolding;

/// <summary>
/// Reads which types a file that was not generated has, and which members the developer's own part of a class: nothing that is generated beside them can be called the same, or it does
/// not build. It knows only as much of C# as that takes, and where it finds a name too many, a class or a property gets a number that it did not need.
/// </summary>
internal static partial class DeveloperPart
{
    /// <summary>The members in every part of a class that the file has, each with the class. Those of a class inside it are none of its own.</summary>
    /// <param name="file">The file's text.</param>
    public static IEnumerable<(string Class, string Member)> MembersIn(string file)
    {
        var code = NotCode().Replace(file, " ");
        return PartialClass().Matches(code).SelectMany(
            part => DeclarationsIn(code, part.Index + part.Length).SelectMany(declaration => NamesOf(declaration.Text)),
            (part, member) => (part.Groups["name"].Value, member));
    }

    /// <summary>
    /// The types that the file has, each with its namespace, but not those inside another type. A partial class is none of them: it may be the developer's part of a generated one.
    /// </summary>
    /// <param name="file">The file's text.</param>
    public static IEnumerable<(string Namespace, string Type)> TypesIn(string file) => TypesIn(NotCode().Replace(file, " "), 0, []);

    private static IEnumerable<(string Namespace, string Type)> TypesIn(string code, int start, IReadOnlyList<string> outer)
    {
        var parts = outer;
        foreach (var (text, body) in DeclarationsIn(code, start))
        {
            if (Namespace().Match(text) is { Success: true } name)
            {
                // One that has no braces is that of all that follows.
                IReadOnlyList<string> named = [.. outer, name.Groups["name"].Value];
                parts = body is null ? named : outer;
                foreach (var type in body is { } open ? TypesIn(code, open, named) : [])
                {
                    yield return type;
                }

                continue;
            }

            foreach (var type in Type().IsMatch(text) && !PartialClass().IsMatch(text) ? NamesOf(text) : [])
            {
                yield return (string.Join('.', parts), type);
            }
        }
    }

    /// <summary>
    /// The declarations between the braces of a class, or of a namespace, without what is between braces of their own. What follows such a brace is one too, as the value in <c>{ get; } = 1;</c> is,
    /// which declares nothing.
    /// </summary>
    /// <param name="code">The file without comments and texts.</param>
    /// <param name="open">Where that begins, after the opening brace.</param>
    /// <returns>Each declaration, and where what is between its own braces begins, if it has any.</returns>
    private static IEnumerable<(string Text, int? Body)> DeclarationsIn(string code, int open)
    {
        var declaration = new StringBuilder();
        int? body = null;
        var depth = 1;
        for (var at = open; at < code.Length && depth > 0; at++)
        {
            var c = code[at];
            depth -= c == '}' ? 1 : 0;
            if (depth == 1 && c is not '}')
            {
                declaration.Append(c);
            }

            if (c == '{')
            {
                body ??= at + 1;
                depth++;
            }

            if (depth == 1 && c is ';' or '}')
            {
                yield return (declaration.ToString(), body);
                declaration.Clear();
                body = null;
            }
        }
    }

    /// <summary>What a declaration declares, but for nothing that a generated name could be, which never begins with a small letter from a to z. Fields and events may be several.</summary>
    private static IEnumerable<string> NamesOf(string declaration)
    {
        var text = Attributes().Replace(declaration, "").TrimStart();
        var first = Named().Matches(text).FirstOrDefault(name => CSharpText.IsIdentifier(name.Groups["name"].Value));
        IEnumerable<string> names = text switch
        {
            ['=', ..] => [],
            [',', ..] => FieldsIn(text),
            _ when first is null => [],
            _ when first.Groups["next"].Value is "=" or ";" => FieldsIn(text),
            _ => [first.Groups["name"].Value],
        };
        return names.Where(name => CSharpText.IsIdentifier(name) && !char.IsAsciiLetterLower(name[0]));
    }

    /// <summary>The names in <c>int A = 1, B;</c>, or in what follows a value with braces there.</summary>
    private static IEnumerable<string> FieldsIn(string declaration)
    {
        // A comma between brackets is one of a type or of a value.
        var (text, before) = (declaration, "");
        while (text != before)
        {
            (text, before) = (Brackets().Replace(text, " "), text);
        }

        return text.Split(',').Select(field => Field().Match(field)).Where(field => field.Success).Select(field => field.Groups["name"].Value);
    }

    /// <summary>Texts and characters. Those with a value inside them come first, if they can be read as such.</summary>
    private const string PlainText = """
        (@\$?|\$@)"([^"]|"")*" | "([^"\\\n]|\\.)*" | '([^'\\\n]|\\.)*'
        """;

    /// <summary>A value inside a text, which may have texts of its own.</summary>
    private const string Value = $$"""\{(?> {{PlainText}} | \{(?> {{PlainText}} | [^{}"] )*\} | [^{}"] )+\}""";

    private const string TextWithValues = $$"""(\$@|@\$)"(?> "" | \{\{ | {{Value}} | [^"{] )*" | \$"(?!"")(?> \\. | \{\{ | {{Value}} | [^"\\\n{] )*" """;

    /// <summary>One that has such texts in its values again.</summary>
    private const string OuterValue = $$"""\{(?> {{TextWithValues}} | {{PlainText}} | \{(?> {{PlainText}} | [^{}"] )*\} | [^{}"] )+\}""";

    private const string Text = $$"""(\$@|@\$)"(?> "" | \{\{ | {{OuterValue}} | [^"{] )*" | \$"(?!"")(?> \\. | \{\{ | {{OuterValue}} | [^"\\\n{] )*" | {{PlainText}}""";

    /// <summary>Comments, lines for the preprocessor, texts and characters, in which a brace or a name is none.</summary>
    [GeneratedRegex(
        """" //[^\n]* | /\*.*?\*/ | ^[ \t]*\#[^\n]* | (?<raw>"{3,}).*?\k<raw>"* | """" + Text,
        RegexOptions.Singleline | RegexOptions.Multiline | RegexOptions.IgnorePatternWhitespace | RegexOptions.ExplicitCapture | RegexOptions.CultureInvariant)]
    private static partial Regex NotCode();

    [GeneratedRegex($@"\bpartial\s+class\s+(?<name>{CSharpText.NamePattern})[^{{;]*\{{", RegexOptions.CultureInvariant)]
    private static partial Regex PartialClass();

    [GeneratedRegex($@"^\s*namespace\s+(?<name>{CSharpText.NamePattern}(\.{CSharpText.NamePattern})*)", RegexOptions.CultureInvariant)]
    private static partial Regex Namespace();

    [GeneratedRegex(@"\b(class|struct|interface|enum|record|delegate)\b", RegexOptions.CultureInvariant)]
    private static partial Regex Type();

    [GeneratedRegex(@"\([^()]*\)|\[[^\[\]]*\]|<[^<>=;]*>", RegexOptions.CultureInvariant)]
    private static partial Regex Brackets();

    /// <summary>One of several fields: the first has the type before its name.</summary>
    [GeneratedRegex($@"(^\s*|\s)(?<name>{CSharpText.NamePattern})\s*([=;]|$)", RegexOptions.CultureInvariant)]
    private static partial Regex Field();

    [GeneratedRegex(@"^(\s*\[[^\]]*\])+", RegexOptions.CultureInvariant)]
    private static partial Regex Attributes();

    /// <summary>A name, and what can follow the one that is declared: a body, a value, parameters, a base class, or nothing.</summary>
    [GeneratedRegex($@"(?<name>{CSharpText.NamePattern})\s*(<[^<>(){{}}=;]*>\s*)?(?<next>[{{=;(]|:(?!:))", RegexOptions.CultureInvariant)]
    private static partial Regex Named();
}
