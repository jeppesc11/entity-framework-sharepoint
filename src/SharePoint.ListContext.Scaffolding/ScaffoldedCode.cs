using System.Text.RegularExpressions;

namespace SharePoint.Lists.Scaffolding;

/// <summary>What <see cref="Scaffolder"/> generated: the files, not yet written anywhere.</summary>
/// <param name="Files">One file per Entity, and one for the List Context.</param>
/// <param name="Warnings">Everything left out of the model, and everything it cannot do, one sentence each.</param>
public sealed record ScaffoldedCode(IReadOnlyList<ScaffoldedFile> Files, IReadOnlyList<string> Warnings);

/// <summary>A generated file.</summary>
/// <param name="Name">The file's name, e.g. <c>Order.cs</c>.</param>
/// <param name="Content">The C# code, with <c>\n</c> line endings on every platform.</param>
public sealed partial record ScaffoldedFile(string Name, string Content)
{
    /// <summary>What the file of a generated class is called.</summary>
    internal static string NameOf(string className) => $"{className}.cs";

    /// <summary>Whether this one is.</summary>
    internal bool WasGenerated => IsGenerated(new StringReader(Content));

    /// <summary>
    /// Whether a file on disk is one that was generated: it starts with the whole header of a generated file, whatever its
    /// line endings. Anything else may be a developer's own code.
    /// </summary>
    /// <param name="file">The file's text, from its start.</param>
    internal static bool IsGenerated(TextReader file) =>
        HeaderLines.All(line => file.ReadLine() == line);

    /// <summary>
    /// Refuses generated files in which git left a conflict. Its two sides may say different things of a name, and what the file reads as with both is not certain to be what either said.
    /// </summary>
    /// <param name="files">The files. A developer's own may have a conflict.</param>
    /// <exception cref="ScaffoldingException">One of them has one.</exception>
    internal static void RefuseConflicts(IEnumerable<ScaffoldedFile> files)
    {
        // The header itself can be in the conflict, so a line of it anywhere counts.
        var conflicts = files.Where(f => f.Content.Contains(HeaderLines[1], StringComparison.Ordinal) && ConflictMarker().IsMatch(f.Content)).Select(f => f.Name).ToList();
        if (conflicts.Count > 0)
        {
            throw new ScaffoldingException(
                $"Nothing was written, since git left a conflict in {string.Join(", ", conflicts)}, so it is not certain which names your code uses. " +
                "Take one side of every generated file whole, the same side for all of them, and run the tool again.");
        }
    }

    private static readonly string[] HeaderLines = CSharpText.Header.ReplaceLineEndings("\n").Split('\n');

    /// <summary>What git puts at the start of a line around each side. Nothing that is generated begins a line so.</summary>
    [GeneratedRegex(@"^(<{7}|\|{7}|={7}|>{7})( |\r?$)", RegexOptions.Multiline | RegexOptions.CultureInvariant)]
    private static partial Regex ConflictMarker();
}
