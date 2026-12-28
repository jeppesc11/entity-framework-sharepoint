namespace SharePoint.Lists.Scaffolding;

/// <summary>What <see cref="Scaffolder"/> generated: the files, not yet written anywhere.</summary>
/// <param name="Files">One file per Entity, and one for the List Context.</param>
/// <param name="Warnings">Everything left out of the model, and everything it cannot do, one sentence each.</param>
public sealed record ScaffoldedCode(IReadOnlyList<ScaffoldedFile> Files, IReadOnlyList<string> Warnings);

/// <summary>A generated file.</summary>
/// <param name="Name">The file's name, e.g. <c>Order.cs</c>.</param>
/// <param name="Content">The C# code, with <c>\n</c> line endings on every platform.</param>
public sealed record ScaffoldedFile(string Name, string Content)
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
        CSharpText.Header.ReplaceLineEndings("\n").Split('\n').All(line => file.ReadLine() == line);
}
