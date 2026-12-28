using System.Runtime.CompilerServices;
using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace SharePoint.Lists.Scaffolding.Tests;

/// <summary>
/// The README and the guides in <c>docs</c>, with their samples, and the Lists that their example has: those of the Playground's PnP templates, so all of
/// it can be tried there. The unit tests run the samples over a fake SharePoint, and the integration tests on a tenant.
/// </summary>
internal static partial class Guides
{
    /// <summary>Can be read alone, so its samples use the model of its own command.</summary>
    public const string Readme = "README.md";

    /// <summary>The guide whose command gives the model that the samples of every guide use.</summary>
    public const string Scaffolding = "docs/scaffolding.md";

    public const string Querying = "docs/querying.md";

    public const string Saving = "docs/saving.md";

    public const string SigningIn = "docs/sign-in.md";

    public const string Playground = "samples/SharePoint.ListContext.Playground";

    /// <summary>Where the guides have you put the id of your app registration. The tool finds it there, and so does a sample.</summary>
    public const string ClientIdVariable = "ENTRAID_APP_ID";

    public static readonly string Repository = Path.GetFullPath(Path.Combine(ThisFolder(), "..", ".."));

    /// <summary>The guides, by their paths in the repository, in alphabetical order, as their samples are run.</summary>
    public static readonly IReadOnlyList<string> All =
        Directory.GetFiles(Path.Combine(Repository, "docs"), "*.md").Select(path => $"docs/{Path.GetFileName(path)}").Order(StringComparer.Ordinal).ToList();

    public static string Text(string document) => File.ReadAllText(Path.Combine(Repository, document)).ReplaceLineEndings("\n");

    /// <summary>The samples of a document in a language, as what follows <c>```</c> calls it.</summary>
    public static IEnumerable<string> Samples(string document, string language) =>
        Sample().Matches(Text(document)).Where(m => m.Groups[1].Value == language).Select(m => m.Groups[2].Value);

    /// <summary>A document without its samples.</summary>
    public static string Prose(string document) => Sample().Replace(Text(document), "");

    /// <summary>What a document says right before the one of its samples that has these words in it: after the sample before that, or from the top.</summary>
    public static string Before(string document, string words)
    {
        var text = Text(document);
        var samples = Sample().Matches(text).ToList();
        var sample = samples.Single(m => m.Groups[2].Value.Contains(words, StringComparison.Ordinal));
        var from = samples.TakeWhile(m => m != sample).Select(m => m.Index + m.Length).LastOrDefault();
        return text[from..sample.Index];
    }

    /// <summary>The C# samples that use the model of a document's command.</summary>
    public static List<string> SamplesUsing(string model) =>
        (model == Readme ? [Readme] : All).SelectMany(document => Samples(document, "csharp")).Where(sample => !TakesFieldValuesApart(sample)).ToList();

    /// <summary>
    /// The sample that takes PnP.Core's field values apart. The Lists of the example have no columns that are read as those, so it is run by itself, with a
    /// model that has.
    /// </summary>
    public static string FieldValues => All.SelectMany(document => Samples(document, "csharp")).Single(TakesFieldValuesApart);

    /// <summary>What the guides show of the log for two of their samples. The time that a query takes is another every time.</summary>
    public static IReadOnlyList<string> LinesOfQueriesThatRan =>
        Samples(Querying, "text").Single(sample => sample.StartsWith("Ran a query", StringComparison.Ordinal) && !sample.Contains(" failed ", StringComparison.Ordinal)).Split('\n');

    private static bool TakesFieldValuesApart(string sample) => sample.Contains("OfType<IField", StringComparison.Ordinal);

    /// <summary>The commands of a document that scaffold.</summary>
    public static IEnumerable<string> Commands(string document) =>
        Samples(document, "sh").Where(s => s.StartsWith("dotnet listcontext scaffold", StringComparison.Ordinal));

    /// <summary>What the tool gets of a command that scaffolds, with another folder to write to.</summary>
    public static string[] ArgumentsOf(string command, string folder)
    {
        var words = OnOneLine(command).Split(' ');
        var arguments = words[Array.IndexOf(words, "scaffold")..]; // What comes before starts the tool.
        arguments[Array.IndexOf(arguments, "--output") + 1] = folder;
        return arguments;
    }

    /// <summary>A command as it is typed, without the <c>\</c> of a shell, or PowerShell's backtick, that let it go on on the next line.</summary>
    public static string OnOneLine(string command) => GoesOn().Replace(command, " ");

    /// <summary>The Lists in the Playground's template of a Site, such as <c>sales-denmark</c>.</summary>
    public static IReadOnlyList<XElement> ListsOf(string site) =>
        XDocument.Load(Path.Combine(Repository, Playground, "Templates", $"{site}.xml")).Descendants().Where(element => element.Name.LocalName == "ListInstance").ToList();

    [GeneratedRegex(@"^```(\w+)\n(.*?)\n```$", RegexOptions.Multiline | RegexOptions.Singleline)]
    private static partial Regex Sample();

    [GeneratedRegex(@" [\\`]\n *")]
    private static partial Regex GoesOn();

    private static string ThisFolder([CallerFilePath] string path = "") => Path.GetDirectoryName(path)!;
}
