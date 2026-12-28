using System.Runtime.CompilerServices;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using Microsoft.CodeAnalysis;
using Microsoft.CodeAnalysis.CSharp;
using Microsoft.CodeAnalysis.CSharp.Syntax;

namespace SharePoint.Lists.Scaffolding.Tests;

/// <summary>
/// The rules of <c>docs/agents/coding-standards.md</c> that no analyzer of the SDK checks, held against every file in <c>src</c>, and one for the project files.
/// They are here since this project has the C# compiler already. A failure names each place, by file and line.
/// </summary>
public sealed partial class CodingStandardTests
{
    /// <summary>How deep branches, loops and <c>try</c> may sit inside each other in one function.</summary>
    private const int DeepestNesting = 3;

    private static readonly string Source = Path.GetFullPath(Path.Combine(ThisFolder(), "..", "..", "src"));

    private static readonly IReadOnlyList<SyntaxTree> Files = Directory.EnumerateFiles(Source, "*.cs", SearchOption.AllDirectories)
        .Where(path => !Path.GetRelativePath(Source, path).Split(Path.DirectorySeparatorChar).Any(folder => folder is "bin" or "obj"))
        .Select(path => CSharpSyntaxTree.ParseText(File.ReadAllText(path), new CSharpParseOptions(LanguageVersion.Latest), path))
        .ToList();

    [Fact]
    public void Conditional_expressions_are_not_nested() =>
        AssertNone(
            All<ConditionalExpressionSyntax>().Where(inner => WithoutParentheses(inner) is ConditionalExpressionSyntax),
            "is a conditional expression inside another. Say one condition at a time: a guard clause, a switch expression, or a method with a name.");

    [Fact]
    public void Nothing_follows_an_else_after_a_branch_that_has_left() =>
        AssertNone(
            All<IfStatementSyntax>().Where(branch => branch.Else is not null && Leaves(branch.Statement)).Select(branch => branch.Else!),
            "is an else after a branch that has returned, thrown or gone on. Leave it out, and what it holds stands on its own.");

    [Fact]
    public void An_if_else_is_not_nested_in_another_if() =>
        AssertNone(
            All<IfStatementSyntax>().Where(branch => !IsElseIf(branch) && Enclosing(branch).OfType<IfStatementSyntax>().Any(outer => branch.Else is not null || IsInElse(branch, outer))),
            "is an if-else inside another if. Turn the outer one round into a guard clause, or give the inner one a method with a name.");

    [Fact]
    public void Branches_and_loops_are_at_most_three_deep() =>
        AssertNone(
            All<StatementSyntax>().Where(statement => IsControlFlow(statement) && Enclosing(statement).Count() >= DeepestNesting),
            $"is more than {DeepestNesting} branches and loops deep. Give what is inside a method with a name.");

    [Fact]
    public void No_warning_is_suppressed() =>
        AssertNone(
            All<PragmaWarningDirectiveTriviaSyntax>()
                .Concat<SyntaxNode>(All<AttributeSyntax>().Where(attribute => attribute.Name.ToString().Contains("SuppressMessage", StringComparison.Ordinal)))
                .Concat(All<NullableDirectiveTriviaSyntax>()),
            "suppresses warnings. Change the code instead.");

    /// <summary>An application tells the lines of the log apart by it, whatever they say.</summary>
    [Fact]
    public void Every_line_of_the_log_has_an_event_id_of_its_own() =>
        AssertNone(
            All<ObjectCreationExpressionSyntax>().Where(created => created.Type.ToString() == "EventId").Select(id => (SyntaxNode)id.ArgumentList!.Arguments[0])
                .Concat(All<AttributeSyntax>().Where(attribute => attribute.Name.ToString() == "LoggerMessage").Select(line => line.ArgumentList!.Arguments[0]))
                .GroupBy(id => id.ToString())
                .SelectMany(same => same.Skip(1)),
            "gives a line of the log the event id of another. Take a number that none has.");

    /// <summary>The guides say that the library finds the related items first, and so do the errors. A developer reads the other word in a Query Plan only, beside the query that it is.</summary>
    [Fact]
    public void Only_the_Query_Plan_says_Reverse_Walk() =>
        AssertNone(
            Files.SelectMany(file => file.GetRoot().DescendantTokens())
                .Where(token => token.Parent is LiteralExpressionSyntax or InterpolatedStringTextSyntax)
                .Where(token => token.Text.Contains("Reverse Walk", StringComparison.OrdinalIgnoreCase))
                .Where(token => token.Parent!.FirstAncestorOrSelf<PropertyDeclarationSyntax>()?.Identifier.Text != "Description")
                .Select(token => token.GetLocation()),
            "says Reverse Walk, which the guide to querying explains as a word of the Query Plan alone. Say that the library finds the related items first.");

    [Fact]
    public void No_comment_puts_work_off()
    {
        var excuses =
            from file in Files
            from trivia in file.GetRoot().DescendantTrivia()
            where trivia.IsKind(SyntaxKind.SingleLineCommentTrivia) || trivia.IsKind(SyntaxKind.MultiLineCommentTrivia)
            where Excuse().IsMatch(trivia.ToString())
            select trivia.GetLocation();

        AssertNone(excuses, "puts work off. Do it now, or write an issue.");
    }

    [GeneratedRegex(@"\b(TODO|HACK|FIXME|XXX)\b", RegexOptions.IgnoreCase)]
    private static partial Regex Excuse();

    private static IEnumerable<T> All<T>() where T : SyntaxNode =>
        Files.SelectMany(file => file.GetRoot().DescendantNodes(descendIntoTrivia: true).OfType<T>());

    /// <summary>The nightly tests give the whole solution another version by it, so a project that names its own would be tested with the old one without a word.</summary>
    [Fact]
    public void Every_project_takes_the_version_of_PnP_Core_from_one_property()
    {
        var versions = new[] { "src", "tests", "samples" }
            .SelectMany(folder => Directory.EnumerateFiles(Path.Combine(Guides.Repository, folder), "*.csproj", SearchOption.AllDirectories))
            .SelectMany(project => XDocument.Load(project).Descendants("PackageReference"))
            .Where(package => package.Attribute("Include")!.Value.StartsWith("PnP.Core", StringComparison.Ordinal))
            .Select(package => package.Attribute("Version")?.Value)
            .ToList();

        Assert.NotEmpty(versions);
        Assert.All(versions, version => Assert.Equal("$(PnPCoreVersion)", version));
    }

    private static void AssertNone(IEnumerable<SyntaxNode> nodes, string problem) => AssertNone(nodes.Select(node => node.GetLocation()), problem);

    private static void AssertNone(IEnumerable<Location> places, string problem)
    {
        Assert.NotEmpty(Files);
        var found = places
            .Select(place => place.GetLineSpan())
            .Select(span => $"{Path.GetRelativePath(Source, span.Path)}:{span.StartLinePosition.Line + 1} {problem}")
            .ToList();
        Assert.True(found.Count == 0, string.Join(Environment.NewLine, found));
    }

    /// <summary>What an expression is directly inside, parentheses aside.</summary>
    private static SyntaxNode? WithoutParentheses(ExpressionSyntax expression) =>
        expression.Parent is ParenthesizedExpressionSyntax parentheses ? WithoutParentheses(parentheses) : expression.Parent;

    /// <summary>Whether nothing after a statement runs, since it ends by leaving.</summary>
    private static bool Leaves(StatementSyntax statement) =>
        statement switch
        {
            BlockSyntax { Statements: [.., var last] } => Leaves(last),
            YieldStatementSyntax yield => yield.IsKind(SyntaxKind.YieldBreakStatement),
            _ => statement is ReturnStatementSyntax or ThrowStatementSyntax or ContinueStatementSyntax or BreakStatementSyntax,
        };

    /// <summary>The branches, loops and <c>try</c> blocks a statement is inside, within its own function, innermost first.</summary>
    private static IEnumerable<StatementSyntax> Enclosing(StatementSyntax statement) =>
        statement.Ancestors()
            .TakeWhile(node => node is not (MemberDeclarationSyntax or LocalFunctionStatementSyntax or AnonymousFunctionExpressionSyntax))
            .OfType<StatementSyntax>()
            .Where(IsControlFlow);

    /// <summary>Whether a statement branches or loops. An <c>else if</c> goes on with the branch before it.</summary>
    private static bool IsControlFlow(StatementSyntax statement) =>
        statement is ForStatementSyntax or CommonForEachStatementSyntax or WhileStatementSyntax or DoStatementSyntax or SwitchStatementSyntax or TryStatementSyntax
        || (statement is IfStatementSyntax branch && !IsElseIf(branch));

    private static bool IsElseIf(IfStatementSyntax branch) => branch.Parent is ElseClauseSyntax;

    /// <summary>Whether a branch sits inside the last <c>else</c> of another, or of an <c>else if</c> after it.</summary>
    private static bool IsInElse(IfStatementSyntax branch, IfStatementSyntax outer) =>
        branch.Ancestors().TakeWhile(node => node != outer).OfType<ElseClauseSyntax>().Any();

    private static string ThisFolder([CallerFilePath] string path = "") => Path.GetDirectoryName(path)!;
}
