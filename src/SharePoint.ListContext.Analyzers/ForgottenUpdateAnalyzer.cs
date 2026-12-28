using System.Collections.Immutable;
using Microsoft.CodeAnalysis;
using Microsoft.CodeAnalysis.Diagnostics;
using Microsoft.CodeAnalysis.Operations;

namespace SharePoint.Lists.Analyzers;

/// <summary>Warns of an item that a method reads and changes, and that no Update takes before it saves.</summary>
[DiagnosticAnalyzer(LanguageNames.CSharp)]
public sealed class ForgottenUpdateAnalyzer : DiagnosticAnalyzer
{
    private static readonly DiagnosticDescriptor ForgottenUpdate = new(
        "SPLC001",
        "An item is changed without an Update",
        "What is set in {0} is not saved: no Update is registered for the item. Changes are not tracked, so an item that was changed needs an Update.",
        "Usage",
        DiagnosticSeverity.Warning,
        isEnabledByDefault: true,
        helpLinkUri: "https://github.com/jeppesc11/entity-framework-sharepoint/blob/main/docs/saving.md#if-you-forget-an-update");

    /// <inheritdoc />
    public override ImmutableArray<DiagnosticDescriptor> SupportedDiagnostics { get; } = ImmutableArray.Create(ForgottenUpdate);

    /// <inheritdoc />
    public override void Initialize(AnalysisContext context)
    {
        context.EnableConcurrentExecution();
        context.ConfigureGeneratedCodeAnalysis(GeneratedCodeAnalysisFlags.None);
        context.RegisterCompilationStartAction(start =>
        {
            if (LibraryTypes.In(start.Compilation) is { } library)
            {
                var unsaved = new UnsavedProperties(start.Compilation);
                start.RegisterOperationBlockAction(code => Analyze(code, library, unsaved));
            }
        });
    }

    private static void Analyze(OperationBlockAnalysisContext code, LibraryTypes library, UnsavedProperties unsaved)
    {
        var lost = new HashSet<Change>();
        foreach (var block in code.OperationBlocks.Where(block => block.Descendants().OfType<IInvocationOperation>().Any(call => library.IsSave(call.TargetMethod))))
        {
            var whole = code.GetControlFlowGraph(block);
            var shared = Functions.SharedIn(whole.OriginalOperation);
            foreach (var function in Functions.In(whole))
            {
                try
                {
                    lost.UnionWith(FunctionWalk.LostIn(function, shared, library, code.Compilation, code.CancellationToken));
                }
                catch (InsufficientExecutionStackException)
                {
                    // An expression in it is too long to go through, so what else it registers is not known, and nothing is said of it.
                }
            }
        }

        foreach (var item in lost.Where(change => !unsaved.Has(change.Items.Entity, change.Property)).GroupBy(change => change.Items))
        {
            var changes = item.OrderBy(change => change.At.SpanStart).ToList();
            var properties = changes.Select(change => $"'{item.Key.Entity.Name}.{change.Property}'").Distinct();
            code.ReportDiagnostic(Diagnostic.Create(ForgottenUpdate, changes[0].At.GetLocation(), string.Join(", ", properties)));
        }
    }
}
