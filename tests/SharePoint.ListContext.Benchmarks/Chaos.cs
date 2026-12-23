using System.Collections.Concurrent;
using System.Text.Json;

namespace SharePoint.Lists.Benchmarks;

/// <summary>
/// Runs the benchmark's List Context queries again and again while Dev Proxy injects latency, throttling or faults, and
/// checks that every query either returns exactly the rows of a snapshot taken without Dev Proxy, or fails with an
/// exception: never a partial or wrong answer, never a failure that sticks. See the integration tests' DevProxy folder.
/// </summary>
public static class Chaos
{
    private const string CancellationProbe = "Every main item, cancelled at random";

    private sealed record Snapshot(string OrderTitle, string CustomerNo, List<int?> CustomerIds, Dictionary<string, List<string>> Results);

    /// <summary>Records every scenario's rows. Run it without Dev Proxy.</summary>
    public static async Task SnapshotAsync(IListContextFactory<BenchmarkContext> lists, Uri site, string path)
    {
        var data = await Benchmark.Data.LoadAsync(lists);
        var results = new Dictionary<string, List<string>>();
        foreach (var scenario in Benchmark.Scenarios(site, data))
        {
            await using var context = lists.Create();
            results[scenario.Name] = Sorted(await scenario.ListContext(context));
            Console.WriteLine($"{scenario.Name}: {results[scenario.Name].Count} rows");
        }

        await File.WriteAllTextAsync(path, JsonSerializer.Serialize(new Snapshot(data.OrderTitle, data.CustomerNo, data.CustomerIds, results)));
        Console.WriteLine($"Snapshot written to {path}");
    }

    /// <summary>Returns 0 if no query returned a wrong answer and every scenario that failed later succeeded again.</summary>
    public static async Task<int> RunAsync(IListContextFactory<BenchmarkContext> lists, Uri site, string path, int rounds, int parallel)
    {
        var snapshot = JsonSerializer.Deserialize<Snapshot>(await File.ReadAllTextAsync(path))!;
        var data = new Benchmark.Data(snapshot.OrderTitle, snapshot.CustomerNo, snapshot.CustomerIds);
        var scenarios = Benchmark.Scenarios(site, data).ToList();
        var expectedMain = snapshot.Results["Every main item (paging)"];
        var outcomes = new ConcurrentQueue<(int Round, string Scenario, string Outcome)>();

        var queries = scenarios
            .Select(s => (s.Name, Run: (Func<Task<string>>)(() => RunScenarioAsync(lists, s, snapshot.Results[s.Name]))))
            .Append((CancellationProbe, () => RunCancelledAsync(lists, expectedMain)))
            .ToList();

        Console.WriteLine($"Chaos: {rounds} rounds, {queries.Count} queries per round, {parallel} at a time.");
        // After the rounds, up to three recovery rounds run again only the queries whose last run failed, so a failure in
        // the last round still gets its chance to recover.
        for (var round = 1; round <= rounds + 3; round++)
        {
            var work = round <= rounds
                ? queries
                : queries.Where(q => outcomes.Where(o => o.Scenario == q.Name).MaxBy(o => o.Round).Outcome.StartsWith("failed")).ToList();
            if (work.Count == 0)
            {
                break;
            }

            var current = round;
            await Parallel.ForEachAsync(work, new ParallelOptions { MaxDegreeOfParallelism = parallel }, async (item, _) =>
                outcomes.Enqueue((current, item.Name, await item.Run())));

            var thisRound = outcomes.Where(o => o.Round == current).ToList();
            Console.WriteLine($"  {(round <= rounds ? "round" : "retry")} {round,3}: {thisRound.Count(o => o.Outcome is "ok" or "cancelled")} ok/cancelled, " +
                              $"{thisRound.Count(o => o.Outcome.StartsWith("failed"))} failed, {thisRound.Count(o => o.Outcome.StartsWith("WRONG"))} WRONG");
        }

        Console.WriteLine();
        Console.WriteLine($"{"Query",-44} {"ok",4} {"cancelled",9} {"failed",6} {"WRONG",5}  {"recovered",9}");
        var healthy = true;
        foreach (var group in outcomes.GroupBy(o => o.Scenario))
        {
            var ordered = group.OrderBy(o => o.Round).ToList();
            var firstFailure = ordered.FindIndex(o => o.Outcome.StartsWith("failed"));
            // A later run recovers when it ends without an exception: with the right answer, or, for the query cancelled on
            // purpose, cancelled on time.
            var recovered = firstFailure < 0 ? "-"
                : ordered.Skip(firstFailure + 1).Any(o => o.Outcome is "ok" or "cancelled") ? "yes" : "NO";
            var wrong = ordered.Count(o => o.Outcome.StartsWith("WRONG"));
            healthy &= wrong == 0 && recovered != "NO";
            Console.WriteLine($"{group.Key,-44} {ordered.Count(o => o.Outcome == "ok"),4} {ordered.Count(o => o.Outcome == "cancelled"),9} " +
                              $"{ordered.Count(o => o.Outcome.StartsWith("failed")),6} {wrong,5}  {recovered,9}");
        }

        Console.WriteLine();
        Console.WriteLine("Failures by exception:");
        foreach (var failure in outcomes.Where(o => o.Outcome.StartsWith("failed")).GroupBy(o => o.Outcome).OrderByDescending(g => g.Count()))
        {
            Console.WriteLine($"  {failure.Count(),4} × {failure.Key["failed: ".Length..]}");
        }

        foreach (var wrong in outcomes.Where(o => o.Outcome.StartsWith("WRONG")))
        {
            Console.WriteLine($"  round {wrong.Round}, {wrong.Scenario}: {wrong.Outcome}");
        }

        Console.WriteLine();
        Console.WriteLine(healthy
            ? "Verdict: no wrong answers, and every query that failed succeeded again later."
            : "Verdict: FAILED: a wrong answer, or a query that never recovered.");
        return healthy ? 0 : 1;
    }

    private static async Task<string> RunScenarioAsync(IListContextFactory<BenchmarkContext> lists, Benchmark.Scenario scenario, List<string> expected)
    {
        try
        {
            await using var context = lists.Create();
            return Compare(Sorted(await scenario.ListContext(context)), expected);
        }
        catch (Exception error)
        {
            return Failed(error);
        }
    }

    /// <summary>Reads 10,000 items and cancels at a random moment: it must stop, or finish with every row.</summary>
    private static async Task<string> RunCancelledAsync(IListContextFactory<BenchmarkContext> lists, List<string> expected)
    {
        using var cancellation = new CancellationTokenSource(TimeSpan.FromMilliseconds(Random.Shared.Next(50, 2500)));
        try
        {
            await using var context = lists.Create();
            var items = await context.Main.ToListAsync(cancellation.Token);
            return Compare(Sorted(items.Select(m => Benchmark.Line(m.Id, m.Title, m.OrderTaskId))), expected);
        }
        catch (OperationCanceledException) when (cancellation.IsCancellationRequested)
        {
            return "cancelled";
        }
        catch (Exception error)
        {
            return Failed(error);
        }
    }

    private static string Compare(List<string> actual, List<string> expected) =>
        actual.SequenceEqual(expected)
            ? "ok"
            : $"WRONG: {actual.Count} rows, expected {expected.Count}; first difference: " +
              $"{actual.Except(expected).FirstOrDefault() ?? "(missing) " + expected.Except(actual).FirstOrDefault()}";

    private static string Failed(Exception error)
    {
        var innermost = error;
        while (innermost.InnerException is not null)
        {
            innermost = innermost.InnerException;
        }

        var message = error.Message.ReplaceLineEndings(" ");
        return $"failed: {error.GetType().Name}" +
               (ReferenceEquals(innermost, error) ? "" : $" ← {innermost.GetType().Name}") +
               $": {(message.Length > 110 ? message[..110] + "…" : message)}";
    }

    private static List<string> Sorted(IEnumerable<string> rows) => rows.Order(StringComparer.Ordinal).ToList();
}
