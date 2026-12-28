using System.Diagnostics;

namespace SharePoint.Lists.Benchmarks;

/// <summary>One run of one side: a whole unit of work, and the rows it gave or left behind, as text.</summary>
internal sealed record Run(TimeSpan Time, int Requests, long Allocated, IReadOnlyList<string> Rows)
{
    /// <summary>Does the work while the clock runs.</summary>
    public static async Task<Run> OfAsync(Func<Task<List<string>>> work)
    {
        var requests = RequestCounter.Count;
        var allocated = GC.GetTotalAllocatedBytes(precise: true);
        var watch = Stopwatch.StartNew();
        var rows = await work();
        watch.Stop();
        return new Run(watch.Elapsed, RequestCounter.Count - requests, GC.GetTotalAllocatedBytes(precise: true) - allocated, rows);
    }
}

/// <summary>One way to do what a comparison is about. It is told the number of the round, in which every side does the same.</summary>
internal sealed record Side(string Name, Func<int, Task<Run>> RunAsync);

/// <summary>What the runs of one side came to.</summary>
/// <param name="Difference">Where its rows first differed from those of the first side; empty if they never did.</param>
internal sealed record Measured(string Side, IReadOnlyList<Run> Runs, IReadOnlyList<string> Difference)
{
    public TimeSpan Median => (Nearest(Runs.Select(run => run.Time), 0.5) + Upper) / 2;

    /// <summary>By the nearest rank: the time that 95 of 100 runs do not go over. Of fewer than 20 it is the slowest.</summary>
    public TimeSpan Percentile95 => Nearest(Runs.Select(run => run.Time), 0.95);

    public int Requests => Nearest(Runs.Select(run => run.Requests), 0.5);

    public int MostRequests => Runs.Max(run => run.Requests);

    public long Allocated => Nearest(Runs.Select(run => run.Allocated), 0.5);

    /// <summary>The other of the two in the middle if there are two, and otherwise the one.</summary>
    private TimeSpan Upper => Runs.Select(run => run.Time).Order().ElementAt(Runs.Count / 2);

    private static T Nearest<T>(IEnumerable<T> values, double share)
    {
        var ordered = values.Order().ToList();
        return ordered[(int)Math.Ceiling(share * ordered.Count) - 1];
    }
}

/// <summary>The same work done in several ways, which are measured alike: they take turns, and each begins as often as the others.</summary>
internal sealed record Comparison(string Name, IReadOnlyList<Side> Sides)
{
    /// <summary>
    /// Runs every side once without counting it, for the JIT, the token and what SharePoint remembers. Then come the rounds, in each of which every side runs once.
    /// </summary>
    /// <param name="atLeast">How many rounds to run at least. It takes a multiple of the number of sides for each to begin as often.</param>
    /// <param name="cancellationToken">Heeded between two runs.</param>
    public async Task<IReadOnlyList<Measured>> MeasureAsync(int atLeast, CancellationToken cancellationToken = default)
    {
        var rounds = (Math.Max(atLeast, 1) + Sides.Count - 1) / Sides.Count * Sides.Count;
        var runs = Sides.Select(_ => new List<Run>()).ToList();
        var differences = Sides.Select(_ => new List<string>()).ToList();
        for (var round = 0; round <= rounds; round++)
        {
            var ran = new Run[Sides.Count];
            for (var turn = 0; turn < Sides.Count; turn++)
            {
                cancellationToken.ThrowIfCancellationRequested();
                var side = (Math.Max(round - 1, 0) + turn) % Sides.Count;
                ran[side] = await Sides[side].RunAsync(round);
            }

            for (var side = 0; side < Sides.Count; side++)
            {
                if (differences[side].Count == 0)
                {
                    differences[side].AddRange(Difference(ran[0].Rows, ran[side].Rows));
                }

                if (round > 0)
                {
                    runs[side].Add(ran[side] with { Rows = round == rounds ? ran[side].Rows : [] }); // So that long runs do not fill the memory.
                }
            }
        }

        return Sides.Select((side, i) => new Measured(side.Name, runs[i], differences[i])).ToList();
    }

    /// <summary>Up to three rows of each that the other does not have; rows are compared in any order, since some queries promise none.</summary>
    private List<string> Difference(IReadOnlyList<string> first, IReadOnlyList<string> other)
    {
        if (first.Order(StringComparer.Ordinal).SequenceEqual(other.Order(StringComparer.Ordinal)))
        {
            return [];
        }

        return
        [
            $"{other.Count} rows, not {first.Count}",
            .. first.Except(other).Take(3).Select(row => $"missing: {row}"),
            .. other.Except(first).Take(3).Select(row => $"not in \"{Sides[0].Name}\": {row}"),
        ];
    }
}

/// <summary>The table that the benchmark prints, a comparison at a time.</summary>
internal sealed class Report(TextWriter output)
{
    /// <summary>Whether every side gave the same rows in all that was printed so far.</summary>
    public bool AllSame { get; private set; } = true;

    public void Begin()
    {
        output.WriteLine($"{"",-36} {"Runs",5} {"Rows",6} {"Same",5} {"Median ms",10} {"95th ms",9} {"Requests",9} {"Most",5} {"MB",7}");
        output.WriteLine(new string('-', 100));
    }

    public void Print(string name, IReadOnlyList<Measured> sides)
    {
        output.WriteLine(name);
        foreach (var side in sides)
        {
            var same = side.Difference.Count == 0;
            AllSame &= same;
            output.WriteLine(
                $"  {side.Side,-34} {side.Runs.Count,5} {side.Runs[^1].Rows.Count,6} {(same ? "yes" : "NO"),5} {side.Median.TotalMilliseconds,10:0} " +
                $"{side.Percentile95.TotalMilliseconds,9:0} {side.Requests,9} {side.MostRequests,5} {side.Allocated / 1024d / 1024d,7:0.0}");
            foreach (var line in side.Difference)
            {
                output.WriteLine($"      {line}");
            }
        }
    }

    public void End()
    {
        output.WriteLine();
        output.WriteLine("Median, 95th: the median and the 95th percentile of the runs, which is the slowest of fewer than 20.");
        output.WriteLine("Requests, Most: the median of the HTTP requests to SharePoint, and the most of any run.");
        output.WriteLine("MB: the median of what the process allocated. README.md says what each side does.");
    }
}
