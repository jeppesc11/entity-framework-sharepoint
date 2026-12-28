using SharePoint.Lists.Benchmarks;

namespace SharePoint.Lists.Tests;

/// <summary>How the benchmark measures: every side alike, whichever it is.</summary>
public sealed class BenchmarkComparisonTests
{
    [Theory]
    [InlineData(1, 3)]
    [InlineData(3, 3)]
    [InlineData(5, 6)]
    public async Task The_sides_take_turns_and_each_begins_as_often_as_the_others(int atLeast, int rounds)
    {
        var ran = new List<(int Round, string Side)>();
        var comparison = new Comparison("Turns", [.. new[] { "a", "b", "c" }.Select(name => Side(name, round =>
        {
            ran.Add((round, name));
            return 1;
        }))]);

        var measured = await comparison.MeasureAsync(atLeast);

        var order = ran.Skip(3).Chunk(3).Select(round => string.Concat(round.Select(run => run.Side))).ToList(); // After one of each that does not count.
        Assert.Equal(["abc", "bca", "cab"], order.Take(3));
        Assert.All(order.GroupBy(sides => sides), same => Assert.Equal(rounds / 3, same.Count()));
        Assert.All(ran.Skip(3).Chunk(3), round => Assert.Single(round.Select(run => run.Round).Distinct()));
        Assert.All(measured, side => Assert.Equal(rounds, side.Runs.Count));
    }

    [Fact]
    public async Task The_table_has_the_runs_the_median_the_95th_percentile_and_the_requests()
    {
        System.Globalization.CultureInfo.CurrentCulture = System.Globalization.CultureInfo.InvariantCulture;
        // The run that does not count is the slowest. 19 of the others take 10 to 190 ms, and the last one a second and three more requests.
        var comparison = new Comparison("Orders", [Side("one", round => round is 0 ? 5000 : round is 20 ? 1000 : round * 10, round => round is 20 ? 4 : 1)]);
        var output = new StringWriter();

        new Report(output).Print("Orders", await comparison.MeasureAsync(20));

        var row = output.ToString().ReplaceLineEndings("\n").Split('\n')[1].Split(' ', StringSplitOptions.RemoveEmptyEntries);
        Assert.Equal(["one", "20", "1", "yes", "105", "190", "1", "4", "0.0"], row.Select(cell => cell.Replace(',', '.')));
    }

    [Fact]
    public async Task Rows_that_differ_in_any_round_are_shown_and_no_order_is_asked_for()
    {
        var comparison = new Comparison("Rows",
        [
            new Side("first", _ => Task.FromResult(new Run(TimeSpan.Zero, 1, 0, ["a", "b"]))),
            new Side("reversed", _ => Task.FromResult(new Run(TimeSpan.Zero, 1, 0, ["b", "a"]))),
            new Side("wrong once", round => Task.FromResult(new Run(TimeSpan.Zero, 1, 0, round == 2 ? ["a", "c"] : ["a", "b"]))),
        ]);
        var output = new StringWriter();
        var report = new Report(output);

        report.Print("Rows", await comparison.MeasureAsync(3));

        Assert.False(report.AllSame);
        var lines = output.ToString().ReplaceLineEndings("\n").Split('\n').Select(line => line.Trim()).ToList();
        Assert.Equal(2, lines.Count(line => line.Contains(" yes ", StringComparison.Ordinal)));
        Assert.Equal(["2 rows, not 2", "missing: b", "not in \"first\": c"], lines.Skip(4).Take(3));
    }

    private static Side Side(string name, Func<int, int> milliseconds, Func<int, int>? requests = null) =>
        new(name, round => Task.FromResult(new Run(TimeSpan.FromMilliseconds(milliseconds(round)), requests?.Invoke(round) ?? 1, 0, ["row"])));
}
