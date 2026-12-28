using System.Diagnostics;
using System.Reflection;
using System.Text.Json;
using PnP.Core.Services;

namespace SharePoint.Lists.Benchmarks;

/// <summary>
/// The first query of a new process, which also signs in, opens the Site and compiles. Each run is a process of its own, which is this program again, told which side it is.
/// </summary>
internal static class FirstQuery
{
    /// <summary>The argument that tells the program to be such a process. The name of the side comes after it.</summary>
    public const string Argument = "--first-query";

    /// <summary>There is no side with a context that is kept, since a new process has none yet.</summary>
    public static Comparison Comparison { get; } = new(
        $"First query of a new process: {Benchmark.EveryCustomer.Name}",
        [.. new[] { Sides.New, Sides.Library }.Select(side => new Side(side, _ => InNewProcessAsync(side)))]);

    /// <summary>What such a process does: the query, and then it writes its run as the last line.</summary>
    public static async Task RunAsync(string side, IPnPContextFactory pnp, IListContextFactory<BenchmarkContext> lists, Uri site, TextWriter output)
    {
        var run = side == Sides.Library
            ? await Sides.LibraryAsync(() => lists.Create(), Benchmark.EveryCustomer.ListContext)
            : await Sides.NewAsync(pnp, site, Benchmark.EveryCustomer.Raw);
        await output.WriteLineAsync(JsonSerializer.Serialize(run));
    }

    /// <summary>The run that such a process wrote, after whatever it logged.</summary>
    public static Run Read(string output) =>
        JsonSerializer.Deserialize<Run>(output.Split('\n', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries)[^1])!;

    private static async Task<Run> InNewProcessAsync(string side)
    {
        using var process = Process.Start(new ProcessStartInfo("dotnet") { ArgumentList = { Assembly.GetEntryAssembly()!.Location, Argument, side }, RedirectStandardOutput = true })!;
        var output = await process.StandardOutput.ReadToEndAsync();
        await process.WaitForExitAsync();
        return process.ExitCode == 0
            ? Read(output)
            : throw new InvalidOperationException($"The process for the first query of \"{side}\" ended with {process.ExitCode}: {output}");
    }
}
