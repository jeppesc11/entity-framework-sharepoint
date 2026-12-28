using Microsoft.Extensions.Configuration;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Hosting;
using Microsoft.Extensions.Logging;
using PnP.Core.Services;
using SharePoint.Lists;
using SharePoint.Lists.Benchmarks;
using SharePoint.Lists.IntegrationTests;

var builder = Host.CreateApplicationBuilder(new HostApplicationBuilderSettings { ContentRootPath = AppContext.BaseDirectory });
builder.Logging.ClearProviders().AddSimpleConsole().SetMinimumLevel(LogLevel.Warning);

builder.AddTenant();

var charlie = builder.Configuration.GetSection("ProjectCharlie");
builder.Services.AddListContext<BenchmarkContext>(charlie);
builder.Services.AddListContext<OwnContext>();
builder.Services.ConfigureHttpClientDefaults(http => http.AddHttpMessageHandler(() => new RequestCounter()));

using var host = builder.Build();
var pnp = host.Services.GetRequiredService<IPnPContextFactory>();
var lists = host.Services.GetRequiredService<IListContextFactory<BenchmarkContext>>();
var site = new Uri(charlie["SiteRoles:Project"]!);

switch (args)
{
    // --snapshot <file>: records every scenario's rows, without Dev Proxy.
    case ["--snapshot", var file]:
        await Chaos.SnapshotAsync(lists, file);
        return 0;

    // --chaos <file> [rounds] [parallel]: reruns them through Dev Proxy, and compares.
    case ["--chaos", var file, ..]:
        return await Chaos.RunAsync(lists, file, rounds: Number(2, otherwise: 10), parallel: Number(3, otherwise: 4));

    // One of the processes that the benchmark starts to measure the first query of a new one.
    case [FirstQuery.Argument, var side]:
        await FirstQuery.RunAsync(side, pnp, lists, site, Console.Out);
        return 0;

    // [runs]: the benchmark.
    default:
        return await BenchmarkAsync(atLeast: Number(0, otherwise: 5));
}

int Number(int argument, int otherwise) => args.Length > argument ? int.Parse(args[argument]) : otherwise;

async Task<int> BenchmarkAsync(int atLeast)
{
    // Ctrl+C ends the benchmark after the run that is under way, so that its Site is deleted. Pressed again, it ends at once, and the next run deletes the Site.
    using var stop = new CancellationTokenSource();
    Console.CancelKeyPress += (_, pressed) =>
    {
        pressed.Cancel = !stop.IsCancellationRequested;
        stop.Cancel();
    };

    var report = new Report(Console.Out);
    report.Begin();
    await PrintAsync([FirstQuery.Comparison]);

    using (var kept = await ByHand.OpenAsync(pnp, site))
    {
        var sides = Benchmark.SidesOf(pnp, kept, lists);
        var data = await Benchmark.Data.LoadAsync(lists);
        await PrintAsync(Benchmark.Scenarios(data).Select(scenario => sides.Query(scenario.Name, scenario.Raw, scenario.ListContext)));
    }

    await OwnSite.UseAsync(new TenantSites(pnp, site), site, async own =>
    {
        using (var context = await pnp.CreateAsync(own))
        {
            await OwnLists.MakeAsync(context);
        }

        using var kept = await ByHand.OpenAsync(pnp, own);
        await PrintAsync(OwnComparisons.On(pnp, kept, host.Services.GetRequiredService<IListContextFactory<OwnContext>>()));
    });

    report.End();
    return report.AllSame ? 0 : 1;

    async Task PrintAsync(IEnumerable<Comparison> comparisons)
    {
        foreach (var comparison in comparisons)
        {
            report.Print(comparison.Name, await comparison.MeasureAsync(atLeast, stop.Token));
        }
    }
}
