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
builder.Services.ConfigureHttpClientDefaults(http => http.AddHttpMessageHandler(() => new RequestCounter()));

using var host = builder.Build();
var lists = host.Services.GetRequiredService<IListContextFactory<BenchmarkContext>>();
var site = new Uri(charlie["SiteRoles:Project"]!);

switch (args)
{
    // --snapshot <file>: records every scenario's rows, without Dev Proxy.
    case ["--snapshot", var file]:
        await Chaos.SnapshotAsync(lists, site, file);
        return 0;

    // --chaos <file> [rounds] [parallel]: reruns them through Dev Proxy, and compares.
    case ["--chaos", var file, ..]:
        return await Chaos.RunAsync(lists, site, file, rounds: Number(2, otherwise: 10), parallel: Number(3, otherwise: 4));

    // [iterations]: the benchmark.
    default:
        await Benchmark.RunAsync(host.Services.GetRequiredService<IPnPContextFactory>(), lists, site, iterations: Number(0, otherwise: 5));
        return 0;
}

int Number(int argument, int otherwise) => args.Length > argument ? int.Parse(args[argument]) : otherwise;
