# SharePoint.ListContext benchmarks

Runs the same queries twice against [the benchmark Lists of Project Charlie](../SharePoint.ListContext.IntegrationTests/README.md#lists-that-have-to-be-there): written by
hand against PnP.Core, with the CAML, the paging and the mapping in `Benchmark.cs`, and as LINQ on a List Context. Each iteration is one
unit of work, a new `PnPContext` or a new `BenchmarkContext`. Both sides' rows are compared, and must be equal.

```sh
dotnet run -c Release --project tests/SharePoint.ListContext.Benchmarks -- 5
```

The table shows the median time of that many iterations, the HTTP requests of one, opening the context included, and the bytes
allocated. `LISTCONTEXT_TRACE_REQUESTS=1` prints every request.

It reads the Lists of 10,000 items. Change `Prefix` in `BenchmarkContext.cs` to `"Bm"` for those of 1,000. The filter scenario on the
large ones needs `Title` indexed on BgOrders.

`--snapshot` and `--chaos` run the same queries while Dev Proxy injects latency, throttling or faults: see
[its README](../SharePoint.ListContext.IntegrationTests/DevProxy/README.md).

It runs on [the tenant of the integration tests](../SharePoint.ListContext.IntegrationTests/README.md#the-tenant).
