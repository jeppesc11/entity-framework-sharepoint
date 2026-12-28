# SharePoint.ListContext benchmarks

Does the same work by hand against PnP.Core, with the CAML, the paging and the mapping written out, and with the library, and compares the times and the HTTP requests.

```sh
dotnet run -c Release --project tests/SharePoint.ListContext.Benchmarks -- 20
```

The number is how many times each side runs, 5 if you leave it out. It is rounded up, so that each side begins as often as the others. Ctrl+C stops the benchmark after the run
that is under way, and deletes its Site.

## What each side does

| Side | A run |
|---|---|
| **By hand, new PnPContext** | Opens the Site, looks up the List and has PnP.Core read its columns, and then does the work. A query of one page is five requests. |
| **By hand, kept PnPContext** | Does the work on a `PnPContext` that is open already and has the Lists loaded. A query of one page is one request. |
| **The library** | Does the work on a new List Context, **whose connection is open already**: it takes over that of the one before it ([ADR 0011](../../docs/adr/0011-a-list-context-hands-on-its-connections.md)). A query of one page is one request. |

So compare the library with the `PnPContext` that is kept. The first side shows what it costs to open a Site for each piece of work, and not what CAML costs.

- **The sides take turns**, and each begins as often as the others. Whatever SharePoint remembers of a query helps them all. Each runs once before that, without being counted.
- **The library opens a Site anew after two minutes.** The runs of the other sides can take that long, so just before each run of the library, a List Context reads an item of
  each List, off the clock. The kept `PnPContext` does the same. In an application, one List Context every two minutes takes longer than the table says.
- **All sides have to give the same rows**, and a save has to leave the same items behind. `Same` says so, `NO` comes with some of the rows, and then the program ends with 1.

The table has the runs of each side, their median and 95th percentile, the median and the most of the HTTP requests, and the median of the memory allocated. Of fewer than 20
runs, the 95th percentile is the slowest. A request that SharePoint throttles, and that PnP.Core repeats, counts as one.
`LISTCONTEXT_TRACE_REQUESTS=1` prints every request.

## What is measured

- **The first query of a new process**, which also signs in and compiles. Each run is a process of its own. No `PnPContext` can be kept there, so there are two sides.
- **Queries on [the Lists of Project Charlie](../SharePoint.ListContext.IntegrationTests/README.md#lists-that-have-to-be-there)**, which are only read: those of 10,000 items.
  Change `Prefix` in `BenchmarkContext.cs` to `"Bm"` for those of 1,000. The filter scenario on the large ones needs `Title` indexed on BgOrders.
- **Queries that cost the library more**: an `Include` that brings a choice, which takes a query of its own, for sales with 10 buyers and with one for each sale; an `Include` over a
  lookup with several values; and a List with 40 columns.
- **10, 100, 500 and 1,000 items by id**: with `Contains`, with the same `In` by hand, in queries of at most 500 ids, and with a query for each id, one after another.
- **Saving 100 and 1,000 items**, new ones and changed ones. By hand it is PnP.Core's `AddBatchAsync` and `UpdateBatchAsync`. An update reads its items first, with one query, and
  that is part of the time. **`UpdateBatchAsync` checks no version**: it overwrites what somebody else saved after the read. The library checks the version of each item, and refuses
  the save of one that has changed ([ADR 0005](../../docs/adr/0005-writes-as-rest-requests-with-version-checks.md)).

## The Site it makes

The benchmark makes the Lists for the last three itself, on a Site of its own, `/sites/listcontext-bm-<run>`, and deletes that Site afterwards, recycle bin included, also if a run
fails. It writes to no other. If the process is killed, the Site stays, and the next benchmark deletes it before it makes its own. So run one at a time: another one would lose its
Site.

It runs on [the tenant of the integration tests](../SharePoint.ListContext.IntegrationTests/README.md#the-tenant), and the app needs the same permissions as there. Project Charlie's
administrator comes to own the Site.

## With Dev Proxy

`--snapshot` and `--chaos` run the queries on Project Charlie while Dev Proxy injects latency, throttling or faults: see
[its README](../SharePoint.ListContext.IntegrationTests/DevProxy/README.md).
