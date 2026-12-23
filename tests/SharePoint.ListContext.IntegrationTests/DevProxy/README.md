# Dev Proxy configurations

With these, [Dev Proxy](https://learn.microsoft.com/microsoft-cloud/dev/dev-proxy/overview) (3.3) injects trouble into the
requests that the integration suite sends to SharePoint. The suite starts it itself. Those to start by hand are
[the Playground's](../../../samples/SharePoint.ListContext.Playground/README.md#when-sharepoint-is-busy-slow-or-fails):
`throttling.json`, `faults.json` and `latency.json`.

| Config | Injects |
|---|---|
| `passthrough.json` | Nothing: only checks that the traffic goes through the proxy. Dev Proxy needs one plugin, so this is the latency plugin at 0 ms. |
| `write-504.json` | 504 on a `$batch` whose body contains `devproxy-write-504` (`write-504-mocks.json`); everything else passes through. |
| `write-429.json` | 429 with `Retry-After: 3` on the first `$batch` whose body contains `devproxy-write-429` (`write-429-mocks.json`). |

The Unknown Outcome tests (`UnknownOutcomeTests.cs`) each start Dev Proxy on free ports and route only their own PnP.Core
client through it, so they run in a plain tenant run and need no proxy started by hand. The dropped-connection test kills its
Dev Proxy while the write batch is in flight. They are skipped when Dev Proxy is not installed (set `DEVPROXY_PATH`).

## The whole suite, and the chaos check

Both can also run through one of the Playground's configurations. `throttling.json` answers 429 (`Retry-After` set
dynamically) and 503 (`Retry-After: 2`), and throttles the whole host when a request arrives before its `Retry-After` has
passed, as SharePoint does. Start Dev Proxy in their folder, `samples/SharePoint.ListContext.Playground/DevProxy`. It is a
proxy for our process only, not for the system:

```sh
devproxy --config-file throttling.json
```

Its root certificate must be trusted (`devproxy cert ensure`).

In a second terminal, from the repo root, point only that process at the proxy:

```sh
# 1. Record what every scenario returns. Run this without the proxy.
dotnet run --project tests/SharePoint.ListContext.Benchmarks -- --snapshot expected.json

# 2. Run the chaos check through the proxy: 10 rounds, 4 queries at a time.
HTTPS_PROXY=http://127.0.0.1:8000 dotnet run --project tests/SharePoint.ListContext.Benchmarks -- --chaos expected.json 10 4

# 3. Run the integration suite through the proxy.
HTTPS_PROXY=http://127.0.0.1:8000 LISTCONTEXT_TENANT_TESTS=1 dotnet test tests/SharePoint.ListContext.IntegrationTests
```

### Reading the chaos result

The chaos check runs every benchmark scenario on a new List Context per query. It also runs a 10,000-item read that
it cancels at a random moment. Each query must have one of three outcomes:

- it returns exactly the snapshot's rows;
- it fails with an exception;
- in the cancelled case, it is cancelled.

A query is **WRONG** if it returns a partial or different answer.

A query **did not recover** if it failed and never succeeded again in a later round. If a query failed in its last round, up to three retry rounds run it again. For the query cancelled on purpose, a later run that is cancelled on time also counts as recovered.

The check exits with 1 if either happens.

## Results, 2026-12-21

| Mode | Integration suite | Chaos | Notes |
|---|---|---|---|
| Pass-through | 18/18 | 2 rounds, 4 at a time, all correct | |
| Latency | 18/18 | 3 rounds, 4 at a time, all correct | Every random cancellation stopped cleanly. |
| Throttling | 18/18 | 4 rounds 4 at a time and 4 rounds 8 at a time, all correct | 29 throttles in the 4-way run; 5 requests arrived before their `Retry-After` period, against 243 without the gate. This is consistent with requests that were already in flight when the host was throttled; the log was not checked request by request. |
| Faults | not run | 6 rounds, 4 at a time, 0 wrong, every failure recovered | Each failure was a clean `SharePointRestServiceException`. |

### Throttling before the Throttle Gate

PnP.Core waits out `Retry-After`, but only for the request that was throttled. With 4 queries at a time, the other requests kept calling the throttled host. 243 calls arrived before their `Retry-After` period, and each one extended the throttling. In the end every query ran out of PnP.Core's 10 retries.

The Throttle Gate fixes this. `AddListContext` puts it inside PnP.Core's retry handler, so every request to a throttled host waits until the latest `Retry-After` has passed. See `ThrottleGate.cs` and the glossary. It holds a host for at most 5 minutes, whatever `Retry-After` says, and only gates SharePoint requests, not Microsoft Graph.

## Unknown Outcomes, 2026-12-21

`UnknownOutcomeTests`, against the hub's ItNotes:

- **504** on the second of two write batches: the batch was sent once; the first batch's 100 Adds succeeded, the
  second batch's change was reported Unknown, and the next save refused to send until it was resolved.
- **Dropped connection** (Dev Proxy killed 5.2 s into the second batch of 100 Adds): the client saw `SocketException`
  10054 (connection reset), which PnP.Core's retry handler would have resent; the write guard stopped that, so the batch
  was sent once and its 100 changes reported Unknown. SharePoint had created 38 of the 100 items: the outcome really was
  unknown, part carried out and part not.
- **429** with `Retry-After: 3` on a write batch: resent once, 3 s later, and saved.
