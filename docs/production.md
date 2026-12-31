# In production, and when something goes wrong

**Look in [the log](#what-the-log-says) first.** PnP.Core's own exceptions name neither the List nor the Site, and the log does. For an exception of the library, the message
says what to do.

## What an error means

| What you see | What to do |
|---|---|
| `ArgumentNullException`: "(Parameter 'certificate')", when the application starts | The certificate is not in the store of the user that the application runs as. [Install it there](sign-in.md#with-a-certificate), or [take it from somewhere else](sign-in.md#a-certificate-from-somewhere-else) |
| `MsalServiceException`, or another that begins with `Msal`: "AADSTS" | Nobody could sign in, so SharePoint was not asked. The message has Microsoft's code, which begins with `AADSTS`, and says why. See first whether the certificate has expired |
| `HttpRequestException` | No connection could be made, or it broke: look at the network, DNS and the proxy. You can run a query again. For a save, look at [the outcome of each change](saving.md#what-sharepoint-refuses) |
| `SharePointRestServiceException`: "SharePoint Rest service exception" | SharePoint refused a request, and the log has the status. 401 or 403: look at the certificate, and at [the permission](sign-in.md#which-permission). 404: [there is no Site at the address](sites.md#if-the-address-is-wrong). 500 and above: try again |
| `CsomServiceException` | SharePoint refused the query itself. The `Error` of the exception has SharePoint's words, which may be no more than "Cannot complete this action", and Microsoft's support can find it by the id of the request in the log. If it happens every time, [please say so](https://github.com/jeppesc11/sharepoint-listcontext/issues), with the [Query Plan](querying.md#the-query-plan) |
| `ThrottledException`: "SharePoint throttles the application" | Wait as long as `RetryAfter` says, and [send less](#what-requests-cost) |
| `TimeoutException` | SharePoint took longer than [the limit for one request](#when-sharepoint-is-busy). Try again |
| `ListViewThresholdException`: "exceeds the list view threshold" | The List has passed 5,000 items. If the query orders or filters by one column, index that in SharePoint, which takes no new version of your application. For another order, [change the query](querying.md#an-order-past-5000-items) |
| `NotSupportedException` of a query that ran yesterday: "more than" | By now, it finds more than 1,500 related items [in an order](querying.md#in-order-with-many-related-items), or its values make more than 500 [conditions](querying.md#many-conditions), or are more than SharePoint takes in one query |
| `NotSupportedException`: "DateTimeKind.Unspecified" | The filter has a date that does not say whether it is UTC or local: [say which](querying.md#dates). A save refuses such a date with an `InvalidChangeException` |
| `InvalidOperationException`: "does not exist on Site", or "has no such column" | Somebody changed the Lists, or the access to them. [`ValidateModelAsync`](sites.md#sites-that-are-not-quite-alike) names all that differs |
| `InvalidOperationException`: "cannot hold null", or "more than one item with the same key" | An item is not as your classes expect. The message names it, or its List |
| `InvalidOperationException`: "Run the query again" | Somebody changed an item, or its List, while the query read it. Mostly the library reads it again by itself, but not without end, nor once you have got some of the items |
| `InvalidOperationException`: "SharePoint's answer", and "is missing" | Something on the way [emptied the answer](#an-answer-without-the-result). Try again |
| `SaveChangesException`: "Version Conflict" | Somebody else changed the item after you had read it, and nothing is overwritten. [Read it again](saving.md#when-somebody-else-was-faster), and see whether your change is still right |
| `SaveChangesException` | Its message has a line for each change, with [its outcome](saving.md#what-sharepoint-refuses). If it has an `InnerException`, that says why, and is mostly one of those above |
| `InvalidChangeException` | [The library refused a change](saving.md#what-is-refused) and sent nothing. The message says what to correct |

**If the sign-in fails**, a query throws what the sign-in threw, and a save has it as the `InnerException` of its `SaveChangesException`.

**Not all of this has been tried on a tenant.** What has is the 404, a query and a change that SharePoint refuses, an order on a large List, and a List that is not there. The rest is
tested with a simulated SharePoint. Nobody has tried a certificate that has expired.

## When a query is slow

[Its line in the log](#of-a-query) says how long it took, and mostly why:

| What the line says | Why it takes long | What to do |
|---|---|---|
| Many `Requests sent`, few `Items` | SharePoint goes through the whole List, 5,000 items in a request | Have [a condition on an indexed column](querying.md#large-lists) |
| `Fetched separately` | The related items, or some of their columns, took requests of their own, 500 items in each | [Read only the columns that you need](querying.md#only-the-columns-you-need), with a `Select` |
| `Filtered separately` | The library had to find the related items first | Across a lookup with one value, filter by [a line of text of theirs](querying.md#filters-on-a-related-item). Otherwise filter by their ids, if you have them |
| Many `Items` | They all have to be sent | Narrow the filter, `Take` fewer, or name the columns in a `Select` |
| The same line again and again | The query runs in a loop | [`Include`](querying.md#related-items) the related items, or ask for all at once, with [`Contains`](querying.md#items-by-id) |
| Few requests and few items | It waited: for the Site to open, for [another query of the same context](querying.md#what-a-query-can-do), or since [SharePoint was busy](#when-sharepoint-is-busy) | [A trace](#in-a-trace) tells these apart |

**An example.** A page that finds orders by their title takes five seconds. The log has this line of it, as a warning:

```text
Ran a query on List Lists/Orders on Site https://contoso.sharepoint.com/sites/sales-denmark in 5210 ms. Requests sent: 21. Items: 3. An index may be missing: https://github.com/jeppesc11/sharepoint-listcontext/blob/main/docs/querying.md#large-lists
```

1. It took 21 requests to find 3 orders, so SharePoint went through all of them: some 100,000.
2. [`ToQueryPlanAsync`](querying.md#the-query-plan) shows what the query asks for. Here that is `<Eq><FieldRef Name="Title" />`, and nothing else.
3. In SharePoint, `Title` is not among the *Indexed columns* in the List's settings. Index it, and the line says `Requests sent: 1`. If you cannot, add a condition on a column that
   has an index, one that leaves at most 5,000 orders. `Modified` has an index on every large List.

## What the log says

The library writes to .NET's `ILogger`, as the rest of your application does. So its lines are in your log already, from `Information` up, in these categories:

| Category | What it has |
|---|---|
| `SharePoint.Lists.Query` | [A line for each query](#of-a-query) |
| `SharePoint.Lists.Save` | [A line for each save](#of-a-save), and what SharePoint refused of it |
| `SharePoint.Lists.Throttling` | A line when [SharePoint has the application wait](#when-sharepoint-is-busy) |

You choose the level of each in `appsettings.json`. This leaves out the queries that went well, and the lines that .NET itself writes for every request:

```json
{
  "Logging": {
    "LogLevel": {
      "Default": "Information",
      "SharePoint.Lists.Query": "Warning",
      "System.Net.Http.HttpClient": "Warning"
    }
  }
}
```

A slow query then has a line only if it took more than 20 requests. So set the category back to `Information` while you look for [why a query is slow](#when-a-query-is-slow).

**To see the CAML of every query, and what every save sends**, set `SharePoint.Lists.Query` and `SharePoint.Lists.Save` to `Debug`. Do that for these two only: PnP.Core's own log has
the values that you save.

**No line has a value that an item holds or that you save.** SharePoint's message and that of an exception of PnP.Core may quote one, so of an exception the log has only the
type. The values that a query filters on are in the lines at `Debug` alone.

### Of a query

The category is `SharePoint.Lists.Query`. Each query has [one line](querying.md#in-the-log) once it has ended, and the level says how it went:

| The query | Level | What its line has |
|---|---|---|
| Ran | `Information` | How long it took, how many requests and items there were, and what was joined or fetched separately |
| Ran, and took more than 20 requests | `Warning` | All of that, and a link to [what helps on a large List](querying.md#large-lists), since an index may be missing |
| Failed, also because its Site did not open | `Error` | The type of the exception, and SharePoint's status and the id of the request, by which Microsoft's support can find it, if SharePoint gave any |
| Was cancelled, or left half-way | `Information` | That it was, and how many items you had got by then |

```text
Ran a query on List Lists/Orders on Site https://contoso.sharepoint.com/sites/sales-denmark in 5210 ms. Requests sent: 21. Items: 3. An index may be missing: https://github.com/jeppesc11/sharepoint-listcontext/blob/main/docs/querying.md#large-lists
A query on List Lists/Orders on Site https://contoso.sharepoint.com/sites/sales-denmark failed after 412 ms: SharePointRestServiceException. Requests sent: 1. SharePoint answered with status 500, request id 5f3a81a1-40a5-9000-c5f2-2bd0a3a7f1c4.
A query on List Lists/Orders on Site https://contoso.sharepoint.com/sites/sales-denmark was cancelled after 1310 ms. Requests sent: 1. Items until then: 1.
A query on List Lists/Orders on Site https://contoso.sharepoint.com/sites/sales-denmark was left half-way after 96 ms. Requests sent: 1. Items until then: 1.
```

- **The time is how long your code waited**, also for the Site to open, and [while SharePoint was busy](#when-sharepoint-is-busy). What your code does between two items of
  `AsAsyncEnumerable` is not in it.
- The List and the Site are those that the query starts from, also if it fails on another.
- Four more lines at `Warning` tell of an order that [SharePoint will refuse](querying.md#an-order-past-5000-items) once the List has grown, of an item whose
  [key](scaffolding.md#your-own-code) has a character that no query can carry, of a calculated column whose formula fails, with how many items it fails for and the first of
  them, and of a filter on a choice [that the column does not have](sites.md#one-model-many-sites), if the query found nothing. That one has the choices of the column, and comes
  once for each List and property while your application runs.
- A query that is [refused](querying.md#the-limits) before anything is sent logs nothing. One that is refused later, since it found
  [too many related items](querying.md#in-order-with-many-related-items), is an `Error` with the type `NotSupportedException`.

If your application reads much on purpose, as an export does, let a query take more requests before the log warns of it:

```csharp
builder.Services.AddListContext<SalesContext>(options => options.WarnOfMoreRequestsThan(100));
```

### Of a save

Every save logs one line once it has ended, at `Information` in the category `SharePoint.Lists.Save`, also if it fails or is cancelled. It counts the changes by their outcome,
and says how long the save took:

```text
A save of List Context SalesContext ended after 212 ms. Succeeded: 1. Failed: 1, of which Version Conflicts: 0. NotSent: 0. Unknown: 0.
```

Changes that need a look are named on lines of their own, at most one of each kind for a batch of 100. These are of a save in which SharePoint refused an order, and of one
whose connection broke:

```text
SharePoint refused 1 of 2 changes in write batch 1 of 1 to Site https://contoso.sharepoint.com/sites/sales-denmark:
Add of Order to List Lists/Orders: Failed, 400 -2130575169, Microsoft.SharePoint.SPDuplicateValuesFoundException, request id 5f3a81a1-40a5-9000-c5f2-2bd0a3a7f1c4
1 of 1 changes in write batch 1 of 1 to Site https://contoso.sharepoint.com/sites/sales-denmark have an Unknown Outcome, since no answer tells whether SharePoint carried them out. They are not sent again:
Update of Order item 1 to List Lists/Orders: Unknown, HttpRequestException
```

| Level | What it has |
|---|---|
| `Error` | The changes that [got no answer](saving.md#when-no-answer-arrives), which you have to look up |
| `Warning` | The changes that SharePoint refused, and those that were not sent. Not those of a save that you cancelled, and no [version conflicts](saving.md#when-somebody-else-was-faster), which are only counted |
| `Information` | The line of each save, or [the one that nothing was registered](saving.md#if-you-forget-an-update) |
| `Debug` | Every batch, and every change with its outcome |

- If SharePoint answered, its status, its code and the id of the request are there. The changes of one batch are sent in one request, so they have the same id.
- A save that [the library refuses](saving.md#what-is-refused) logs nothing. The exception says why.
- If a logger of your own throws at one of these lines, that line is lost, and the save goes on and tells you what was saved.
- [A trace](#in-a-trace) can have an activity for each save, with the same figures and how long it waited.

## In a trace

.NET traces each HTTP request, but all queries on a Site go to one address, so a trace does not say which List was slow. The library has an activity around the requests of each
query and of each save, which does. OpenTelemetry collects them once you name their source:

```sh
dotnet add package OpenTelemetry.Extensions.Hosting
dotnet add package OpenTelemetry.Instrumentation.Http
```

```csharp
using OpenTelemetry.Trace;

builder.Services.AddOpenTelemetry().WithTracing(tracing => tracing
    .AddSource("SharePoint.ListContext")
    .AddHttpClientInstrumentation());
```

Add the exporter of what you read your traces in. If your application has OpenTelemetry already, it only lacks the `AddSource`.

An activity is called `query` and the List, or `save` and your context, and has these tags:

| Tag | What it has |
|---|---|
| `db.collection.name` and `db.namespace` | The List that a query starts from, and its Site |
| `db.response.returned_rows` | How many items the query gave you |
| `sharepoint.sites` | The Sites of a save |
| `sharepoint.changes.add`, `sharepoint.changes.update`, `sharepoint.changes.recycle` and `sharepoint.changes.delete` | How many changes of each kind a save has |
| `sharepoint.changes.succeeded`, `sharepoint.changes.failed`, `sharepoint.changes.not_sent` and `sharepoint.changes.unknown` | How many of them had [which outcome](saving.md#what-sharepoint-refuses) |
| `sharepoint.changes.version_conflicts` | How many of those that failed did so because [somebody else was faster](saving.md#when-somebody-else-was-faster) |
| `sharepoint.requests` | How many requests the query took, as the log counts them, or in how many batches the changes were sent |
| `sharepoint.throttled_ms` | For how many milliseconds requests waited, because [SharePoint throttles your application](#when-sharepoint-is-busy) |
| `sharepoint.outcome` | `Ran` for a query, `Ended` for a save, and otherwise `Failed`, `Cancelled`, or `Left` for a query that was left half-way |
| `error.type`, `db.response.status_code` and `sharepoint.request_id` | The type of the exception, and SharePoint's status and the id of the request, if it gave any |
| `db.system.name` and `db.operation.name` | `sharepoint`, and `query` or `save` |

- **All HTTP requests of a query belong to it**, also those that open the Site. If several queries need the Site at the same time, it is opened once, and those requests belong
  to the first.
- One that failed has the status `Error`. One that you cancelled or left has not, unless a change that a save sent before that failed.
- With `AsAsyncEnumerable`, the activity lasts until your code has had the last item, with what your code does in between. The time in the log leaves that out. What your code
  sends in between does not belong to the query.
- No tag has a value that you filter on or save, and none has the message of an exception.
- A query that is [refused](querying.md#the-limits) can have an activity that failed, also where the log has no line: some are only refused once the library has begun with
  them.

## When SharePoint is busy

If SharePoint throttles your application, it answers 429 or 503, and says how long to wait. All requests of the application to that
tenant then wait that long, and are sent again. So a query that takes long need not hang. [A trace](#in-a-trace) says how long each query waited, and the log has a warning when a wait begins, one for all the requests that it
holds back:

```text
SharePoint is throttling the application: contoso.sharepoint.com answered 429, and every request to it now waits 30 seconds
```

**A request gets 100 seconds, with all its tries and waits**, and a query can take several requests. A batch of a save has all of it once more
for its answer when it leaves, so that a wait never cuts off what SharePoint is working on. When a request is given up, the error says why:

- **SharePoint throttles your application**: a query throws a `ThrottledException`. Its `RetryAfter` is how long SharePoint still asks to wait, or `null` if it did not say. A save
  throws a `SaveChangesException` that has it as its `InnerException`, and the next save sends what was not saved. Its batches have 100 seconds each, but once these are up for one,
  the save sends no more to that Site.
- **SharePoint is slow to answer**, or the connection has gone silent, as when a firewall drops it: a query throws a `TimeoutException`, and the next one asks again. A save has
  [an Unknown Outcome](saving.md#when-no-answer-arrives), or has sent nothing if it was still opening the Site.
- **An HTTP handler of your own did not pass the request on**: that is a `TimeoutException` too, and its message says so. SharePoint has not been asked anything then.

None of these is an `OperationCanceledException`, so code that ignores a cancelled query does not miss them. PnP.Core's `options.HttpRequests.Timeout`, in
`AddPnPCore`, sets the limit: [a job can wait longer](sign-in.md#more-settings).

**`AddListContext` takes .NET's resilience handlers, such as those of .NET Aspire, off `SharePointRestClient`**, the client that PnP.Core sends to SharePoint with. The standard
one ends each try after 10 seconds, also that of a save which SharePoint is still working on. Do not add another handler to that client that gives up, or that sends a request
again. PnP.Core's options have the limits instead: the timeout above, and `options.HttpRequests.SharePointRest` for how often it tries again, which it does not after a 500 or 502.

[Name your application](sign-in.md#more-settings) to be served first. [The Playground](../samples/SharePoint.ListContext.Playground/README.md#when-sharepoint-is-busy-slow-or-fails)
lets you see it happen, with Dev Proxy.

### An answer without the result

That is an error, not an empty List. If a proxy or a gateway on the way empties SharePoint's answer, or sends a page of its own with the status 200, a query throws an
`InvalidOperationException`, also when that happens to one page of many. So `AnyAsync` returns `false` only when SharePoint has answered that there is nothing. Nobody has seen
SharePoint itself answer like this.

## What requests cost

SharePoint throttles an application that uses too much. It counts that in *resource units*, not in requests. These are
[Microsoft's figures](https://learn.microsoft.com/sharepoint/dev/general-development/how-to-avoid-getting-throttled-or-blocked-in-sharepoint-online#application-throttling) of
December 2026, and they change:

- In a tenant with up to 1,000 licences, an application has 1,250 units a minute and 1,200,000 a day, for all its users together. In a larger tenant it has more.
- Microsoft's estimate is 2 units for a request, which makes some 600 requests a minute. **Expect fewer with this library.** It uses CSOM and REST, which have no fixed cost, and
  usually cost more than Microsoft Graph.

Nobody has measured what the library's requests cost. A save sends up to 100 changes in one request, as a batch. In
[a batch of Microsoft Graph](https://learn.microsoft.com/graph/json-batching), each request counts by itself, but Microsoft does not say whether that goes for REST too.

Microsoft highly recommends Graph over CSOM and REST where it is possible. The library does not use it, since it has SharePoint join Lists, and [Microsoft's page on reading
list items with Graph](https://learn.microsoft.com/graph/api/listitem-list) names no join. For some tasks, [Graph is the better choice](alternatives.md).

To send less:

- Get related items with [`Include`](querying.md#related-items), and many items by their ids with [`Contains`](querying.md#items-by-id), not with a query for each.
- Filter a large List on [an indexed column](querying.md#large-lists).
- Keep a copy of what is read often and seldom changes, such as a List of countries. If your application signs in [as each of its users](sign-in.md#as-each-of-your-users), do not
  share the copy between them: some may not be allowed to see all of it.

## Cancelling a query

A query ends as soon as its `CancellationToken` is cancelled, with an `OperationCanceledException`, as in Entity Framework. It does not wait for SharePoint to answer, nor for
the time that SharePoint asks to wait. So pass on the token of a web request, and it ends when its user leaves. To give a query a time limit of its own, pass the token of a
`new CancellationTokenSource(TimeSpan.FromSeconds(5))`.

- **A request that has been sent goes on.** A context sends a Site one request at a time, so its next query there waits until the cancelled one is answered. If it is not to wait,
  give it a context of its own.
- A request that still waits, because SharePoint [throttles your application](#when-sharepoint-is-busy) or your user has not signed in yet, is not sent any more. One that other
  contexts wait for too still is, such as one that opens a Site or finds its Lists.
- **A user who closes the window to sign in is not reported to anybody.** The query waits for them until you cancel it. The next query then asks them to sign in again.
- `EnsureUsersAsync` and `ValidateModelAsync` end in the same way. A save does not: it [waits for the batch that is under way](saving.md#cancelling-a-save).

## With little time

Some hosts give your code little time. [An Azure Function with an HTTP trigger](https://learn.microsoft.com/azure/azure-functions/functions-scale#timeout) has 230 seconds to
answer, whatever its own limit is. A query or a save can take several requests, of up to [100 seconds](#when-sharepoint-is-busy) each.

- **To limit a query, give it a token** [with a time limit](#cancelling-a-query). It holds for all its requests.
- **`options.HttpRequests.Timeout` limits each request**, with [its tries and waits](#when-sharepoint-is-busy), and those of saves too, where a batch may wait that long and then
  has as long again for its answer. So a short one has a price: a batch that is not answered by then has [an Unknown Outcome](saving.md#when-no-answer-arrives), and 100 new items
  [take some 9 seconds](saving.md#many-at-once).
- **Put a large save in a queue, and answer at once**, as
  [Microsoft advises](https://learn.microsoft.com/azure/azure-functions/performance-reliability#avoid-long-running-functions) for long work. If the save fails, do not just run it
  all again: [some of its changes](saving.md#what-sharepoint-refuses) may have been made.
- **Other instances of your application do not know that SharePoint has asked for a wait.** They go on, until SharePoint refuses
  them too.

## In a trimmed application

The library does not support trimming, and neither does PnP.Core. They find your List Context, your Entities and their properties while the application runs, and
`PublishTrimmed` takes out what .NET does not see used. A property that you set but never read can go too, and a save then leaves out its column without an error.

If you trim your application all the same, put these two settings in its project. They keep your own code and the library whole, and let PnP.Core read SharePoint's answers:

```xml
<PropertyGroup>
  <TrimMode>partial</TrimMode>
  <JsonSerializerIsReflectionEnabledByDefault>true</JsonSerializerIsReflectionEnabledByDefault>
</PropertyGroup>
```

.NET warns at the constructor of your List Context and where you call `AddListContext`, with the settings too. Native AOT, `PublishAot`, is not supported.

## The culture of your own code

While the library sends a request, your sign-in, HTTP handlers and loggers see the invariant culture as `CultureInfo.CurrentCulture`. Give the user's culture to whatever
of them writes a number or a date for the user.
