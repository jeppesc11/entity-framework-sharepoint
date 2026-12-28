# Build on PnP.Core, not raw CSOM or REST

The library talks to SharePoint through PnP.Core's `PnPContext`, reusing its authentication, throttling/retry handling and batching, and fitting into the PnP ecosystem developers already use. Server Joins run through `IList.LoadItemsByCamlQueryViaCsomAsync` (PnP.Core 1.18.0+), which sends the CAML over the CSOM wire protocol: the route that measured fastest for joins (~254 ms vs ~427 ms over REST for a 1,000-row, three-hop join), without taking a dependency on the CSOM SDK.

## Considered Options

- **Raw CSOM**: fastest join, but the library would own authentication and throttling, and sit outside the stack it aims to improve.
- **REST `RenderListDataAsStream`** (PnP.Core's `LoadListDataAsStreamAsync`): returns projected columns, but every value is a string under `Row` with untrimmable view fields, and past the list view threshold it returns a truncated result with `200 OK` and no indication anything is missing.
- **REST `GetItems`** (PnP.Core's `LoadItemsByCamlQueryAsync`): runs the join and filter but silently drops the projected columns. Unusable for Server Joins.

## Consequences

- Requires PnP.Core 1.18.0 or later. The library's package sets no upper limit: with one, an application that takes a new version of PnP.Core would get a conflict between packages until the library is released again, also where the new version works.
- What PnP.Core brings along changes with its version, so the library's package asks for every package whose types the library uses, in the version that it is built against. Without that, an application for .NET 8 ended in `AddListContext` with PnP.Core 1.19.50-nightly, which has no build for .NET 8: the application gets the one for .NET Standard instead, and that asks for version 2.2 of the `Microsoft.Extensions` packages.
- The application sends through the same HTTP client of PnP.Core's as the library. So what the library adds there (`SharePointHandlers`) acts on its own requests alone, except for the Throttle Gate, which has to know of all. That each answer has to arrive within PnP.Core's time limit is one example. Done for every request, it would read a file that the application streams into memory, and have PnP.Core send a batch of the application's again when its answer breaks off.
- An application may have .NET's resilience handler on all its HTTP clients, as the service defaults of .NET Aspire put it there. On PnP.Core's client for SharePoint it sat around PnP.Core's own retry handler, and gave up before that: after 10 seconds on a save, whose changes then had an Unknown Outcome, and after 30 on a wait that SharePoint had asked for. So `AddListContext` takes such handlers off that client, also for what the application sends through it itself. PnP.Core and the Throttle Gate do the same work, but for another try after a `500` or `502`. The library knows the handlers by the name of their type. Microsoft's `RemoveAllResilienceHandlers` does the same, but is experimental, and with it every application would get the package `Microsoft.Extensions.Http.Resilience` along with the library.
- Projected columns come back as `IFieldLookupValue` with the value in `LookupValue`, and as `null` when a LEFT join finds no match; the library owns converting them to the Entity's property types.
- A `PnPContext` is bound to one Site, so a query spanning Sites needs one context per Site.
