# Build on PnP.Core, not raw CSOM or REST

The library talks to SharePoint through PnP.Core's `PnPContext`, reusing its authentication, throttling/retry handling and batching, and fitting into the PnP ecosystem developers already use. Server Joins run through `IList.LoadItemsByCamlQueryViaCsomAsync` (PnP.Core 1.18.0+), which sends the CAML over the CSOM wire protocol: the route that measured fastest for joins (~254 ms vs ~427 ms over REST for a 1,000-row, three-hop join), without taking a dependency on the CSOM SDK.

## Considered Options

- **Raw CSOM**: fastest join, but the library would own authentication and throttling, and sit outside the stack it aims to improve.
- **REST `RenderListDataAsStream`** (PnP.Core's `LoadListDataAsStreamAsync`): returns projected columns, but every value is a string under `Row` with untrimmable view fields, and past the list view threshold it returns a truncated result with `200 OK` and no indication anything is missing.
- **REST `GetItems`** (PnP.Core's `LoadItemsByCamlQueryAsync`): runs the join and filter but silently drops the projected columns. Unusable for Server Joins.

## Consequences

- Requires PnP.Core 1.18.0 or later.
- Projected columns come back as `IFieldLookupValue` with the value in `LookupValue`, and as `null` when a LEFT join finds no match; the library owns converting them to the Entity's property types.
- A `PnPContext` is bound to one Site, so a query spanning Sites needs one context per Site.
