# SharePoint.ListContext

[![NuGet](https://img.shields.io/nuget/v/SharePoint.ListContext)](https://www.nuget.org/packages/SharePoint.ListContext)
[![Build](https://github.com/jeppesc11/sharepoint-listcontext/actions/workflows/build.yml/badge.svg?branch=dev)](https://github.com/jeppesc11/sharepoint-listcontext/actions)

Work with SharePoint Online lists from C# the way you work with a database in Entity Framework Core. Built on [PnP.Core](https://pnp.github.io/pnpcore/), for .NET 8 and .NET 10.

**Why not PnP.Core, CSOM or Microsoft Graph?** With the first two, you write joins as CAML text, and PnP.Core does not notice that others have changed an item. Graph documents no
join. Here you write LINQ. It is for you if your data is in SharePoint because people work with it there, and you know the columns when you write the code. A database is better if
only your application uses the data, if changes have to be saved together or not at all, or for reports over many rows. [When to choose something else](docs/alternatives.md).

> [!IMPORTANT]
> - **Changes are not tracked**: an item that you changed is saved only if you call `Update` for it. [No error tells you if you forget](docs/saving.md#if-you-forget-an-update).
> - **This is an early version.** Until 1.0, a new minor version may change the API, and one person maintains it: [what you can count on](docs/maintenance.md).

```csharp
var orders = await context.Orders
    .Include(o => o.Customer)
    .Where(o => o.Stage == "Planned" && o.Customer!.City == "Aarhus")
    .OrderBy(o => o.DueDate)
    .Take(10)
    .ToListAsync();

foreach (var order in orders)
{
    order.Stage = "In progress";
    context.Orders.Update(order, o => o.Stage);
}

await context.SaveChangesAsync();
```

- **Classes from your Lists.** A tool writes them, as `dotnet ef dbcontext scaffold` does for a database. One model serves many Sites, such as one for each customer or project.
- **SharePoint does the work.** LINQ becomes CAML, with joins. What it cannot join is fetched separately, and logged. A filter that it cannot run is refused, never run in memory.
- **No silent overwrites.** An update is refused if somebody else changed the item since you read it: [optimistic concurrency](docs/saving.md#when-somebody-else-was-faster).
- **Throttling is handled.** When SharePoint asks your application to wait, it waits and tries again, [for up to 100 seconds](docs/production.md#when-sharepoint-is-busy).

## What it does not do

- **No transactions.** A change that SharePoint refuses fails by itself, and the others are saved: [what to do about it](docs/saving.md#changes-that-belong-together).
- **No migrations.** It never creates or changes a List. Nor is it a provider for Entity Framework Core: [what is different](docs/entity-framework.md).
- **No `GroupBy`, `Count` or `Skip`**, but [there are other ways](docs/querying.md#instead-of-the-linq-methods-join-groupby-count-and-skip).
- **Past 5,000 items in a List**, filter by an indexed column. Without that, any order but the id or one indexed column throws: [large Lists](docs/querying.md#large-lists).

## Get started

With the .NET SDK, [8.0 or newer](docs/compatibility.md), install the library, the package it signs in with, and the tool:

```sh
dotnet add package SharePoint.ListContext
dotnet add package PnP.Core.Auth
dotnet tool install --global SharePoint.ListContext.Tool
```

The tool has you sign in in the browser, through [an app registration](docs/sign-in.md#in-the-browser) of your own, which an administrator may have to consent to. One that you
have for PnP PowerShell will do. Put its client id in the environment variable `ENTRAID_APP_ID`. Then let the tool write a class for each List on a Site, and a context.
`Sales` is what the model calls the Site, so the context is `SalesContext`. To take only some Lists, and name their classes, add `--list Lists/Orders=Order` for each.

```sh
dotnet listcontext scaffold --site Sales=https://contoso.sharepoint.com/sites/sales-denmark --namespace Contoso.Sales --output Model
```

Register the context, and inject `SalesContext` or [an interface](docs/testing.md), with the same `using` lines. This sign-in opens the browser, and is for your own machine.
On a server, and for a console application, take [this program](docs/sign-in.md#with-a-certificate):

```csharp
using Contoso.Sales;
using PnP.Core.Auth;
using SharePoint.Lists;

builder.Services.AddPnPCore(options =>
{
    options.DefaultAuthenticationProvider = new InteractiveAuthenticationProvider(
        Environment.GetEnvironmentVariable("ENTRAID_APP_ID"), tenantId: "contoso.onmicrosoft.com", redirectUri: new Uri("http://localhost"));
    options.HttpRequests.UserAgent = "NONISV|Contoso|Sales/1.0"; // Tells SharePoint which application this is.
    options.DisableTelemetry = true; // Otherwise PnP.Core, up to 1.19, sends usage data with your tenant's id to its makers.
});
builder.Services.AddListContext<SalesContext>();
```

## Documentation

- [Signing in](docs/sign-in.md) in the browser, with a certificate or as each of your users, and [scaffolding](docs/scaffolding.md): options, column types, and your own code
- [Querying](docs/querying.md): filters, joins, large Lists, and seeing what is sent. [Saving](docs/saving.md): what is refused, conflicts, edit forms, and people
- [When something goes wrong](docs/production.md), and in production: what an error means, slow queries, the log, traces, throttling, and time limits
- [Several Sites](docs/sites.md) with one model, [testing](docs/testing.md) your own code, and [files and everything else](docs/files.md) in SharePoint
- [The Playground](samples/SharePoint.ListContext.Playground/README.md) makes Lists on your tenant to try it on, and has examples to run. It takes the .NET 10 SDK

[Each release](https://github.com/jeppesc11/sharepoint-listcontext/releases) says what changed, and [Contributing](CONTRIBUTING.md) tells where to say what is wrong or missing.
It has the [MIT license](LICENSE), and is not affiliated with Microsoft.
