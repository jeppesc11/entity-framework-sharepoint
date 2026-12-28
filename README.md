# SharePoint.ListContext

Work with SharePoint Online lists from C# the way you work with a database in Entity Framework Core. It is built on [PnP.Core](https://pnp.github.io/pnpcore/).

This library is for you if your data is in SharePoint Lists because people work with it there, and you know the columns when you write the code. It saves you from writing CAML as
text and joining Lists by hand. A database is better if only your application uses the data, if changes have to be saved together or not at all, or for reports over many rows.
[When something else is the better choice](docs/alternatives.md) compares it with PnP.Core alone, Microsoft Graph and others, and tells how to begin and how to leave.

**Unlike in Entity Framework Core, changes are not tracked: an item that you changed is saved only if you call `Update` for it.**
No error tells you if you forget, at most [a warning when you build](docs/saving.md#if-you-forget-an-update).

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

- **Classes from your Lists.** A tool writes them, as `dotnet ef dbcontext scaffold` does for a database.
- **SharePoint does the work.** LINQ becomes CAML, with joins. What it cannot join is fetched separately, and logged. A filter that it cannot run is refused, never run in memory.
- **No silent overwrites.** If somebody else changed an item since you read it, your update is refused.
- **Throttling is handled.** When SharePoint asks your application to wait, it waits and tries again, for up to 100 seconds. After that, the error says how much longer to wait.
- **One model, many Sites**, such as one for each customer or project.
- **No transactions.** A change that SharePoint refuses fails by itself, and the others are saved: [what to do about it](docs/saving.md#changes-that-belong-together).
- **No `GroupBy`, `Count` or `Skip`**, but [there are other ways](docs/querying.md#instead-of-the-linq-methods-join-groupby-count-and-skip).
- **Past 5,000 items in a List**, filter by an indexed column to be fast. Order by one, or by the id: any other order throws. [More on large Lists](docs/querying.md#large-lists).

> [!NOTE]
> This is version 0.1: its API may still change. One person maintains it: [what you can count on](docs/maintenance.md). It runs on .NET 8 and .NET 10 on Windows, Linux and macOS.

## Get started

Install the library, the package it signs in with, and the tool:

```sh
dotnet add package SharePoint.ListContext
dotnet add package PnP.Core.Auth
dotnet tool install --global SharePoint.ListContext.Tool
```

The tool has you sign in in the browser, through [an app registration](docs/sign-in.md#in-the-browser) of your own, which an administrator may have to consent to. One that you
have for PnP PowerShell will do. Put its client id in the environment variable `ENTRAID_APP_ID`.

Then let it write a class for each List on a Site, and a context. `Sales` is what the model calls the Site, so the context is `SalesContext`.
To take only the Lists you need, and name their classes, add `--list Lists/Orders=Order` for each.

```sh
dotnet listcontext scaffold --site Sales=https://contoso.sharepoint.com/sites/sales-denmark --namespace Contoso.Sales --output Model
```

Register the context, and say how to sign in. On a server, that is [with a certificate](docs/sign-in.md#with-a-certificate). This opens the browser, and is for your own machine:

```csharp
using Contoso.Sales;
using PnP.Core.Auth;
using SharePoint.Lists;

builder.Services.AddPnPCore(options =>
{
    options.DefaultAuthenticationProvider = new InteractiveAuthenticationProvider(
        clientId: Environment.GetEnvironmentVariable("ENTRAID_APP_ID"),
        tenantId: "contoso.onmicrosoft.com", redirectUri: new Uri("http://localhost"));
    options.HttpRequests.UserAgent = "NONISV|Contoso|Sales/1.0"; // Tells SharePoint which application this is.
    options.DisableTelemetry = true; // Otherwise PnP.Core, up to 1.19, sends usage data with your tenant's id to its makers.
});
builder.Services.AddListContext<SalesContext>();
```

With the same `using` lines, inject `SalesContext` or [an interface](docs/testing.md). [The Playground](samples/SharePoint.ListContext.Playground/README.md) has examples to try.

## Documentation

- [Signing in](docs/sign-in.md) in the browser, with a certificate or as each of your users, and [scaffolding](docs/scaffolding.md): options, column types, and your own code
- [Querying](docs/querying.md): filters, joins, large Lists, and seeing what is sent
- [Saving](docs/saving.md): what is refused, conflicts, edit forms, and people
- [In production](docs/production.md): what an error means, the log, traces, throttling, and time limits
- [Several Sites](docs/sites.md) with one model, [testing](docs/testing.md) your own code, and [files and everything else](docs/files.md) in SharePoint
- [If you know Entity Framework Core](docs/entity-framework.md): what is different

It has the [MIT license](LICENSE), and is not affiliated with Microsoft. [Contributing](CONTRIBUTING.md) tells how to build and test it, and where to say what is wrong or missing.
