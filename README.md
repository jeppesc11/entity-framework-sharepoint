# SharePoint.ListContext

Work with SharePoint lists from C# the way you work with a database in Entity Framework Core.

**But changes are not tracked: an item that you changed is saved only if you call `Update` for it.** No error tells you if you forget.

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
- **SharePoint does the work.** LINQ becomes CAML, with joins. What SharePoint cannot join is fetched separately, and the log says so. A filter that SharePoint cannot run is
  refused, never quietly run in memory.
- **No silent overwrites.** If somebody else changed an item since you read it, your update is refused.
- **Throttling is handled.** When SharePoint asks your application to wait, it waits and tries again, for up to 100 seconds. After that, the error says how much longer
  SharePoint asks it to.
- **One model, many Sites**, such as one for each customer or project.

It is for SharePoint Online, runs on .NET 8 and .NET 10, on Windows, Linux and macOS, and is built on [PnP.Core](https://pnp.github.io/pnpcore/).

> [!NOTE]
> This is version 0.1, and its API may still change.

## Get started

Install the library, the package it signs in with, and the tool:

```sh
dotnet add package SharePoint.ListContext
dotnet add package PnP.Core.Auth
dotnet tool install --global SharePoint.ListContext.Tool
```

Let the tool write a class for each List on a Site, and a context:

```sh
dotnet listcontext scaffold --site Sales=https://contoso.sharepoint.com/sites/sales-denmark --namespace Contoso.Sales --output Model
```

You sign in in the browser, through [an app registration](docs/sign-in.md) of your own. One that you have for PnP PowerShell will do. To take only the Lists you need, and
name their classes, add `--list Lists/Orders=Order` for each.

Register the context, and say how your application signs in:

```csharp
builder.Services.AddPnPCore(options => options.DefaultAuthenticationProvider = new InteractiveAuthenticationProvider(
    clientId: "00000000-0000-0000-0000-000000000000",
    tenantId: "contoso.onmicrosoft.com",
    redirectUri: new Uri("http://localhost")));
builder.Services.AddListContext<SalesContext>();
```

Then inject `SalesContext`, and use it as above.

**No Lists to try it on?** [The Playground](samples/SharePoint.ListContext.Playground/README.md) makes some on your tenant, and has examples to run on them.

## Good to know

- There are no transactions: a change that SharePoint refuses fails by itself, and the others are saved.
- `GroupBy`, `Count` and `Skip` are not supported, but [there are other ways](docs/querying.md#instead-of-the-linq-methods-join-groupby-count-and-skip).
- On Lists past 5,000 items, filter by an indexed column to be fast, and order only by one, or by the id. [More on large Lists](docs/querying.md#large-lists).

## Documentation

- [Signing in](docs/sign-in.md), in the browser or with a certificate
- [Scaffolding](docs/scaffolding.md): options, column types, and your own code
- [Querying](docs/querying.md): filters, joins, large Lists, and seeing what is sent
- [Saving](docs/saving.md): what is refused, conflicts, edit forms, and people
- [Several Sites](docs/sites.md) with one model
- [Files, and everything else](docs/files.md) in SharePoint
- [If you know Entity Framework Core](docs/entity-framework.md): what is different

[Contributing](CONTRIBUTING.md) tells how to build and test it, and where to say what is wrong or missing.

## License

[MIT](LICENSE). This is an independent project, not affiliated with Microsoft.
