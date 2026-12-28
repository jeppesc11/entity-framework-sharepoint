# Files, and everything else

The library reads and writes list items. A file in a document library has one too, which holds its columns. For the file's content, and everything else in SharePoint, use
[PnP.Core](https://pnp.github.io/pnpcore/) next to the library. It is set up already.

## The columns of files

The tool leaves document libraries out, but you can write the class for one yourself. This is for a library `Shared Documents` with a column `OrderNumber`:

```csharp
using SharePoint.Lists;

namespace Contoso.Sales;

public class Contract
{
    public int Id { get; set; }
    public string? FileName { get; set; }
    public string? OrderNumber { get; set; }
    public string? ContentTypeId { get; set; }
}

public partial class SalesContext
{
    public ListSet<Contract> Contracts { get; set; } = null!;

    partial void OnModelCreatingPartial(ListModelBuilder model) =>
        model.Entity<Contract>()
            .ToList("Shared Documents")
            .InSiteRole("Sales")
            .HasColumnName(c => c.FileName, "FileLeafRef")
            .HasReadOnlyColumn(c => c.FileName);
}
```

You can now query the files, change their columns, and remove them, as any other item:

```csharp
var contracts = await context.Contracts
    .Where(c => c.OrderNumber == "5" && c.ContentTypeId!.StartsWith("0x0101"))
    .ToListAsync();
```

- The content type of every file starts with `0x0101`. If you do not ask for that, you also get the document sets with that order number. A document set is a folder with files in
  it, and its content type starts with `0x0120`, as that of every folder does.
- **If you remove a document set or a folder, all the files in it go with it.** To delete one for good, you have to
  [say that you mean it](saving.md#a-folder-or-a-document-set).
- `Add` is refused, since a file needs content.

## The content of files

This uploads a contract for an order, and fills in its column. PnP.Core's `IPnPContextFactory` is there to inject:

```csharp
using PnP.Core.Services;

namespace Contoso.Sales;

public sealed class ContractFiles(IPnPContextFactory sites)
{
    public async Task SaveAsync(Uri site, int orderId, string fileName, Stream content)
    {
        using var context = await sites.CreateAsync(site);
        var library = await context.Web.Lists.GetByServerRelativeUrlAsync($"{site.AbsolutePath}/Shared Documents", l => l.RootFolder);
        var file = await library.RootFolder.Files.AddAsync(fileName, content, overwrite: false);
        await file.ListItemAllFields.LoadAsync();
        file.ListItemAllFields["OrderNumber"] = orderId.ToString();
        await file.ListItemAllFields.UpdateAsync();
    }
}
```

Register the class as you do any other, with `builder.Services.AddTransient<ContractFiles>()`.

- The two do not share a transaction. If the upload fails, remove the order yourself: `context.Orders.Remove(order, permanently: true)`, then `SaveChangesAsync`.
- What you change on an item through PnP.Core, an attachment included, gives the item a new version. Read it again before you update it through the library.

## Only what has changed

A job that copies a List to another system needs to know what is new, changed or gone since last time. A filter on `Modified` never finds what is gone, and the library cannot tell.
SharePoint can: it keeps a log of the changes to a List, and gives those after a *token*, which is a place in that log. PnP.Core reads the log, and the library the orders:

```csharp
using PnP.Core.Model.SharePoint;
using PnP.Core.Services;
using SharePoint.Lists;

namespace Contoso.Sales;

public sealed record OrderChanges(List<Order> NewOrChanged, List<int> Gone, string Token);

public sealed class ChangedOrders(IPnPContextFactory sites, IListContextFactory<SalesContext> contexts)
{
    public async Task<OrderChanges> SinceAsync(Uri site, string token)
    {
        using var context = await sites.CreateAsync(site);
        var list = await context.Web.Lists.GetByServerRelativeUrlAsync($"{site.AbsolutePath}/Lists/Orders", l => l.Id);
        var query = new ChangeQueryOptions(allChangeObjectTypes: false, allChangeTypes: true) { Item = true, FetchLimit = 1000 };
        var ids = new HashSet<int>();
        while (true)
        {
            query.ChangeTokenStart = new ChangeTokenOptions(token);
            var changes = await list.GetChangesAsync(query);
            if (changes.Count == 0)
            {
                break;
            }

            ids.UnionWith(changes.OfType<IChangeItem>().Select(c => c.ItemId));
            token = changes.Last().ChangeToken.StringValue;
        }

        await using var sales = contexts.Create(options => options.BindSiteRole("Sales", site));
        var orders = await sales.Orders.Where(o => ids.Contains(o.Id)).ToListAsync();
        return new OrderChanges(orders, ids.Except(orders.Select(o => o.Id)).ToList(), token);
    }
}
```

Register it with `builder.Services.AddTransient<ChangedOrders>()`. Each time, hand it the token that it gave last time.

- **An order that the library does not find by its id any more is gone**, recycled or deleted for good. So it does not matter in which order it was changed, removed and restored.
  One that was added and removed again since last time is among them too, so `Gone` can have ids that you never saw.
- SharePoint gives the changes in parts, of at most 1,000 here. The class asks again, from the last token, until there are none.
- **Keep the new token only when you have dealt with everything before it.** If the job fails halfway, the next one then gets the same changes again.
- **The first time, take a token before you read the whole List.** What changes meanwhile is then read twice, and not lost. Microsoft shows
  [how to make a token](https://learn.microsoft.com/en-us/sharepoint/dev/solution-guidance/query-sharepoint-change-log-with-changequery-and-changetoken) of the List's id and a
  time in UTC: `$"1;3;{list.Id};{time.Ticks};-1"`. Take a time some minutes back, in case your clock is ahead of SharePoint's.
- **Read the whole List again after a long pause, and now and then anyway.** The log does not go back for ever. Microsoft writes of 60 days for SharePoint 2010, and
  SharePoint Online [seems to give no error](https://learn.microsoft.com/en-us/answers/questions/5543568/the-sharepoint-list-getchanges-api-does-not-throw) for a token that is too old.
- When a customer changes, its orders do not. If you copy the customer's city with each order, ask for the changes to the customers too.
- Not tried: a List with folders, and a job that may not read every order. An order that it may not read would look as if it were gone.
- A [webhook](https://learn.microsoft.com/en-us/sharepoint/dev/apis/webhooks/overview-sharepoint-webhooks) tells you that a List has changed, but not what. It can
  start the job, in place of a clock.

## Both in one file

A file of code can use both libraries: each has its own `ToListAsync`, `FirstAsync` and the like, and your queries always get this library's. On .NET 10, PnP.Core's own clash
with .NET's, with or without this library: the compiler calls `context.Web.Lists.Where(…)` ambiguous. `AsQueryable()` first tells them apart:
`context.Web.Lists.AsQueryable().Where(…).ToListAsync()`, with `using PnP.Core.QueryModel`.
