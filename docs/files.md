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

**The library that a Site comes with is only called `Shared Documents` if the Site was made in English.** In another language it has another address.
Give `ToList` the one that the browser shows when you open the library, with a space for `%20`. If you have Sites in several languages, see
[Lists that are called something else](sites.md#lists-that-are-called-something-else).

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
- **What an `Update` does to a file that somebody has checked out has not been tried yet.** If people check files out in your library, try it there first.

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
  [A system update](#what-the-library-does-not-do) may not.

## What the library does not do

PnP.Core does, for one item at a time, by the item's id. This changes the stage of many orders without a new version of each, and without the application as the one who
changed them last:

```csharp
using PnP.Core.Services;

namespace Contoso.Sales;

public sealed class OrderCorrections(IPnPContextFactory sites)
{
    public async Task SetStageAsync(Uri site, IEnumerable<int> orderIds, string stage)
    {
        using var context = await sites.CreateAsync(site);
        var list = await context.Web.Lists.GetByServerRelativeUrlAsync($"{site.AbsolutePath}/Lists/Orders", l => l.Id);
        foreach (var id in orderIds)
        {
            if (await list.Items.GetByIdAsync(id) is { } order) // null if it is gone.
            {
                order["Stage"] = stage;
                await order.SystemUpdateAsync(); // UpdateAsync would make a new version.
            }
        }
    }
}
```

That is two requests for each order. If SharePoint refuses one, it throws, and those before it are saved.

This is the rest, with the `list` and an `order` of the sample, and `using PnP.Core.Model.SharePoint`. `ann` is [the id of a person](saving.md#people) on the Site:

| What the library does not do | With PnP.Core |
|---|---|
| Save without a new version, and leave `Modified` and `Editor` alone | `order["Stage"] = "Closed"; await order.SystemUpdateAsync();` |
| Set `Created` and `Author`, as for old data that you move. It takes full control. | `order["Created"] = created; order["Author"] = new FieldUserValue(ann); await order.UpdateOverwriteVersionAsync();` |
| Add an item in a folder. `Add` puts it outside of them all. | `await list.Items.AddAsync(new() { ["Title"] = "Chairs" }, "2026");` |
| Write a managed metadata column with several terms | `order["Topics"] = new FieldValueCollection([new FieldTaxonomyValue(termId, "Office")]); await order.UpdateAsync();` |
| Add an attachment | `await order.AttachmentFiles.AddAsync("drawing.txt", content);` |
| Give an item permissions of its own | `await order.BreakRoleInheritanceAsync(copyRoleAssignments: false, clearSubscopes: true); await order.AddRoleDefinitionsAsync(ann, "Read");` |

- **PnP.Core checks no version.** If somebody else saved the same columns in the meantime, what they saved is overwritten, without an error.
- **Read an order again before you update it through the library**, if you read it before any of these. Whether an order gets a new version for the library's check from a
  `SystemUpdateAsync` has not been tried yet. If it does not, the update is not refused, and an `Update(order)` without columns writes the old values back.
- **Do not count on `SystemUpdateAsync` to start no flow.** Of SharePoint 2010, Microsoft writes that
  [it sends no alerts, but does trigger events](https://learn.microsoft.com/en-us/previous-versions/office/developer/sharepoint-2010/ms461526%28v=office.14%29).
- **Neither the sample nor the table has been tried on a Site yet**, only what they send. What the first two rows do to `Modified`, `Editor` and the versions, and that the second
  takes full control, is what PnP.Core writes of [updating items](https://pnp.github.io/pnpcore/using-the-sdk/listitems-intro.html).
- What the library leaves out of a save, such as the status of an approval, is in the [guide to saving](saving.md#which-columns-are-written).

## CAML of your own

CAML can ask for things that LINQ cannot say here, such as an order whose title comes after another in the alphabet (`Gt`), or the events of a month (`DateRangesOverlap`).
Send such a query through PnP.Core, and have it find the ids only. Then ask the library for the items with those ids. They are Entities like any other: you can `Include` what
they look up, and save them, and an update of one that somebody else has changed since [is refused](saving.md#when-somebody-else-was-faster).

This finds the next 50 orders in the order of their titles, after the last one that you have:

```csharp
using System.Xml.Linq;
using PnP.Core.Model.SharePoint;
using PnP.Core.Services;
using SharePoint.Lists;

namespace Contoso.Sales;

public sealed class OrdersByTitle(IPnPContextFactory sites, SalesContext context)
{
    public async Task<IReadOnlyList<Order>> AfterAsync(string title, int id)
    {
        var ids = await IdsAfterAsync(title, id);
        return await context.Orders
            .Include(o => o.Customer)
            .Where(o => ids.Contains(o.Id))
            .OrderBy(o => o.Title).ThenBy(o => o.Id)
            .ToListAsync();
    }

    private async Task<IReadOnlyList<int>> IdsAfterAsync(string title, int id)
    {
        var last = new XElement("Value", new XAttribute("Type", "Text"), title); // Writes a title with & or < as XML has it.
        var view = $"""
            <View Scope="Recursive">
              <Query>
                <Where>
                  <Or>
                    <Gt><FieldRef Name="Title" />{last}</Gt>
                    <And>
                      <Eq><FieldRef Name="Title" />{last}</Eq>
                      <Gt><FieldRef Name="ID" /><Value Type="Counter">{id}</Value></Gt>
                    </And>
                  </Or>
                </Where>
                <OrderBy><FieldRef Name="Title" /><FieldRef Name="ID" /></OrderBy>
              </Query>
              <ViewFields><FieldRef Name="ID" /></ViewFields>
              <RowLimit Paged="TRUE">50</RowLimit>
            </View>
            """;

        var url = (await context.Orders.ToQueryPlanAsync()).Steps[0].Site;
        using var site = await sites.CreateAsync(url);
        var list = await site.Web.Lists.GetByServerRelativeUrlAsync($"{url.AbsolutePath}/Lists/Orders", l => l.Id);

        var ids = new List<int>();
        string? next = null;
        do
        {
            var page = await list.LoadItemsByCamlQueryViaCsomAsync(new CamlQueryOptions { ViewXml = view, AllowIncrementalResults = true, PagingInfo = next });
            ids.AddRange(page.Items.Select(item => item.Id));
            next = page.PagingInfo;
        }
        while (next is not null && ids.Count < 50);

        return ids.Take(50).ToList();
    }
}
```

Register the class with `builder.Services.AddTransient<OrdersByTitle>()`. The first page needs no CAML: it is
`context.Orders.OrderBy(o => o.Title).ThenBy(o => o.Id).Take(50)`.

- **The Site** is the one that the context uses, which the [Query Plan](querying.md#seeing-what-is-sent) says. If your code [binds it](sites.md), you know the address already.
- **The `Query` goes before the `ViewFields`.** Otherwise SharePoint ignores `AllowIncrementalResults`, and refuses to look through more than 5,000 items.
  Even with both, it refuses the order of the title on [a large List](querying.md#large-lists), unless a condition on an indexed column leaves at most 5,000 items.
- **The ids can come in several pages**, and a page can have fewer than you asked for, or none, though there are more. So go on until `PagingInfo` is `null`, or until you have
  enough.
- **The order of the ids is lost** on the way, so the second query needs an `OrderBy` of its own.
- **An item can change between the two queries.** You get it as it is by then, also if your CAML would no longer find it, and one that has been deleted is not there.
- **`Membership` and `<UserID />`** ask for what belongs to one of my groups, or to me. That is whoever PnP.Core is signed in as, which can be [the app itself](sign-in.md) and not
  the user in front of the screen. Neither has been tried yet.
- **You cannot get each date of a recurring event.** SharePoint gives one row for the series, with its id.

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
