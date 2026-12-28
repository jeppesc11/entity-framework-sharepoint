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

## Both in one file

A file of code can use both libraries: each has its own `ToListAsync`, `FirstAsync` and the like, and your queries always get this library's. On .NET 10, PnP.Core's own clash
with .NET's, with or without this library: the compiler calls `context.Web.Lists.Where(…)` ambiguous. `AsQueryable()` first tells them apart:
`context.Web.Lists.AsQueryable().Where(…).ToListAsync()`, with `using PnP.Core.QueryModel`.
