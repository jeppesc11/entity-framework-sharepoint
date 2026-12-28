# Saving

**Changes are not tracked: an item that you changed is saved only if you call `Update` for it.** No error tells you [if you forget](#if-you-forget-an-update), at most a
warning when you build.

```csharp
var order = new Order { Title = "Chairs", Stage = "Planned", CustomerId = 1 };
context.Orders.Add(order);
await context.SaveChangesAsync(); // order.Id is now the new item's id.

order.Stage = "In progress";
context.Orders.Update(order, o => o.Stage); // Without this line, the change is lost.
await context.SaveChangesAsync();
```

`Add`, `Update` and `Remove` register a change. Nothing is sent until `SaveChangesAsync`, which sends the changes in batches of up to 100, and below the 2 MB SharePoint takes
in one request. What is saved is what your objects hold at that moment. Afterwards a new object has its id, but not what SharePoint filled in or rounded: read the item again
for that. The examples use [the model from Scaffolding](scaffolding.md).

## Which columns are written

- `Update` takes the columns to write: one, as in `o => o.Stage`, or several, as in `o => new { o.Stage, o.DueDate }`.
- **`Update(order)` writes every column, and empties those that you did not read or fill in.** Use it only for an order that you read whole. For one from a form, name the
  columns.
- `Add(order)` writes every column too, and sends an empty property as empty. `Add` with columns, as in `Add(order, o => new { o.Title, o.CustomerId })`, has SharePoint give
  the others their default values.
- Some are never written, whatever you set them to: those SharePoint fills in itself (`Created`, `Modified`, `Author`, `Editor`), those it calculates, and those that you mark in
  [`OnModelCreatingPartial`](scaffolding.md#your-own-code), with `model.Entity<Order>().HasReadOnlyColumn(o => o.ProductNumber)`. That goes for the column, whichever property you
  set.
- The status of an item in a [List that requires approval](querying.md#lists-that-require-approval) is not written either. `Add` and `Update` leave it out, and neither
  approves anything. **What SharePoint makes of the status when you change an approved item has not been tried yet.** The item may have to be approved again, so try it on your
  List first.
- **SharePoint sets `Modified` and `Editor` itself with every change.** If the application signs in as itself, it is the application that changed the item last, whoever asked for it.
  PnP.Core can [leave them alone](files.md#what-the-library-does-not-do).
- If [two properties are on one column](scaffolding.md#two-properties-on-one-column), `Add` and `Update` without columns are refused. Name the columns, with one of the two.
- A lookup with several values may have [items that SharePoint does not tell of](querying.md#lookups-with-several-values). So `Update(shipment)` leaves such a lookup out if its ids
  are as the context read them. They are written, and those items are removed from the lookup, in three cases: you changed the ids, you named them in the `Update`, or this
  context did not read the shipment.

## Related items

Set the id, `CustomerId`. The related item, `Customer`, is never saved.

- A new customer has no id until it is saved, so save it before its orders:

```csharp
var customer = new Customer { Title = "Tailspin Toys", City = "Odense" };
context.Customers.Add(customer);
await context.SaveChangesAsync();

context.Orders.Add(new Order { Title = "Lamps", CustomerId = customer.Id });
await context.SaveChangesAsync();
```

- If you read an order with `Include` and give it another `CustomerId`, set its `Customer` to that customer or to `null`. A save is refused while the two disagree.
- A lookup with several values is saved as the list of ids it is to hold, and an empty list empties it. If you read `Orders` too, set them to `null` when you change the ids:

```csharp
var shipment = await context.Shipments.FirstAsync(s => s.Title == "Aarhus");
shipment.OrdersIds = [.. shipment.OrdersIds!, 8]; // One more.
context.Shipments.Update(shipment, s => s.OrdersIds);
await context.SaveChangesAsync();
```

### When a customer is removed

What becomes of its orders depends on a setting of their lookup column, `Customer`. So does whether you can save an order with an id that no customer has:

| The setting | You remove a customer that has orders | You save an order whose `CustomerId` no customer has |
|---|---|---|
| None, as in a new column | The orders stay as they are. They keep the id, and `Include` gives `null` for it. | It is saved with that id, without an error. |
| *Restrict delete* | SharePoint [refuses it](#what-sharepoint-refuses), and nothing is lost. | SharePoint refuses it. |
| *Cascade delete* | **SharePoint removes the orders too.** `SaveChangesAsync` does not say so: it counts the customer only. | SharePoint refuses it. |

- You find the setting in SharePoint: open the settings of the List that has the lookup, here `Orders`, click the column, and look under *Relationship*. It has none if
  *Enforce relationship behavior* is not ticked, and a lookup with several values never has one. The library neither reads the setting nor changes it.
- If you want SharePoint to look after the relationship, choose *Restrict delete*: it loses nothing.
- **The last two rows have not been tried yet.** They are what Microsoft writes of
  [lookup columns](https://support.microsoft.com/en-us/office/create-list-relationships-by-using-lookup-columns-80a3e0a6-8016-41fb-ad09-8bf16d490632), and, for SharePoint 2010, of
  [the check of the id](https://learn.microsoft.com/en-us/previous-versions/office/developer/sharepoint-2010/ff623048%28v=office.14%29). Nor has it been tried whether the orders that
  *Cascade delete* removes are in the recycle bin, and come back when you restore the customer.

## If you forget an `Update`

The change is lost, without an error. When you build, the compiler warns of it, if it can see that the item was read, changed and not registered before the save:

```text
warning SPLC001: What is set in 'Order.Stage' is not saved: no Update is registered for the item. Changes are not tracked, so an item that was changed needs an Update.
```

The warning comes with the package. It is silent when in doubt, so not every change that is lost gets one:

- **Found**: an item, or the items of a list, that one method reads and changes, and does not register before it saves, whatever else it saves.
- **Missed**: an item that is changed or saved in another method, or changed by a mapper. Any method of yours that gets the item may register it, so nothing is said of it then. The
  same goes if you put it in a field or in a list, or use it in a lambda. Of several items that were read together, all pass if one is registered.
- **Missed as well**: an item whose change you also put on another object, as in `now.Stage = order.Stage` or `new Order { Stage = order.Stage }`. That one may be registered in its place. If
  you put it on an object that is only shown, as one for a page, you still get the warning.
- **Missed too**: a related item, as in `order.Customer.City = "Odense"`, and a value that you add to a list that a property holds.
- **Not lost at all**: if you change an item only to show it, and save something else, you get the warning as well. Turn it off there with `#pragma warning disable SPLC001`.
- **Not lost either**: a property that the model leaves out, with `Ignore`, `HasReadOnlyColumn` or `HasVersion`, gets no warning in the project that has
  the model. In other projects it does, since the compiler does not see that code there. Turn it off in the same way where you set the property.

What the compiler misses, the number that `SaveChangesAsync` returns can tell you. It is how many changes were saved, one for each item, and it is 0 if nothing was registered.
What you forgot is not counted: if you change two orders, and call `Update` for one of them, it is 1.

A save with nothing registered also writes a line to the log, at `Information` in the category `SharePoint.Lists.Save`:

```text
Nothing to save in List Context SalesContext: no Add, Update or Remove is registered. Changes are not tracked, so an item that was changed needs an Update.
```

It is no warning, since code that saves at the end of every request often has nothing to save. To do without it, set the category to `Warning`. If anything else is registered,
[another line](#what-the-log-says) comes in its place, which counts only what is registered.

## Many at once

`AddRange`, `UpdateRange` and `RemoveRange` take many items. Adds, updates and removes, also of several Lists and Sites, can be saved together. The changes of one Site are
made in the order you registered them:

```csharp
var late = await context.Orders.Where(o => o.Stage == "Planned" && o.DueDate < DateTime.UtcNow).ToListAsync();
late.ForEach(o => o.Stage = "In progress");
context.Orders.UpdateRange(late, o => o.Stage);
context.Orders.AddRange([new Order { Title = "Tables" }, new Order { Title = "Lamps" }]);
await context.SaveChangesAsync();
```

- A save makes one change for each item. Two updates of one object are one change, which writes the columns of both, or every column if one of them names none. `Remove` takes
  back an `Add` that is not saved yet, and nothing is sent. Any other two changes to one item in one save [are refused](#what-is-refused).
- SharePoint still makes the changes one by one: 100 new items took about 9 seconds, and 100 updates 6.

**Each change sets off what it would if somebody made it in the browser.** To correct 5,000 orders is not like an `UPDATE` in a database:

- All of them were [changed today, by the application](#which-columns-are-written) if it signs in as itself.
- Where the List keeps versions, each order gets one more.
- Each change can start every flow that waits for one: Microsoft's trigger
  [*When an item is created or modified*](https://learn.microsoft.com/en-us/connectors/sharepointonline/#when-an-item-is-created-or-modified) starts each time an item is modified.
- [A rule](https://support.microsoft.com/en-us/sharepoint/lists/documents-and-library/create-a-rule-to-automate-a-list-or-library) of the List can send somebody a notification
  when an item changes. Alerts did too: Microsoft
  [retires them](https://support.microsoft.com/en-us/sharepoint/documents-and-library/manage-view-or-delete-sharepoint-alerts) from July 2026.

**None of this has been tried yet.** The first two are what PnP.Core writes of
[updating an item](https://pnp.github.io/pnpcore/using-the-sdk/listitems-intro.html), and the others what Microsoft writes. PnP.Core can also
[save without a new version](files.md#what-the-library-does-not-do).

## What is refused

There are [no transactions](#changes-that-belong-together), and a change can be refused in two places: by the library before anything is sent, or
[by SharePoint](#what-sharepoint-refuses). Either way, what was not saved stays registered, and the next save tries it again. Correct it, drop it with
`context.DiscardPendingChange(entity)`, or go on with a new context. If you update the object again, that is one change with the update that is still registered, unless
[somebody else was faster](#when-somebody-else-was-faster). `DiscardPendingChange` drops all that is registered for the object: to keep one of two changes, register that one
again.

**The library refuses what it can see is wrong.** `SaveChangesAsync` then throws an `InvalidChangeException`, and *nothing* is saved, the good changes neither. Its `Entity` is
the object that you registered, its `PropertyName` the property that is wrong, such as `Stage`, and its message says what to do. That goes for:

- a required column that is left empty
- a choice that the column does not have, in exactly those letters. If an order got its choice before that was taken off the column, name the columns to update, without that one
- a `DateTime` that does not say whether it is UTC or local
- a whole number of more than 15 digits, which SharePoint [does not keep](scaffolding.md#column-types), and `NaN` and infinity
- a text with half an emoji in it, as one may have that was cut after 255 characters. That goes for a choice and a hyperlink too
- an item whose [version is not known](#items-that-this-context-did-not-read). `PropertyName` is the [property that you have for it](#an-edit-form), or `null` if you have none
- an `Add` of an object that has an `Id`, and an update or a remove of one that has none
- an update of an object whose `Id` you [changed after it was read](#items-that-this-context-did-not-read)
- a `Customer` that is not the one `CustomerId` names
- an id of 0 or less for a customer or a person: a new customer's `Id` is 0 until [it is saved](#related-items), and an `int` of your own is 0 until you set it
- a content type that the List does not have
- a folder or a document set that you delete for good, unless you [say that you mean it](#a-folder-or-a-document-set) (without a `PropertyName`)
- an object that belongs to another List (without a `PropertyName`): with `class SpecialOrder : Order` and a List for each, C# takes a special order in `context.Orders.Update`
  too, where its id is that of another item. Register it in the `ListSet` of its own class
- an update or a remove of an object from a List that has been [replaced since](#items-that-this-context-did-not-read) (without a `PropertyName`)
- two changes to one item, unless they count as [one](#many-at-once) (without a `PropertyName`). That goes for an update and a remove, for changes of two objects with the same
  `Id`, and for two updates of which only one has `overwrite: true`
- an `Update(order)` without columns, if a `Select` read only some of the order's (without a `PropertyName`)

**No message of the library, and no line of its log, quotes what an item holds**, since a key can be somebody's e-mail address. They have the property, the column and the id
of the item.

**What no value can correct is an `InvalidOperationException` of another kind**: a context that is not set up, since `AddListContext`, `AddPnPCore` or the sign-in
is missing, a save that is running already, a change whose [outcome is unknown](#when-no-answer-arrives), and a column that the List lacks, that the library does not write, or that the
List requires and your class does not have. An `InvalidChangeException` is an `InvalidOperationException` too, so a `catch` of that gets both.

## What SharePoint refuses

SharePoint refuses the rest, such as a text that is too long, a value that has to be unique, or an item that somebody else changed or removed. The other changes are saved all
the same, and a `SaveChangesException` says what happened to each:

```csharp
try
{
    await context.SaveChangesAsync();
}
catch (SaveChangesException failure)
{
    foreach (var change in failure.Changes.Where(c => c.Outcome != ChangeOutcome.Succeeded))
    {
        var title = change.Entity is Order order ? order.Title : null; // The object that you registered.
        Console.WriteLine($"{title}: {change} {change.Error?.Message}");
    }
}
```

| `Outcome` | What happened |
|---|---|
| `Succeeded` | SharePoint made the change. |
| `Failed` | SharePoint refused it. `Error` has its `StatusCode`, `Code` and `Message`, and the `RequestId` by which Microsoft's support can find it. `IsVersionConflict` tells whether it was because someone else changed the item. |
| `NotSent` | It was never sent: a Site of the save could not be opened, no connection could be made, a batch before it got no answer, SharePoint throttles your application, the library does not work with your version of PnP.Core, or the save was cancelled. |
| `Unknown` | [SharePoint's answer never arrived, or does not tell](#when-no-answer-arrives), so nobody knows whether it made the change. |

**`Error.Message` has SharePoint's own words, which may quote the values that you save.** So the message of the `SaveChangesException` does not have them, nor does the text of a
change, as `change.ToString()` gives it: they have the id of the item, and SharePoint's status and code. Print `Error.Message` on its own, as above, where such values may go.

**If a Site cannot be opened, nothing is sent, also not to the other Sites of the save.** The first save on a Site opens it, unless a query has, and that fails when nobody can
sign in, for example, or when SharePoint refuses. The `InnerException` says why. If a Site that is open already refuses, the changes on the other Sites are saved.

If the `InnerException` is a `ThrottledException`, [SharePoint throttles your application](querying.md#when-sharepoint-is-busy). Its `RetryAfter` says how long to wait before you save again.

If the `InnerException` says that the library does not work with your version of PnP.Core, that version does not send the version of the item along, and SharePoint could overwrite what somebody else
has saved. So the library holds back every batch with such an update or permanent delete. Go back to the version of PnP.Core that you had, or take a newer version of the library.

**Nobody checks** that a customer or a person with the id you set exists, unless the lookup [is set to do so](#when-a-customer-is-removed). Otherwise SharePoint saves the id as it
is, or leaves it out of a column with several values, without an error. The library itself refuses only an id of 0 or less.

## Changes that belong together

SharePoint has no transactions, so an order may be saved without one of its lines. Save in such an order that this is noticed, and does no harm.

**Save last what makes the rest count**, in a save of its own. Here that is the shipment, which points at its orders:

```csharp
var desks = new Order { Title = "Desks", Stage = "Planned", CustomerId = 1 };
var lamps = new Order { Title = "Lamps", Stage = "Planned", CustomerId = 1 };
context.Orders.AddRange([desks, lamps]);
await context.SaveChangesAsync(); // If an order is refused, this throws, and there is no shipment yet.

context.Shipments.Add(new Shipment { Title = "Odense", OrdersIds = [desks.Id, lamps.Id] }, s => new { s.Title, s.OrdersIds });
await context.SaveChangesAsync();
```

**Where the lines point at their order**, the order has to be saved first, since they need its id. Give it a column that tells whether it is complete, and have your queries ask
for that. Set it last, in a save of its own: first the order, then its lines, then `IsComplete`. **In one save with the lines, it is saved even if a line is refused**, and
the order says that it is complete.

**Give each new item a key of its own**, such as a `Guid`, in a text column that is set to *Enforce unique values*. Make the key before you first try to save, and use the same one
when you try again. If [no answer arrives](#when-no-answer-arrives), you can find the item by its key, and SharePoint refuses a second one that has it.

**When it stops half-way**, the `SaveChangesException` says [what was refused](#what-sharepoint-refuses). Then do one of these, with the same context:

- **Correct it and save again.** It is still registered, and what was saved is not sent again. Go on from the save that failed: if you start over, you add the first orders once more.
- **Remove what was saved**, also by the saves before. First drop what was not, with `context.DiscardPendingChange(entity)`, or the next save tries it again.

If your application itself stops half-way, nothing does that for it. What it leaves is an order that is not complete, or that no shipment has: look for those.

**If nobody may ever see an order that is half saved, it belongs in a database.**

## When somebody else was faster

If somebody else changed the item since you read it, your update is refused, and nothing is overwritten. So it is if they saved at the very same moment. The check is for the
whole item, whichever column they changed. It also holds for permanent deletes, but not for the recycle bin, from where an item can be restored.

To go on, read the item again. That gives you another object, with what somebody else saved:

```csharp
var order = await context.Orders.FirstAsync(o => o.Title == "Chairs");
order.Stage = "Closed";
context.Orders.Update(order, o => o.Stage);
try
{
    await context.SaveChangesAsync();
}
catch (SaveChangesException failure) when (failure.Changes.Any(c => c.IsVersionConflict))
{
    context.DiscardPendingChange(order); // It is still registered, and would be refused again.
    var now = await context.Orders.FindAsync(order.Id);
    if (now is { Stage: "In progress" }) // Is your change still right?
    {
        now.Stage = "Closed";
        context.Orders.Update(now, o => o.Stage);
        await context.SaveChangesAsync();
    }
}
```

**Drop the update that was refused, also if you go on with the same object** and give it the [version](#an-edit-form) that the item has now. It may write what is outdated, over what somebody else
saved, so a second update beside it is refused.

### An edit form

A form is loaded in one request and saved in another, with a context of its own. So the version of the order has to travel with the form. Give the class a property for it:

```csharp
using SharePoint.Lists;

namespace Contoso.Sales;

public partial class Order
{
    /// <summary>The version of the item this order was read as.</summary>
    public int? Version { get; set; }
}

public partial class SalesContext
{
    partial void OnModelCreatingPartial(ListModelBuilder model) =>
        model.Entity<Order>().HasVersion(o => o.Version);
}
```

The save is then refused if somebody else changed the order in the meantime:

```csharp
using SharePoint.Lists;

namespace Contoso.Sales;

public sealed record OrderForm(int Id, int? Version, string? Stage, DateTime? DueDate);

public sealed class OrderEditor(IListContextFactory<SalesContext> contexts)
{
    public async Task<OrderForm> LoadAsync(int id)
    {
        await using var context = contexts.Create();
        var order = await context.Orders.SingleAsync(o => o.Id == id);
        return new OrderForm(order.Id, order.Version, order.Stage, order.DueDate);
    }

    /// <summary>Saves the form. Returns false, and overwrites nothing, if somebody else changed the order.</summary>
    public async Task<bool> SaveAsync(OrderForm form)
    {
        await using var context = contexts.Create();
        var order = new Order { Id = form.Id, Version = form.Version, Stage = form.Stage, DueDate = form.DueDate };
        context.Orders.Update(order, o => new { o.Stage, o.DueDate }); // The other columns are left alone.
        try
        {
            await context.SaveChangesAsync();
            return true;
        }
        catch (SaveChangesException failure) when (failure.Changes.Any(c => c.IsVersionConflict))
        {
            return false;
        }
    }
}
```

- Check `IsVersionConflict`, not just that the change failed: it also fails if, for example, the order was deleted. That is not a conflict, and the exception goes on.
- After a save, `order.Version` is the new version. Give it back to the form if that stays open, or the next save from it is refused.
- You can also read the order again, and change that object. Then set its `Version` to the form's: that is what counts, not the version it was just read with. If the form
  comes back without one, the save is refused either way, and the `PropertyName` of the `InvalidChangeException` is `Version`.
- A date from a form mostly does not say which time zone it is in, and is refused. Convert it from your user's to UTC first.

### In a web API

The version is what HTTP calls an ETag: send `Version` as the `ETag`, and take it back from `If-Match`. As in the edit form, no read is needed before the update. These are the
answers a client expects:

| What the save gives | Status |
|---|---|
| A change with `IsVersionConflict` | `412 Precondition Failed` |
| A change whose `Error.StatusCode` is `404`, or `400` for a `Remove` | `404 Not Found`: the item is not there |
| An `InvalidChangeException` whose `PropertyName` is one that the client is to send, also if it left it out, as it may the `Version` | `400 Bad Request` |
| Any other `InvalidOperationException`, also an `InvalidChangeException` | `500 Internal Server Error`: the client can do nothing about it |

The messages of these exceptions are for you, and not for the client: they name the List and its Site.

A `400` for a `Remove` is no proof that the item is gone if a lookup with [*Restrict delete*](#when-a-customer-is-removed) may point at it. SharePoint refuses that too, and nobody has
tried with which status. Read the item then, and answer `409 Conflict` if it is there.

Give each request a context of its own, as a scoped service is: a second save on one context while the first runs is refused.

What an Entity holds of its columns can be returned as JSON, and received, also a hyperlink, a term and what a lookup shows: [Scaffolding](scaffolding.md#as-json) shows how that
looks. A hyperlink that arrives without its `url`, or a term without its `termId`, is refused in the save, and not taken for an empty column.

### Items that this context did not read

A context knows the version of every item that it read or added. For any other object, such as one from a form or from another context, an update is refused, unless the object
has its version, as above, or you overwrite on purpose.

An object stays the item that it was read or saved as. If you give it another `Id`, an update is refused, as Entity Framework refuses to change a key: make a new object for
another item. So it is with an overwrite or a remove if you use one object for several items, and give it another `Id` before each: only the last would be left.

It also stays an item of the List that it was read from. If that List was deleted and made again since, or another List has the title that your model names, the same `Id` may be somebody
else's item there. So an update or a remove is refused, also with `overwrite: true`: read the item again. **An object from a form cannot be told apart**: it is saved to the item that has its
`Id` and its version in the new List, if there is one.

To write a few columns without reading the item first, pass `overwrite: true`. There is no version check then: if somebody else changed those columns, their change is lost,
without an error. The columns must be named:

```csharp
context.Orders.Update(new Order { Id = 5, Stage = "Closed" }, o => o.Stage, overwrite: true);
```

## Removing

`Remove(order)` moves the item to the recycle bin. It needs only the id, as in `Remove(new Order { Id = 5 })`, and checks no version. `Remove(order, permanently: true)` deletes
the item for good, and needs its version, as an update does. The library does not look into the recycle bin: restore an item, or empty the bin, in SharePoint.

What becomes of the items that point at the one you remove [depends on their lookup](#when-a-customer-is-removed). It may have SharePoint remove them too.

### A folder or a document set

**All the files in it go with it**, to the recycle bin or for good. You may have one without knowing: a query on a document library
[returns its document sets like files](files.md#the-columns-of-files).

- `Remove(contract)` moves it to the recycle bin with its files, from where you can restore them all.
- `Remove(contract, permanently: true)` is refused, since all its files would be lost. The version does not protect them: it is that of the folder alone. If you mean it, pass
  `recursive: true` as well, as you do for .NET's `Directory.Delete`.
- The context knows what an item is if a query returned it. It does not know it of an object [from a form](#an-edit-form), and not always of one that came along with an
  `Include`. Give the class a `string? ContentTypeId`, and have it travel with the form as the version does: it starts with `0x0120` for both. **Without it, the folder is deleted,
  and all its files.**
- **That the files go with it, and come back with it, has not been tried yet.** It is what Microsoft writes of
  [deleting a folder](https://support.microsoft.com/en-US/sharepoint/documents-and-library/delete-a-file-folder-or-link-from-a-sharepoint-document-library) and of
  [restoring one](https://support.microsoft.com/en-us/office/restore-deleted-items-from-the-site-collection-recycle-bin-5fa924ee-16d7-487b-9a0a-021b9062d14b).

## When no answer arrives

If the connection breaks or goes silent while SharePoint works, nobody knows whether it made the changes of that batch. They get the outcome `Unknown`, and are never sent
again by themselves. Any other context saves as before. The one that made them saves nothing more until you have dealt with them:

1. Read the item again: `ItemId` of the change has its id. One that you added has no id yet: look for it by something that only it has, such as
   [a key of its own](#changes-that-belong-together).
2. Drop the change with `context.DiscardPendingChange(entity)`. Nothing else does: `Remove` does not take back an `Add` that SharePoint may have made.
3. If it was not made, make it again, for an update on the object that you just read.

In a web application the context is gone once its request has ended, and nothing is registered any more. Only the first step is left then: look the item up, by the id that
[the log](#what-the-log-says) has or by its key, and make the change again if it was not made.

If no connection could be made at all, as when the network is down, nothing has left. The changes are `NotSent` then, and the next save sends them.

The `InnerException` of the `SaveChangesException` says why there was no answer, and after how many seconds if [a time limit](querying.md#when-sharepoint-is-busy) ended the request.
Before you set a shorter one, read [what to do with little time](querying.md#with-little-time). It says so too if you cancelled the save, or if another Site of it failed for a
reason of its own: these changes are the ones that you have to look up.

Some answers do not tell either, and the `InnerException` says what came:

- **For a whole batch**, any error that is no refusal, such as a 500, a 504, or a 503 that does not say how long to wait. A gateway between your application and SharePoint may
  answer so when it has lost the connection to SharePoint. All changes of the batch are `Unknown` then.
- **For a single change**, a 408 or a 504: something took too long. An `Add`, or a `Remove` to the recycle bin, is `Unknown` then. An update or a permanent delete is `Failed`: it
  may have been made too, but it does no harm to save it again. The update is then refused as [a version conflict](#when-somebody-else-was-faster), or writes the same once
  more if it overwrites, and the delete fails, since the item is gone.
- **An answer that is not as expected**, which SharePoint is not known to give. An `Add` that is answered without the id of its item is `Unknown`, and the other changes keep their
  outcomes. If it has the id but no version, it is `Succeeded`, and you have to read the item again before you update it. If a response has fewer answers than the batch has changes,
  nobody can tell which are missing, so all of them are `Unknown`. If it broke off on its way, the answers that came whole count, and the other changes are `Unknown`.

## Cancelling a save

`SaveChangesAsync` takes a `CancellationToken`. [A query ends at once](querying.md#cancelling-a-query) when it is cancelled. A save waits for the batch that is under way,
since nobody would know otherwise what came of it, and stops before the next: what was sent by then is saved, and a `SaveChangesException` says which. If nothing was sent yet,
it throws an `OperationCanceledException`, and nothing is saved.

A batch that waits since [SharePoint throttles your application](querying.md#when-sharepoint-is-busy), or for your user to sign in, is not under way: SharePoint has done
nothing of it, so it is not sent any more.

## What the log says

Every save logs one line once it has ended, at `Information` in the category `SharePoint.Lists.Save`, also if it fails or is cancelled. It counts the changes by their outcome, and says how
long the save took:

```text
A save of List Context SalesContext ended after 212 ms. Succeeded: 1. Failed: 1, of which Version Conflicts: 0. NotSent: 0. Unknown: 0.
```

Changes that need a look are named on lines of their own, at most one of each kind for a batch of 100. These are of a save in which SharePoint refused an order, and of one whose connection broke:

```text
SharePoint refused 1 of 2 changes in write batch 1 of 1 to Site https://contoso.sharepoint.com/sites/sales-denmark:
Add of Order to List Lists/Orders: Failed, 400 -2130575169, Microsoft.SharePoint.SPDuplicateValuesFoundException, request id 5f3a81a1-40a5-9000-c5f2-2bd0a3a7f1c4
1 of 1 changes in write batch 1 of 1 to Site https://contoso.sharepoint.com/sites/sales-denmark have an Unknown Outcome, since no answer tells whether SharePoint carried them out. They are not sent again:
Update of Order item 1 to List Lists/Orders: Unknown, HttpRequestException
```

| Level | What it has |
|---|---|
| `Error` | The changes that [got no answer](#when-no-answer-arrives), which you have to look up |
| `Warning` | The changes that SharePoint refused, and those that were not sent. Not those of a save that you cancelled, and no [version conflicts](#when-somebody-else-was-faster), which are only counted |
| `Information` | The line of each save, or [the one that nothing was registered](#if-you-forget-an-update) |
| `Debug` | Every batch, and every change with its outcome |

- If SharePoint answered, its status, its code and the id of the request are there. The changes of one batch are sent in one request, so they have the same id.
- SharePoint's message is not there, nor that of an exception of PnP.Core, since either may quote a value that you save. Of an exception, the log has the type.
- A save that [the library refuses](#what-is-refused) logs nothing. The exception says why.
- [A trace](querying.md#in-a-trace) can have an activity for each save, with the same figures and how long it waited.

## People

A Person column holds the id that the user has on that Site, and so does its property. `EnsureUsersAsync` gives the ids by e-mail or login name. It adds a person that the Site
does not know yet to its list of users, which gives no access to anything. Someone it cannot find is not in the result:

```csharp
var ids = await context.EnsureUsersAsync("Sales", ["ann@contoso.com", "bo@contoso.com"]);
if (ids.TryGetValue("ann@contoso.com", out var ann))
{
    Console.WriteLine(ann);
}
```

## Content types

To choose the content type of an item, or read it, add a property `string? ContentTypeId` to the class, in [your own code](scaffolding.md#your-own-code). It takes the id the
content type has on the List or on the Site. Without one, a new item gets the List's default. Filter on it with `==` or, for a Site's content type, `StartsWith`.
