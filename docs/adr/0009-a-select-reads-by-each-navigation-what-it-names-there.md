# A Select reads by each navigation what it names there

Several navigations may lead to one List: the customer of a deal and the one it is for in the end, or a task and the task it is part of. What a `Select` reads by one of them, it may not need by another, as in `new { d.Customer!.Status, End = d.EndCustomer!.Title }`. SharePoint joins the title, but a choice takes a request of its own (ADR 0008). So each navigation brings what the selector names by it, and no more: here, one such request, for the customers. Of the items of a lookup with several values, too, only the columns are fetched that the selector names. What a query costs can then be told from its `Select`, and the log names nothing that the `Select` does not.

An Entity that a query returns is one instance for each item, as after an `Include`. One of which a `Select` only reads something cannot be: that instance would have to hold what every navigation needs, so each would have to fetch it all. So each navigation has instances of its own. Mostly nobody sees them, since the `Select` returns what it reads of them. If it returns the Entity before them as well, as in `new { Deal = d, d.Customer!.City }`, the navigation of that holds an instance with only the city, and the List Context refuses to update it whole.

## Considered Options

- **To read of a List what the selector names by any navigation**, as it was at first: every item is one instance, and that is simple. But what was named by one navigation was fetched for the others as well, which could take one more request, and the log then named columns that the `Select` did not.
- **One instance for each item, which remembers what it holds so far**: when another navigation comes to an item on a later page, it would have to be filled with more, and by then the caller may have it, and have changed it.

## Consequences

- A query reads all there is of an Entity where it cannot tell what is read of it: where a method, a delegate or a comparer of the application's gets it, or a property that is not mapped is read of an item of a collection. So it does of items that an operator looks for among others, as `Contains` does, since that takes one instance for each.
- Navigations that go on from Entities returned whole share what they read, since those are one instance for each item: of `d.Customer.Parent` and `d.EndCustomer.Parent`, where both customers are returned, each reads what either names.
- An item may be among the query's own, as the task is that others are part of. If the query reads of its own items what a navigation wants of it, that takes no request.
