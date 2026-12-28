# A Select reads by each navigation what it names there

Several navigations may lead to one List: the customer of a deal and the one it is for in the end, or a task and the task it is part of. What a `Select` reads by one of them, it may not need by another, as in `new { d.Customer!.Status, End = d.EndCustomer!.Title }`. SharePoint joins the title, but a choice takes a request of its own (ADR 0008). So each navigation brings what the selector names by it, and no more: here, one such request, for the customers. Of the items of a lookup with several values, too, only the columns are fetched that the selector names. What a query costs can then be told from its `Select`, and the log names nothing that the `Select` does not.

An Entity that a query returns is one instance for each item, as after an `Include`. One of which a `Select` only reads something cannot be: that instance would have to hold what every navigation needs, so each would have to fetch it all. So each navigation has instances of its own, and nobody sees them, since the `Select` returns what it reads of them.

That goes too where the `Select` returns the Entity before them, as in `new { Deal = d, d.Customer!.City }`. A navigation of an Entity that a query returns is filled if it was included, or if the `Select` returns the related item as well, and then with all of it. Otherwise it is as a query without a `Select` leaves it: this deal has no `Customer`, as in Entity Framework. So code that takes `deal.Customer != null` for "the customer was read" is right, and the deal as JSON shows no customer without a name. What the selector reads of the customer it finds beside the deal, where the caller does not see it.

## Considered Options

- **To read of a List what the selector names by any navigation**, as it was at first: every item is one instance, and that is simple. But what was named by one navigation was fetched for the others as well, which could take one more request, and the log then named columns that the `Select` did not.
- **To put on the deal what the `Select` read of its customer**, as it was up to version 0.1.1: the selector could then go by the properties, as C# does. But a customer of whom only the city was read looks like one without a title. A deal could not be given another `CustomerId`, since it held a customer that nobody had asked for. And another List Context would save such a customer whole, and empty what was never read.
- **To take the customer off the deal again once the selector has run**: a sequence in the result, such as `d.Partners!.Select(p => p.Parent!.Title)`, runs when the caller reads it, and would find nothing.
- **One instance for each item, which remembers what it holds so far**: when another navigation comes to an item on a later page, it would have to be filled with more, and by then the caller may have it, and have changed it.

## Consequences

- A query reads all there is of an Entity where it cannot tell what is read of it: where a method, a delegate or a comparer of the application's gets it, or a property that is not mapped is read of an item of a collection. So it does of items that an operator looks for among others, as `Contains` does, since that takes one instance for each.
- Navigations that go on from Entities returned whole share what they read, since those are one instance for each item: of `d.Customer.Parent` and `d.EndCustomer.Parent`, where both customers are returned, each reads what either names.
- Whether a method hands on an Entity that it gets, a query cannot tell either. It goes by the type of the result: a customer, or a list of customers, may be or hold the one that the method got. A text does not, and an object of the application's own is taken not to.
- A method gets an Entity as the caller does. So one that takes the whole deal sees its `Customer` if that was included, and else only where the `Select` returns both the deal and the customer.
- An item may be among the query's own, as the task is that others are part of. If the query reads of its own items what a navigation wants of it, that takes no request.
