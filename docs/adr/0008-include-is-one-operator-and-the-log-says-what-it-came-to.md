# Include is one operator, and the log says what it came to

An `Include` comes to one of two things. A lookup of one item SharePoint joins, within the query's own request. Everything else the library asks for in requests of its own: the items of a lookup with several values, and of a Logical Relationship, which SharePoint cannot join, and those columns of a joined item that a join does not bring. Both give the same Entities, so it is one operator, as in Entity Framework. But they do not cost the same, and neither the code nor the result shows which it was.

So a developer is told without asking, in two places. A query logs a line at Information once it has run: how long it took, how many requests it sent, what SharePoint joined, and what was fetched or filtered separately, and why. That is the level at which Entity Framework logs the SQL it runs, and what an application logs unless it is told otherwise. The line names Lists and properties, and never a value. And the comment of a scaffolded navigation says it, where a developer reads it while writing the `Include`. The log is the one to go by, since it tells what was sent. The comment only knows the Lists as they were scaffolded.

All queries on a Site go to one address, so this line is also the only one that tells which List a request was for. So there is one for a query that went otherwise too, and its level says how that went. One that failed is an error, as in Entity Framework. Its line has the type of the exception, and SharePoint's status and request id, but not the message, which may quote a value. One that its caller cancelled or left is at Information, since nothing went wrong. One that SharePoint cannot carry out exactly (ADR 0002) logs nothing, since it never ran.

A query that took more than 20 requests is a warning. That many look through 100,000 items, so an index may be missing, and an index can be added. The line links to the part of the guide that says how. An application that reads as much on purpose sets another limit, with `WarnOfMoreRequestsThan`.

A save that has nothing to save logs a line at Information too, in `SharePoint.Lists.Save`. Changes are not tracked, so an item that was changed without an `Update` is not saved, and there is no error. To somebody who knows Entity Framework the code looks right, and few look at the 0 that the save returns. So the line says that nothing is registered, and what a changed item needs. It is no warning: code that saves at the end of every request often has nothing to save, and then nothing is wrong.

A save that has something to save tells of itself in the same way: one line at Information once it has ended, however it did, with how many changes had which outcome. A change that no answer tells the outcome of is an error, since somebody has to look it up by hand, and an application that did not note the exception would have no trace of it. One that SharePoint refused, or that was not sent, is a warning. A Version Conflict is neither, since an application has to expect it, and nor is what was not sent because the caller cancelled. These lines name each change by its item, with SharePoint's status, code and request id, and never a value, nor a message, which may quote one. There is one for each batch, and not for each change, so that a lost connection is one error. A save that the library refuses logs nothing, as a query that it refuses.

An application that reads traces is told the same there, since .NET's activity of an HTTP request does not know the List either. Each query and each save is one activity, of the source `SharePoint.ListContext`, with the outcome and the figures of its line, and no value. Two things differ. A log says what went wrong, so what the library refuses is not in it, but an activity that has begun has to end: a query that is refused once the columns of its List are known, and a save that is refused, are errors there. And an activity lasts from its beginning to its end, with what the caller does between two items, which the time in the log leaves out.

## Considered Options

- **An operator to opt in with, like Entity Framework's `AsSplitQuery`**, or one of another name: a database can do both, so there the developer has a choice. SharePoint leaves none, so it would only be one more thing to know before an `Include` works.
- **Only the Query Plan, and the log at Debug**, as it was at first: both tell more, but only those who already know that there is something to ask.
- **A warning where a query takes requests of its own**: there is nothing to put right, and a log that warns of what is as it should be is soon read by nobody. So only the number of requests gives a warning, not what they were for.

## Consequences

- An application that logs Information gets a line for every query and for every save. Setting the category `SharePoint.Lists.Query` or `SharePoint.Lists.Save` to Warning takes them away, and leaves the queries that failed or were costly, and the changes that were not saved.
- The line that says what a changed item needs comes only if nothing is registered. So the log does not tell of a change that was forgotten beside others.
- Which columns come with a join is known twice: to the library, and to the scaffolding, which does not use it (ADR 0006). A test holds the comments against the requests that the library plans.
