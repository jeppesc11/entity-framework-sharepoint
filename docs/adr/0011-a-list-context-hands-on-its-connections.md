# A List Context hands on its connections

PnP.Core reads the items of a List by the columns of the list object it loads them into, and that object belongs to one `PnPContext`. A List Context has contexts of its own, and mostly lives no longer than a web request. So each one loaded every List it queried once more, though the library knew the columns already: to look up one item took two requests instead of one, and twice the time.

So a List Context that is disposed hands on the connections it has opened, with the Lists loaded over them, to the next one that asks for the same Site. Entity Framework's connections are pooled in the same way, by the driver of the database. As there, one is used by a single List Context at a time.

- One is handed on for two minutes from when it was opened, like the template it was cloned from. When the library reads a List's schema again, nobody gets a connection that was opened before that. So a changed column is followed as soon as without this.
- At most 64 are kept, of all Sites together, since an application may go through thousands. One takes some 0.2 MB for each List loaded over it. PnP.Core would also keep the last answer it has read, so it is made to let go of that.
- Only connections of PnP.Core's own `PnPContextFactory` are handed on, which signs in to all of them alike. A factory of the application's may open each for one user.

## Considered Options

- **One connection for every List Context on a Site**: a `PnPContext` is not thread-safe, so the requests of all would have to wait for each other.
- **To read SharePoint's answers without PnP.Core**: nothing would have to be loaded, but how each type of column comes back would be the library's to know, for which it builds on PnP.Core (ADR 0001).
- **To advise applications to keep a List Context**: it remembers what it has read and has changes waiting to be saved, so it belongs to one unit of work, as a `DbContext` does.

## Consequences

- A List Context that is not disposed hands on nothing. A scoped service is disposed by its scope.
- A connection is not handed on before the last request on it is answered: a List Context that was cancelled may leave one behind.
