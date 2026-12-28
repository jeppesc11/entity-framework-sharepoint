# A List Context hands on its connections

PnP.Core reads the items of a List by the columns of the list object it loads them into, and that object belongs to one `PnPContext`. A List Context has contexts of its own, and mostly lives no longer than a web request. So each one loaded every List it queried once more, though the library knew the columns already: to look up one item took two requests instead of one, and twice the time.

So a List Context that is disposed hands on the connections it has opened, with the Lists loaded over them, to the next one that asks for the same Site. Entity Framework's connections are pooled in the same way, by the driver of the database. As there, one is used by a single List Context at a time.

- One is handed on for two minutes from when it was opened, like the template it was cloned from. When the library reads a List's schema again and it is another than before, nobody gets a connection that was opened before that. So a changed column is followed as soon as without this. If it is the same, the connections are as good as before: the library also reads a schema again before it refuses a value, and a user who typed something wrong must not cost everybody else requests.
- A List Context that stays open keeps its connection, with the Lists as it has loaded them, while others may have read a schema again. So a schema says since when it is known, and a connection that loaded the List before that loads it once more for the next query.
- At most 64 are kept, of all Sites together, since an application may go through thousands. One takes some 0.2 MB for each List loaded over it. PnP.Core would also keep the last answer it has read, so it is made to let go of that.
- What is kept beside them has no such limit: what a Site is opened from, for two minutes, and the ids and the columns of its Lists, for ten, or as long as `KeepListSchemasFor` says. It is small, some 20 KB for a Site and as much for a List with many columns, and it saves requests until it is too old. Then it is dropped when another is kept, which takes no timer. So an application that goes through thousands of Sites keeps what it needs for those of the last minutes. Beside that, it remembers the last 1,000 orders that the log has warned of, so that each warning comes once. Up to version 0.1.1 it grew with each of them until it ended.
- One is handed on only to a List Context that signs in with the very same authentication provider, since it goes on signing in with the one that opened it. Mostly there is one for the whole application, which may ask for each request whose it is. With another provider, as in an application that has one for each user or for each web request, the Site is opened as if nobody had been there. What is kept goes when the application lets go of the provider. Up to version 0.1.1 the library took it for granted that there is only one, and one user could read and save as another.
- Which provider signs in is known of PnP.Core's own `PnPContextFactory` only. A factory of the application's may open each connection for one user, so nobody else gets what that opens.

A List Context signs in as the scope that it is created in, such as a web request. If the application registers how it signs in for each scope, the root service provider would give everybody what it made for the first user. So the library creates no List Context from the root then, in any environment. .NET refuses that too, but by default only in Development. `IListContextFactory<T>` is a singleton, which gets what the root has, so it can be given another lifetime, as Entity Framework's can.

## Considered Options

- **One connection for every List Context on a Site**: a `PnPContext` is not thread-safe, so the requests of all would have to wait for each other.
- **To read SharePoint's answers without PnP.Core**: nothing would have to be loaded, but how each type of column comes back would be the library's to know, for which it builds on PnP.Core (ADR 0001).
- **To advise applications to keep a List Context**: it remembers what it has read and has changes waiting to be saved, so it belongs to one unit of work, as a `DbContext` does.
- **To make `IListContextFactory<T>` scoped for everybody**: a console application gets it from the root service provider, and .NET would refuse that in Development.
- **To have a factory that is a singleton create a scope for each List Context**: such a scope knows nothing of the web request. A provider that goes by a service of that request would find nobody there, and might sign in as the application instead, without a word.

## Consequences

- A List Context that is not disposed hands on nothing. A scoped service is disposed by its scope.
- A connection is not handed on before the last request on it is answered: a List Context that was cancelled may leave one behind.
- What List Contexts share, such as the ids of the Lists of a Site, is asked for once, by the one that needed it first and as its user, whoever else waits for it. SharePoint may refuse that user alone, so nobody is refused for it: those who wait share a second attempt, by one of them, and if that is refused too, each asks for itself. Not at once, since hundreds would send requests at the same moment if SharePoint failed for everybody. Up to version 0.1.1 the second refusal went to all of them, also to those who have access.
- Whether what signs in belongs to a scope is read from how it is registered. A delegate does not show what it asks for: if an `IPnPContextFactory` is registered as transient with one that asks for something scoped, only .NET's own check finds it.
