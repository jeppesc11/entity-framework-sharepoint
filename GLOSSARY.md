# SharePoint.ListContext

A library for working with SharePoint lists in C# the way Entity Framework works with databases: one place where lists are mapped and relationships declared, and queries that follow those relationships across lists and sites.

## Lists and sites

**Site Role**:
A named place in the model where Lists live, such as Hub or CustomerSite. Many Sites can fill the same Site Role, because they were provisioned with the same Lists, but only one at a time.
_Avoid_: Site (when the model, not a concrete site, is meant), site template

**List Context**:
One unit of work against SharePoint, in which every Site Role is bound to exactly one Site. Site Roles that never vary (e.g. Hub) are bound by configuration; varying ones (e.g. CustomerSite) are bound when the List Context is created. One that the application binds in neither way is bound to the Site the List Context names itself in `OnConfiguring`, as a scaffolded one names the Sites it was scaffolded from.
_Avoid_: Session, connection

**Site**:
A concrete SharePoint site within one tenant, identified by its URL, bound to a Site Role at runtime. Lists in one query may live on different Sites.
_Avoid_: Web, site collection (when the distinction doesn't matter)

**List**:
A SharePoint list that is part of the model, with its items read as instances of one Entity.
_Avoid_: Table, library (unless it is a document library specifically)

**Entity**:
A C# class whose instances represent the items of one List.
_Avoid_: Model, POCO, class model

**Junction List**:
A List whose items exist only to connect items of two other Lists, forming a many-to-many relationship (e.g. UsersCustomerRelations connecting Users and Customers).
_Avoid_: Relation list, mapping list, link list

**Folder**:
An item of a List that holds others: files in a document library, items in any other List. A document set is one too. A query returns document sets like files (verified against a live tenant), and other Folders only if the model asks for them. SharePoint's answer says of every item whether it is a Folder, and the content type of every Folder starts with `0x0120`. Removing one removes all that is in it (verified against a live tenant). So a permanent delete of one is refused, unless the code says that it is meant.
_Avoid_: Directory, container

## Relationships

**Relationship**:
A declared connection between two Lists that queries can follow.
_Avoid_: Join (a Join is how a Relationship is executed, not the Relationship itself), link

**Lookup Relationship**:
A Relationship backed by a SharePoint lookup column. Both Lists are on the same Site, so SharePoint itself can follow it.
_Avoid_: Lookup join

**Logical Relationship**:
A Relationship declared only in the model, by matching a column value on one List to a unique column value on another. It needs no lookup column and may span Sites. Two texts match if the Site of the other List takes them for one: it disregards case and spaces at the end, and more by its language, as an English one takes `æ` for `ae` and a Danish one does not. Texts that it finds for each other only since some characters count as nothing to it, as `Mureș` and `Mureț`, do not match.
_Avoid_: Virtual relationship, soft key, cross-site lookup

**Referencing List**:
The List in a Relationship that holds the lookup column or the key value pointing at the other List. Navigation only goes from the Referencing List to the Referenced List.
_Avoid_: Child list, dependent list, source list

**Referenced List**:
The List in a Relationship that is pointed at.
_Avoid_: Parent list, principal list, target list

**Hidden Reference**:
An item that a multi-value lookup points at and SharePoint leaves out of the column's value without a word, because the item is in the recycle bin or deleted, or because the column that the lookup shows, mostly `Title`, is empty on it (verified against a live tenant). A filter on its id still finds the item that points at it. Once it is restored, or has a value to show, SharePoint returns it again, unless the lookup has been written without it in the meantime. A lookup holding one value hides nothing: it keeps the id.
_Avoid_: Dangling reference (the item may well exist), broken lookup

**Enforced Relationship**:
A Lookup Relationship that SharePoint looks after, because its lookup column is set to *Enforce relationship behavior*. With Restrict delete, SharePoint refuses to remove an item that others point at; with Cascade delete, it removes those too, and restores them with it. Either way it refuses an id that no item has, or that of one in the recycle bin. All of this is verified against a live tenant. A lookup is not set so unless somebody does it, and one that holds several values cannot be. The library neither reads the setting nor changes it.
_Avoid_: Foreign key, referential integrity, required lookup (whether the column may be empty is another matter)

## Querying

**Server Join**:
Following a Lookup Relationship inside SharePoint, as a single CAML query with joins and projected fields. It finds no item where the lookup is empty, nor where the item it points at is deleted or in the recycle bin, though the lookup keeps the id of that one (verified against a live tenant).
_Avoid_: CAML join (when talking about the concept rather than the syntax)

**In-Memory Join**:
Following a Relationship by fetching each List separately and matching the items in the library. A multi-value lookup is always followed so: SharePoint refuses a join through one (verified against a live tenant).
_Avoid_: Client-side join, manual join

**Projectable Column**:
A column of a Referenced List that a Server Join reads: Text, Number, Currency and DateTime columns. SharePoint projects their values as text in a fixed format, verified against a live tenant, which the library reads back into exactly the value a direct read gives. Other columns of a Referenced List are fetched separately, calculated ones too: SharePoint projects those that give text, but a number that the formula gives as another text than a direct read. Only one that holds text can be filtered inside the Server Join: SharePoint compares projected Number, Currency and DateTime values wrongly without an error, so a filter on them takes a Reverse Walk.
_Avoid_: Joinable column

**Reverse Walk**:
Filtering the Referenced List first and passing the matching ids or keys into the query on the Referencing List. Used when a filter crosses a Logical Relationship or a multi-value lookup, or targets a related column that cannot be filtered inside a Server Join. It crosses one Relationship: a filter that follows more of them runs inside Server Joins, or is refused. Only the Query Plan and the code call it so: guides and errors say that the library finds the related items first.
_Avoid_: Reverse traversal, key pushdown

**Query Plan**:
The strategy chosen for one query: which Relationships become Server Joins, which become In-Memory Joins, and which requests that produces. It can be inspected without running the query.
_Avoid_: Execution plan, query strategy

**Optional Column**:
A mapped column that some of the Sites filling a Site Role may lack, usually because it was added to the Lists after they were provisioned. Marked in the model; every other mapped column must exist on every Site, and a query is refused where it does not. A query reads an Optional Column as empty where it is lacking, and `HasColumnAsync` tells the two apart.
_Avoid_: Nullable column (whether an item has a value is another matter), missing column

**Read-Only Column**:
A mapped column the application reads and never writes, because the model marks it so, SharePoint does, or SharePoint computes it. A whole change leaves it out, and one naming it is refused.
_Avoid_: Computed column (only one of the reasons), ignored column (an ignored property is not read either)

**List View Threshold**:
SharePoint's limit of 5,000 items that it looks through for one request. It goes by the first indexed column in the filter, so one that leaves few items keeps a query below it, however large the List is. Past it, a request that allows incremental results is answered in parts, each with what SharePoint finds among the next 5,000 items, which may be nothing. It then orders the items by their id or by one indexed column that is no lookup or person, and refuses any other order. All of this is verified against a live tenant.
_Avoid_: List view limit, throttling (which is about how many requests an application sends)

**Lookup Column Threshold**:
SharePoint's limit of 12 columns that it looks up for one query. It looks up a lookup, person or managed metadata column to read what it shows, to order by that or to tell whether it is empty, and the lookup column each Server Join follows, up to twice where the join goes on from a joined List. It looks up nothing for a column read by its id, nor to compare one by its id. One that holds several values it looks up to read, by id or not, but not to tell whether it is empty. All of this is verified against a live tenant. The Query Plan reads a lookup by its id where that is all an Entity holds of it. Past the threshold it reads user ids that way too, and fetches the other columns a query only reads by the ids of its items, in further requests. It fails before sending anything when the query joins through, orders by and compares with null more columns than that.
_Avoid_: Lookup limit, list view lookup threshold

**Throttle Gate**:
What makes every SharePoint request of the application wait once SharePoint has throttled one of them: when a response carries `Retry-After`, every later request to that host waits until then, not only the request being retried. SharePoint throttles an app, not a request, and each request sent while throttled extends the throttling. By Microsoft's documentation it may throttle a single user too. Its answer does not say which, so then the requests of all users wait. `AddListContext` puts it inside PnP.Core's retry handler, so it covers the application's own PnP.Core requests too. It logs a warning for each wait, and the activity of a query or a save has the time that its own requests waited, also for the next try of one that was throttled itself. The waiting counts in the time that a request gets, and a query that is given up for it throws a `ThrottledException`. One that is cancelled while it waits is not sent.
_Avoid_: Rate limiter, circuit breaker

## Writing

**Pending Change**:
An Add, Update or Remove registered on a List Context and not yet sent. Two Updates of one instance are one Pending Change, which writes the columns of both, unless the first was a Version Conflict, and a Remove takes back an Add that is not saved yet, unless the instance has been given another id in between; any other two for one item are refused. `SaveChangesAsync` sends the Pending Changes registered when it starts, one save at a time; those that succeed leave the queue, those that fail or were not sent stay, and those with an Unknown Outcome stay marked as such. An Add, and an Update naming no columns, write every writable mapped column: not the system columns (ID, Created, Modified, Author, Editor) nor those SharePoint marks read-only or computes, which an Entity may map to read them. Such an Update also leaves out a multi-value lookup whose ids are as the List Context read them, since they may lack a Hidden Reference.
_Avoid_: Tracked change, dirty entity

**Item Version**:
The version SharePoint keeps for a list item (`owshiddenversion`, also its REST ETag), raised by every change, also by one that adds no version to those that the List keeps (verified against a live tenant). A query reads it, also for an item it reads through a Server Join, which projects it like a Projectable Column (verified against a live tenant). A version property mapped with `HasVersion` carries it, and what that holds counts: if it is empty, the version is unknown. For an Entity without one, the List Context remembers it per instance it read. An Update or permanent delete sends it, and SharePoint refuses the change if the item has moved on since. It is that of one item: an Update or permanent delete is refused too if the List Context read, added or updated the instance as another. If it did so as an item of a List that has been replaced since, every change of the instance but an Add is refused.
_Avoid_: ETag (when the concept, not the header, is meant), row version

**Version Conflict**:
A change SharePoint refused because the item changed after it was read, or at the very same moment: its Item Version no longer matches. Nothing is overwritten; the item has to be read again.
_Avoid_: Concurrency exception, save conflict

**Overwrite**:
An Update sent without a version check because the code asks for it: the last writer wins, and what others wrote to the same columns is lost without an error. It names its columns, and needs no Item Version, so the item need not be read first. Every other Update is refused as a Version Conflict instead.
_Avoid_: Force, blind update

**Unknown Outcome**:
A change sent to SharePoint of which nobody knows whether SharePoint carried it out: the response never arrived, or it does not tell. A `504` does not, nor does a `503` that does not say how long to wait. The library reports it as such and never sends it again by itself, since a resent Add can create a duplicate. While one is queued, no save of that List Context sends anything until the developer resolves it: they read the item again, discard the change, and register it again if it should still be made. A whole batch can be partly carried out.
_Avoid_: Timeout, failed change

**Recycle**:
Removing an item to the recycle bin, from where it can be restored: what `Remove` does unless deleting permanently is chosen. SharePoint cannot check the Item Version when recycling, so it is not refused by a Version Conflict; deleting permanently is.
_Avoid_: Soft delete

## Scaffolding

**Scaffold**:
To generate the Entities and the List Context as C# from Lists that already exist, with `dotnet listcontext scaffold`. It only reads from SharePoint. What it leaves out, or what the generated model cannot do, it reports as a warning; it never guesses silently. Done again, it keeps the names that the files it replaces have for a List or a column.
_Avoid_: Reverse engineer, import, generate (when the whole step is meant)
