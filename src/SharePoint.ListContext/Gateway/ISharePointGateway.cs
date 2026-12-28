using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.Gateway;

/// <summary>
/// The only place the library talks to SharePoint, and the single test seam.
/// The production implementation wraps PnP.Core (ADR 0001).
/// Every request ends, if only with an error, however long its answer takes. One that takes too long ends with a <see cref="ThrottledException"/> or a
/// <see cref="TimeoutException"/>, and with an <see cref="OperationCanceledException"/> only if the application has cancelled it.
/// A sign-in is no request, and may never end: nobody can tell whether a user has closed the window that they were to do it in. It ends the method when the token is cancelled. List Contexts
/// share what some requests give, so none waits for another's for longer than <see cref="LongestWait"/> (<see cref="SharedTask{T}"/>).
/// A token that is cancelled keeps what has not been sent from being sent, and no more: a request that has left goes on, and the method with it.
/// <see cref="SiteConnections"/> lets the caller of a query go all the same, and sends the Site nothing else until the method ends.
/// </summary>
internal interface ISharePointGateway
{
    /// <summary>
    /// Identifies the process-wide metadata cache this gateway shares with every other gateway instance over the same
    /// SharePoint. Gateways may be created per List Context; their scope must not be, or List schemas and list ids are
    /// fetched again for every List Context. The PnP.Core gateway uses the <see cref="PnPCoreMetadataScope"/> singleton
    /// (not <c>IPnPContextFactory</c>, which PnP.Core registers as transient).
    /// </summary>
    object MetadataScope { get; }

    /// <summary>How long a List Context waits for what another asks of SharePoint, before it asks for itself: as long as a request may take.</summary>
    TimeSpan LongestWait { get; }

    /// <summary>
    /// Connects to a Site: the PnP.Core gateway creates the Site's <c>PnPContext</c> from <c>IPnPContextFactory</c>.
    /// Every other operation on a Site needs an open connection to it. The List Context connects lazily, at most once
    /// per Site, and disposes its connections when it is disposed, each once no request to its Site is under way: the PnP.Core gateway
    /// then keeps what it opened for the next List Context that signs in with the same authentication provider.
    /// </summary>
    Task<IDisposable> ConnectAsync(Uri site, CancellationToken cancellationToken);

    /// <summary>
    /// Has a Site opened anew before anything else is asked of it, by this gateway and by all that share its <see cref="MetadataScope"/>. A List of it has another id than it had, so the Site
    /// may have been set up again as a whole, and a connection goes on asking for items by the ids that the Site had when it was opened.
    /// </summary>
    void Forget(Uri site);

    /// <summary>
    /// Resolves Lists on a Site to their ids in one batched request, or in two if some are named by URL and some by title. Lists that do not exist on the Site, or that whoever is signed in may not see,
    /// are left out of the result rather than failing the batch.
    /// </summary>
    Task<IReadOnlyList<ResolvedList>> ResolveListsAsync(Uri site, IReadOnlyList<ListIdentity> lists, CancellationToken cancellationToken);

    /// <summary>
    /// Loads the schema (columns and their types) of a resolved List. The PnP.Core gateway loads a List with its schema and
    /// keeps it for its connection, so the schema costs no request of its own when the List was just resolved.
    /// </summary>
    /// <param name="site">The Site.</param>
    /// <param name="list">The List, resolved on that Site.</param>
    /// <param name="again">
    /// Whether to read the schema as it is in SharePoint now, never one the connection has kept: it may have loaded the List
    /// before its schema changed, for this List Context or for one before it. Otherwise one that it loaded in the last minutes will do.
    /// </param>
    /// <param name="kept">
    /// The schema that List Contexts have gone by until now, if any. If the List has the same now, others can go on with what they have loaded of it
    /// (<see cref="ListSchema.KnownSince"/>). If it does not, or there is none to tell, nobody is handed a connection from before.
    /// </param>
    /// <param name="cancellationToken">Cancels the load before it is sent.</param>
    /// <returns>The schema; <c>null</c> if the Site gives no List with that id any more, or not to whoever is signed in.</returns>
    Task<ListSchema?> LoadSchemaAsync(Uri site, ResolvedList list, bool again, ListSchema? kept, CancellationToken cancellationToken);

    /// <summary>
    /// The schema that <see cref="LoadSchemaAsync"/> would give without a request, if not asked to read it again: the connection has loaded the List in the last minutes. <c>null</c> if it would
    /// send one. It may be asked for while a request is under way.
    /// </summary>
    ListSchema? FindSchemaAtHand(Uri site, ResolvedList list, ListSchema? kept);

    /// <summary>
    /// The ids of users on a Site, in the order of their names, adding those the Site does not know yet; <c>null</c> for one
    /// SharePoint does not find.
    /// </summary>
    /// <exception cref="InvalidOperationException">SharePoint refused for another reason.</exception>
    Task<IReadOnlyList<int?>> EnsureUsersAsync(Uri site, IReadOnlyList<string> names, CancellationToken cancellationToken);

    /// <summary>
    /// The time zone set for a Site. It costs no request: it came with the connection to the Site.
    /// </summary>
    Task<SiteTimeZone> GetTimeZoneAsync(Uri site, CancellationToken cancellationToken);

    /// <summary>
    /// Executes one CAML query against a List and returns one page of rows, starting at <see cref="CamlQueryRequest.PagingInfo"/>.
    /// The executor calls it once per page while streaming, so an implementation must not keep earlier pages alive:
    /// the PnP.Core implementation clears the PnP.Core list's <c>Items</c> before loading the next page.
    /// <see cref="CamlQueryRequest.AllowIncrementalResults"/> is sent to SharePoint only when set.
    /// A multi-value column's value is an <see cref="IFieldValueCollection"/>, also a managed metadata column's, which PnP.Core
    /// by itself reads as one term without a value. An item's content type is the text of its id. A text is read as it is, also one such as
    /// <c>/Date(0)/</c>, which PnP.Core by itself reads as a date.
    /// </summary>
    /// <exception cref="SharePointThresholdException">
    /// SharePoint refused the query for exceeding the list view threshold, in whichever form it reported that.
    /// </exception>
    /// <exception cref="SharePointListNotFoundException">The Site gives no List with that id any more, or not to whoever is signed in.</exception>
    Task<CamlQueryPage> ExecuteCamlQueryAsync(CamlQueryRequest request, CancellationToken cancellationToken);

    /// <summary>
    /// Sends one batch of write requests to a Site (ADR 0005) and returns each request's outcome, in the order of the
    /// requests. SharePoint batches are not transactional: a request SharePoint refuses does not stop the others, so it
    /// is reported on the request that caused it, never thrown, and so is one its response has no answer to. A batch SharePoint
    /// refused as a whole before doing anything comes back as a failure of each request, with why it was given up if it was still
    /// throttled after every retry. The batch is sent once, resent only after a refusal made before doing anything (<c>429</c>, or <c>503</c>
    /// with <c>Retry-After</c>).
    /// </summary>
    /// <exception cref="WriteBatchNotSentException">The batch never left, e.g. no access token could be acquired, or PnP.Core did not put in the versions it was given.</exception>
    /// <exception cref="Exception">
    /// Any other exception, except a cancellation through <paramref name="cancellationToken"/> before sending, means that the
    /// batch's response never arrived (a timeout, a lost connection), or does not tell what SharePoint did (a <c>500</c>, a <c>504</c>, a <c>503</c>
    /// without <c>Retry-After</c>, a complete response with fewer answers than requests): SharePoint may have carried out any of its requests, so they have an Unknown Outcome.
    /// </exception>
    Task<IReadOnlyList<WriteResponse>> SendWriteBatchAsync(Uri site, IReadOnlyList<WriteRequest> requests, CancellationToken cancellationToken);
}

internal enum ListIdentityKind
{
    Url,
    Title,
}

/// <summary>
/// How the model identifies a List on a Site: by web-relative URL or by title (ADR 0003). Two are equal if SharePoint takes them for one List whatever Lists there are, though each keeps the
/// words it was given, for messages: if they differ only in upper and lower case, or if they are URLs that differ in how they are encoded. A title is never decoded. Whether a URL and a title
/// are one List, only the Site tells: that is one <see cref="ResolvedList.Id"/>.
/// </summary>
internal sealed record ListIdentity(ListIdentityKind Kind, string Value)
{
    /// <summary>The title or the web-relative URL as SharePoint shows it, with nothing encoded.</summary>
    public string Name { get; } = Kind == ListIdentityKind.Url ? Uri.UnescapeDataString(Value) : Value;

    public static ListIdentity Url(string webRelativeUrl) => new(ListIdentityKind.Url, webRelativeUrl);

    public static ListIdentity Title(string title) => new(ListIdentityKind.Title, title);

    public bool Equals(ListIdentity? other) => other is not null && Kind == other.Kind && string.Equals(Name, other.Name, StringComparison.OrdinalIgnoreCase);

    public override int GetHashCode() => HashCode.Combine(Kind, StringComparer.OrdinalIgnoreCase.GetHashCode(Name));

    public override string ToString() => Kind == ListIdentityKind.Url ? Value : $"title '{Value}'";
}

internal sealed record ResolvedList(Guid Id, ListIdentity Identity);

/// <summary>One column of a List: its internal name and type.</summary>
/// <param name="InternalName">The column's internal name.</param>
/// <param name="Type">
/// The column's type. It cannot tell a single from a multi-value lookup, person or managed metadata column; see
/// <paramref name="AllowsMultipleValues"/>. A managed metadata column's is <see cref="FieldType.Invalid"/>, like other
/// column types without a kind of their own; see <paramref name="TypeAsString"/>.
/// </param>
/// <param name="AllowsMultipleValues">
/// Whether the column holds several values: a multi-value lookup, person or managed metadata column, whose values
/// PnP.Core returns as an <see cref="IFieldValueCollection"/>. (A MultiChoice column is told apart by its type.)
/// </param>
/// <param name="TypeAsString">
/// The column's type by name (e.g. <c>TaxonomyFieldType</c>), which tells apart the column types whose
/// <paramref name="Type"/> is <see cref="FieldType.Invalid"/>; <c>null</c> if unknown.
/// </param>
internal sealed record ColumnSchema(string InternalName, FieldType Type, bool AllowsMultipleValues = false, string? TypeAsString = null)
{
    /// <summary>Whether the column must hold a value. SharePoint's REST API does not enforce it (verified on a tenant): the library does.</summary>
    public bool Required { get; init; }

    /// <summary>
    /// A Choice or MultiChoice column's choices; <c>null</c> for another column, or if unknown. SharePoint's REST API stores a
    /// value that is not among them (verified on a tenant): the library refuses it, unless <see cref="FillInChoice"/>.
    /// </summary>
    public IReadOnlyList<string>? Choices { get; init; }

    /// <summary>Whether a Choice or MultiChoice column takes values that are not among its <see cref="Choices"/>.</summary>
    public bool FillInChoice { get; init; }

    /// <summary>Whether SharePoint marks the column read-only, like <c>Created</c> or <c>Modified</c>: SharePoint sets it.</summary>
    public bool ReadOnlyField { get; init; }

    /// <summary>Whether the column is hidden from the List's forms, like <c>ContentType</c>.</summary>
    public bool Hidden { get; init; }

    /// <summary>
    /// The value SharePoint gives the column when an Add does not send it (verified on a tenant); <c>null</c> for none.
    /// </summary>
    public string? DefaultValue { get; init; }

    /// <summary>
    /// Whether an Add or Update can write the column: not one SharePoint marks read-only, nor one whose value SharePoint
    /// computes (a Calculated or Computed column, the item id's Counter). SharePoint marks an item's content type read-only
    /// too, but takes one (verified on a tenant).
    /// </summary>
    public bool IsWritable =>
        IsContentType || (!ReadOnlyField && Type is not (FieldType.Calculated or FieldType.Computed or FieldType.Counter));

    /// <summary>Whether the column is <c>ContentTypeId</c>, which holds the id of the item's content type.</summary>
    public bool IsContentType => Type is FieldType.ContentTypeId;

    /// <summary>What a Calculated column gives, such as <see cref="FieldType.Text"/>; <c>null</c> for another column, or if unknown.</summary>
    public FieldType? ResultType { get; init; }

    /// <summary>
    /// Whether a DateTime column holds days: SharePoint's forms take and show no time, though the column stores an instant.
    /// </summary>
    public bool IsDateOnly { get; init; }

    /// <summary>
    /// Whether a lookup column only shows more of the item that another lookup column of the List leads to. It holds no id of its own:
    /// SharePoint refuses a condition that compares it by one, and gives nothing for it in a view that reads it by one (verified on a tenant).
    /// </summary>
    public bool IsDependentLookup { get; init; }

    /// <summary>
    /// Whether SharePoint has an index of the column, by which it finds and orders items past its list view threshold. It always has one of the id,
    /// whatever this says of it.
    /// </summary>
    public bool Indexed { get; init; }

    /// <summary>Whether the column is a managed metadata (Taxonomy) column, holding one term or several.</summary>
    public bool IsTaxonomy => TypeAsString is "TaxonomyFieldType" or MultiTaxonomyType;

    /// <summary>Whether SharePoint has to look up what the column shows: it is a lookup, person or managed metadata column.</summary>
    public bool IsLookedUp => Type is FieldType.Lookup or FieldType.User || IsTaxonomy;

    /// <summary>The <see cref="TypeAsString"/> of a managed metadata column holding several terms.</summary>
    public const string MultiTaxonomyType = "TaxonomyFieldTypeMulti";

    /// <summary>The column's type as a developer knows it: its type by name where its kind is <see cref="FieldType.Invalid"/>.</summary>
    public string TypeName => Type is FieldType.Invalid && TypeAsString is { } name ? name : Type.ToString();
}

internal sealed record ListSchema(IReadOnlyList<ColumnSchema> Columns)
{
    public ColumnSchema? FindColumn(string internalName) =>
        Columns.FirstOrDefault(c => string.Equals(c.InternalName, internalName, StringComparison.Ordinal));

    /// <summary>How many items the List had when its schema was read, folders included.</summary>
    public int ItemCount { get; init; }

    /// <summary>The List's content types.</summary>
    public IReadOnlyList<ContentTypeSchema> ContentTypes { get; init; } = [];

    /// <summary>
    /// Since when the List is known to have these columns and content types: right before they were first read so. What a connection loaded of the List before that may have others
    /// (<see cref="CamlQueryRequest.ColumnsSince"/>).
    /// </summary>
    public DateTimeOffset KnownSince { get; init; }

    /// <summary>Whether another schema has the same columns and content types, however many items the List had at the time.</summary>
    public bool HasSameColumnsAs(ListSchema other) =>
        Columns.Count == other.Columns.Count && Columns.Zip(other.Columns).All(pair => IsSame(pair.First, pair.Second)) && ContentTypes.SequenceEqual(other.ContentTypes);

    private static bool IsSame(ColumnSchema one, ColumnSchema other) =>
        one with { Choices = null } == other with { Choices = null } && (one.Choices ?? []).SequenceEqual(other.Choices ?? []);

    /// <summary>
    /// Whether an item of the List can be given the content type with this id: one of the List's own, or the one of the Site
    /// that one of the List's was made from, whose id the List's starts with. Any other id SharePoint takes for the List's
    /// default content type, without an error (verified on a tenant).
    /// </summary>
    public bool TakesContentType(string id) =>
        ContentTypes.Any(c => c.Id.Equals(id, StringComparison.OrdinalIgnoreCase) ||
                              (c.Id.Length == id.Length + ChildSuffixLength && c.Id.StartsWith(id + "00", StringComparison.OrdinalIgnoreCase)));

    /// <summary>What the id of a content type made from another has after the other's: <c>00</c> and a Guid.</summary>
    private const int ChildSuffixLength = 34;
}

/// <summary>A content type of a List: its id there, e.g. <c>0x0100…</c>, and its name.</summary>
internal sealed record ContentTypeSchema(string Id, string Name);

/// <summary>A request for a page of the items that a CAML view finds.</summary>
/// <param name="Site">The Site.</param>
/// <param name="ListId">The List.</param>
/// <param name="ViewXml">The view.</param>
/// <param name="PagingInfo">Where the page begins, as the one before it gave it; <c>null</c> for the first.</param>
/// <param name="AllowIncrementalResults">Whether SharePoint may answer in parts, as a List past the list view threshold takes.</param>
/// <param name="ColumnsSince">
/// The <see cref="ListSchema.KnownSince"/> of the schema that the query was planned by. PnP.Core reads the items by the columns of the List as the connection has loaded it, and one that was
/// open before then has the columns from before.
/// </param>
internal sealed record CamlQueryRequest(
    Uri Site,
    Guid ListId,
    string ViewXml,
    string? PagingInfo,
    bool AllowIncrementalResults,
    DateTimeOffset ColumnsSince);

/// <summary>One list item: its id, and its column values as PnP.Core-typed values keyed by internal name.</summary>
internal sealed record SharePointRow(int Id, IReadOnlyDictionary<string, object?> Values)
{
    /// <summary>Whether the item is a folder, as a document set is too. SharePoint's answer to a query says so of every item, whichever columns the view asks for.</summary>
    public bool IsFolder { get; init; }
}

internal sealed record CamlQueryPage(IReadOnlyList<SharePointRow> Rows, string? NextPagingInfo);

/// <summary>
/// One write request of a batch: what it does to a List's item, with all that takes and nothing besides. An
/// <see cref="Update"/> or <see cref="Delete"/> cannot be made without the Item Version it is checked by: to write
/// whatever the item holds by now is another request, <see cref="Overwrite"/>.
/// </summary>
internal abstract record WriteRequest
{
    // Private, so there are no others than those below.
    private WriteRequest(Guid listId) => ListId = listId;

    /// <summary>The List it writes to.</summary>
    public Guid ListId { get; }

    /// <summary>Creates an item: a <c>POST</c> to the List's <c>items</c>.</summary>
    /// <param name="ListId">The List it writes to.</param>
    /// <param name="Body">The column values as a JSON object, keyed by internal name, as the library serialized them.</param>
    public sealed record Add(Guid ListId, string Body) : WriteRequest(ListId);

    /// <summary>
    /// Changes an item's columns: a <c>PATCH</c> of <c>items(id)</c> carrying its Item Version as <c>If-Match</c>, which
    /// SharePoint refuses with <c>412</c>, a Version Conflict, if the item changed since.
    /// </summary>
    /// <param name="ListId">The List it writes to.</param>
    /// <param name="ItemId">The item it writes to.</param>
    /// <param name="Version">The Item Version the item was read with.</param>
    /// <param name="Body">The column values, as an <see cref="Add"/>'s.</param>
    public sealed record Update(Guid ListId, int ItemId, ItemVersion Version, string Body) : WriteRequest(ListId);

    /// <summary>
    /// Changes an item's columns whatever the item holds by now: a <c>PATCH</c> of <c>items(id)</c> with <c>If-Match: *</c>, so
    /// what others wrote to the same columns is lost.
    /// </summary>
    /// <param name="ListId">The List it writes to.</param>
    /// <param name="ItemId">The item it writes to.</param>
    /// <param name="Body">The column values, as an <see cref="Add"/>'s.</param>
    public sealed record Overwrite(Guid ListId, int ItemId, string Body) : WriteRequest(ListId);

    /// <summary>
    /// Moves an item to the Site's recycle bin: a <c>POST</c> to <c>items(id)/recycle</c>, without a body or a version
    /// check, which SharePoint cannot do for a recycle (it ignores <c>If-Match</c>, verified against a live tenant).
    /// </summary>
    /// <param name="ListId">The List it writes to.</param>
    /// <param name="ItemId">The item it recycles.</param>
    public sealed record Recycle(Guid ListId, int ItemId) : WriteRequest(ListId);

    /// <summary>
    /// Deletes an item for good: a <c>DELETE</c> of <c>items(id)</c> carrying its Item Version as <c>If-Match</c>, which
    /// SharePoint refuses with <c>412</c>, a Version Conflict, if the item changed since.
    /// </summary>
    /// <param name="ListId">The List it writes to.</param>
    /// <param name="ItemId">The item it deletes.</param>
    /// <param name="Version">The Item Version the item was read with.</param>
    public sealed record Delete(Guid ListId, int ItemId, ItemVersion Version) : WriteRequest(ListId);
}

/// <summary>SharePoint's answer to one write request.</summary>
internal abstract record WriteResponse
{
    private WriteResponse()
    {
    }

    /// <summary>SharePoint carried it out.</summary>
    /// <param name="ItemId">The id of the item written.</param>
    /// <param name="Version">
    /// The item's Item Version now; <c>null</c> after a recycle or delete, which leaves no item, after an overwrite, whose
    /// answer does not tell, and after an <see cref="WriteRequest.Add"/> that was answered without a version that can be read.
    /// </param>
    public sealed record Succeeded(int ItemId, ItemVersion? Version) : WriteResponse;

    /// <summary>SharePoint did not carry it out, or took too long for one that does no harm if it is sent again.</summary>
    /// <param name="Error">SharePoint's error.</param>
    public sealed record Failed(SharePointError Error) : WriteResponse;

    /// <summary>SharePoint refused the whole batch each time that it was sent, since it throttles the application, and so carried out none of it.</summary>
    /// <param name="Error">SharePoint's error, with the status of the last refusal.</param>
    /// <param name="Reason">Why the batch was given up.</param>
    public sealed record Throttled(SharePointError Error, Exception Reason) : WriteResponse;

    /// <summary>
    /// SharePoint answered an <see cref="WriteRequest.Add"/> or a <see cref="WriteRequest.Recycle"/> with a <c>408</c> or a <c>504</c>. Both say that something took too long, not that
    /// nothing was done, so whether SharePoint carried it out is unknown. Any other write is <see cref="Failed"/> then, since it does no harm to send it again.
    /// </summary>
    /// <param name="Error">SharePoint's error.</param>
    public sealed record TimedOut(SharePointError Error) : WriteResponse;

    /// <summary>
    /// SharePoint answered an <see cref="WriteRequest.Add"/> with the status of a success, but without the id of an item. Whether it made one is unknown: an error can come under such a status too.
    /// </summary>
    /// <param name="Answer">The answer.</param>
    public sealed record Unidentified(SharePointAnswer Answer) : WriteResponse;

    /// <summary>The gateway has said nothing of it, which is a fault of the gateway's, so whether SharePoint carried it out is unknown.</summary>
    public sealed record Unanswered : WriteResponse;

    /// <summary>
    /// The response broke off before the answer to it. Or SharePoint said to try it again, and no response tells what came of the batch it was then sent in. So whether SharePoint carried it
    /// out is unknown.
    /// </summary>
    /// <param name="Reason">Why no answer tells.</param>
    public sealed record Lost(Exception Reason) : WriteResponse;
}
