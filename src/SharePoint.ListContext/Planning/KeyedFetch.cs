using System.Xml.Linq;
using SharePoint.Lists.Gateway;
using SharePoint.Lists.Modeling;
using SharePoint.Lists.Querying;

namespace SharePoint.Lists.Planning;

/// <summary>
/// A fetch of the items of one List whose <see cref="Key"/> column holds one of a set of keys known only at run time:
/// one CAML query per chunk of at most <see cref="KeysPerRequest"/> keys, so SharePoint's <c>In</c> limit is never hit.
/// A follow-up fetch keys on <c>ID</c>; an In-Memory Join or a Reverse Walk may key on any column, of a List on any Site.
/// </summary>
/// <param name="Key">The column the keys are matched against, with the CAML type of its values.</param>
/// <param name="ViewFields">The fields fetched.</param>
internal sealed record KeyedFetch(FilterColumn Key, IReadOnlyList<ViewField> ViewFields)
{
    /// <summary>The most keys one request carries, unless its items are ordered: SharePoint's limit on values in one CAML <c>In</c>.</summary>
    public const int ChunkSize = CamlWhere.MaxInValues;

    /// <summary>The most keys that one request carries: more than <see cref="ChunkSize"/> for a query that is ordered (<see cref="OrderLimit"/>).</summary>
    public int KeysPerRequest { get; init; } = ChunkSize;

    /// <summary>
    /// The folders the fetch reads: every item and folder, unless the keys are values any item may hold, as an In-Memory
    /// Join's are. An id names one item, or folder, wherever it lies.
    /// </summary>
    public XAttribute Scope { get; init; } = CamlScope.ItemsAndFolders;

    /// <summary>
    /// Items the first chunk also matches, besides those holding one of its keys; <c>null</c> for none. Only the first
    /// chunk carries it. With no keys at all, the first chunk is sent with this alone.
    /// </summary>
    public Filter? FirstChunkAlso { get; init; }

    /// <summary>
    /// The Server Joins the fetch follows from its List, for an In-Memory Join into a Server Join segment; their
    /// projected fields must be among <see cref="ViewFields"/>. Ignored with <see cref="Around"/>, which renders them itself.
    /// </summary>
    public IReadOnlyList<ServerJoin> Joins { get; init; } = [];

    /// <summary>
    /// The CAML of the whole view around the condition on the keys, for a fetch whose view is more than its ViewFields and
    /// keys, such as the query on the Referencing List of a Reverse Walk with its filter, Server Joins, ordering and row
    /// limit; <c>null</c> for the plain view.
    /// </summary>
    public Func<XElement, string>? Around { get; init; }

    /// <summary>
    /// The same fetch from a List whose columns are known, as they are once there are keys to ask for. A text may be what a formula gives (<see cref="ValueKind.Calculated"/>), which is asked
    /// for otherwise.
    /// </summary>
    public KeyedFetch From(ListSchema schema)
    {
        var key = SchemaTypes.TextOf(Key, schema);
        return this with { Key = key, KeysPerRequest = Math.Min(KeysPerRequest, ValueChunks.PerRequest(key)) };
    }

    /// <summary>The CAML of the request for one chunk of keys; <paramref name="first"/> for the first chunk.</summary>
    public string Caml(IReadOnlyCollection<object> chunk, bool first = false)
    {
        var keys = chunk.Count == 0 ? null : CamlWhere.OneOf(Key, chunk);
        var also = first && FirstChunkAlso is not null ? CamlWhere.ConditionInOr(FirstChunkAlso) : null;
        var condition = keys is not null && also is not null
            ? new XElement("Or", keys, also)
            : keys ?? also ?? throw new InvalidOperationException("A chunk without keys matches nothing and is never sent.");
        return View(condition);
    }

    /// <summary>The CAML of the first chunk with a comment in place of its keys, as the Query Plan shows it.</summary>
    public string CamlTemplate
    {
        get
        {
            var values = new XComment($"at most {KeysPerRequest} {Key.ColumnName} values per chunk{(KeysPerRequest > ChunkSize ? $", in an In for each {ChunkSize}" : "")}");
            var keys = Key.ColumnName == EntityModel.ContentTypeColumnName
                ? new XElement("Eq", CamlWhere.FieldRef(Key), values) // One for each value, as CamlWhere.In sends them.
                : new XElement("In", CamlWhere.FieldRef(Key), new XElement("Values", values));
            return View(FirstChunkAlso is null ? keys : new XElement("Or", keys, CamlWhere.ConditionInOr(FirstChunkAlso)));
        }
    }

    private string View(XElement keys) => Around is not null ? Around(keys) : CamlView.Of(Scope, ViewFields, keys: keys, joins: Joins);
}
