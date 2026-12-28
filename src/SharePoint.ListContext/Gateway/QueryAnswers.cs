using System.Text.Json;

namespace SharePoint.Lists.Gateway;

/// <summary>
/// A CAML query being sent: set around PnP.Core's execution of the query, and seen by the <see cref="QueryAnswerHandler"/> through the async flow,
/// so no other response is touched.
/// </summary>
internal sealed class QueryAnswerScope : IDisposable
{
    private static readonly AsyncLocal<QueryAnswerScope?> Active = new();

    private QueryAnswerScope(bool hasTermCollections, IReadOnlySet<string> textColumns) =>
        (HasTermCollections, TextColumns) = (hasTermCollections, textColumns);

    /// <summary>The query that this async flow is running, if any.</summary>
    public static QueryAnswerScope? Current => Active.Value;

    /// <summary>Whether the List has a multi-value managed metadata column (<see cref="TermCollections"/>).</summary>
    public bool HasTermCollections { get; }

    /// <summary>The columns of the List that hold one text, by internal name (<see cref="TypedTexts"/>).</summary>
    public IReadOnlySet<string> TextColumns { get; }

    /// <summary>
    /// Whether an answer with the status of a success came without the query's result. PnP.Core (1.18 and 1.19) passes over one that is empty, and has no items then, as of a List without any.
    /// </summary>
    public bool LacksResult { get; set; }

    /// <summary>Marks the rest of the calling async flow as running a query of a List with these columns.</summary>
    public static QueryAnswerScope Begin(bool hasTermCollections, IReadOnlySet<string> textColumns) =>
        Active.Value = new QueryAnswerScope(hasTermCollections, textColumns);

    public void Dispose()
    {
        if (Active.Value == this)
        {
            Active.Value = null;
        }
    }
}

/// <summary>
/// A List being asked for by its id: set around PnP.Core's request for it, and seen by the <see cref="QueryAnswerHandler"/> through the async flow. PnP.Core has no List both when SharePoint
/// has none and when the answer is empty.
/// </summary>
internal sealed class ListAnswerScope : IDisposable
{
    private static readonly AsyncLocal<ListAnswerScope?> Active = new();

    private ListAnswerScope()
    {
    }

    /// <summary>The request that this async flow is sending, if any.</summary>
    public static ListAnswerScope? Current => Active.Value;

    /// <summary>Whether an answer with the status of a success came without a collection of Lists. One of SharePoint's has that, with none in it if there is no such List.</summary>
    public bool LacksResult { get; set; }

    /// <summary>Marks the rest of the calling async flow as asking for a List by its id.</summary>
    public static ListAnswerScope Begin() => Active.Value = new ListAnswerScope();

    public void Dispose()
    {
        if (Active.Value == this)
        {
            Active.Value = null;
        }
    }
}

/// <summary>
/// Changes what PnP.Core would read wrong in the answer to a query, before PnP.Core gets it: <see cref="TermCollections"/> and <see cref="TypedTexts"/>. The rest of the
/// response is passed on byte for byte. It also notes when the answer does not have the query's result (<see cref="QueryAnswerScope.LacksResult"/>),
/// and when that to a request for a List says nothing of any (<see cref="ListAnswerScope.LacksResult"/>).
/// </summary>
internal sealed class QueryAnswerHandler : DelegatingHandler
{
    protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
    {
        var response = await base.SendAsync(request, cancellationToken).ConfigureAwait(false);
        var (query, list) = (QueryAnswerScope.Current, ListAnswerScope.Current);
        if ((query is null && list is null) || !response.IsSuccessStatusCode)
        {
            return response;
        }

        // Reading the content buffers it, so PnP.Core can still read it when nothing is replaced.
        var body = await response.Content.ReadAsByteArrayAsync(cancellationToken).ConfigureAwait(false);
        if (list is not null)
        {
            list.LacksResult = !HasArray(body, "value"u8, depth: 1);
        }

        if (query is null)
        {
            return response;
        }

        // It has a collection of items, also when there are none: […,{"_ObjectType_":"SP.ListItemCollection",…,"_Child_Items_":[…]}].
        query.LacksResult = !HasArray(body, "_Child_Items_"u8, depth: 2);
        var withTerms = query.HasTermCollections ? TermCollections.AsArrays(body) : null;
        if ((TypedTexts.AsLists((withTerms ?? body).Span, query.TextColumns) ?? withTerms) is { } replaced)
        {
            var original = response.Content;
            var content = new ReadOnlyMemoryContent(replaced);
            foreach (var (name, values) in original.Headers.Where(h => !h.Key.Equals("Content-Length", StringComparison.OrdinalIgnoreCase)))
            {
                content.Headers.TryAddWithoutValidation(name, values);
            }

            response.Content = content;
            original.Dispose();
        }

        return response;
    }

    /// <summary>Whether an answer is JSON with an array of this name, that many levels down. It is read no further than to where the array begins.</summary>
    private static bool HasArray(ReadOnlySpan<byte> json, ReadOnlySpan<byte> name, int depth)
    {
        var reader = new Utf8JsonReader(json);
        try
        {
            while (reader.Read())
            {
                if (reader.TokenType == JsonTokenType.PropertyName && reader.CurrentDepth == depth && reader.ValueTextEquals(name) &&
                    reader.Read() && reader.TokenType == JsonTokenType.StartArray)
                {
                    return true;
                }
            }
        }
        catch (JsonException)
        {
            return false;
        }

        return false;
    }
}
