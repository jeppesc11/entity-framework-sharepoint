using System.Text.Json;

namespace SharePoint.Lists.Gateway;

/// <summary>
/// A CAML query being sent: set around PnP.Core's execution of the query, and seen by the <see cref="QueryAnswerHandler"/> through the async flow.
/// </summary>
internal sealed class QueryAnswerScope : FlowMark<QueryAnswerScope>, IDisposable
{
    private QueryAnswerScope(bool hasTermCollections, IReadOnlySet<string> textColumns) =>
        (HasTermCollections, TextColumns) = (hasTermCollections, textColumns);

    /// <summary>Whether the List has a multi-value managed metadata column (<see cref="TermCollections"/>).</summary>
    public bool HasTermCollections { get; }

    /// <summary>The columns of the List that hold one text, by internal name (<see cref="TypedTexts"/>).</summary>
    public IReadOnlySet<string> TextColumns { get; }

    /// <summary>
    /// Whether the answer has the query's result; <c>null</c> until one with the status of a success has come. PnP.Core (1.18 and 1.19) passes over one that is empty, and has no items then, as
    /// of a List without any.
    /// </summary>
    public bool? HasResult { get; set; }

    /// <summary>Marks the rest of the calling async flow as running a query of a List with these columns.</summary>
    public static QueryAnswerScope Begin(bool hasTermCollections, IReadOnlySet<string> textColumns)
    {
        var query = new QueryAnswerScope(hasTermCollections, textColumns);
        query.Mark();
        return query;
    }

    public void Dispose() => End();
}

/// <summary>
/// A List being asked for by its id: set around PnP.Core's request for it, and seen by the <see cref="QueryAnswerHandler"/> through the async flow. PnP.Core has no List both when SharePoint
/// has none and when the answer is empty.
/// </summary>
internal sealed class ListAnswerScope : FlowMark<ListAnswerScope>, IDisposable
{
    private ListAnswerScope()
    {
    }

    /// <summary>
    /// Whether the answer has a collection of Lists; <c>null</c> until one with the status of a success has come. One of SharePoint's has that, with none in it if there is no such List.
    /// </summary>
    public bool? HasResult { get; set; }

    /// <summary>Marks the rest of the calling async flow as asking for a List by its id.</summary>
    public static ListAnswerScope Begin()
    {
        var request = new ListAnswerScope();
        request.Mark();
        return request;
    }

    public void Dispose() => End();
}

/// <summary>
/// Changes what PnP.Core would read wrong in the answer to a query, before PnP.Core gets it: <see cref="TermCollections"/> and <see cref="TypedTexts"/>. The rest of the
/// response is passed on byte for byte. It also notes whether the answer has the query's result (<see cref="QueryAnswerScope.HasResult"/>),
/// and whether that to a request for a List says anything of one (<see cref="ListAnswerScope.HasResult"/>). What the application sends in the same flow is none of the library's requests
/// (<see cref="SentRequest"/>), and is left alone.
/// </summary>
internal sealed class QueryAnswerHandler : DelegatingHandler
{
    protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
    {
        var response = await base.SendAsync(request, cancellationToken).ConfigureAwait(false);
        var (query, list) = (QueryAnswerScope.Current, ListAnswerScope.Current);
        if (SentRequest.Current is null || (query is null && list is null) || !response.IsSuccessStatusCode)
        {
            return response;
        }

        // Reading the content buffers it, so PnP.Core can still read it when nothing is replaced.
        var body = await response.Content.ReadAsByteArrayAsync(cancellationToken).ConfigureAwait(false);
        if (list is not null)
        {
            list.HasResult = HasArray(body, "value"u8, depth: 1);
        }

        if (query is null)
        {
            return response;
        }

        // It has a collection of items, also when there are none: […,{"_ObjectType_":"SP.ListItemCollection",…,"_Child_Items_":[…]}].
        query.HasResult = HasArray(body, "_Child_Items_"u8, depth: 2);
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
