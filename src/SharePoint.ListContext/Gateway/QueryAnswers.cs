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
/// Changes what PnP.Core would read wrong in the answer to a query, before PnP.Core gets it: <see cref="TermCollections"/> and <see cref="TypedTexts"/>. The rest of the
/// response is passed on byte for byte.
/// </summary>
internal sealed class QueryAnswerHandler : DelegatingHandler
{
    protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
    {
        var response = await base.SendAsync(request, cancellationToken).ConfigureAwait(false);
        if (QueryAnswerScope.Current is not { } query || !response.IsSuccessStatusCode)
        {
            return response;
        }

        // Reading the content buffers it, so PnP.Core can still read it when nothing is replaced.
        var body = await response.Content.ReadAsByteArrayAsync(cancellationToken).ConfigureAwait(false);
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
}
