using System.Buffers;
using System.Text.Json;

namespace SharePoint.Lists.Gateway;

/// <summary>
/// A CAML query of a List with a multi-value managed metadata column being sent: set around PnP.Core's execution of the
/// query, and seen by the <see cref="TermCollectionHandler"/> through the async flow, so no other response is touched.
/// </summary>
internal sealed class TermCollectionScope : IDisposable
{
    private static readonly AsyncLocal<TermCollectionScope?> Active = new();

    private TermCollectionScope()
    {
    }

    /// <summary>Whether this async flow is running such a query.</summary>
    public static bool IsActive => Active.Value is not null;

    /// <summary>Marks the rest of the calling async flow as running such a query.</summary>
    public static TermCollectionScope Begin() => Active.Value = new TermCollectionScope();

    public void Dispose()
    {
        if (Active.Value == this)
        {
            Active.Value = null;
        }
    }
}

/// <summary>
/// Lets PnP.Core read a multi-value managed metadata column. SharePoint answers a CAML query with the column's
/// terms as an object, <c>{"_ObjectType_":"SP.Taxonomy.TaxonomyFieldValueCollection","_Child_Items_":[…]}</c>, which PnP.Core
/// (1.18.0 and 1.19.0) takes for a single term, losing them all. It does read an array of terms, as SharePoint sends the
/// values of other multi-value columns, into an <c>IFieldValueCollection</c>, so inside a <see cref="TermCollectionScope"/>
/// each such object is replaced by its array. The rest of the response is passed on byte for byte.
/// </summary>
internal sealed class TermCollectionHandler : DelegatingHandler
{
    protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
    {
        var response = await base.SendAsync(request, cancellationToken).ConfigureAwait(false);
        if (!TermCollectionScope.IsActive || !response.IsSuccessStatusCode)
        {
            return response;
        }

        // Reading the content buffers it, so PnP.Core can still read it when nothing is replaced.
        var body = await response.Content.ReadAsByteArrayAsync(cancellationToken).ConfigureAwait(false);
        if (TermCollections.AsArrays(body) is { } replaced)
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

/// <summary>Rewrites the managed metadata collections of a CSOM response; see <see cref="TermCollectionHandler"/>.</summary>
internal static class TermCollections
{
    private static ReadOnlySpan<byte> CollectionType => "SP.Taxonomy.TaxonomyFieldValueCollection"u8;

    /// <summary>
    /// The response with every collection of terms replaced by the array it holds, or <c>null</c> if it holds none or is no
    /// JSON. Only an object of that type is replaced, never text that looks like one.
    /// </summary>
    public static ReadOnlyMemory<byte>? AsArrays(ReadOnlySpan<byte> json)
    {
        // Most responses without terms are told apart by a search, without parsing them.
        if (json.IndexOf(CollectionType) < 0)
        {
            return null;
        }

        var output = new ArrayBufferWriter<byte>(json.Length);
        var copied = 0;
        try
        {
            var reader = new Utf8JsonReader(json);
            while (reader.Read())
            {
                if (reader.TokenType != JsonTokenType.StartObject)
                {
                    continue;
                }

                var start = (int)reader.TokenStartIndex;
                var ahead = reader;
                if (TermsOf(ref ahead) is { } terms)
                {
                    output.Write(json[copied..start]);
                    output.Write(json[terms]);
                    copied = (int)ahead.BytesConsumed;
                    reader = ahead;
                }
            }
        }
        catch (JsonException)
        {
            return null;
        }

        if (copied == 0)
        {
            return null;
        }

        output.Write(json[copied..]);
        return output.WrittenMemory;
    }

    /// <summary>
    /// Where the array of terms is, if the object the reader stands at is a collection of them, with the reader moved to the
    /// object's end; otherwise <c>null</c>. CSOM names an object's type first, so any other object is told apart at once.
    /// </summary>
    private static Range? TermsOf(ref Utf8JsonReader reader)
    {
        if (!reader.Read() || reader.TokenType != JsonTokenType.PropertyName || !reader.ValueTextEquals("_ObjectType_"u8) ||
            !reader.Read() || reader.TokenType != JsonTokenType.String || !reader.ValueTextEquals(CollectionType))
        {
            return null;
        }

        Range? terms = null;
        while (reader.Read() && reader.TokenType == JsonTokenType.PropertyName)
        {
            var isTerms = reader.ValueTextEquals("_Child_Items_"u8);
            reader.Read();
            var start = (int)reader.TokenStartIndex;
            var isArray = reader.TokenType == JsonTokenType.StartArray;
            reader.Skip();
            if (isTerms && isArray)
            {
                terms = start..(int)reader.BytesConsumed;
            }
        }

        return terms;
    }
}
