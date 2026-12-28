using System.Text.RegularExpressions;

namespace SharePoint.Lists.Gateway;

/// <summary>Finds the requests in the body of a batch, as PnP.Core is about to send it.</summary>
internal static partial class RequestsInBatch
{
    /// <summary>
    /// The requests, each as the first line of it, with the groups <c>method</c> and <c>url</c>, and the <c>headers</c> after that, up to the empty line before its body.
    /// </summary>
    public static MatchCollection In(string batch) => RequestHead().Matches(batch);

    /// <summary>The body of a request, which stays buffered, so it is sent as it was read.</summary>
    public static async Task<string> BodyOfAsync(HttpRequestMessage request, CancellationToken cancellationToken) =>
        request.Content is { } content ? await content.ReadAsStringAsync(cancellationToken).ConfigureAwait(false) : "";

    /// <summary>Whether a request is a batch of nothing but these.</summary>
    /// <param name="request">The request, as PnP.Core sends it.</param>
    /// <param name="own">The requests that the library has added to its batch.</param>
    /// <param name="cancellationToken">Cancels the reading of the body.</param>
    public static async Task<bool> IsOfAsync(HttpRequestMessage request, IReadOnlyList<RestRequest> own, CancellationToken cancellationToken) =>
        request.Method == HttpMethod.Post &&
        request.RequestUri?.AbsolutePath.EndsWith("/$batch", StringComparison.OrdinalIgnoreCase) == true &&
        AreAllAmong(await BodyOfAsync(request, cancellationToken).ConfigureAwait(false), own);

    /// <summary>
    /// Whether a batch holds nothing but requests of the library's own, in their order. PnP.Core makes several batches of one that is too big, so some may be missing. One in which no
    /// request is found counts as the library's: no version of PnP.Core that has been tried writes such a one, and it is safer guarded than not.
    /// </summary>
    /// <param name="batch">The body of the batch.</param>
    /// <param name="own">The requests that the library has added to its batch.</param>
    private static bool AreAllAmong(string batch, IReadOnlyList<RestRequest> own)
    {
        var next = 0;
        for (var request = RequestHead().Match(batch); request.Success; request = request.NextMatch())
        {
            var end = request.NextMatch() is { Success: true } following ? following.Index : batch.Length;
            var body = batch.AsSpan(request.Index + request.Length, end - request.Index - request.Length);
            while (next < own.Count && !IsThe(own[next], request, body))
            {
                next++;
            }

            if (next++ >= own.Count)
            {
                return false;
            }
        }

        return true;
    }

    private static bool IsThe(RestRequest own, Match request, ReadOnlySpan<char> body) =>
        request.Groups["method"].ValueSpan.Equals(own.Method.Method, StringComparison.OrdinalIgnoreCase) &&
        request.Groups["url"].ValueSpan.Contains($"/{own.Url}", StringComparison.OrdinalIgnoreCase) &&
        body.Contains(own.Json, StringComparison.Ordinal);

    /// <summary>No body has a line like the first, since a line break in a value is escaped in JSON.</summary>
    [GeneratedRegex(@"^(?<method>[A-Za-z]+) (?<url>\S+) HTTP/[0-9.]+\r?\n(?<headers>(?:[^\r\n]+\r?\n)*)", RegexOptions.Multiline | RegexOptions.CultureInvariant)]
    private static partial Regex RequestHead();
}
