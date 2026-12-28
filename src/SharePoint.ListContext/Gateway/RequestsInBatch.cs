using System.Text.RegularExpressions;

namespace SharePoint.Lists.Gateway;

/// <summary>Finds the requests in the body of a batch, as PnP.Core is about to send it.</summary>
internal static partial class RequestsInBatch
{
    /// <summary>
    /// The requests, each as the first line of it, with the groups <c>method</c> and <c>url</c>, and the <c>headers</c> after that, up to the empty line before its body.
    /// </summary>
    public static MatchCollection In(string batch) => RequestHead().Matches(batch);

    /// <summary>
    /// Whether a batch holds nothing but requests of the library's own, in their order. PnP.Core makes several batches of one that is too big, so some may be missing. One in which no
    /// request is found counts as the library's: no version of PnP.Core that has been tried writes such a one, and it is safer guarded than not.
    /// </summary>
    /// <param name="batch">The body of the batch.</param>
    /// <param name="own">The requests that the library has added to its batch.</param>
    public static bool AreAllAmong(string batch, IReadOnlyList<RestRequest> own)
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
