using System.Linq.Expressions;
using System.Net;
using PnP.Core;
using PnP.Core.Model.SharePoint;
using PnP.Core.Services;

namespace SharePoint.Lists.Gateway;

/// <summary>
/// The PnP.Core implementation of <see cref="ISharePointGateway.ResolveListsAsync"/>: every List of a Site resolved to
/// its id in one PnP.Core batch, by server-relative URL (ADR 0003) or by title, and loaded with the properties the
/// caller asks for in the same batch. If some are named by URL and some by title, each kind has a batch.
/// </summary>
/// <remarks>The production gateway calls this with the <see cref="PnPContext"/> of the Site.</remarks>
internal static class PnPCoreListResolution
{
    /// <summary>Resolves the Lists, leaving out any that the Site does not have, or that whoever is signed in may not see.</summary>
    /// <param name="site">The Site's context; the returned lists belong to it.</param>
    /// <param name="lists">The Lists to resolve.</param>
    /// <param name="properties">What to load each List with; it must include its <c>Id</c>.</param>
    /// <param name="cancellationToken">Checked before each batch is sent.</param>
    /// <returns>Each List found, with the PnP.Core list loaded through <paramref name="site"/>.</returns>
    public static async Task<IReadOnlyList<(ResolvedList Resolved, IList List)>> ResolveListsAsync(
        PnPContext site,
        IReadOnlyList<ListIdentity> lists,
        Expression<Func<IList, object>>[] properties,
        CancellationToken cancellationToken)
    {
        // A URL and a title may be one List. PnP.Core (1.18) keeps one object for each List that a batch finds, and every use of the other throws that it "was deleted", so all of the batch is lost.
        // From two batches it keeps both.
        var resolved = new List<(ResolvedList, IList)>(lists.Count);
        foreach (var kind in lists.GroupBy(l => l.Kind))
        {
            cancellationToken.ThrowIfCancellationRequested();
            resolved.AddRange(await ResolveInOneBatchAsync(site, kind.ToList(), properties).ConfigureAwait(false));
        }

        return resolved;
    }

    private static async Task<IReadOnlyList<(ResolvedList Resolved, IList List)>> ResolveInOneBatchAsync(
        PnPContext site, IReadOnlyList<ListIdentity> lists, Expression<Func<IList, object>>[] properties)
    {
        var batch = site.NewBatch();
        var requested = new List<(ListIdentity Identity, IList List)>(lists.Count);
        foreach (var identity in lists)
        {
            var list = identity.Kind switch
            {
                ListIdentityKind.Url => await site.Web.Lists.GetByServerRelativeUrlBatchAsync(
                    batch, ServerRelativeUrl(site.Uri, identity.Name), properties).ConfigureAwait(false),
                ListIdentityKind.Title => await site.Web.Lists.GetByTitleBatchAsync(
                    batch, Encoded(identity.Name), properties).ConfigureAwait(false),
                _ => throw new ArgumentOutOfRangeException(nameof(lists), identity.Kind, "Unknown kind of List identity."),
            };
            requested.Add((identity, list));
        }

        // A List that is missing from the Site, or refused, fails only its own request and is left out of the result; the other Lists
        // still resolve. Any other failure fails the whole resolution, so it is never mistaken for a missing List.
        try
        {
            var results = await site.ExecuteAsync(batch, throwOnError: false).ConfigureAwait(false);
            if (results.FirstOrDefault(r => r.Error is not null && !IsOfOneList(r.StatusCode)) is { } failure)
            {
                throw new InvalidOperationException(
                    $"Resolving the Lists of Site {site.Uri} failed with HTTP {(int)failure.StatusCode}: {failure.Error!.Message}");
            }
        }
        catch (SharePointRestServiceException error) when (lists.Count == 1 && error.Error is SharePointRestError refused && IsOfOneList((HttpStatusCode)refused.HttpResponseCode))
        {
            // PnP.Core sends the request of a batch with only one by itself, and then throws what SharePoint says, whatever it was told.
            return [];
        }

        return requested
            .Where(r => r.List.Requested && r.List.IsPropertyAvailable(l => l.Id))
            .Select(r => (new ResolvedList(r.List.Id, r.Identity), r.List))
            .ToList();
    }

    /// <summary>
    /// Whether the status of a request for a List is about that List alone: the Site has none, or whoever is signed in may not see it. Which of the two SharePoint says of a List that a user
    /// may not see is unverified.
    /// </summary>
    private static bool IsOfOneList(HttpStatusCode status) => status is HttpStatusCode.NotFound or HttpStatusCode.Forbidden;

    /// <summary>
    /// A name for between the quotes of a REST request, where a quote of its own is doubled and every other character that means something in a URL is percent-encoded. PnP.Core (1.18) sends what it
    /// is given as it is, alone and in a batch.
    /// </summary>
    private static string Encoded(string name) => Uri.EscapeDataString(name.Replace("'", "''", StringComparison.Ordinal));

    /// <summary>The server-relative URL of a List, encoded for the request, from the Site's URL and the List's web-relative URL with nothing encoded.</summary>
    private static string ServerRelativeUrl(Uri site, string webRelativeUrl) =>
        string.Join('/', $"{Uri.UnescapeDataString(site.AbsolutePath).TrimEnd('/')}/{webRelativeUrl.Trim('/')}".Split('/').Select(Encoded));
}
