using System.Net;
using System.Text.Json;
using PnP.Core;
using PnP.Core.Services;

namespace SharePoint.Lists.Gateway;

/// <summary>The PnP.Core implementation of <see cref="ISharePointGateway.EnsureUsersAsync"/>.</summary>
/// <remarks>Asking twice does nothing more than asking once, so PnP.Core may resend these requests as it does reads.</remarks>
internal static class PnPCoreUsers
{
    /// <summary>The most users asked for in one batch: as many requests as SharePoint takes.</summary>
    private const int PerBatch = 100;

    /// <summary>
    /// SharePoint's error code for a user it does not find, which comes with a <c>400</c> (0x80131600, verified on a tenant); the
    /// message is in the Site's language.
    /// </summary>
    private const long NoSuchUserErrorCode = -2146232832;

    /// <param name="site">The Site's context.</param>
    /// <param name="names">The users, by e-mail address or login name.</param>
    /// <param name="cancellationToken">Checked before each batch is sent.</param>
    /// <returns>Each user's id on the Site, in the order of the names; <c>null</c> for one SharePoint does not find.</returns>
    /// <exception cref="InvalidOperationException">SharePoint refused for another reason.</exception>
    public static async Task<IReadOnlyList<int?>> EnsureAsync(PnPContext site, IReadOnlyList<string> names, CancellationToken cancellationToken)
    {
        var ids = new List<int?>(names.Count);
        foreach (var chunk in names.Chunk(PerBatch))
        {
            cancellationToken.ThrowIfCancellationRequested();
            var batch = new PnPCoreRestBatch(site);
            using var own = OwnRequestScope.Begin(OwnRequests.ToSend(batch.Requests), cancellationToken);
            foreach (var name in chunk)
            {
                await batch.AddAsync(HttpMethod.Post, "_api/web/ensureuser", JsonSerializer.Serialize(new { logonName = name })).ConfigureAwait(false);
            }

            var answers = await batch.SendAsync().ConfigureAwait(false);
            ids.AddRange(answers.Select(answer => IdOf(answer, site.Uri)));
        }

        return ids;
    }

    private static int? IdOf(RestAnswer answer, Uri site)
    {
        if (answer.Refusal is not { } refusal)
        {
            using var user = answer.Read();
            return user.RootElement.GetProperty("Id").GetInt32();
        }

        if (refusal is { StatusCode: HttpStatusCode.BadRequest, Error: SharePointRestError { ServerErrorCode: NoSuchUserErrorCode } })
        {
            return null;
        }

        throw new InvalidOperationException(
            $"SharePoint refused to look up users on Site {site}, with status {SharePointAnswer.Of(refusal)}.");
    }
}
