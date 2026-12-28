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
    /// <exception cref="InvalidOperationException">SharePoint refused for another reason, or an answer is missing.</exception>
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

            ids.AddRange((await AnswersAsync(() => own.AskAsync(site, batch.SendAsync, cancellationToken), site.Uri).ConfigureAwait(false)).Select(answer => IdOf(answer, site.Uri)));
        }

        return ids;
    }

    private static async Task<IReadOnlyList<RestAnswer>> AnswersAsync(Func<Task<IReadOnlyList<RestAnswer>>> send, Uri site)
    {
        try
        {
            return await send().ConfigureAwait(false);
        }
        catch (Exception error) when (error is JsonException or KeyNotFoundException)
        {
            // Such as a proxy's page. PnP.Core throws the other one for a response that comes to its end without any answer.
            throw Unanswered(site, error);
        }
    }

    private static int? IdOf(RestAnswer answer, Uri site)
    {
        if (answer.Refusal is not { } refusal)
        {
            // If an answer is left out, PnP.Core gives a user that about the next, and the last has none. Then all of them count for nothing.
            return IdIn(answer) ?? throw Unanswered(site);
        }

        if (refusal is { StatusCode: HttpStatusCode.BadRequest, Error: SharePointRestError { ServerErrorCode: NoSuchUserErrorCode } })
        {
            return null;
        }

        throw new InvalidOperationException(
            $"SharePoint refused to look up users on Site {site}, with status {SharePointAnswer.Of(refusal)}.");
    }

    /// <summary>The id in an answer about a user; <c>null</c> if it does not have one.</summary>
    private static int? IdIn(RestAnswer answer)
    {
        try
        {
            using var user = JsonDocument.Parse(answer.Json ?? "");
            return user.RootElement is { ValueKind: JsonValueKind.Object } root && root.TryGetProperty("Id", out var id) && id.ValueKind == JsonValueKind.Number && id.TryGetInt32(out var found)
                ? found
                : null;
        }
        catch (JsonException)
        {
            return null;
        }
    }

    private static InvalidOperationException Unanswered(Uri site, Exception? readingError = null) =>
        new($"Looking up users on Site {site} failed: SharePoint's answer is missing: {SharePointAnswerMissingException.Cause} Try again.", readingError);
}
