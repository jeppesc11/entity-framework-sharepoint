using System.Diagnostics;
using System.Net;
using System.Text.Json;
using PnP.Core;
using PnP.Core.Services;

namespace SharePoint.Lists.Gateway;

/// <summary>
/// The PnP.Core implementation of <see cref="ISharePointGateway.SendWriteBatchAsync"/> (ADR 0005): each write as a REST request
/// of the library's own, all in one batch, and what came of each, also when the batch as a whole did not come back.
/// </summary>
internal static class PnPCoreWriteBatch
{
    /// <summary>
    /// Sends the writes, and once more those that SharePoint says to try again and that may be sent twice. Of changes made to one item at the very same moment
    /// it carries out one, and by the second time it knows that the others come too late.
    /// </summary>
    /// <param name="connected">Returns the Site's context; if it throws, the batch was not sent.</param>
    /// <param name="requests">The writes.</param>
    /// <param name="cancellationToken">Ends a batch that waits, since SharePoint throttles the application or no connection could be made. One that has left is waited for.</param>
    /// <returns>SharePoint's answer to each write, in the order of the writes.</returns>
    /// <exception cref="WriteBatchNotSentException">The batch never left.</exception>
    /// <exception cref="OperationCanceledException">The caller has cancelled, and SharePoint has done nothing of the batch.</exception>
    public static async Task<IReadOnlyList<WriteResponse>> SendAsync(Func<PnPContext> connected, IReadOnlyList<WriteRequest> requests, CancellationToken cancellationToken)
    {
        var responses = (await SendOnceAsync(connected, requests, cancellationToken).ConfigureAwait(false)).ToList();
        var again = Enumerable.Range(0, requests.Count)
            .Where(i => responses[i] is WriteResponse.Failed { Error.IsWorthAnotherTry: true } && MayBeSentTwice(requests[i]))
            .ToList();
        if (again.Count == 0)
        {
            return responses;
        }

        try
        {
            var answers = await SendOnceAsync(connected, again.Select(i => requests[i]).ToList(), cancellationToken).ConfigureAwait(false);
            again.Zip(answers).ToList().ForEach(second => responses[second.First] = second.Second);
        }
        catch (Exception unsent) when (unsent is WriteBatchNotSentException || cancellationToken.Caused(unsent))
        {
            // What SharePoint said the first time still stands.
        }
        catch (Exception lost)
        {
            // The others were answered. Whether these have been carried out by now, nobody knows.
            again.ForEach(i => responses[i] = new WriteResponse.Lost(lost));
        }

        return responses;
    }

    /// <summary>
    /// Whether a write can do no harm if it is sent again although it was carried out: one that names the version it changes is refused then, and an overwrite
    /// writes the same once more. An Add would make a second item, and a recycle would fail for an item that is gone.
    /// </summary>
    private static bool MayBeSentTwice(WriteRequest request) => request is WriteRequest.Update or WriteRequest.Overwrite or WriteRequest.Delete;

    private static async Task<IReadOnlyList<WriteResponse>> SendOnceAsync(Func<PnPContext> connected, IReadOnlyList<WriteRequest> requests, CancellationToken cancellationToken)
    {
        var batch = await BatchOfAsync(connected, requests).ConfigureAwait(false);
        using var own = OwnRequestScope.Begin(OwnRequests.ToSend(batch.Requests), cancellationToken);
        using var write = WriteScope.Begin(batch.Requests);
        IReadOnlyList<RestAnswer> answers;
        try
        {
            answers = await own.SaveAsync(batch.Site, batch.SendAsync, cancellationToken).ConfigureAwait(false);
        }
        catch (Exception) when (cancellationToken.IsCancellationRequested && !write.MayHaveBeenCarriedOut)
        {
            // It never left, or was refused each time that it did. A caller that has cancelled is told just that, whatever else has happened.
            throw new OperationCanceledException(cancellationToken);
        }
        catch (Exception error) when (write.Attempts == 0 || write.IsHeldBack)
        {
            // Nothing left, e.g. no access token, or all that did was refused, and then the batch was held back. (The WriteGuardHandler, which AddListContext puts in PnP.Core's
            // pipeline with the Throttle Gate, counts the attempts; the gateway is only created through AddListContext.)
            throw new WriteBatchNotSentException(error);
        }
        catch (Exception error) when (!write.MayHaveBeenCarriedOut && write.Refusal is { } refusal)
        {
            // Refused every time before SharePoint did anything, until PnP.Core gave up retrying.
            return Each(requests, new WriteResponse.Throttled(new SharePointError((int)refusal, null, "SharePoint throttles the application.") { RequestId = write.RequestId }, error));
        }
        catch (KeyNotFoundException) when (write is { IsComplete: true, Answers: [] })
        {
            // PnP.Core (1.18 and 1.19) takes the end of a response for the end of an answer too, and looks for the request that it is to.
            throw TooFewAnswers(write, requests.Count);
        }
        catch (SharePointRestServiceException error) when (error.Error is SharePointRestError refused && DidNothing(refused.HttpResponseCode, requests.Count))
        {
            // The batch as a whole was refused, and none of it was carried out. Any other error leaves it unknown whether
            // SharePoint carried it out, and propagates as such.
            return Each(requests, new WriteResponse.Failed(ErrorOf(refused, refused.HttpResponseCode, write.RequestId)));
        }

        if (write.Attempts == 0)
        {
            // The batch went out without passing the guard, so PnP.Core may have resent it: its outcome is unknown.
            throw new InvalidOperationException(
                "A write batch was sent through a PnP.Core HTTP pipeline without the List Context's write guard, which keeps " +
                "PnP.Core from resending a write whose response was lost. Register List Contexts with AddListContext.");
        }

        if (write.IsComplete && write.Answers.Count != requests.Count)
        {
            throw TooFewAnswers(write, requests.Count);
        }

        return requests
            .Select((request, i) => i < write.Answers.Count
                ? ResponseTo(request, answers[i], write.Answers[i], write.RequestId)
                : new WriteResponse.Lost(CutOff(write, requests.Count)))
            .ToList();
    }

    /// <summary>Why the changes that a response ends before have no answer. Those that came are those of the changes before them.</summary>
    private static WriteOutcomeUnknownException CutOff(WriteScope write, int changes) =>
        new(
            $"The response to a batch of {changes} changes " +
            (write.Answers.Count == 0 ? "has no answer of SharePoint's" : $"broke off after {write.Answers.Count} answers") +
            (write.RequestId is { } id ? $" (request id {id})" : "") +
            ". So whether SharePoint carried out the changes without an answer is unknown, and they are not sent again.",
            answer: new SharePointAnswer((int)HttpStatusCode.OK, null, write.RequestId));

    /// <summary>
    /// Why no answer in a complete response counts. They come in the order of the writes, and say nothing else of whose they are. Of a response that was cut short, it is the end that is
    /// missing.
    /// </summary>
    private static WriteOutcomeUnknownException TooFewAnswers(WriteScope write, int changes) =>
        new(
            $"SharePoint answered a batch of {changes} changes with {write.Answers.Count} answers{(write.RequestId is { } id ? $" (request id {id})" : "")}. " +
            (write.Answers.Count == 0 ? "So whether" : "Nothing tells which answer is to which change, so whether") +
            " SharePoint carried them out is unknown, and they are not sent again.",
            answer: new SharePointAnswer((int)HttpStatusCode.OK, null, write.RequestId));

    /// <summary>
    /// What came of a write, by what PnP.Core noted of the answer and by the status the answer had. The status alone tells a
    /// refusal without JSON from a deletion carried out: SharePoint answers that with an empty <c>200</c>
    /// (verified on a tenant), of which PnP.Core notes nothing either.
    /// </summary>
    /// <param name="request">The write.</param>
    /// <param name="answer">What PnP.Core noted.</param>
    /// <param name="status">The status.</param>
    /// <param name="requestId">The id that SharePoint gave the batch. The answer to a write has none of its own.</param>
    private static WriteResponse ResponseTo(WriteRequest request, RestAnswer answer, HttpStatusCode status, string? requestId)
    {
        if (answer.Refusal is { } refusal)
        {
            return AnsweredWith(ErrorOf(refusal, requestId), request);
        }

        return status switch
        {
            >= HttpStatusCode.OK and < HttpStatusCode.Ambiguous => CarriedOut(request, answer, new SharePointAnswer((int)status, null, requestId)),
            _ => AnsweredWith(new SharePointError((int)status, null, ReasonIn(null)) { RequestId = requestId }, request),
        };
    }

    /// <summary>
    /// What an error to a write comes to. It is a refusal, but a <c>408</c> and a <c>504</c> say only that something took too long: a write that must not be sent twice may have been carried
    /// out then. A <c>500</c> can leave that open too, but SharePoint gives it for ordinary refusals.
    /// </summary>
    private static WriteResponse AnsweredWith(SharePointError error, WriteRequest request) =>
        error.StatusCode is 408 or 504 && !MayBeSentTwice(request) ? new WriteResponse.TimedOut(error) : new WriteResponse.Failed(error);

    /// <summary>
    /// Whether SharePoint carried out nothing of a batch it answered with this status as a whole. It refuses a batch it may
    /// not take (<c>401</c>, <c>403</c>) or finds no Site for (<c>404</c>) before it starts. It carries a batch out while it
    /// reads it, though, so one it finds too big, or cannot read on, is refused after the requests before that are done
    /// (<c>400</c>, verified on a tenant); only a batch of one has none before it.
    /// </summary>
    internal static bool DidNothing(int status, int requests) =>
        status is 401 or 403 or 404 || (requests == 1 && status is 400 or 413);

    /// <summary>
    /// The writes as a batch, which sends nothing yet: whatever fails here, e.g. a request that cannot be built, leaves them
    /// not sent, rather than of Unknown Outcome.
    /// </summary>
    private static async Task<PnPCoreRestBatch> BatchOfAsync(Func<PnPContext> connected, IReadOnlyList<WriteRequest> requests)
    {
        try
        {
            var batch = new PnPCoreRestBatch(connected());
            foreach (var request in requests)
            {
                await AddAsync(batch, request).ConfigureAwait(false);
            }

            return batch;
        }
        catch (Exception error)
        {
            throw new WriteBatchNotSentException(error);
        }
    }

    private static Task AddAsync(PnPCoreRestBatch batch, WriteRequest request)
    {
        var items = $"_api/web/lists(guid'{request.ListId}')/items";
        return request switch
        {
            WriteRequest.Add add => batch.AddAsync(HttpMethod.Post, items, add.Body),
            WriteRequest.Update update => batch.AddAsync(HttpMethod.Patch, $"{items}({update.ItemId})", update.Body, ETagOf(update.Version)),
            WriteRequest.Overwrite overwrite => batch.AddAsync(HttpMethod.Patch, $"{items}({overwrite.ItemId})", overwrite.Body, "*"),
            WriteRequest.Recycle recycle => batch.AddAsync(HttpMethod.Post, $"{items}({recycle.ItemId})/recycle"),
            WriteRequest.Delete delete => batch.AddAsync(HttpMethod.Delete, $"{items}({delete.ItemId})", ifMatch: ETagOf(delete.Version)),
            _ => throw Unknown(request),
        };
    }

    /// <summary>
    /// A write SharePoint carried out, and the item's Item Version after it. An Add's answer carries its item's id and
    /// ETag. An Update's answer is a <c>204</c> without them (PnP.Core does not parse a <c>204</c> part's headers, and
    /// SharePoint ignores <c>Prefer: return=representation</c>), so its version is the one after the one sent. Reading the
    /// version back instead could see someone else's later change and so let the next Update overwrite it; the one after
    /// the one sent can only be too low, which the next Update reports as a Version Conflict, never too high. After an
    /// overwrite it is unknown, since others may have changed the item before it.
    /// </summary>
    private static WriteResponse CarriedOut(WriteRequest request, RestAnswer answer, SharePointAnswer said) =>
        request switch
        {
            WriteRequest.Add => Added(answer, said),
            WriteRequest.Update update => new WriteResponse.Succeeded(update.ItemId, update.Version.Next),
            WriteRequest.Overwrite overwrite => new WriteResponse.Succeeded(overwrite.ItemId, Version: null),
            WriteRequest.Recycle recycle => new WriteResponse.Succeeded(recycle.ItemId, Version: null),
            WriteRequest.Delete delete => new WriteResponse.Succeeded(delete.ItemId, Version: null),
            _ => throw Unknown(request),
        };

    /// <summary>
    /// The item an Add made. An answer without JSON, or cut off before the end of it, does not tell which that is, and one without an id not even that there is one. Nothing is thrown for it,
    /// since that would lose the answers to the other writes of the batch. Without a version that can be read, the item is known all the same, and its Item Version is not.
    /// </summary>
    private static WriteResponse Added(RestAnswer answer, SharePointAnswer said)
    {
        if (answer.Json is not { } json)
        {
            return new WriteResponse.Unidentified(said);
        }

        try
        {
            using var item = JsonDocument.Parse(json);
            return item.RootElement.TryGetProperty("Id", out var id) && id.ValueKind == JsonValueKind.Number && id.TryGetInt32(out var itemId) && itemId > 0
                ? new WriteResponse.Succeeded(itemId, VersionOf(item.RootElement))
                : new WriteResponse.Unidentified(said);
        }
        catch (JsonException)
        {
            return new WriteResponse.Unidentified(said);
        }
    }

    private static ItemVersion? VersionOf(JsonElement item) =>
        item.TryGetProperty("odata.etag", out var etag) && etag.ValueKind == JsonValueKind.String ? ItemVersion.Parse(etag.GetString()!.Trim('"')) : null;

    /// <summary>An Item Version as an ETag, e.g. <c>"3"</c>, quotes included: without them SharePoint refuses even the right one.</summary>
    private static string ETagOf(ItemVersion version) => $"\"{version}\"";

    private static List<WriteResponse> Each(IReadOnlyList<WriteRequest> requests, WriteResponse response) => Enumerable.Repeat(response, requests.Count).ToList();

    /// <summary>
    /// What SharePoint said of a refusal, or that it said nothing. Of an answer without a body, some versions of PnP.Core note an empty message and some nothing at all: 1.19.51-nightly does
    /// not on .NET 8, where it is the build for .NET Standard.
    /// </summary>
    private static string ReasonIn(string? message) => string.IsNullOrEmpty(message) ? "SharePoint gave no reason." : message;

    private static SharePointError ErrorOf(BatchResult refusal, string? requestId) =>
        refusal.Error is SharePointRestError error
            ? ErrorOf(error, (int)refusal.StatusCode, requestId)
            : new SharePointError((int)refusal.StatusCode, refusal.Error?.Code, ReasonIn(refusal.Error?.Message ?? refusal.ApiResponse)) { RequestId = requestId };

    private static SharePointError ErrorOf(SharePointRestError error, int statusCode, string? requestId) =>
        new(statusCode, SharePointAnswer.CodeOf(error), ReasonIn(error.Message)) { RequestId = requestId };

    /// <summary>By its type alone: the request holds the values it writes.</summary>
    private static UnreachableException Unknown(WriteRequest request) => new($"Unknown write request {request.GetType().Name}.");
}
