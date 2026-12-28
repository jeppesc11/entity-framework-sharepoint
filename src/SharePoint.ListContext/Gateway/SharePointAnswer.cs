using System.Globalization;
using PnP.Core;
using PnP.Core.Services;

namespace SharePoint.Lists.Gateway;

/// <summary>What is known of SharePoint's answer to a request that has failed, but for SharePoint's words, which may quote a value.</summary>
/// <param name="Status">
/// The HTTP status; <c>null</c> if PnP.Core says that all went well. CSOM, through which queries go, answers with <c>200</c> and has the error inside.
/// </param>
/// <param name="Code">SharePoint's own code; <c>null</c> if it gave none.</param>
/// <param name="RequestId">The id that SharePoint gave the request, by which Microsoft's support can find it; <c>null</c> if it is not known.</param>
internal sealed record SharePointAnswer(int? Status, string? Code, string? RequestId)
{
    /// <summary>The answer that an error tells of; <c>null</c> for one that tells of none, such as of a request that never left.</summary>
    /// <param name="error">The error. It may be one of the library's own, with PnP.Core's inside.</param>
    public static SharePointAnswer? In(Exception error)
    {
        for (Exception? cause = error; cause is not null; cause = cause.InnerException)
        {
            switch (cause)
            {
                case PnPException { Error: ServiceError answer }:
                    return new SharePointAnswer(answer.HttpResponseCode >= 300 ? answer.HttpResponseCode : null, CodeOf(answer), answer.ClientRequestId);
                case WriteOutcomeUnknownException { Answer: { } answer }:
                    return answer;
            }
        }

        return null;
    }

    /// <summary>The refusal of one request of a batch.</summary>
    public static SharePointAnswer Of(BatchResult refusal) =>
        new((int)refusal.StatusCode, refusal.Error is ServiceError error ? CodeOf(error) : refusal.Error?.Code, (refusal.Error as ServiceError)?.ClientRequestId);

    /// <summary>SharePoint's code as it gives it, e.g. <c>-2130575169, Microsoft.SharePoint.SPDuplicateValuesFoundException</c>, which PnP.Core takes apart.</summary>
    public static string? CodeOf(ServiceError error) =>
        error is SharePointRestError { ServerErrorCode: not 0 and var number } ? string.Create(CultureInfo.InvariantCulture, $"{number}, {error.Code}") : error.Code;

    /// <summary>What is known of it, e.g. <c>409 -2130575169, Microsoft.SharePoint.SPDuplicateValuesFoundException, request id 5f3a81a1-40a5-9000-c5f2-2bd0a3a7f1c4</c>.</summary>
    public override string ToString()
    {
        var said = string.Join(' ', new[] { $"{Status}", Code }.Where(part => !string.IsNullOrEmpty(part)));
        return string.Join(", ", new[] { said, RequestId is null ? "" : $"request id {RequestId}" }.Where(part => part.Length > 0));
    }
}
