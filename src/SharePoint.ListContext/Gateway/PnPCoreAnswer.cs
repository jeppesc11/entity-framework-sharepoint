using PnP.Core;

namespace SharePoint.Lists.Gateway;

/// <summary>What PnP.Core tells of SharePoint's answer to a request that has failed, but for SharePoint's words, which may quote a value.</summary>
/// <param name="Status">
/// The HTTP status; <c>null</c> if it says that all went well. CSOM, through which queries go, answers with <c>200</c> and has the error inside.
/// </param>
/// <param name="RequestId">The id that SharePoint gave the request, by which Microsoft's support can find it; <c>null</c> if PnP.Core does not know it.</param>
internal sealed record PnPCoreAnswer(int? Status, string? RequestId)
{
    /// <summary>The answer that an error tells of; <c>null</c> for one that tells of none, such as of a request that never left.</summary>
    /// <param name="error">The error. It may be one of the library's own, with PnP.Core's inside.</param>
    public static PnPCoreAnswer? In(Exception error)
    {
        for (Exception? cause = error; cause is not null; cause = cause.InnerException)
        {
            if (cause is PnPException { Error: ServiceError answer })
            {
                return new PnPCoreAnswer(answer.HttpResponseCode >= 300 ? answer.HttpResponseCode : null, answer.ClientRequestId);
            }
        }

        return null;
    }
}
