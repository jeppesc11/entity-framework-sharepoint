using System.Net;
using PnP.Core;

namespace SharePoint.Lists.Gateway;

/// <summary>Tells SharePoint's refusals of a CAML query for exceeding one of its thresholds from its other errors.</summary>
internal static class PnPCoreQueryRefusals
{
    /// <summary>SharePoint's error code for a query exceeding the list view threshold (0x80070024).</summary>
    private const long ListViewThresholdErrorCode = -2147024860;

    private const string ListViewThresholdErrorType = "SPQueryThrottledException";

    /// <summary>
    /// SharePoint's error code for a query for which it would look up more columns than its lookup column threshold
    /// (0x80070093), verified against a live tenant. Its error type is the list view threshold's, and its
    /// message is localized, so only the code tells the two apart.
    /// </summary>
    private const long LookupColumnThresholdErrorCode = -2147024749;

    /// <summary>The gateway's signal for the threshold a query exceeded; <c>null</c> for any other error.</summary>
    public static Exception? Of(PnPException error)
    {
        if (ExceedsLookupColumnThreshold(error))
        {
            return new SharePointLookupColumnThresholdException(error);
        }

        return ExceedsListViewThreshold(error) ? new SharePointThresholdException(error) : null;
    }

    /// <summary>
    /// Whether SharePoint refused the query itself, for whatever reason: it answered with an error over CSOM, or failed on the request. A status such as 403 or 404 says
    /// what else is wrong.
    /// </summary>
    public static bool IsOfTheQuery(PnPException error) =>
        error.Error is CsomError or SharePointRestError { HttpResponseCode: (int)HttpStatusCode.BadRequest or (int)HttpStatusCode.InternalServerError };

    /// <summary>
    /// Whether SharePoint refused a query, whether for what it asks or for where it asks it, as for a List that is gone. A status such as 502 or 504 says that something on the way has failed.
    /// </summary>
    public static bool IsRefusal(PnPException error) =>
        IsOfTheQuery(error) || error.Error is SharePointRestError { HttpResponseCode: >= (int)HttpStatusCode.BadRequest and < (int)HttpStatusCode.InternalServerError };

    private static bool ExceedsLookupColumnThreshold(PnPException exception) =>
        exception.Error switch
        {
            CsomError csom => csom.ServerErrorCode == LookupColumnThresholdErrorCode,
            SharePointRestError rest => rest.ServerErrorCode == LookupColumnThresholdErrorCode,
            _ => false,
        };

    /// <summary>
    /// Whether PnP.Core reports SharePoint refusing a query for exceeding the list view threshold. Over CSOM that is a
    /// <see cref="CsomServiceException"/> whose <see cref="CsomError"/> carries the code or error type (the type is
    /// raw JSON, quotes included, hence <c>Contains</c>); over REST, or as a non-2xx CSOM response whose body PnP.Core
    /// does not parse, a <see cref="SharePointRestServiceException"/> carrying them in its code or message.
    /// </summary>
    /// <remarks>The exact CSOM error is unverified against a live tenant.</remarks>
    private static bool ExceedsListViewThreshold(PnPException exception) =>
        exception.Error switch
        {
            CsomError csom =>
                csom.ServerErrorCode == ListViewThresholdErrorCode ||
                (csom.AdditionalData?.TryGetValue("ErrorTypeName", out var type) == true &&
                 $"{type}".Contains(ListViewThresholdErrorType, StringComparison.Ordinal)),
            SharePointRestError rest =>
                rest.ServerErrorCode == ListViewThresholdErrorCode ||
                rest.Code?.Contains(ListViewThresholdErrorType, StringComparison.Ordinal) == true ||
                rest.Message?.Contains(ListViewThresholdErrorType, StringComparison.Ordinal) == true,
            _ => false,
        };
}
