using System.Globalization;
using System.Text.Json;
using PnP.Core;
using SharePoint.Lists.Gateway;

namespace SharePoint.Lists.Tests;

/// <summary>Which threshold a query exceeded, told from the error PnP.Core reports for it, over CSOM or REST.</summary>
public sealed class PnPCoreQueryRefusalsTests
{
    private const long ListViewThreshold = -2147024860;
    private const long LookupColumnThreshold = -2147024749;
    private const string Throttled = "Microsoft.SharePoint.SPQueryThrottledException";
    private const string Other = "Microsoft.SharePoint.SPException";

    /// <summary>The gateway reads every answer in the invariant culture (<see cref="OwnRequestScope"/>).</summary>
    public PnPCoreQueryRefusalsTests() => CultureInfo.CurrentCulture = CultureInfo.InvariantCulture;

    [Theory]
    [InlineData(ListViewThreshold, Other)]
    [InlineData(-1, Throttled)]
    public void The_list_view_threshold_is_told_by_the_errors_code_or_by_its_type(long code, string type)
    {
        Assert.IsType<SharePointThresholdException>(PnPCoreQueryRefusals.Of(Csom(code, type)));
        Assert.IsType<SharePointThresholdException>(PnPCoreQueryRefusals.Of(Rest(code, type)));
    }

    /// <summary>SharePoint gives the two thresholds one error type (verified on a tenant).</summary>
    [Fact]
    public void The_lookup_column_threshold_is_told_by_its_code_though_its_type_is_the_list_view_thresholds()
    {
        Assert.IsType<SharePointLookupColumnThresholdException>(PnPCoreQueryRefusals.Of(Csom(LookupColumnThreshold, Throttled)));
        Assert.IsType<SharePointLookupColumnThresholdException>(PnPCoreQueryRefusals.Of(Rest(LookupColumnThreshold, Throttled)));
    }

    [Fact]
    public void The_error_PnP_Core_reported_is_kept_as_the_cause()
    {
        var reported = Csom(ListViewThreshold, Throttled);

        Assert.Same(reported, PnPCoreQueryRefusals.Of(reported)!.InnerException);
    }

    [Fact]
    public void Any_other_error_is_no_threshold()
    {
        Assert.Null(PnPCoreQueryRefusals.Of(Csom(-2130575251, Other)));
        Assert.Null(PnPCoreQueryRefusals.Of(Rest(-2130575251, Other)));
        Assert.Null(PnPCoreQueryRefusals.Of(new ClientException(ErrorType.Unsupported, "No list with that id.")));
    }

    /// <summary>The error of a CSOM response, as its first object carries it.</summary>
    internal static CsomServiceException Csom(long code, string type)
    {
        using var error = JsonDocument.Parse(
            $$$"""
            {
              "SchemaVersion": "15.0.0.0", "LibraryVersion": "16.0.26700.12000", "TraceCorrelationId": "44444444-4444-4444-4444-444444444444",
              "ErrorInfo": {
                "ErrorMessage": "Refused.", "ErrorValue": null, "TraceCorrelationId": "44444444-4444-4444-4444-444444444444",
                "ErrorCode": {{{code.ToString(System.Globalization.CultureInfo.InvariantCulture)}}}, "ErrorTypeName": "{{{type}}}"
              }
            }
            """);
        return new CsomServiceException(ErrorType.CsomServiceError, 200, error.RootElement.Clone());
    }

    private static SharePointRestServiceException Rest(long code, string type) =>
        new(ErrorType.SharePointRestServiceError, 500, HttpSharePoint.Error($"{code}, {type}", "Refused."), []);
}
