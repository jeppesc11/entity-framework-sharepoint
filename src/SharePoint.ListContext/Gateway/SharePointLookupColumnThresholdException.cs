namespace SharePoint.Lists.Gateway;

/// <summary>
/// The gateway's signal that SharePoint refused a CAML query for which it would have to look up more columns than its lookup
/// column threshold. The Query Plan keeps every request within it, so this means a column SharePoint looks up that the
/// library does not count; the executor names the List and Site.
/// </summary>
internal sealed class SharePointLookupColumnThresholdException(Exception sharePointError)
    : Exception("SharePoint refused the query because it would have to look up more columns than the lookup column threshold.", sharePointError);
