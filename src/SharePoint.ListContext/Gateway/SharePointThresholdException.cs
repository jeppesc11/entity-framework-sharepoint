namespace SharePoint.Lists.Gateway;

/// <summary>
/// The gateway's signal that SharePoint refused a CAML query for exceeding the list view threshold, whatever form
/// SharePoint's error took. The gateway knows the List only by id, so the executor turns this into the public
/// <see cref="ListViewThresholdException"/>, which names the List and Site as the model does.
/// </summary>
internal sealed class SharePointThresholdException(Exception sharePointError)
    : Exception("SharePoint refused the query because it exceeds the list view threshold.", sharePointError);
