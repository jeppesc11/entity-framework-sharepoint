namespace SharePoint.Lists;

/// <summary>
/// SharePoint refused a query because it exceeds the list view threshold (5,000 items), typically a query filtered or
/// ordered on a List over the threshold. Every form SharePoint reports this in surfaces as this one exception.
/// </summary>
public sealed class ListViewThresholdException : InvalidOperationException
{
    internal ListViewThresholdException(string list, Uri site, bool incrementalResultsAllowed, Exception sharePointError)
        : base(MessageFor(list, site, incrementalResultsAllowed), sharePointError)
    {
        List = list;
        Site = site;
    }

    /// <summary>
    /// The List, as the model identifies it: its web-relative URL, e.g. <c>Lists/ProjectRequests</c>,
    /// or its title, e.g. <c>title 'Employee Tasks'</c>.
    /// </summary>
    public string List { get; }

    /// <summary>The Site the List was queried on.</summary>
    public Uri Site { get; }

    /// <remarks>
    /// It advises what worked on Lists of 6,000 and 10,000 items. Allowing incremental results is not among that: it made no difference to any of some 90
    /// queries there, and nor did ordering by an indexed column (verified on a tenant).
    /// </remarks>
    private static string MessageFor(string list, Uri site, bool incrementalResultsAllowed) =>
        $"The query on List {list} on Site {site} exceeds the list view threshold{(incrementalResultsAllowed ? ", even with incremental results allowed" : "")}. " +
        "SharePoint goes by the first indexed column in the filter, or by a lookup or person column asked whether it holds one of several ids: start with such a " +
        "condition, one that leaves at most 5,000 items, also beside a condition on a related item. Without a filter, order by the id only.";
}
