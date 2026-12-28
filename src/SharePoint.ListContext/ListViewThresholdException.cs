namespace SharePoint.Lists;

/// <summary>
/// SharePoint refused a query because it exceeds the list view threshold: it would have to look through more than 5,000 items at once,
/// typically since the query orders them by a column that is not indexed. Every form SharePoint reports this in surfaces as this one exception.
/// </summary>
public sealed class ListViewThresholdException : InvalidOperationException
{
    /// <summary>
    /// Makes what a query throws, for an application's own tests. The message is that of a query that does not allow incremental results.
    /// </summary>
    /// <param name="list">The List, as the model identifies it, e.g. <c>Lists/Orders</c>.</param>
    /// <param name="site">The Site of the List.</param>
    /// <param name="innerException">SharePoint's error, if there is one.</param>
    public ListViewThresholdException(string list, Uri site, Exception? innerException = null)
        : this(list, site, incrementalResultsAllowed: false, innerException)
    {
        ArgumentNullException.ThrowIfNull(list);
        ArgumentNullException.ThrowIfNull(site);
    }

    internal ListViewThresholdException(string list, Uri site, bool incrementalResultsAllowed, Exception? sharePointError)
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
    /// With incremental results allowed, SharePoint answered every filter that was tried on Lists of up to 10,000 items, and refused only an order
    /// (verified on a tenant).
    /// </remarks>
    private static string MessageFor(string list, Uri site, bool incrementalResultsAllowed) =>
        $"The query on List {list} on Site {site} exceeds the list view threshold. SharePoint looks through more than 5,000 items only " +
        (incrementalResultsAllowed
            ? "in the order of their id or of one indexed column, which may be no lookup or person column: order by one of those, or "
            : "for a query that allows incremental results: allow them, with AllowIncrementalResults(), or ") +
        "start the filter with a condition on an indexed column, one that leaves at most 5,000 items.";
}
