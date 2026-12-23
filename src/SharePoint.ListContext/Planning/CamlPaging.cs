using System.Globalization;
using System.Xml.Linq;

namespace SharePoint.Lists.Planning;

/// <summary>
/// The row limit every CAML view carries. Without one SharePoint answers with the whole List in one response, and
/// refuses any List past the list view threshold of 5,000 items even when the query would match a handful; with a
/// paged row limit it answers one page at a time and hands back a cursor to the next, which the executor follows.
/// </summary>
internal static class CamlPaging
{
    /// <summary>The most items one page asks for: as many as the list view threshold allows.</summary>
    public const int PageSize = 5000;

    /// <summary>The <c>RowLimit</c> of a view: a page of <see cref="PageSize"/>, or fewer when the query wants fewer.</summary>
    /// <param name="take">The most items the query wants in all, if it is limited.</param>
    public static XElement RowLimit(int? take = null) =>
        new("RowLimit",
            new XAttribute("Paged", "TRUE"),
            Math.Min(take ?? PageSize, PageSize).ToString(CultureInfo.InvariantCulture));
}
