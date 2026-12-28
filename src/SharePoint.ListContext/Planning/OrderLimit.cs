using SharePoint.Lists.Modeling;
using SharePoint.Lists.Querying;

namespace SharePoint.Lists.Planning;

/// <summary>
/// How many related items may be found first for a query that is ordered. SharePoint orders the items of one request, so those of several cannot come back in one order, and an
/// ordered query asks for all of them at once.
/// </summary>
internal static class OrderLimit
{
    /// <summary>
    /// The most keys in the request of an ordered query. In <c>In</c>s that are joined by Or, SharePoint answers 1,500 texts and 2,050 ids of a lookup, also beside 500
    /// conditions, and refuses 1,800 and 2,100 (verified on a tenant).
    /// </summary>
    private const int Most = 3 * CamlWhere.MaxInValues;

    /// <summary>
    /// The most keys that one request of a query carries. A column that holds several ids can only be asked with a single <c>In</c>, and the content type takes a condition for
    /// each (<see cref="CamlWhere"/>).
    /// </summary>
    public static int KeysPerRequest(FilterColumn key, bool isOrdered) =>
        isOrdered && !key.HoldsSeveral && key.ColumnName != EntityModel.ContentTypeColumnName ? Most : KeyedFetch.ChunkSize;

    /// <summary>The error for an ordered query with more keys than one request carries.</summary>
    /// <param name="entity">The Entity it starts from.</param>
    /// <param name="site">The Site of that Entity's List.</param>
    /// <param name="walked">The Reverse Walk that finds keys, and what the query then asks for with them.</param>
    /// <param name="found">How many the Reverse Walk has found; <c>null</c> if it has not run, since those that the filter names are too many already.</param>
    /// <param name="named">How many others the filter names itself.</param>
    public static NotSupportedException Passed(EntityModel entity, Uri site, QueryRequests.PerWalkedKeys walked, int? found, int named)
    {
        var walk = walked.Walk;
        var keys = (found, named) switch
        {
            (null, _) => $"and it names {named} ids itself, which is",
            (_, 0) => $"and it found {found} keys in List {walk.List} on Site {walk.Site},",
            _ => $"and it found {found} keys in List {walk.List} on Site {walk.Site}, and the filter names {named} others itself, together",
        };
        return new(
            $"The query on List {entity.List} on Site {site} is ordered, but its filter across '{walk.Relationship}' has the library find the related items first, " +
            $"{keys} more than the {walked.Fetch.KeysPerRequest} one request carries then. " +
            "SharePoint orders the items of each request on its own, so the items of several cannot be returned in one order. " +
            "Narrow the filter so it matches fewer related items, or remove OrderBy and order the items in memory.");
    }
}
