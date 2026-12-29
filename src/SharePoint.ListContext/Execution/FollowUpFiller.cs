using SharePoint.Lists.Gateway;
using SharePoint.Lists.Planning;

namespace SharePoint.Lists.Execution;

/// <summary>
/// Fills the navigation instances a page's Server Join created, and no earlier step filled, with the columns that did not
/// travel through the join, from one chunked fetch by id against the Referenced List. An item that was changed between the two is fetched once more, with all of its columns: from one
/// row, what an instance holds is always of one version.
/// </summary>
internal sealed class FollowUpFiller(KeyedStep step, FollowUp followUp, StepReader reader, Materializer materializer, Materializer anew) : NavigationFiller(step, reader)
{
    public override Pass PassFor(ItemPage page)
    {
        var pending = new Dictionary<int, QueryItem>();
        foreach (var item in page.ReachedBy(followUp.Navigation).Where(item => !item.IsFilled && followUp.IsNeededBy(item.Instance)))
        {
            pending.TryAdd(item.Id, item);
        }

        return PassBy(async cancellationToken =>
        {
            var rows = (await RowsByIdAsync(page, pending.Keys, cancellationToken).ConfigureAwait(false)).ToLookup(row => ItemVersions.Of(row.Values) == pending[row.Id].Version);
            var changed = await RowsAsync(followUp.FetchAnew, rows[false].Select(row => (object)row.Id), cancellationToken).ConfigureAwait(false);
            return () => Fill(pending, rows[true], changed);
        });
    }

    private void Fill(Dictionary<int, QueryItem> pending, IEnumerable<SharePointRow> rows, IReadOnlyList<SharePointRow> changed)
    {
        foreach (var row in rows)
        {
            if (pending.Remove(row.Id, out var item))
            {
                materializer.FillFollowUp(item, row);
            }
        }

        foreach (var row in changed)
        {
            if (pending.Remove(row.Id, out var item))
            {
                anew.FillAnew(item, row);
            }
        }

        if (pending.Count > 0)
        {
            throw NoSuchItem(pending.Keys.First(), $"The follow-up fetch for '{followUp.Join.Relationship}'", "the Server Join");
        }
    }
}
