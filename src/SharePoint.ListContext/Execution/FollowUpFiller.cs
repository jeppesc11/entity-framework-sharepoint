using SharePoint.Lists.Planning;

namespace SharePoint.Lists.Execution;

/// <summary>
/// Fills the navigation instances a page's Server Join created, and no earlier step filled, with the columns that did not
/// travel through the join, from one chunked fetch by id against the Referenced List.
/// </summary>
internal sealed class FollowUpFiller(KeyedStep step, FollowUp followUp, StepReader reader, Materializer materializer) : NavigationFiller(step, reader)
{
    public override Pass PassFor(ItemPage page)
    {
        var pending = new Dictionary<int, QueryItem>();
        foreach (var item in page.ReachedBy(followUp.Navigation).Where(item => !item.IsFilled && followUp.IsNeededBy(item.Instance)))
        {
            pending.TryAdd(item.Id, item);
        }

        return PassById(page, [.. pending.Keys], rows =>
        {
            foreach (var row in rows)
            {
                if (pending.Remove(row.Id, out var item))
                {
                    materializer.FillFollowUp(item, row);
                }
            }

            if (pending.Count > 0)
            {
                throw NoSuchItem(pending.Keys.First(), $"The follow-up fetch for '{followUp.Join.Relationship}'", "the Server Join");
            }
        });
    }
}
