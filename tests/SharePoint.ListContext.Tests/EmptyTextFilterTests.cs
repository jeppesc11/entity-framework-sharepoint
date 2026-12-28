using System.Linq.Expressions;
using System.Xml.Linq;

namespace SharePoint.Lists.Tests;

/// <summary>
/// Filters that look for a text of no characters, or ask whether there is any. SharePoint finds nothing for an empty text in a <c>Contains</c> (verified on a tenant), where C#
/// finds it in every text.
/// </summary>
public sealed class EmptyTextFilterTests
{
    [Fact]
    public async Task Every_text_contains_and_starts_with_the_empty_one()
    {
        var search = "";
        string[] words = ["", "chairs"];
        var isThere = await WhereOfAsync(o => o.Title != null);

        Assert.Equal(isThere, await WhereOfAsync(o => o.Title!.Contains(search)));
        Assert.Equal(isThere, await WhereOfAsync(o => o.Title!.StartsWith("")));
        Assert.Equal(await WhereOfAsync(o => o.Account!.Title != null), await WhereOfAsync(o => o.Account!.Title!.Contains(search)));
        Assert.Equal(await WhereOfAsync(o => o.Title != null && o.Title.Contains("chairs")), await WhereOfAsync(o => words.All(w => o.Title!.Contains(w))));
        Assert.Equal(await WhereOfAsync(o => o.Title != null || o.Title!.Contains("chairs")), await WhereOfAsync(o => words.Any(w => o.Title!.Contains(w))));
    }

    [Fact]
    public async Task IsNullOrEmpty_asks_for_none_and_for_one_of_no_characters()
    {
        Assert.Equal(await WhereOfAsync(o => o.Title == null || o.Title == ""), await WhereOfAsync(o => string.IsNullOrEmpty(o.Title)));
        Assert.Equal(await WhereOfAsync(o => o.Title != null && o.Title != ""), await WhereOfAsync(o => !string.IsNullOrEmpty(o.Title)));
        Assert.Equal(
            await WhereOfAsync(o => o.Account!.Title == null || o.Account.Title == ""),
            await WhereOfAsync(o => string.IsNullOrEmpty(o.Account!.Title)));
        Assert.Equal(
            await WhereOfAsync(o => o.Id == 5 && (o.Title == null || o.Title == "")),
            await WhereOfAsync(o => o.Id == 5 && string.IsNullOrEmpty(o.Title)));
    }

    /// <summary>What stands in the <c>Where</c> of the query.</summary>
    private static async Task<string> WhereOfAsync(Expression<Func<SalesOrder, bool>> filter)
    {
        var (gateway, _, _) = Accounts.Fake();
        await using var context = Accounts.Context(gateway);
        var plan = await context.Orders.Where(filter).ToQueryPlanAsync();

        return XElement.Parse(Assert.Single(plan.Steps).Caml).Descendants("Where").Single().Elements().Single().ToString(SaveOptions.DisableFormatting);
    }
}
