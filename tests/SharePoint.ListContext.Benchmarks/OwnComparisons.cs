using PnP.Core.Services;
using static SharePoint.Lists.Benchmarks.Benchmark;
using static SharePoint.Lists.Benchmarks.Caml;

namespace SharePoint.Lists.Benchmarks;

/// <summary>What is compared on the Lists of <see cref="OwnLists"/>: the queries that cost the library most, items by id, and saving.</summary>
internal static class OwnComparisons
{
    /// <param name="pnp">Opens a new <see cref="PnPContext"/> for each run.</param>
    /// <param name="kept">The one that is kept, on the benchmark's own Site. Everything is written there, and nowhere else.</param>
    /// <param name="lists">Creates the List Contexts, which are bound to the same Site.</param>
    public static IReadOnlyList<Comparison> On(IPnPContextFactory pnp, ByHand kept, IListContextFactory<OwnContext> lists)
    {
        var sides = new Sides<OwnContext>(pnp, kept, OwnLists.All, () => lists.Create(options => options.BindSiteRole(OwnContext.SiteRole, kept.Site)), ReadEachListAsync);
        return [.. Queries(sides), .. ById(sides), .. Adds(sides, kept), .. Updates(sides, kept)];
    }

    private static async Task ReadEachListAsync(OwnContext context)
    {
        await context.Buyers.Take(1).ToListAsync();
        await context.Sales.Take(1).ToListAsync();
        await context.Articles.Take(1).ToListAsync();
        await context.Baskets.Take(1).ToListAsync();
        await context.Wide.Take(1).ToListAsync();
        await context.Added.Take(1).ToListAsync();
        await context.Updated.Take(1).ToListAsync();
    }

    private static IEnumerable<Comparison> Queries(Sides<OwnContext> sides)
    {
        yield return sides.Query(
            $"{OwnLists.SaleCount} sales with a choice of their buyers, who are {OwnLists.RegularBuyers} (Include)",
            site => SalesWithBuyerAsync(site, "RegularBuyer"),
            async context => (await context.Sales.Include(s => s.Regular).ToListAsync())
                .Select(s => Line(s.Id, s.Title, s.RegularId, s.Regular?.Title, s.Regular?.Segment))
                .ToList());

        yield return sides.Query(
            $"{OwnLists.SaleCount} sales with a choice of their buyers, one for each sale (Include)",
            site => SalesWithBuyerAsync(site, "SingleBuyer"),
            async context => (await context.Sales.Include(s => s.Single).ToListAsync())
                .Select(s => Line(s.Id, s.Title, s.SingleId, s.Single?.Title, s.Single?.Segment))
                .ToList());

        yield return sides.Query(
            $"{OwnLists.BasketCount} baskets with their articles, a lookup with several values (Include)",
            async site =>
            {
                var baskets = await site.QueryAsync(OwnLists.Baskets, View(Fields("ID", "Title", "BasketArticles"), paged: ByHand.PageSize));
                var articles = (await site.QueryByIdAsync(OwnLists.Articles, Fields("ID", "Title"), baskets.SelectMany(b => b.LookupIds("BasketArticles"))))
                    .ToDictionary(a => a.Id);
                return baskets
                    .Select(b => Line(b.Id, b.Text("Title"), string.Join(", ", b.LookupIds("BasketArticles").Order().Select(id => articles.GetValueOrDefault(id)?.Text("Title")))))
                    .ToList();
            },
            async context => (await context.Baskets.Include(b => b.Articles).ToListAsync())
                .Select(b => Line(b.Id, b.Title, string.Join(", ", b.Articles.OrderBy(a => a.Id).Select(a => a.Title))))
                .ToList());

        yield return sides.Query(
            $"{OwnLists.WideCount} items of a List with 40 columns",
            async site => (await site.QueryAsync(OwnLists.Wide, View(Fields(WideItem.Columns), paged: ByHand.PageSize))).Select(r => WideItem.Of(r).Line()).ToList(),
            async context => (await context.Wide.ToListAsync()).Select(w => w.Line()).ToList());
    }

    /// <summary>A choice cannot come through a join, so the buyers take a query of their own.</summary>
    private static async Task<List<string>> SalesWithBuyerAsync(ByHand site, string lookup)
    {
        var sales = await site.QueryAsync(OwnLists.Sales, View(Fields("ID", "Title", lookup), paged: ByHand.PageSize));
        var buyers = (await site.QueryByIdAsync(OwnLists.Buyers, Fields("ID", "Title", "Segment"), sales.Select(s => s.LookupId(lookup)).OfType<int>()))
            .ToDictionary(b => b.Id);
        return sales
            .Select(s =>
            {
                var buyer = s.LookupId(lookup) is { } id ? buyers.GetValueOrDefault(id) : null;
                return Line(s.Id, s.Text("Title"), s.LookupId(lookup), buyer?.Text("Title"), buyer?.Text("Segment"));
            })
            .ToList();
    }

    private static IEnumerable<Comparison> ById(Sides<OwnContext> sides)
    {
        foreach (var count in new[] { 10, 100, 500, 1000 })
        {
            var ids = Enumerable.Range(1, count).Select(i => i * 2).ToList(); // Every other buyer, so they are no range.
            var comparison = sides.Query(
                $"{count} items by id (Contains, or the same In by hand)",
                async site => Lines(await site.QueryByIdAsync(OwnLists.Buyers, Fields("ID", "Title", "Segment"), ids)),
                async context => (await context.Buyers.Where(b => ids.Contains(b.Id)).ToListAsync()).Select(b => Line(b.Id, b.Title, b.Segment)).ToList());
            var each = sides.Kept("By hand, kept, a request for each", async site => Lines(await site.QueryEachAsync(OwnLists.Buyers, Fields("ID", "Title", "Segment"), ids)));
            yield return comparison with { Sides = [.. comparison.Sides, each] };
        }

        static List<string> Lines(List<ByHand.Row> buyers) => buyers.Select(b => Line(b.Id, b.Text("Title"), b.Text("Segment"))).ToList();
    }

    private static IEnumerable<Comparison> Adds(Sides<OwnContext> sides, ByHand kept)
    {
        var last = 0; // The id of the last item that was there before the save.
        foreach (var count in new[] { 100, 1000 })
        {
            yield return sides.Save(
                $"{count} new items",
                (site, _, _) => site.AddAsync(
                    OwnLists.Added,
                    Enumerable.Range(1, count).Select(i => new Dictionary<string, object> { ["Title"] = $"Item {i}", ["Amount"] = i, ["Stage"] = OwnLists.Choice(i) })),
                async (context, _, _) =>
                {
                    context.Added.AddRange(Enumerable.Range(1, count).Select(i => new AddedItem { Title = $"Item {i}", Amount = i, Stage = OwnLists.Choice(i) }));
                    await context.SaveChangesAsync();
                },
                async _ =>
                {
                    var added = await kept.QueryAsync(OwnLists.Added, View(
                        Fields("ID", "Title", "Amount", "Stage"),
                        where: $"<Gt><FieldRef Name=\"ID\" /><Value Type=\"Counter\">{last}</Value></Gt>",
                        paged: ByHand.PageSize));
                    last = added.Select(a => a.Id).Append(last).Max();
                    return added.Select(a => Line(a.Text("Title"), a.Number("Amount"), a.Text("Stage"))).ToList();
                });
        }
    }

    private static IEnumerable<Comparison> Updates(Sides<OwnContext> sides, ByHand kept)
    {
        foreach (var count in new[] { 100, OwnLists.MostUpdated })
        {
            yield return sides.Save(
                $"{count} items read and updated",
                (site, side, round) => site.UpdateAsync(OwnLists.Updated, OfSide(side, count), item =>
                {
                    item["Amount"] = round;
                    item["Stage"] = OwnLists.Choice(round);
                }),
                async (context, side, round) =>
                {
                    foreach (var item in await context.Updated.Where(u => u.Side == side && u.Number <= count).ToListAsync())
                    {
                        item.Amount = round;
                        item.Stage = OwnLists.Choice(round);
                        context.Updated.Update(item, u => new { u.Amount, u.Stage });
                    }

                    await context.SaveChangesAsync();
                },
                async side => (await kept.QueryAsync(OwnLists.Updated, OfSide(side, OwnLists.MostUpdated)))
                    .Select(u => Line(u.Text("Title"), u.Number("Number"), u.Number("Amount"), u.Text("Stage")))
                    .ToList());
        }

        static string OfSide(string side, int count) => View(
            Fields("ID", "Title", "Side", "Number", "Amount", "Stage"),
            where: $"<And><Eq><FieldRef Name=\"Side\" /><Value Type=\"Text\">{side}</Value></Eq>" +
                   $"<Leq><FieldRef Name=\"Number\" /><Value Type=\"Number\">{count}</Value></Leq></And>",
            paged: ByHand.PageSize);
    }
}
