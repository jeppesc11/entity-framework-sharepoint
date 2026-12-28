using PnP.Core.Model.SharePoint;
using PnP.Core.Services;

namespace SharePoint.Lists.Benchmarks;

/// <summary>The Lists that the benchmark makes on a Site of its own, and what is on them.</summary>
internal static class OwnLists
{
    public const string Buyers = "Lists/Buyers";
    public const string Sales = "Lists/Sales";
    public const string Articles = "Lists/Articles";
    public const string Baskets = "Lists/Baskets";
    public const string Wide = "Lists/Wide";
    public const string Added = "Lists/Added";
    public const string Updated = "Lists/Updated";

    public static readonly IReadOnlyList<string> All = [Buyers, Sales, Articles, Baskets, Wide, Added, Updated];

    public const int SaleCount = 1000;
    public const int RegularBuyers = 10;
    public const int BasketCount = 500;
    public const int WideCount = 1000;

    /// <summary>The most items that one save updates, and so how many each side has.</summary>
    public const int MostUpdated = 1000;

    /// <summary>Twice as many as are ever read by id.</summary>
    private const int BuyerCount = 2000;
    private const int ArticleCount = 100;

    private static readonly string[] Choices = ["Low", "Medium", "High"];

    /// <summary>Makes the Lists on a Site that has none of them, so the first item of each gets the id 1, and the others the ids after it.</summary>
    public static async Task MakeAsync(PnPContext site)
    {
        var buyers = await AddListAsync(site, Buyers);
        await AddChoiceAsync(buyers, "Segment");
        await FillAsync(site, buyers, BuyerCount, i => new() { ["Title"] = $"Buyer {i}", ["Segment"] = Choice(i) });

        var sales = await AddListAsync(site, Sales);
        await sales.Fields.AddLookupAsync("RegularBuyer", new FieldLookupOptions { LookupListId = buyers.Id, LookupFieldName = "Title" });
        await sales.Fields.AddLookupAsync("SingleBuyer", new FieldLookupOptions { LookupListId = buyers.Id, LookupFieldName = "Title" });
        await FillAsync(site, sales, SaleCount, i => new()
        {
            ["Title"] = $"Sale {i}",
            ["RegularBuyer"] = new FieldLookupValue(1 + (i % RegularBuyers)),
            ["SingleBuyer"] = new FieldLookupValue(i),
        });

        var articles = await AddListAsync(site, Articles);
        await FillAsync(site, articles, ArticleCount, i => new() { ["Title"] = $"Article {i}" });

        var baskets = await AddListAsync(site, Baskets);
        await baskets.Fields.AddLookupMultiAsync("BasketArticles", new FieldLookupOptions { LookupListId = articles.Id, LookupFieldName = "Title" });
        await FillAsync(site, baskets, BasketCount, i => new()
        {
            ["Title"] = $"Basket {i}",
            ["BasketArticles"] = new FieldValueCollection(new[] { 0, 7, 14 }.Select(further => new FieldLookupValue(1 + ((i + further) % ArticleCount)))),
        });

        await MakeWideAsync(site);

        var added = await AddListAsync(site, Added);
        await added.Fields.AddNumberAsync("Amount", new FieldNumberOptions());
        await AddChoiceAsync(added, "Stage");

        var updated = await AddListAsync(site, Updated);
        await updated.Fields.AddTextAsync("Side", new FieldTextOptions());
        await updated.Fields.AddNumberAsync("Number", new FieldNumberOptions());
        await updated.Fields.AddNumberAsync("Amount", new FieldNumberOptions());
        await AddChoiceAsync(updated, "Stage");
        foreach (var side in new[] { Sides.New, Sides.Kept, Sides.Library })
        {
            await FillAsync(site, updated, MostUpdated, i => new() { ["Title"] = $"Item {i}", ["Side"] = side, ["Number"] = i, ["Amount"] = -1, ["Stage"] = Choice(0) });
        }
    }

    /// <summary>One of the choices, and another for the number after.</summary>
    public static string Choice(int number) => Choices[number % Choices.Length];

    private static async Task MakeWideAsync(PnPContext site)
    {
        var wide = await AddListAsync(site, Wide);
        var numbers = Enumerable.Range(1, 10).ToList();
        foreach (var n in numbers)
        {
            await wide.Fields.AddTextAsync($"Text{n}", new FieldTextOptions());
            await wide.Fields.AddNumberAsync($"Number{n}", new FieldNumberOptions());
            await wide.Fields.AddDateTimeAsync($"Date{n}", new FieldDateTimeOptions { DisplayFormat = DateTimeFieldFormatType.DateTime });
            await AddChoiceAsync(wide, $"Choice{n}");
        }

        var start = new DateTime(2026, 1, 1, 12, 0, 0, DateTimeKind.Utc);
        await FillAsync(site, wide, WideCount, i =>
        {
            var values = new Dictionary<string, object> { ["Title"] = $"Wide {i}" };
            foreach (var n in numbers)
            {
                values[$"Text{n}"] = $"Text {n} of item {i}";
                values[$"Number{n}"] = i * n;
                values[$"Date{n}"] = start.AddDays(n).AddMinutes(i);
                values[$"Choice{n}"] = Choice(i + n);
            }

            return values;
        });
    }

    private static async Task<IList> AddListAsync(PnPContext site, string url)
    {
        var title = url["Lists/".Length..];
        await site.Web.Lists.AddAsync(title, ListTemplateType.GenericList);
        return await site.Web.Lists.GetByTitleAsync(title, l => l.Id, l => l.Title);
    }

    private static Task<IField> AddChoiceAsync(IList list, string name) =>
        list.Fields.AddChoiceAsync(name, new FieldChoiceOptions { Choices = Choices, FillInChoice = false });

    private static async Task FillAsync(PnPContext site, IList list, int count, Func<int, Dictionary<string, object>> values)
    {
        var batch = site.NewBatch();
        foreach (var i in Enumerable.Range(1, count))
        {
            await list.Items.AddBatchAsync(batch, values(i));
        }

        await site.ExecuteAsync(batch);
    }
}
