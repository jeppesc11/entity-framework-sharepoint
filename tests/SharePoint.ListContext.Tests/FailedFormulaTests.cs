using Microsoft.Extensions.Logging;
using PnP.Core.Model.SharePoint;
using SharePoint.Lists.Gateway;
using static SharePoint.Lists.Tests.Relations;

namespace SharePoint.Lists.Tests;

/// <summary>
/// Calculated columns whose formula fails for an item, as one that divides by nothing does. Whoever may write an item can make it so, and the others are read all the same: it has no
/// value there, and the log says so.
/// </summary>
public sealed class FailedFormulaTests
{
    private const string SiteUrl = "https://contoso.sharepoint.com/sites/customer-1";
    private static readonly FailedFormula Failed = new();

    private readonly RecordingLoggerProvider _log = new();
    private readonly FakeSharePointGateway _gateway = new();
    private readonly FakeSharePointGateway.FakeList _parts;
    private readonly FakeSharePointGateway.FakeList _kits;

    public FailedFormulaTests()
    {
        _parts = _gateway.AddList(SiteUrl, "Lists/Parts")
            .Column("Title", FieldType.Text)
            .Column("UnitPrice", FieldType.Calculated)
            .Column("Label", FieldType.Calculated)
            .Row(1, ("Title", "Leg"), ("UnitPrice", 2.5), ("Label", "P-1"))
            .Row(2, ("Title", "Top"), ("UnitPrice", Failed), ("Label", Failed))
            .Row(3, ("Title", "Bolt"), ("UnitPrice", Failed), ("Label", "P-3"));
        _kits = _gateway.AddList(SiteUrl, "Lists/Kits")
            .Column("Title", FieldType.Text)
            .Column("Part", FieldType.Lookup)
            .Column("PartLabel", FieldType.Text);
    }

    private IEnumerable<string> Warnings =>
        _log.Entries.Where(entry => entry is { Level: LogLevel.Warning, Category: "SharePoint.Lists.Query" }).Select(entry => entry.Message);

    [Fact]
    public async Task The_items_are_read_with_null_and_the_log_says_so_once_for_each_column()
    {
        await using var context = Open();
        _parts.PageSize = 1;

        var parts = await context.Parts.ToListAsync();

        Assert.Equal([(2.5, "P-1"), (null, null), (null, "P-3")], parts.Select(p => (p.UnitPrice, p.Label)));
        Assert.Equal([WarningOf("UnitPrice", items: 2, first: 2), WarningOf("Label", items: 1, first: 2)], Warnings);
    }

    [Fact]
    public async Task A_Select_finds_nothing_there()
    {
        await using var context = Open();

        Assert.Equal([5, null, null], await context.Parts.Select(p => p.UnitPrice * 2).ToListAsync());
        Assert.Equal<string?>(["p-1", null, "p-3"], await context.Parts.Select(p => p.Label!.ToLower()).ToListAsync());
    }

    [Fact]
    public async Task A_query_that_does_not_read_the_column_says_nothing_of_it()
    {
        await using var context = Open();

        Assert.Equal(["Leg", "Top", "Bolt"], await context.Parts.Select(p => p.Title).ToListAsync());
        Assert.Empty(Warnings);
    }

    [Fact]
    public async Task A_related_item_is_read_with_null_too()
    {
        _kits
            .Row(7, ("Title", "Table"), ("Part", Lookup(2)), ("Part_Title", new Projected(2, "Top")))
            .Row(8, ("Title", "Desk"), ("Part", Lookup(2)), ("Part_Title", new Projected(2, "Top")));
        await using var context = Open();

        var kits = await context.Kits.Include(k => k.Part).ToListAsync();
        Assert.Equal([("Top", null, null), ("Top", null, null)], kits.Select(k => (k.Part!.Title, k.Part.UnitPrice, k.Part.Label)));
        Assert.Equal([WarningOf("UnitPrice", items: 1, first: 2), WarningOf("Label", items: 1, first: 2)], Warnings);

        Assert.Equal([(null, null), (null, null)], (await context.Kits.Select(k => new { k.Part!.UnitPrice, k.Part.Label }).ToListAsync()).Select(k => (k.UnitPrice, k.Label)));
    }

    [Fact]
    public async Task An_item_whose_key_fails_is_led_to_by_none()
    {
        _kits.Row(7, ("Title", "Table"), ("PartLabel", "P-1")).Row(8, ("Title", "Desk"), ("PartLabel", "P-2"));
        await using var context = Open();

        var included = await context.Kits.Include(k => k.Labelled).ToListAsync();
        Assert.Equal(["Leg", null], included.Select(k => k.Labelled?.Title));

        await context.Kits.Where(k => k.Labelled!.Title!.StartsWith("L")).ToListAsync();
        var filter = _gateway.CamlRequests.Last().ViewXml;
        Assert.Contains("P-3", filter);
        Assert.DoesNotContain(nameof(FailedFormula), filter);
        Assert.Contains(WarningOf("Label", items: 1, first: 2), Warnings);
    }

    /// <summary>An <c>In</c> with texts finds no number, though the property of the part has it as text.</summary>
    [Fact]
    public async Task A_key_that_a_formula_gives_is_asked_for_as_a_number_too_if_it_reads_as_one()
    {
        _parts.Row(4, ("Title", "Foot"), ("UnitPrice", 1d), ("Label", 12d));
        _kits.Row(7, ("Title", "Table"), ("PartLabel", "P-1")).Row(8, ("Title", "Desk"), ("PartLabel", "12"));
        await using var context = Open();

        var included = await context.Kits.Include(k => k.Labelled).ToListAsync();

        Assert.Equal(["Leg", "Foot"], included.Select(k => k.Labelled?.Title));
        Assert.Contains(
            """<Or><In><FieldRef Name="Label" /><Values><Value Type="Text">P-1</Value><Value Type="Text">12</Value></Values></In>""" +
            """<Eq><FieldRef Name="Label" /><Value Type="Number">12</Value></Eq></Or>""",
            _gateway.CamlRequests.Last().ViewXml);
    }

    [Fact]
    public async Task A_filter_across_a_key_that_a_formula_gives_on_both_Lists_goes_by_the_text_that_the_properties_have()
    {
        _parts.Row(4, ("Title", "Leg"), ("UnitPrice", 1d), ("Label", 12d));
        _kits.Columns.RemoveAll(column => column.InternalName == "PartLabel");
        _kits.Column("PartLabel", FieldType.Calculated).Row(7, ("Title", "Table"), ("PartLabel", "P-1")).Row(8, ("Title", "Desk"), ("PartLabel", 12d)).Row(9, ("Title", "Chair"), ("PartLabel", 13d));
        await using var context = Open();

        var found = await context.Kits.Where(k => k.Labelled!.Title == "Leg").ToListAsync();

        Assert.Equal([("Table", "P-1"), ("Desk", "12")], found.Select(k => (k.Title, k.PartLabel)));
    }

    /// <summary>Each may be asked for as a text and as a number, and SharePoint takes some 1,500 values in one query.</summary>
    [Fact]
    public async Task An_ordered_query_takes_half_as_many_keys_that_a_formula_gives()
    {
        for (var i = 1; i <= 751; i++)
        {
            _parts.Row(1000 + i, ("Title", "Bolt"), ("UnitPrice", 1d), ("Label", (double)(1000 + i)));
        }

        _kits.Columns.RemoveAll(column => column.InternalName == "PartLabel");
        _kits.Column("PartLabel", FieldType.Calculated);
        await using var context = Open();

        var error = await Assert.ThrowsAsync<NotSupportedException>(() => context.Kits.Where(k => k.Labelled!.UnitPrice == 1).OrderBy(k => k.Title).ToListAsync());

        Assert.Contains("more than the 750 one request carries then", error.Message);
        await context.Kits.Where(k => k.Labelled!.UnitPrice == 1).ToListAsync();
        Assert.All(_gateway.CamlRequests, request => Assert.InRange(request.ViewXml.Split("<Value ").Length - 1, 0, 1500));
    }

    [Fact]
    public async Task A_property_that_cannot_hold_null_fails_as_for_an_empty_column_and_the_error_says_why()
    {
        await using var context = Open();

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.Priced.ToListAsync());

        Assert.Equal(
            $"The formula of column 'UnitPrice' fails for item 2 in List Lists/Parts on Site {new Uri(SiteUrl)}, so it has no value there, but property 'PricedPart.UnitPrice' of type Double " +
            "cannot hold null. Make the property nullable.",
            error.Message);
    }

    /// <summary>As SharePoint answers (verified on a tenant), and PnP.Core hands it on.</summary>
    [Theory]
    [InlineData(0)]
    [InlineData(1280)]
    public async Task What_SharePoint_answers_for_a_formula_that_fails_is_known(int code)
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        sharePoint.Items =
            $$"""{"_ObjectType_":"SP.ListItem","Id":1,"Title":{"_ObjectType_":"SP.FieldCalculatedErrorValue","ErrorMessage":{{code}}},"Amount":{"_ObjectType_":"SP.FieldCalculatedErrorValue","ErrorMessage":{{code}}},"owshiddenversion":3}""";
        await using var context = sharePoint.CreateListContext();

        var note = Assert.Single(await context.Notes.ToListAsync());

        Assert.Equal((null, null), (note.Title, note.Amount));
    }

    private static string WarningOf(string column, int items, int first) =>
        $"The formula of column '{column}' in List Lists/Parts on Site {new Uri(SiteUrl)} fails for {items} of the items that a query has read, the first of them item {first}. " +
        "They were read as if it were empty. Correct the items, or the formula.";

    private PartsContext Open() => new(new ListContextOptions()
        .BindSiteRole("CustomerSite", new Uri(SiteUrl))
        .UseGateway(_gateway)
        .UseLoggerFactory(LoggerFactory.Create(logging => logging.AddProvider(_log).SetMinimumLevel(LogLevel.Debug))));

    public sealed class Part
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public double? UnitPrice { get; set; }
        public string? Label { get; set; }
    }

    public sealed class PricedPart
    {
        public int Id { get; set; }
        public double UnitPrice { get; set; }
    }

    public sealed class Kit
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public Part? Part { get; set; }
        public string? PartLabel { get; set; }
        public Part? Labelled { get; set; }
    }

    private sealed class PartsContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Part> Parts { get; set; } = null!;
        public ListSet<PricedPart> Priced { get; set; } = null!;
        public ListSet<Kit> Kits { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model)
        {
            model.Entity<Part>().ToList("Lists/Parts").InSiteRole("CustomerSite");
            model.Entity<PricedPart>().ToList("Lists/Parts").InSiteRole("CustomerSite");
            model.Entity<Kit>().ToList("Lists/Kits").InSiteRole("CustomerSite")
                .HasOne(k => k.Part).ViaLookup("Part")
                .HasOne(k => k.Labelled).ViaKey(k => k.PartLabel, p => p.Label);
        }
    }
}
