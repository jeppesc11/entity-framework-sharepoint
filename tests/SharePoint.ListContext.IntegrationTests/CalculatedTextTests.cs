using System.Linq.Expressions;
using Microsoft.Extensions.DependencyInjection;
using PnP.Core.Model.SharePoint;
using PnP.Core.Services;

namespace SharePoint.Lists.IntegrationTests;

/// <summary>An item with a calculated column of text, whose formula gives whatever the kind says.</summary>
public sealed class ItResult
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public string? Kind { get; set; }
    public string? Word { get; set; }
    public double? Number { get; set; }
    public string? Given { get; set; }
}

/// <summary>An item with two calculated columns of numbers, made of the same text. The formula of the first gives a text.</summary>
public sealed class ItCoded
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public string? Code { get; set; }
    public double? AsText { get; set; }
    public double? AsNumber { get; set; }
}

/// <summary>An item that points at a result, by its id and by what the formula gives.</summary>
public sealed class ItUse
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public int? ResultId { get; set; }
    public ItResult? Result { get; set; }
    public string? Key { get; set; }
    public ItResult? ByKey { get; set; }
    public double? Count { get; set; }

    /// <summary>The count, or nothing, as a formula of text gives it.</summary>
    public string? Own { get; set; }
    public ItResult? ByOwn { get; set; }
}

public sealed class ItResultsContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<ItResult> Results { get; set; } = null!;
    public ListSet<ItUse> Uses { get; set; } = null!;
    public ListSet<ItCoded> Coded { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model)
    {
        model.Entity<ItResult>().ToList("Lists/ItResults").InSiteRole("CustomerSite").HasReadOnlyColumn(r => r.Given);
        model.Entity<ItCoded>().ToList("Lists/ItCoded").InSiteRole("CustomerSite").HasReadOnlyColumn(c => c.AsText).HasReadOnlyColumn(c => c.AsNumber);
        model.Entity<ItUse>().ToList("Lists/ItUses").InSiteRole("CustomerSite")
            .HasOne(u => u.Result).ViaLookup("Result", u => u.ResultId)
            .HasOne(u => u.ByKey).ViaKey(u => u.Key, r => r.Given)
            .HasOne(u => u.ByOwn).ViaKey(u => u.Own, r => r.Given)
            .HasReadOnlyColumn(u => u.Own);
    }
}

/// <summary>
/// A calculated column of text whose formula gives texts, numbers, yes and no, nothing, and an error, on Lists of their own on customer Site 1. The unit tests of the same name have
/// SharePoint answer as it does here.
/// </summary>
/// <remarks>The guide to scaffolding counts on them.</remarks>
[Collection(CrossSitesCollection.Name)]
public sealed class CalculatedTextTests(CrossSites sites, ITestOutputHelper output) : IAsyncLifetime
{
    private const string Formula = "=IF([Kind]=\"text\",[Word],IF([Kind]=\"number\",[Number],IF([Kind]=\"yes\",TRUE,IF([Kind]=\"no\",FALSE,IF([Kind]=\"nothing\",\"\",1/[Number])))))";

    /// <summary>The items, whose ids are their places from 1, and what the property has of each. The formula fails for the last.</summary>
    private static readonly (string Kind, object? Value, string? Read)[] Given =
    [
        ("text", "red", "red"), ("nothing", null, null), ("number", 2.5, "2.5"), ("text", "2.5", "2.5"), ("number", 0d, "0"), ("text", "0", "0"), ("yes", null, "1"), ("no", null, "0"), ("text", "1", "1"),
        ("number", 1d, "1"), ("number", -4d, "-4"), ("number", 1e17, "1E+17"), ("text", "1E+17", "1E+17"), ("number", 0.001, "0.001"), ("text", "blue 2", "blue 2"), ("number", 2026d, "2026"), ("fails", 0d, null),
    ];

    private static readonly string[] Several = ["red", "2.5", "0", "nothing"];
    private static readonly string?[] SeveralOrNone = ["1", "1E+17", null];

    private static readonly IReadOnlyList<Expression<Func<ItResult, bool>>> Conditions =
    [
        r => r.Given == "blue 2", r => r.Given != "blue 2", r => r.Given == "2.5", r => r.Given != "2.5", r => r.Given == "0", r => r.Given != "0", r => r.Given == "1", r => r.Given != "1",
        r => r.Given == "-4", r => r.Given == "1E+17", r => r.Given != "1E+17", r => r.Given == "0.001", r => r.Given == "2.50", r => r.Given == "100000000000000000", r => r.Given == null, r => r.Given != null,
        r => Several.Contains(r.Given), r => !Several.Contains(r.Given), r => SeveralOrNone.Contains(r.Given), r => !SeveralOrNone.Contains(r.Given), r => r.Given != "2026" && r.Given != "red",
    ];

    private static Task? _lists;

    private readonly Tenant _tenant = new(output, services => services
        .AddListContext<ItResultsContext>(options => options.BindSiteRole("CustomerSite", sites.Customer1)));

    /// <summary>Makes the Lists for the first of the tests. If it cannot, every one of them says why.</summary>
    public Task InitializeAsync() => _lists ??= AddListsAsync();

    public async Task DisposeAsync() => await _tenant.DisposeAsync();

    [TenantFact]
    public async Task What_a_formula_gives_is_read_as_text_directly_and_through_a_lookup()
    {
        await using var context = _tenant.Context<ItResultsContext>();
        await context.ValidateModelAsync();

        Assert.Equal(Given.Select(one => one.Read), (await context.Results.OrderBy(r => r.Id).ToListAsync()).Select(r => r.Given));
        Assert.Equal(Given.Select(one => one.Read), (await context.Uses.Include(u => u.Result).OrderBy(u => u.Id).ToListAsync()).Select(u => u.Result!.Given));
        Assert.Equal(Given.Select(one => one.Read), await context.Uses.OrderBy(u => u.Id).Select(u => u.Result!.Given).ToListAsync());
    }

    [TenantFact]
    public async Task An_item_is_found_by_the_text_that_its_property_has_directly_and_through_a_lookup()
    {
        await using var context = _tenant.Context<ItResultsContext>();
        var others = Given[..^1].Select((one, i) => new ItResult { Id = i + 1, Given = one.Read }).ToList();
        foreach (var condition in Conditions)
        {
            var isMet = condition.Compile();
            var meant = string.Join(' ', others.Where(isMet).Select(r => r.Id));
            var use = Expression.Parameter(typeof(ItUse), "u");
            var ofResult = Expression.Lambda<Func<ItUse, bool>>(new Replaced(condition.Parameters[0], Expression.Property(use, nameof(ItUse.Result))).Visit(condition.Body), use);

            var direct = await context.Results.Where(condition).Where(r => r.Id < Given.Length).Select(r => r.Id).ToListAsync();
            var related = await context.Uses.Where(ofResult).Where(u => u.Id < Given.Length).Select(u => u.Id).ToListAsync();

            Assert.Equal((condition.ToString(), meant, meant), (condition.ToString(), string.Join(' ', direct.Order()), string.Join(' ', related.Order())));
        }
    }

    /// <summary>As the guide says of one whose formula fails, of a part of a text, and of an order.</summary>
    [TenantFact]
    public async Task What_the_guide_says_that_SharePoint_cannot_be_asked_is_so()
    {
        await using var context = _tenant.Context<ItResultsContext>();
        var fails = Given.Length;

        Assert.Contains(fails, await IdsAsync(context.Results.Where(r => r.Given != null)));
        Assert.Contains(fails, await IdsAsync(context.Results.Where(r => r.Given != "red")));
        Assert.DoesNotContain(fails, await IdsAsync(context.Results.Where(r => r.Given != "2.5")));
        Assert.DoesNotContain(fails, await IdsAsync(context.Results.Where(r => r.Given == null)));

        // The number 2026 is not found by a part of it, and nor is 2.5, but the text "2.5" is.
        Assert.Empty(await IdsAsync(context.Results.Where(r => r.Given!.StartsWith("202"))));
        Assert.Equal([4], await IdsAsync(context.Results.Where(r => r.Given!.Contains(".5"))));

        var ordered = await context.Results.Where(r => r.Kind == "text" || r.Kind == "number").OrderBy(r => r.Given).ToListAsync();
        Assert.Equal([.. Enumerable.Repeat("text", ordered.Count(r => r.Kind == "text")), .. Enumerable.Repeat("number", ordered.Count(r => r.Kind == "number"))], ordered.Select(r => r.Kind));
    }

    [TenantFact]
    public async Task A_key_that_a_formula_gives_leads_to_the_item_also_where_it_is_a_number()
    {
        await using var context = _tenant.Context<ItResultsContext>();

        var uses = await context.Uses.Where(u => u.Key != null).Include(u => u.ByKey).OrderBy(u => u.Id).ToListAsync();

        Assert.Equal([("red", 1), ("2026", 16)], uses.Select(u => (u.Key, u.ByKey?.Id ?? 0)));
        Assert.Equal([uses[1].Id], await context.Uses.Where(u => u.ByKey!.Number == 2026).Select(u => u.Id).ToListAsync());

        // Here a formula gives the key on both Lists, as a number on both.
        var own = Assert.Single(await context.Uses.Where(u => u.ByOwn!.Number == 2026).Include(u => u.ByOwn).ToListAsync());
        Assert.Equal(("2026", 16), (own.Own, own.ByOwn!.Id));
    }

    [TenantFact]
    public async Task A_number_that_a_formula_gives_as_a_text_is_read_and_found_by_no_number_until_the_formula_gives_one()
    {
        await using var context = _tenant.Context<ItResultsContext>();

        var coded = Assert.Single(await context.Coded.ToListAsync());

        Assert.Equal(("2026-17", 2026, 2026), (coded.Code, coded.AsText, coded.AsNumber));
        Assert.Empty(await context.Coded.Where(c => c.AsText == 2026 || c.AsText > 2000 || c.AsText != 5).ToListAsync());
        Assert.Single(await context.Coded.Where(c => c.AsNumber == 2026 && c.AsNumber > 2000 && c.AsNumber != 5).ToListAsync());
    }

    private static async Task<List<int>> IdsAsync(IListQueryable<ItResult> query) => await query.OrderBy(r => r.Id).Select(r => r.Id).ToListAsync();

    private async Task AddListsAsync()
    {
        using (var site = await _tenant.PnPContextAsync(sites.Customer1))
        {
            var results = await site.Web.Lists.AddAsync("ItResults", ListTemplateType.GenericList);
            await results.Fields.AddTextAsync("Kind", new FieldTextOptions());
            await results.Fields.AddTextAsync("Word", new FieldTextOptions());
            await results.Fields.AddNumberAsync("Number", new FieldNumberOptions());
            await results.Fields.AddCalculatedAsync("Given", new FieldCalculatedOptions { Formula = Formula, OutputType = FieldType.Text });
            var uses = await site.Web.Lists.AddAsync("ItUses", ListTemplateType.GenericList);
            await uses.Fields.AddTextAsync("Key", new FieldTextOptions());
            await uses.Fields.AddNumberAsync("Count", new FieldNumberOptions());
            await uses.Fields.AddCalculatedAsync("Own", new FieldCalculatedOptions { Formula = "=IF(ISBLANK([Count]),\"\",[Count])", OutputType = FieldType.Text });
            await uses.Fields.AddLookupAsync("Result", new FieldLookupOptions { LookupListId = results.Id, LookupFieldName = "Title" });
            var coded = await site.Web.Lists.AddAsync("ItCoded", ListTemplateType.GenericList);
            await coded.Fields.AddTextAsync("Code", new FieldTextOptions());
            await coded.Fields.AddCalculatedAsync("AsText", new FieldCalculatedOptions { Formula = "=LEFT([Code],4)", OutputType = FieldType.Number });
            await coded.Fields.AddCalculatedAsync("AsNumber", new FieldCalculatedOptions { Formula = "=VALUE(LEFT([Code],4))", OutputType = FieldType.Number });
        }

        await using var context = _tenant.Context<ItResultsContext>();
        var added = Given.Select((one, i) => new ItResult { Title = $"Result {i + 1}", Kind = one.Kind, Word = one.Value as string, Number = one.Value as double? }).ToList();
        context.Results.AddRange(added);
        context.Coded.Add(new ItCoded { Title = "Coded", Code = "2026-17" });
        await context.SaveChangesAsync();
        context.Uses.AddRange(added.Select((result, i) => new ItUse { Title = $"Use {i + 1}", ResultId = result.Id, Key = Given[i].Read is "red" or "2026" ? Given[i].Read : null, Count = Given[i].Read is "2026" ? 2026 : null }));
        await context.SaveChangesAsync();
    }

    private sealed class Replaced(ParameterExpression parameter, Expression by) : ExpressionVisitor
    {
        protected override Expression VisitParameter(ParameterExpression node) => node == parameter ? by : base.VisitParameter(node);
    }
}
