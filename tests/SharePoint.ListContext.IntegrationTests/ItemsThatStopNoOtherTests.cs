using System.Globalization;
using Microsoft.Extensions.DependencyInjection;
using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.IntegrationTests;

/// <summary>A message as anybody may send it through a form, about a part by its number.</summary>
public sealed class ItMessage
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public string? Notes { get; set; }
    public string? Stage { get; set; }
    public DateTime? Due { get; set; }
    public string? PartNumber { get; set; }
    public ItSparePart? Part { get; set; }
}

/// <summary>What a message is about.</summary>
public sealed class ItSparePart
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public string? Number { get; set; }
    public double? Price { get; set; }
}

public sealed class ItMessagesContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<ItMessage> Messages { get; set; } = null!;
    public ListSet<ItSparePart> Parts { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model)
    {
        model.Entity<ItSparePart>().ToList("Lists/ItSpareParts").InSiteRole("CustomerSite");
        model.Entity<ItMessage>().ToList("Lists/ItMessages").InSiteRole("CustomerSite").HasOne(m => m.Part).ViaKey(m => m.PartNumber, p => p.Number);
    }
}

/// <summary>Items with a text that PnP.Core takes for a date or a GUID, and with a key that no request can carry, beside others. On Lists of their own on customer Site 1.</summary>
[Collection(CrossSitesCollection.Name)]
public sealed class ItemsThatStopNoOtherTests(CrossSites sites, ITestOutputHelper output) : IAsyncLifetime
{
    private static readonly string[] Texts = ["Chairs", "/Date(tbd)/", "/Date(0)/", "/Guid(d3ae298e-4ef5-489e-a572-26fa66dbc454)/"];

    private readonly Tenant _tenant = new(output, services => services.AddListContext<ItMessagesContext>());

    /// <summary>Makes the Lists for the first of the tests.</summary>
    public async Task InitializeAsync()
    {
        using var site = await _tenant.PnPContextAsync(sites.Customer1);
        if (await site.Web.Lists.GetByTitleAsync("ItMessages") is not null)
        {
            return;
        }

        var parts = await site.Web.Lists.AddAsync("ItSpareParts", ListTemplateType.GenericList);
        await parts.Fields.AddTextAsync("Number", new FieldTextOptions());
        await parts.Fields.AddNumberAsync("Price", new FieldNumberOptions());
        var messages = await site.Web.Lists.AddAsync("ItMessages", ListTemplateType.GenericList);
        await messages.Fields.AddMultilineTextAsync("Notes", new FieldMultilineTextOptions());
        await messages.Fields.AddChoiceAsync("Stage", new FieldChoiceOptions { Choices = Texts, FillInChoice = false });
        await messages.Fields.AddDateTimeAsync("Due", new FieldDateTimeOptions { DisplayFormat = DateTimeFieldFormatType.DateTime });
        await messages.Fields.AddTextAsync("PartNumber", new FieldTextOptions());
    }

    public async Task DisposeAsync() => await _tenant.DisposeAsync();

    [TenantFact]
    public async Task A_text_that_looks_like_a_date_or_a_GUID_is_read_as_it_is()
    {
        var due = new DateTime(2026, 12, 28, 10, 30, 0, DateTimeKind.Utc);
        await using var context = Context();
        context.Messages.AddRange(Texts.Select(text => new ItMessage { Title = text, Notes = text, Stage = text, Due = due }));
        await context.SaveChangesAsync();

        var found = await context.Messages.Where(m => m.Due == due).OrderBy(m => m.Id).ToListAsync();

        Assert.Equal(Texts, found.Select(m => m.Title));
        Assert.Equal(Texts, found.Select(m => m.Notes));
        Assert.Equal(Texts, found.Select(m => m.Stage));
        Assert.All(found, message => Assert.Equal(due, message.Due));
    }

    /// <summary>Nobody had tried whether SharePoint keeps the character: the output says so. If it does not, the key is one like any other.</summary>
    [TenantFact]
    public async Task A_key_that_no_request_can_carry_leads_to_nothing_and_stops_no_other_item()
    {
        string[] numbers = ["P-1", "P-\u000B2", "P-3"];
        await using var context = Context();
        context.Parts.AddRange(numbers.Select(number => new ItSparePart { Title = "a part", Number = number, Price = 5 }));
        context.Messages.AddRange(numbers.Select(number => new ItMessage { Title = "about a part", PartNumber = number }));
        await context.SaveChangesAsync();

        var all = await context.Messages.Where(m => m.Title == "about a part").Include(m => m.Part).OrderBy(m => m.Id).ToListAsync();
        var filtered = await context.Messages.Where(m => m.Part!.Price == 5).ToListAsync();

        var isKept = all[1].PartNumber!.Contains('\u000B', StringComparison.Ordinal);
        output.WriteLine($"SharePoint keeps U+000B: {isKept}. The number is {string.Join(' ', all[1].PartNumber!.Select(c => ((int)c).ToString("X4", CultureInfo.InvariantCulture)))}.");
        Assert.Equal([true, !isKept, true], all.Select(m => m.Part is not null));
        Assert.Equal(all.Where(m => m.Part is not null).Select(m => m.Id), filtered.Select(m => m.Id).Order());
    }

    private ItMessagesContext Context() => _tenant.Context<ItMessagesContext>(bind => bind.BindSiteRole("CustomerSite", sites.Customer1));
}
