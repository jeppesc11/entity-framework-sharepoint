using Microsoft.Extensions.DependencyInjection;
using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.IntegrationTests;

/// <summary>An event of ItEvents, a calendar.</summary>
public sealed class ItEvent
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public DateTime? EventDate { get; set; }
}

public sealed class ItEventsContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<ItEvent> Events { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model) => model.Entity<ItEvent>().ToList("Lists/ItEvents").InSiteRole("CustomerSite");
}

/// <summary>What the guides say of an event that recurs, on a calendar of its own on customer Site 1.</summary>
[Collection(CrossSitesCollection.Name)]
public sealed class RecurringEventTests(CrossSites sites, ITestOutputHelper output) : IAsyncLifetime
{
    /// <summary>The events of this month, each date of one that recurs by itself if SharePoint gives them.</summary>
    private const string ThisMonth = """
        <View>
          <Query>
            <Where>
              <DateRangesOverlap>
                <FieldRef Name="EventDate" /><FieldRef Name="EndDate" /><FieldRef Name="RecurrenceID" /><Value Type="DateTime"><Month /></Value>
              </DateRangesOverlap>
            </Where>
          </Query>
          <ViewFields><FieldRef Name="ID" /><FieldRef Name="fRecurrence" /></ViewFields>
          <QueryOptions><ExpandRecurrence>TRUE</ExpandRecurrence></QueryOptions>
          <RowLimit Paged="TRUE">100</RowLimit>
        </View>
        """;

    private readonly Tenant _tenant = new(output, services => services.AddListContext<ItEventsContext>(options => options.BindSiteRole("CustomerSite", sites.Customer1)));

    public Task InitializeAsync() => Task.CompletedTask;

    public async Task DisposeAsync() => await _tenant.DisposeAsync();

    [TenantFact]
    public async Task An_event_that_recurs_is_one_item_and_what_CAML_finds_of_it_has_the_id_of_the_series()
    {
        using var site = await _tenant.PnPContextAsync(sites.Customer1);
        var calendar = await site.Web.Lists.AddAsync("ItEvents", ListTemplateType.Events);
        var start = DateTime.UtcNow.Date.AddHours(9);
        await calendar.Items.AddAsync(new Dictionary<string, object>
        {
            ["Title"] = "Stand-up",
            ["EventDate"] = start,
            ["EndDate"] = start.AddDays(2).AddMinutes(15),
            ["Duration"] = 15 * 60,
            ["EventType"] = 1,
            ["fRecurrence"] = true,
            ["RecurrenceData"] =
                "<recurrence><rule><firstDayOfWeek>mo</firstDayOfWeek><repeat><daily dayFrequency=\"1\" /></repeat><repeatInstances>3</repeatInstances></rule></recurrence>",
        });

        var rows = (await calendar.LoadItemsByCamlQueryViaCsomAsync(new CamlQueryOptions { ViewXml = ThisMonth })).Items.ToList();
        output.WriteLine($"SharePoint gave {rows.Count} rows.");
        Assert.NotEmpty(rows);
        Assert.All(rows, row => Assert.Equal((1, true), (row.Id, row["fRecurrence"])));

        await using var context = _tenant.Context<ItEventsContext>();
        var ids = rows.Select(row => row.Id).ToList();
        Assert.Equal("Stand-up", Assert.Single(await context.Events.Where(e => ids.Contains(e.Id)).ToListAsync()).Title);
        Assert.Single(await context.Events.ToListAsync());
    }
}
