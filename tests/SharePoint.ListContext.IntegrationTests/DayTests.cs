using System.Globalization;
using System.Text.Json;
using Microsoft.Extensions.DependencyInjection;
using PnP.Core.Model.SharePoint;
using PnP.Core.Services;
using SharePoint.Lists.Gateway;

namespace SharePoint.Lists.IntegrationTests;

/// <summary>An item of ItDays: the same date-only column, on Sites in different time zones.</summary>
public sealed class ItDay
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public DateOnly? Day { get; set; }
    public int? AfterId { get; set; }
    public ItDay? After { get; set; }
}

public sealed class ItDaysContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<ItDay> Days { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model) =>
        model.Entity<ItDay>().ToList("Lists/ItDays").InSiteRole("CustomerSite").HasOne(d => d.After).ViaLookup("After");
}

/// <summary>Date-only columns as days, on customer Site 1, in Pacific Time, and customer Site 2, in Auckland, which fill one Site Role.</summary>
[Collection(CrossSitesCollection.Name)]
public sealed class DayTests(CrossSites sites, ITestOutputHelper output) : IAsyncLifetime
{
    private readonly Tenant _tenant = new(output, services => services.AddListContext<ItDaysContext>());

    public Task InitializeAsync() => Task.CompletedTask;

    public async Task DisposeAsync() => await _tenant.DisposeAsync();

    [TenantFact]
    public async Task Days_are_the_ones_SharePoint_shows_on_Sites_in_different_time_zones_in_winter_and_in_summer()
    {
        // Every day around the four changes to and from summer time, and one in the middle of each season.
        DateOnly[] days =
        [
            new(2026, 1, 15), new(2026, 3, 7), new(2026, 3, 8), new(2026, 3, 9), new(2026, 4, 4), new(2026, 4, 5), new(2026, 4, 6), new(2026, 6, 15),
            new(2026, 9, 26), new(2026, 9, 27), new(2026, 9, 28), new(2026, 10, 31), new(2026, 11, 1), new(2026, 11, 2),
        ];
        foreach (var site in new[] { sites.Customer1, sites.Customer2 })
        {
            using var pnp = await _tenant.PnPContextAsync(site);
            var list = await pnp.Web.Lists.AddAsync("ItDays", ListTemplateType.GenericList);
            await list.Fields.AddDateTimeAsync("Day", new FieldDateTimeOptions { DisplayFormat = DateTimeFieldFormatType.DateOnly });
            await list.Fields.AddLookupAsync("After", new FieldLookupOptions { LookupListId = list.Id, LookupFieldName = "Title" });

            await using var context = _tenant.Context<ItDaysContext>(s => s.BindSiteRole("CustomerSite", site));
            await context.ValidateModelAsync();
            context.Days.AddRange(days.Select((day, i) => new ItDay { Title = Text(day), Day = day, AfterId = i == 0 ? null : i }));
            context.Days.Add(new ItDay { Title = "none" });
            await context.SaveChangesAsync();

            // As text, the way SharePoint shows them: in the Site's own language.
            var shown = await GetAsync(pnp, $"_api/web/lists(guid'{list.Id}')/items?$select=Id,Title,Day,FieldValuesAsText/Day&$expand=FieldValuesAsText");
            var culture = CultureInfo.GetCultureInfo(site == sites.Customer2 ? "da-DK" : "en-US");
            foreach (var item in shown)
            {
                var text = item.GetProperty("FieldValuesAsText").TryGetProperty("Day", out var day) ? day.GetString() : null;
                Assert.Equal(item.GetProperty("Title").GetString(), string.IsNullOrEmpty(text) ? "none" : Text(DateOnly.Parse(text, culture)));
            }

            // Other instants of a day, as an application that knows nothing of time zones may have stored.
            foreach (var (instant, day) in site == sites.Customer1
                         ? new[] { ("2026-06-15T07:00:00Z", 15), ("2026-06-16T06:59:59Z", 15), ("2026-06-16T07:00:00Z", 16) }
                         : [("2026-06-14T12:00:00Z", 15), ("2026-06-15T11:59:59Z", 15), ("2026-06-15T12:00:00Z", 16)])
            {
                await list.Items.AddAsync(new Dictionary<string, object>
                {
                    ["Title"] = Text(new DateOnly(2026, 6, day)),
                    ["Day"] = DateTime.Parse(instant, CultureInfo.InvariantCulture, DateTimeStyles.AdjustToUniversal),
                });
            }

            var read = await context.Days.ToListAsync();
            Assert.Equal(days.Length + 4, read.Count);
            Assert.All(read, item => Assert.Equal(item.Title, item.Day is { } day ? Text(day) : "none"));

            foreach (var day in days)
            {
                await SameAsync(d => d.Day == day, d => d == day);
                await SameAsync(d => d.Day != day, d => d != day);
                await SameAsync(d => d.Day < day, d => d < day);
                await SameAsync(d => d.Day <= day, d => d <= day);
                await SameAsync(d => d.Day > day, d => d > day);
                await SameAsync(d => d.Day >= day, d => d >= day);
            }

            DateOnly[] two = [new(2026, 3, 8), new(2026, 6, 15)];
            await SameAsync(d => two.Contains(d.Day!.Value), d => d is { } day && two.Contains(day));
            await SameAsync(d => d.Day == null, d => d is null);

            // On a related column, and through a join.
            var after = await context.Days.Include(d => d.After).Where(d => d.After!.Day == new DateOnly(2026, 4, 5)).SingleAsync();
            Assert.Equal((new DateOnly(2026, 4, 6), new DateOnly(2026, 4, 5)), (after.Day, after.After!.Day));

            async Task SameAsync(System.Linq.Expressions.Expression<Func<ItDay, bool>> inSharePoint, Func<DateOnly?, bool> inMemory) =>
                Assert.Equal(
                    read.Where(d => inMemory(d.Day)).Select(d => d.Id).Order(),
                    (await context.Days.Where(inSharePoint).ToListAsync()).Select(d => d.Id).Order());
        }
    }

    [TenantFact]
    public async Task Every_time_zone_of_SharePoint_either_gives_the_time_SharePoint_gives_or_is_refused()
    {
        var instants = new[] { 2024, 2026 }
            .SelectMany(year => Enumerable.Range(1, 12).SelectMany(month => new[] { 1, 15 }.Select(day => new DateTime(year, month, day, 12, 0, 0, DateTimeKind.Utc))))
            .ToList();
        using var site = await _tenant.PnPContextAsync(sites.Customer2);
        var zones = (await GetAsync(site, "_api/web/regionalsettings/timezones?$select=Id")).Select(z => z.GetProperty("Id").GetInt32()).ToList();
        var original = site.Web.RegionalSettings.TimeZone.Id;
        var (wrong, refused) = (new List<string>(), new List<int>());
        try
        {
            foreach (var id in zones)
            {
                await SiteTermGroup.SetTimeZoneAsync(site, id);
                var local = await SiteTermGroup.ToLocalTimeAsync(site, instants);

                // As a List Context has it: PnP.Core reads the time zone when it opens a context.
                using var opened = await _tenant.PnPContextAsync(sites.Customer2);
                var zone = new SiteTimeZone(sites.Customer2, id, opened.Web.RegionalSettings.TimeZone.GetTimeZoneInfo);
                Assert.Equal(id, opened.Web.RegionalSettings.TimeZone.Id);
                try
                {
                    // The day of each instant, and that the day starts at midnight to SharePoint too.
                    var starts = local.Select(l => zone.StartOf(DateOnly.FromDateTime(l))).ToList();
                    var midnights = await SiteTermGroup.ToLocalTimeAsync(site, starts);
                    for (var i = 0; i < instants.Count; i++)
                    {
                        if (zone.DayOf(instants[i]) != DateOnly.FromDateTime(local[i]) || midnights[i] != local[i].Date)
                        {
                            wrong.Add($"{id}: {instants[i]:u} is {local[i]:s} to SharePoint; its day starts {starts[i]:u} to the library, which is {midnights[i]:s} to SharePoint");
                        }
                    }
                }
                catch (NotSupportedException)
                {
                    refused.Add(id);
                }
            }
        }
        finally
        {
            await SiteTermGroup.SetTimeZoneAsync(site, original);
        }

        output.WriteLine($"Refused: {string.Join(", ", refused)}");
        Assert.Empty(wrong);
        Assert.Equal([7, 16, 25, 40, 60, 78, 79, 83, 86, 88, 90, 91, 98, 99], refused.Order());
    }

    private static async Task<IReadOnlyList<JsonElement>> GetAsync(PnPContext site, string request)
    {
        var headers = new Dictionary<string, string> { ["Accept"] = "application/json;odata=nometadata" };
        var response = await site.Web.ExecuteRequestAsync(new ApiRequest(HttpMethod.Get, ApiRequestType.SPORest, request, "", headers));
        return [.. JsonDocument.Parse(response.Response).RootElement.GetProperty("value").EnumerateArray()];
    }

    private static string Text(DateOnly day) => day.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
}
