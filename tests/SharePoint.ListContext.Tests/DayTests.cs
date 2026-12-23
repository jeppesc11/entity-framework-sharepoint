using System.Text.Json.Nodes;
using PnP.Core.Model.SharePoint;
using SharePoint.Lists.Gateway;

namespace SharePoint.Lists.Tests;

/// <summary>
/// Date-only columns as <see cref="DateOnly"/>: the day SharePoint shows in the time zone of the Site, whatever
/// instant of it the column holds.
/// </summary>
public sealed class DayTests
{
    private const string Copenhagen = "https://contoso.sharepoint.com/sites/copenhagen";
    private const string Auckland = "https://contoso.sharepoint.com/sites/auckland";

    public sealed class Job
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public DateOnly? Due { get; set; }
        public int? AfterId { get; set; }
        public Job? After { get; set; }
    }

    public sealed class JobsContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Job> Jobs { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model) =>
            model.Entity<Job>().ToList("Lists/Jobs").InSiteRole("CustomerSite").HasOne(j => j.After).ViaLookup("After");
    }

    private static (FakeSharePointGateway Gateway, FakeSharePointGateway.FakeList List, JobsContext Context) Fake(string site = Copenhagen, bool dateOnly = true)
    {
        var gateway = new FakeSharePointGateway { TimeZones = { [Copenhagen] = (3, "Romance Standard Time"), [Auckland] = (17, "New Zealand Standard Time") } };
        var list = gateway.AddList(site, "Lists/Jobs")
            .Column("Title", FieldType.Text)
            .Column("Due", FieldType.DateTime, dateOnly: dateOnly)
            .Column("After", FieldType.Lookup);
        return (gateway, list, new JobsContext(new ListContextOptions().BindSiteRole("CustomerSite", new Uri(site)).UseGateway(gateway)));
    }

    private static DateTime Utc(string instant) => DateTime.Parse(instant, System.Globalization.CultureInfo.InvariantCulture, System.Globalization.DateTimeStyles.AdjustToUniversal);

    [Theory]
    [InlineData(Copenhagen, "2026-06-14T22:00:00Z", "2026-06-15")]
    [InlineData(Copenhagen, "2026-06-15T21:59:59Z", "2026-06-15")]
    [InlineData(Copenhagen, "2026-01-14T23:00:00Z", "2026-01-15")]
    [InlineData(Copenhagen, "2026-01-14T22:59:59Z", "2026-01-14")]
    [InlineData(Auckland, "2026-06-14T12:00:00Z", "2026-06-15")]
    [InlineData(Auckland, "2026-01-14T11:00:00Z", "2026-01-15")]
    public async Task A_day_is_read_in_the_Sites_time_zone_in_winter_and_in_summer(string site, string stored, string day)
    {
        var (_, list, context) = Fake(site);
        await using var _1 = context;
        list.Row(1, ("Title", "a"), ("Due", Utc(stored))).Row(2, ("Title", "b"), ("Due", null));

        var jobs = await context.Jobs.ToListAsync();

        Assert.Equal([DateOnly.Parse(day, System.Globalization.CultureInfo.InvariantCulture), null], jobs.Select(j => j.Due));
    }

    [Theory]
    [InlineData(Copenhagen, 6, "2026-06-14T22:00:00Z")]
    [InlineData(Copenhagen, 1, "2026-01-14T23:00:00Z")]
    [InlineData(Auckland, 6, "2026-06-14T12:00:00Z")]
    [InlineData(Auckland, 1, "2026-01-14T11:00:00Z")]
    public async Task A_day_is_written_as_midnight_in_the_Sites_time_zone_and_reads_back_as_the_same_day(string site, int month, string stored)
    {
        var (gateway, _, context) = Fake(site);
        await using var _1 = context;
        var day = new DateOnly(2026, month, 15);

        context.Jobs.AddRange([new Job { Title = "a", Due = day }, new Job { Title = "b" }]);
        await context.SaveChangesAsync();

        var bodies = gateway.WriteBatches.Single().Requests.Select(r => JsonNode.Parse(r.Body!)!["Due"]?.GetValue<string>());
        Assert.Equal([stored, null], bodies);
        Assert.Equal([day, null], (await context.Jobs.ToListAsync()).Select(j => j.Due));
    }

    public static TheoryData<System.Linq.Expressions.Expression<Func<Job, bool>>, string> Conditions()
    {
        var day = new DateOnly(2026, 6, 15);
        DateOnly[] days = [day, new DateOnly(2026, 1, 15)];
        const string start = """<FieldRef Name="Due" /><Value Type="DateTime" IncludeTimeValue="TRUE" StorageTZ="TRUE">2026-06-14T22:00:00Z</Value>""";
        const string end = """<FieldRef Name="Due" /><Value Type="DateTime" IncludeTimeValue="TRUE" StorageTZ="TRUE">2026-06-15T22:00:00Z</Value>""";
        const string winterStart = """<FieldRef Name="Due" /><Value Type="DateTime" IncludeTimeValue="TRUE" StorageTZ="TRUE">2026-01-14T23:00:00Z</Value>""";
        const string winterEnd = """<FieldRef Name="Due" /><Value Type="DateTime" IncludeTimeValue="TRUE" StorageTZ="TRUE">2026-01-15T23:00:00Z</Value>""";
        const string empty = """<IsNull><FieldRef Name="Due" /></IsNull>""";
        return new()
        {
            { j => j.Due == day, $"<And><Geq>{start}</Geq><Lt>{end}</Lt></And>" },
            { j => j.Due != day, $"<Or><Or><Lt>{start}</Lt><Geq>{end}</Geq></Or>{empty}</Or>" },
            { j => j.Due < day, $"<Lt>{start}</Lt>" },
            { j => j.Due <= day, $"<Lt>{end}</Lt>" },
            { j => j.Due > day, $"<Geq>{end}</Geq>" },
            { j => j.Due >= day, $"<Geq>{start}</Geq>" },
            { j => j.Due == null, empty },
            { j => days.Contains(j.Due!.Value), $"<Or><And><Geq>{start}</Geq><Lt>{end}</Lt></And><And><Geq>{winterStart}</Geq><Lt>{winterEnd}</Lt></And></Or>" },
        };
    }

    [Theory]
    [MemberData(nameof(Conditions))]
    public async Task A_filter_compares_whole_days(System.Linq.Expressions.Expression<Func<Job, bool>> condition, string where)
    {
        var (_, _, context) = Fake();
        await using var _1 = context;

        var plan = await context.Jobs.Where(condition).ToQueryPlanAsync();

        Assert.Contains($"<Where>{where}</Where>", plan.Steps[0].Caml);
    }

    [Fact]
    public async Task A_filter_on_a_related_day_walks_the_Referenced_List_with_whole_days()
    {
        var (_, _, context) = Fake();
        await using var _1 = context;

        var plan = await context.Jobs.Where(j => j.After!.Due <= new DateOnly(2026, 6, 15)).ToQueryPlanAsync();

        Assert.Equal(QueryPlanStepKind.ReverseWalk, plan.Steps[0].Kind);
        Assert.Contains("<Lt><FieldRef Name=\"Due\" /><Value Type=\"DateTime\" IncludeTimeValue=\"TRUE\" StorageTZ=\"TRUE\">2026-06-15T22:00:00Z</Value></Lt>", plan.Steps[0].Caml);
    }

    [Fact]
    public async Task A_day_of_an_included_item_is_read_from_the_projected_instant()
    {
        var (_, list, context) = Fake();
        await using var _1 = context;
        list.Row(1, ("Title", "a"), ("Due", null), ("After", new FieldLookupValue(2)), ("After_Title", new Projected(2, "b")),
            ("After_Due", new Projected(2, "2026-06-14T22:00:00Z")));

        var due = await context.Jobs.Select(j => j.After!.Due).SingleAsync();

        Assert.Equal(new DateOnly(2026, 6, 15), due);
    }

    [Fact]
    public async Task A_day_on_a_column_that_holds_a_time_is_refused_by_validation_a_query_a_filter_and_a_save()
    {
        var (gateway, _, context) = Fake(dateOnly: false);
        await using var _1 = context;
        context.Jobs.Add(new Job { Title = "a", Due = new DateOnly(2026, 6, 15) });

        foreach (var use in new Func<Task>[]
                 {
                     () => context.ValidateModelAsync(),
                     () => context.Jobs.ToListAsync(),
                     () => context.Jobs.Where(j => j.Due > new DateOnly(2026, 6, 15)).ToQueryPlanAsync(),
                     () => context.SaveChangesAsync(),
                 })
        {
            Assert.Contains("holds a time as well as a date", (await Assert.ThrowsAsync<InvalidOperationException>(use)).Message);
        }

        Assert.Empty(gateway.CamlRequests);
        Assert.Empty(gateway.WriteBatches);
    }

    [Fact]
    public void A_day_whose_midnight_the_clock_skips_starts_at_the_first_time_it_has_and_one_with_two_at_the_first()
    {
        // Santiago's clocks went from 24:00 on 6 September 2025 to 01:00, and Havana's go from 01:00 back to 00:00.
        var santiago = new SiteTimeZone(new Uri(Copenhagen), 65, () => TimeZoneInfo.FindSystemTimeZoneById("Pacific SA Standard Time"));
        var havana = new SiteTimeZone(new Uri(Copenhagen), 1000, () => TimeZoneInfo.FindSystemTimeZoneById("Cuba Standard Time"));

        Assert.Equal(new DateTime(2025, 9, 7, 4, 0, 0, DateTimeKind.Utc), santiago.StartOf(new DateOnly(2025, 9, 7)));
        Assert.Equal(new DateTime(2025, 11, 2, 4, 0, 0, DateTimeKind.Utc), havana.StartOf(new DateOnly(2025, 11, 2)));
        foreach (var zone in new[] { santiago, havana })
        {
            for (var day = new DateOnly(2025, 1, 1); day < new DateOnly(2027, 1, 1); day = day.AddDays(1))
            {
                Assert.Equal(day, zone.DayOf(zone.StartOf(day)));
                Assert.Equal(day, zone.DayOf(zone.EndOf(day).AddSeconds(-1)));
                Assert.Equal(day.AddDays(-1), zone.DayOf(zone.StartOf(day).AddSeconds(-1)));
            }
        }
    }

    [Fact]
    public void Mountain_Time_has_summer_time_though_PnP_Core_takes_it_for_Arizonas()
    {
        var denver = new SiteTimeZone(new Uri(Copenhagen), 12, () => TimeZoneInfo.FindSystemTimeZoneById("US Mountain Standard Time"));

        Assert.Equal(new DateTime(2026, 6, 15, 6, 0, 0, DateTimeKind.Utc), denver.StartOf(new DateOnly(2026, 6, 15)));
        Assert.Equal(new DateTime(2026, 1, 15, 7, 0, 0, DateTimeKind.Utc), denver.StartOf(new DateOnly(2026, 1, 15)));
    }

    [Theory]
    [InlineData(88, "Venezuela Standard Time")]
    [InlineData(9999, "No such time zone")]
    public void A_time_zone_that_could_give_another_day_than_SharePoint_shows_is_refused_once_a_day_is_needed(int id, string name)
    {
        var zone = new SiteTimeZone(new Uri(Copenhagen), id, () => TimeZoneInfo.FindSystemTimeZoneById(name));

        var error = Assert.Throws<NotSupportedException>(() => zone.StartOf(new DateOnly(2026, 6, 15)));

        Assert.Contains($"SharePoint's time zone {id}", error.Message);
        Assert.Contains("Map the column to a DateTime", error.Message);
    }

    [Fact]
    public void The_first_and_last_days_there_are_do_not_overflow()
    {
        var auckland = new SiteTimeZone(new Uri(Copenhagen), 17, () => TimeZoneInfo.FindSystemTimeZoneById("New Zealand Standard Time"));

        Assert.Equal(DateTime.MinValue, auckland.StartOf(DateOnly.MinValue));
        Assert.Equal(DateTime.MaxValue, auckland.EndOf(DateOnly.MaxValue));
    }

    public sealed class Meeting
    {
        public int Id { get; set; }
        public DateTime? Start { get; set; }
    }

    public sealed class MeetingsContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Meeting> Meetings { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model) =>
            model.Entity<Meeting>().ToList("Lists/Meetings").InSiteRole("CustomerSite");
    }

    [Fact]
    public async Task A_filter_with_a_DateTime_that_does_not_say_whether_it_is_UTC_or_local_is_refused_as_a_save_is()
    {
        var gateway = new FakeSharePointGateway();
        gateway.AddList(Copenhagen, "Lists/Meetings").Column("Start", FieldType.DateTime);
        await using var context = new MeetingsContext(new ListContextOptions().BindSiteRole("CustomerSite", new Uri(Copenhagen)).UseGateway(gateway));
        var unclear = new DateTime(2026, 6, 15);
        DateTime[] several = [unclear];

        var one = await Assert.ThrowsAsync<NotSupportedException>(() => context.Meetings.Where(m => m.Start >= unclear).ToListAsync());
        await Assert.ThrowsAsync<NotSupportedException>(() => context.Meetings.Where(m => several.Contains(m.Start!.Value)).ToListAsync());

        Assert.Contains("DateTimeKind.Unspecified", one.Message);
        Assert.Contains("DateTime.SpecifyKind", one.Message);
        Assert.Empty(gateway.Requests);
        await context.Meetings.Where(m => m.Start >= DateTime.SpecifyKind(unclear, DateTimeKind.Local) || m.Start < DateTime.Today).ToListAsync();
    }
}
