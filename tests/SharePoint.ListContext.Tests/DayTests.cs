using System.Linq.Expressions;
using System.Text.Json.Nodes;
using PnP.Core.Model.SharePoint;
using SharePoint.Lists.Gateway;
using SharePoint.Lists.Tests.RandomQueries;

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
        var gateway = new FakeSharePointGateway { TimeZones = { [Copenhagen] = 3, [Auckland] = 17 } };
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

    public static TheoryData<Expression<Func<Job, bool>>, string> Conditions()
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
            { j => days.Contains(j.Due!.Value), $"<Or><And><Geq>{winterStart}</Geq><Lt>{winterEnd}</Lt></And><And><Geq>{start}</Geq><Lt>{end}</Lt></And></Or>" },
        };
    }

    [Theory]
    [MemberData(nameof(Conditions))]
    public async Task A_filter_compares_whole_days(Expression<Func<Job, bool>> condition, string where)
    {
        var (_, _, context) = Fake();
        await using var _1 = context;

        var plan = await context.Jobs.Where(condition).ToQueryPlanAsync();

        Assert.Contains($"<Where>{where}</Where>", plan.Steps[0].Caml);
    }

    /// <summary>90 days on a Site in Copenhagen, whose clocks are put forward on 29 March, in some orders.</summary>
    public static TheoryData<string, DateOnly[]> OrdersOf90Days()
    {
        DateOnly[] days = [.. Enumerable.Range(0, 90).Select(new DateOnly(2026, 3, 1).AddDays)];
        return new()
        {
            { "first to last", days },
            { "last to first", [.. days.OrderDescending()] },
            { "every third day first", [.. days.OrderBy(d => d.DayNumber % 3)] },
            { "some twice", [.. days, .. days.Take(40)] },
        };
    }

    [Theory]
    [MemberData(nameof(OrdersOf90Days))]
    public async Task Days_that_follow_each_other_are_asked_for_as_one_range(string order, DateOnly[] days)
    {
        var (_, _, context) = Fake();
        await using var _1 = context;

        var plan = await context.Jobs.Where(j => days.Contains(j.Due!.Value)).ToQueryPlanAsync();

        Assert.True(plan.Steps[0].Caml.Contains($"<Where>{Range("2026-02-28T23:00:00Z", "2026-05-29T22:00:00Z")}</Where>"), $"{order}: {plan.Steps[0].Caml}");
    }

    [Fact]
    public async Task Days_with_gaps_are_asked_for_as_a_range_for_each_run_of_them()
    {
        var (_, _, context) = Fake();
        await using var _1 = context;
        DateOnly[] days = [new(2026, 1, 20), new(2026, 1, 1), new(2025, 12, 31), new(2026, 1, 4), new(2026, 1, 2), new(2026, 1, 5)];

        var plan = await context.Jobs.Where(j => days.Contains(j.Due!.Value)).ToQueryPlanAsync();

        var (newYear, two, one) = (
            Range("2025-12-30T23:00:00Z", "2026-01-02T23:00:00Z"), Range("2026-01-03T23:00:00Z", "2026-01-05T23:00:00Z"), Range("2026-01-19T23:00:00Z", "2026-01-20T23:00:00Z"));
        Assert.Contains($"<Where><Or>{newYear}<Or>{two}{one}</Or></Or></Where>", plan.Steps[0].Caml);
    }

    /// <summary>A Site that holds these jobs, each with a day's instant or none, and with the job it comes after, if any.</summary>
    private static JobsContext Holding(int timeZone, IEnumerable<(DateTime? Due, int? AfterId)> jobs)
    {
        var sharePoint = new SimulatedSharePoint { TimeZone = timeZone };
        var context = new JobsContext(new ListContextOptions().BindSiteRole("CustomerSite", new Uri(Copenhagen)).UseGateway(sharePoint));
        sharePoint.Hold(context.Model, context.SiteFor, _ => jobs.Select((job, i) =>
            new SimulatedItem(i + 1, 1, new Dictionary<string, object?> { ["Due"] = job.Due, ["After"] = job.AfterId })));
        return context;
    }

    [Fact]
    public async Task One_day_no_days_and_days_with_null_among_them_find_their_items()
    {
        await using var context = Holding(3, [(Utc("2026-06-14T22:00:00Z"), null), (Utc("2026-06-16T21:59:59Z"), null), (Utc("2026-06-16T22:00:00Z"), null), (null, null)]);
        var (first, second) = (new DateOnly(2026, 6, 15), new DateOnly(2026, 6, 16));

        Assert.Equal([1], await FoundAsync(first));
        Assert.Equal([1, 2], await FoundAsync(first, second));
        Assert.Equal([], await FoundAsync());
        Assert.Equal([1, 2, 4], await FoundAsync(second, null, first));
        Assert.Equal([4], await FoundAsync([null]));
        Assert.Equal([1, 2, 3], await FoundAsync(second, DateOnly.MaxValue, new DateOnly(2026, 6, 17), DateOnly.MinValue, first));

        async Task<IEnumerable<int>> FoundAsync(params DateOnly?[] days) => (await context.Jobs.Where(j => days.Contains(j.Due)).ToListAsync()).Select(j => j.Id);
    }

    /// <summary>Such a filter has a Contains already, so to use one is no advice.</summary>
    [Fact]
    public async Task Too_many_runs_of_days_are_refused_with_what_helps_for_days()
    {
        var (gateway, _, context) = Fake();
        await using var _1 = context;
        DateOnly[] days = [.. Enumerable.Range(0, 251).Select(number => new DateOnly(2026, 1, 1).AddDays(2 * number))];

        async Task<string> RefusalOfAsync(Expression<Func<Job, bool>> filter) =>
            (await Assert.ThrowsAsync<NotSupportedException>(() => context.Jobs.Where(filter).ToListAsync())).Message;

        var many = await RefusalOfAsync(j => days.Contains(j.Due!.Value));
        Assert.Contains("has 502 conditions", many);
        Assert.Contains("Days that follow each other are two conditions together, also in a Contains", many);
        Assert.Contains("from the first day to the last, as in o.Due >= first && o.Due <= last, and leave out in memory", many);
        Assert.DoesNotContain("use Contains", many);

        Assert.Contains("read the columns you need, and leave the items out in memory", await RefusalOfAsync(j => !days.Contains(j.Due!.Value)));
        Assert.Contains("use Contains", await RefusalOfAsync(TitlesOneByOne()));
        Assert.Empty(gateway.CamlRequests);

        // Days there are among them, but not too many.
        Expression<Func<Job, bool>> TitlesOneByOne()
        {
            var job = Expression.Parameter(typeof(Job), "j");
            var title = Expression.Property(job, nameof(Job.Title));
            Expression day = Expression.Equal(
                Expression.Property(job, nameof(Job.Due)), Expression.Constant(days[0], typeof(DateOnly?)));
            return Expression.Lambda<Func<Job, bool>>(
                Enumerable.Range(1, 499).Aggregate(day, (all, number) => Expression.OrElse(
                    all, Expression.Equal(title, Expression.Constant($"No {number}")))),
                job);
        }
    }

    /// <summary>The clocks change on the third of the five days, also at midnight, so that a day lacks its first hour or has an hour twice.</summary>
    [Theory]
    [InlineData(3, "2026-03-27")] // Copenhagen
    [InlineData(3, "2026-10-23")]
    [InlineData(10, "2026-03-06")] // New York
    [InlineData(10, "2026-10-30")]
    [InlineData(17, "2026-04-03")] // Auckland
    [InlineData(17, "2026-09-25")]
    [InlineData(29, "2026-03-27")] // The Azores
    [InlineData(29, "2026-10-23")]
    [InlineData(80, "2026-03-27")] // Beirut
    [InlineData(80, "2026-10-30")]
    public async Task A_run_of_days_over_a_change_of_the_clocks_finds_the_items_of_each_of_them_also_of_a_related_item(int timeZone, string first)
    {
        var from = DateOnly.Parse(first, System.Globalization.CultureInfo.InvariantCulture);
        DateOnly[] days = [.. Enumerable.Range(0, 5).Select(from.AddDays)];
        var firstInstant = Utc($"{first}T00:00:00Z").AddDays(-2);
        var instants = Enumerable.Range(0, 9 * 48).Select(i => firstInstant.AddMinutes(30 * i)).ToList();
        await using var context = Holding(timeZone, [.. instants.Select(instant => ((DateTime?)instant, (int?)null)), .. instants.Select((_, i) => ((DateTime?)null, (int?)(i + 1)))]);

        var oneByOne = new List<int>();
        foreach (var day in days)
        {
            oneByOne.AddRange((await context.Jobs.Where(j => j.Due == day).ToListAsync()).Select(j => j.Id));
        }

        var site = new SiteTimeZone(new Uri(Copenhagen), timeZone);
        var shown = Enumerable.Range(1, instants.Count).Where(id => days.Contains(site.DayOf(instants[id - 1]))).ToList();
        Assert.InRange(shown.Count, (5 * 48) - 2, (5 * 48) + 2); // Not all: there are items before the days, and after them.
        Assert.Equal(shown, oneByOne.Order());
        Assert.Equal(shown, (await context.Jobs.Where(j => days.Contains(j.Due!.Value)).ToListAsync()).Select(j => j.Id).Order());
        Assert.Equal(shown, (await context.Jobs.Where(j => days.Contains(j.After!.Due!.Value)).ToListAsync()).Select(j => j.AfterId!.Value).Order());
    }

    [Fact]
    public async Task Days_of_a_related_item_that_follow_each_other_are_asked_for_as_one_range()
    {
        var (_, _, context) = Fake();
        await using var _1 = context;
        DateOnly[] days = [new(2026, 3, 30), new(2026, 3, 28), new(2026, 3, 29)];

        var plan = await context.Jobs.Where(j => days.Contains(j.After!.Due!.Value)).ToQueryPlanAsync();

        Assert.Equal(QueryPlanStepKind.ReverseWalk, plan.Steps[0].Kind);
        Assert.Contains($"<Where>{Range("2026-03-27T23:00:00Z", "2026-03-30T22:00:00Z")}</Where>", plan.Steps[0].Caml);
    }

    /// <summary>The CAML for the instants from one on, and before another.</summary>
    private static string Range(string from, string before) =>
        $"""<And><Geq>{DueAt(from)}</Geq><Lt>{DueAt(before)}</Lt></And>""";

    private static string DueAt(string instant) =>
        $"""<FieldRef Name="Due" /><Value Type="DateTime" IncludeTimeValue="TRUE" StorageTZ="TRUE">{instant}</Value>""";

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

    /// <summary>As SharePoint shows them (verified on a tenant), where .NET has other rules for the time zone, at least where it does not run on Windows.</summary>
    [Theory]
    [InlineData(3, "1960-06-14T22:00:00Z", "1960-06-15")] // Copenhagen has summer time in every year to SharePoint, and to .NET on Linux since 1976.
    [InlineData(3, "1960-01-14T22:30:00Z", "1960-01-14")]
    [InlineData(10, "2006-03-15T04:30:00Z", "2006-03-14")] // New York's summer time begins in March since 2007.
    [InlineData(10, "2007-03-15T04:30:00Z", "2007-03-15")]
    [InlineData(12, "2026-06-15T06:00:00Z", "2026-06-15")] // Denver has summer time, though PnP.Core takes it for Phoenix.
    [InlineData(25, "2026-06-14T19:45:00Z", "2026-06-15")] // Tehran still has it to SharePoint,
    [InlineData(80, "2026-10-25T21:30:00Z", "2026-10-26")] // Beirut has it for a week more,
    [InlineData(88, "2026-06-15T04:15:00Z", "2026-06-14")] // and Caracas is still half an hour behind.
    public void A_day_goes_by_SharePoints_own_rules(int zone, string instant, string day) =>
        Assert.Equal(DateOnly.Parse(day, System.Globalization.CultureInfo.InvariantCulture), new SiteTimeZone(new Uri(Copenhagen), zone).DayOf(Utc(instant)));

    [Theory]
    [InlineData(29, "2026-03-29", "2026-03-29T01:00:00Z")] // The Azores' clocks go from 00:00 to 01:00,
    [InlineData(29, "2026-10-25", "2026-10-25T00:00:00Z")] // and from 01:00 back to 00:00, which the day has twice.
    [InlineData(80, "2026-11-01", "2026-10-31T22:00:00Z")] // Beirut's go from 24:00 back to 23:00, so the day comes an hour later.
    public void A_day_starts_with_the_first_moment_it_has(int zone, string day, string instant) =>
        Assert.Equal(Utc(instant), new SiteTimeZone(new Uri(Copenhagen), zone).StartOf(DateOnly.Parse(day, System.Globalization.CultureInfo.InvariantCulture)));

    /// <summary>Of a place that turns back its clocks by more than it puts them forward, in its first year with summer time.</summary>
    [Fact]
    public void What_a_line_says_from_a_year_on_goes_for_each_year_after_it()
    {
        var rules = new TimeZoneRules("0 Nowhere | +120 | 2030 Mar Sun>=25 02:00 +180, Oct Sun>=25 03:00 +60 | 2033 Jun 1 00:00 +0 | 2034");

        Assert.Equal(
            [120, 180, 60, 60, 180, 60, 60, 0, 0],
            new[] { "2029-07-01", "2030-07-01", "2030-12-01", "2031-01-01", "2032-07-01", "2033-01-01", "2033-05-01", "2033-07-01", "2050-07-01" }
                .Select(day => Utc($"{day}T00:00:00Z"))
                .Select(instant => (int)(rules.LocalTimeOf(instant) - instant).TotalMinutes));
    }

    [Fact]
    public void In_every_time_zone_each_day_starts_where_the_one_before_it_ends()
    {
        var wrong = new List<string>();
        foreach (var zone in TimeZoneRules.Ids)
        {
            var site = new SiteTimeZone(new Uri(Copenhagen), zone);
            for (var day = new DateOnly(2006, 1, 1); day.Year < 2030; day = day.AddDays(1))
            {
                var start = site.StartOf(day);
                if (site.DayOf(start) != day || site.DayOf(start.AddSeconds(-1)) != day.AddDays(-1))
                {
                    wrong.Add($"{zone}: {day:O} at {start:O}");
                }
            }
        }

        Assert.Equal(114, TimeZoneRules.Ids.Count);
        Assert.Empty(wrong);
    }

    [Fact]
    public void A_time_zone_that_SharePoint_has_got_since_is_refused_once_a_day_is_needed()
    {
        var zone = new SiteTimeZone(new Uri(Copenhagen), 9999);

        var error = Assert.Throws<NotSupportedException>(() => zone.StartOf(new DateOnly(2026, 6, 15)));

        Assert.Contains("SharePoint's time zone 9999", error.Message);
        Assert.Contains("Map the column to a DateTime", error.Message);
    }

    [Fact]
    public void The_first_and_last_days_there_are_do_not_overflow()
    {
        foreach (var zone in new[] { 17, 39 }.Select(id => new SiteTimeZone(new Uri(Copenhagen), id))) // Auckland is ahead of UTC, and the date line behind.
        {
            Assert.Equal((DateOnly.MinValue, DateOnly.MaxValue), (zone.DayOf(zone.StartOf(DateOnly.MinValue)), zone.DayOf(zone.StartOf(DateOnly.MaxValue))));
            Assert.Equal(DateTime.MaxValue, zone.EndOf(DateOnly.MaxValue));
        }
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
