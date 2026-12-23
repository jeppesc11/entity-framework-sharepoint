using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.Tests;

/// <summary>DateTime columns as <see cref="DateTimeOffset"/>s: the instant SharePoint stores, with offset zero.</summary>
public sealed class DateTimeOffsetTests
{
    private const string SiteUrl = "https://contoso.sharepoint.com/sites/customer-1";
    private static readonly DateTime Stored = new(2026, 12, 31, 23, 30, 0, DateTimeKind.Utc);

    [Fact]
    public async Task A_direct_and_a_projected_read_give_the_stored_instant_with_offset_zero_and_null_for_an_empty_column()
    {
        var (gateway, meetings, rooms) = Fake();
        rooms.Row(7, ("Title", "Blue"), ("Opened", Stored)).Row(8, ("Title", "Red"), ("Opened", null));
        meetings
            .Row(1, ("Title", "a"), ("Start", Stored), ("Room", new FieldLookupValue(7)), ("Room_Title", new Projected(7, "Blue")), ("Room_Opened", new Projected(7, "2026-12-31T23:30:00Z")))
            .Row(2, ("Title", "b"), ("Start", null), ("Room", new FieldLookupValue(8)), ("Room_Title", new Projected(8, "Red")), ("Room_Opened", new Projected(8, "")));
        await using var context = Context(gateway);
        await context.ValidateModelAsync();

        var direct = await context.Rooms.ToListAsync();
        var read = await context.Meetings.Include(m => m.Room).ToListAsync();

        var expected = new DateTimeOffset(2026, 12, 31, 23, 30, 0, TimeSpan.Zero);
        Assert.Equal([expected, null], direct.Select(r => r.Opened));
        Assert.Equal([expected, null], read.Select(m => m.Start));
        Assert.Equal([expected, null], read.Select(m => m.Room!.Opened));

        // Equality compares instants only.
        Assert.All(new[] { direct[0].Opened, read[0].Start, read[0].Room!.Opened }, instant => Assert.Equal(TimeSpan.Zero, instant!.Value.Offset));
    }

    [Fact]
    public async Task An_empty_column_into_a_property_that_cannot_hold_null_fails_naming_the_column_the_item_the_List_and_the_Site()
    {
        var gateway = new FakeSharePointGateway();
        gateway.AddList(SiteUrl, "Lists/Meetings").Column("Start", FieldType.DateTime).Row(3, ("Start", null));
        await using var context = new RequiredContext(Options(gateway));

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.Meetings.ToListAsync());

        Assert.Contains($"Column 'Start' of item 3 in List Lists/Meetings on Site {SiteUrl} is empty", error.Message);
        Assert.Contains("'RequiredMeeting.Start' of type DateTimeOffset cannot hold null", error.Message);
    }

    [Fact]
    public async Task It_is_saved_as_its_instant_whatever_its_offset()
    {
        var (gateway, _, _) = Fake();
        await using var context = Context(gateway);
        var meeting = new Meeting { Title = "a", Start = new DateTimeOffset(2027, 1, 1, 1, 30, 0, TimeSpan.FromHours(2)) };

        context.Meetings.Add(meeting);
        context.Meetings.Add(new Meeting { Title = "b" });
        await context.SaveChangesAsync();

        Assert.Equal(
            ["""{"Title":"a","Start":"2026-12-31T23:30:00Z","RoomId":null}""", """{"Title":"b","Start":null,"RoomId":null}"""],
            gateway.WriteBatches.Single().Requests.Select(r => r.Body));
        Assert.Equal([meeting.Start, null], (await context.Meetings.ToListAsync()).Select(m => m.Start));
    }

    [Fact]
    public async Task Filters_and_ordering_compare_its_instant_as_a_DateTimes()
    {
        var (gateway, _, _) = Fake();
        await using var context = Context(gateway);
        var instant = new DateTimeOffset(2027, 1, 1, 1, 30, 0, TimeSpan.FromHours(2));
        DateTimeOffset?[] either = [instant, null];
        const string value = """<FieldRef Name="Start" /><Value Type="DateTime" IncludeTimeValue="TRUE" StorageTZ="TRUE">2026-12-31T23:30:00Z</Value>""";

        async Task<string> CamlOf(IListQueryable<Meeting> query) => (await query.ToQueryPlanAsync()).Steps[0].Caml;

        Assert.Contains($"<Where><Eq>{value}</Eq></Where>", await CamlOf(context.Meetings.Where(m => m.Start == instant)));
        Assert.Contains($"<Where><Lt>{value}</Lt></Where>", await CamlOf(context.Meetings.Where(m => m.Start < instant)));
        Assert.Contains($"<Where><Leq>{value}</Leq></Where>", await CamlOf(context.Meetings.Where(m => m.Start < instant.AddMilliseconds(1))));
        Assert.Contains($"<Where><Gt>{value}</Gt></Where>", await CamlOf(context.Meetings.Where(m => m.Start!.Value > instant)));
        Assert.Contains("""<Where><IsNull><FieldRef Name="Start" /></IsNull></Where>""", await CamlOf(context.Meetings.Where(m => m.Start == null)));
        Assert.Contains("""2026-12-31T23:30:00Z</Value></Values></In>""", await CamlOf(context.Meetings.Where(m => either.Contains(m.Start))));
        Assert.Contains("""<OrderBy><FieldRef Name="Start" Ascending="FALSE" /></OrderBy>""", await CamlOf(context.Meetings.OrderByDescending(m => m.Start)));
    }

    [Fact]
    public async Task A_filter_on_a_related_one_takes_a_Reverse_Walk()
    {
        var (gateway, _, _) = Fake();
        await using var context = Context(gateway);
        var instant = new DateTimeOffset(Stored);

        var plan = await context.Meetings.Where(m => m.Room!.Opened >= instant).ToQueryPlanAsync();

        Assert.Equal([QueryPlanStepKind.ReverseWalk, QueryPlanStepKind.Query], plan.Steps.Select(s => s.Kind));
        Assert.Contains(
            """<Geq><FieldRef Name="Opened" /><Value Type="DateTime" IncludeTimeValue="TRUE" StorageTZ="TRUE">2026-12-31T23:30:00Z</Value></Geq>""",
            plan.Steps[0].Caml);
    }

    [Fact]
    public async Task Validation_refuses_it_on_a_column_that_holds_no_date()
    {
        var gateway = new FakeSharePointGateway();
        gateway.AddList(SiteUrl, "Lists/Meetings").Column("Start", FieldType.Text);
        await using var context = new RequiredContext(Options(gateway));

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.ValidateModelAsync());

        Assert.Contains("is of type Text, which is not compatible with property 'RequiredMeeting.Start' of type DateTimeOffset", error.Message);
    }

    private static (FakeSharePointGateway Gateway, FakeSharePointGateway.FakeList Meetings, FakeSharePointGateway.FakeList Rooms) Fake()
    {
        var gateway = new FakeSharePointGateway();
        return (
            gateway,
            gateway.AddList(SiteUrl, "Lists/Meetings").Column("Title", FieldType.Text).Column("Start", FieldType.DateTime).Column("Room", FieldType.Lookup),
            gateway.AddList(SiteUrl, "Lists/Rooms").Column("Title", FieldType.Text).Column("Opened", FieldType.DateTime));
    }

    private static ListContextOptions Options(FakeSharePointGateway gateway) =>
        new ListContextOptions().BindSiteRole("CustomerSite", new Uri(SiteUrl)).UseGateway(gateway);

    private static MeetingsContext Context(FakeSharePointGateway gateway) => new(Options(gateway));

    public sealed class Meeting
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public DateTimeOffset? Start { get; set; }
        public int? RoomId { get; set; }
        public Room? Room { get; set; }
    }

    public sealed class Room
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public DateTimeOffset? Opened { get; set; }
    }

    public sealed class RequiredMeeting
    {
        public int Id { get; set; }
        public DateTimeOffset Start { get; set; }
    }

    private sealed class MeetingsContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Meeting> Meetings { get; set; } = null!;
        public ListSet<Room> Rooms { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model)
        {
            model.Entity<Room>().ToList("Lists/Rooms").InSiteRole("CustomerSite");
            model.Entity<Meeting>().ToList("Lists/Meetings").InSiteRole("CustomerSite").HasOne(m => m.Room).ViaLookup("Room");
        }
    }

    private sealed class RequiredContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<RequiredMeeting> Meetings { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model) =>
            model.Entity<RequiredMeeting>().ToList("Lists/Meetings").InSiteRole("CustomerSite");
    }
}
