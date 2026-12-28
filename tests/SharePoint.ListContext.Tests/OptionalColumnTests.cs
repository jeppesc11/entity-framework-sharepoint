using System.Text.Json.Nodes;
using Microsoft.Extensions.Time.Testing;
using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.Tests;

/// <summary>Columns that only some Sites of a Site Role have.</summary>
public sealed class OptionalColumnTests
{
    private const string New = "https://contoso.sharepoint.com/sites/new";
    private const string Old = "https://contoso.sharepoint.com/sites/old";

    public sealed class Room
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public string? Color { get; set; }
        public int? ContactId { get; set; }
        public Person? Contact { get; set; }
        public IReadOnlyList<int>? GuestIds { get; set; }
        public IReadOnlyList<Person>? Guests { get; set; }
    }

    public sealed class Person
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public string? Phone { get; set; }
    }

    public sealed class RoomsContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Room> Rooms { get; set; } = null!;
        public ListSet<Person> People { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model)
        {
            model.Entity<Person>().ToList("Lists/People").InSiteRole("CustomerSite").HasOptionalColumn(p => p.Phone);
            model.Entity<Room>()
                .ToList("Lists/Rooms")
                .InSiteRole("CustomerSite")
                .HasColumnName(r => r.Color, "RoomColor")
                .HasOptionalColumn(r => r.Color)
                .HasOne(r => r.Contact).ViaLookup("Contact")
                .HasOptionalColumn(r => r.Contact)
                .HasMany(r => r.Guests).ViaLookup("Guests")
                .HasOptionalColumn(r => r.GuestIds);
        }
    }

    /// <summary>The same model without Optional Columns: every column must be on every Site.</summary>
    public sealed class StrictPeopleContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Person> People { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model) =>
            model.Entity<Person>().ToList("Lists/People").InSiteRole("CustomerSite");
    }

    public sealed class StrictRoomsContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Room> Rooms { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model)
        {
            model.Entity<Person>().ToList("Lists/People").InSiteRole("CustomerSite");
            model.Entity<Room>().ToList("Lists/Rooms").InSiteRole("CustomerSite")
                .HasColumnName(r => r.Color, "RoomColor")
                .HasOne(r => r.Contact).ViaLookup("Contact")
                .HasMany(r => r.Guests).ViaLookup("Guests");
        }
    }

    private static (FakeSharePointGateway Gateway, Func<string, RoomsContext> On) Fake()
    {
        var gateway = new FakeSharePointGateway();
        foreach (var site in new[] { New, Old })
        {
            var rooms = gateway.AddList(site, "Lists/Rooms").Column("Title", FieldType.Text);
            var people = gateway.AddList(site, "Lists/People").Column("Title", FieldType.Text);
            if (site == New)
            {
                rooms.Column("RoomColor", FieldType.Text).Column("Contact", FieldType.Lookup).Column("Guests", FieldType.Lookup, allowsMultipleValues: true);
                people.Column("Phone", FieldType.Text).Row(7, ("Title", "Ann"), ("Phone", "1"));
                rooms.Row(1, ("Title", "r"), ("RoomColor", "red"), ("Contact", new FieldLookupValue(7)), ("Contact_Title", new Projected(7, "Ann")),
                    ("Contact_Phone", new Projected(7, "1")), ("Guests", new FieldValueCollection([new FieldLookupValue(7)])), ("owshiddenversion", 1));
            }
            else
            {
                people.Row(7, ("Title", "Bo"));
                rooms.Row(1, ("Title", "r"), ("owshiddenversion", 1));
            }
        }

        return (gateway, site => new RoomsContext(new ListContextOptions().BindSiteRole("CustomerSite", new Uri(site)).UseGateway(gateway.ForAnotherListContext())));
    }

    /// <summary>Gives a Site the List of the rooms with all its columns, and no items.</summary>
    private static FakeSharePointGateway.FakeList AddWholeRooms(FakeSharePointGateway gateway, string site) =>
        gateway.AddList(site, "Lists/Rooms")
            .Column("Title", FieldType.Text)
            .Column("RoomColor", FieldType.Text)
            .Column("Contact", FieldType.Lookup)
            .Column("Guests", FieldType.Lookup, allowsMultipleValues: true);

    private static FakeSharePointGateway.FakeList ListOf(FakeSharePointGateway gateway, string site, string title)
    {
        var id = gateway.SchemaRequests.Last(r => r.Site == new Uri(site) && r.List.Identity.Value.EndsWith(title, StringComparison.Ordinal)).List.Id;
        return gateway.ListWith(id);
    }

    [Theory]
    [InlineData(New, Old)]
    [InlineData(Old, New)]
    public async Task Each_Site_is_read_as_it_is_whichever_is_read_first(string first, string second)
    {
        var (_, on) = Fake();
        foreach (var site in new[] { first, second, first })
        {
            await using var context = on(site);
            await context.ValidateModelAsync();

            var room = await context.Rooms.Include(r => r.Contact).Include(r => r.Guests).SingleAsync();

            Assert.Equal("r", room.Title);
            if (site == New)
            {
                Assert.Equal(("red", 7, "Ann", "1"), (room.Color, room.ContactId, room.Contact!.Title, room.Contact.Phone));
                Assert.Equal([7], room.GuestIds);
                Assert.Equal("Ann", Assert.Single(room.Guests!).Title);
            }
            else
            {
                Assert.Null(room.Color);
                Assert.Null(room.ContactId);
                Assert.Null(room.Contact);
                Assert.Null(room.GuestIds);
                Assert.Null(room.Guests);
            }
        }
    }

    [Fact]
    public async Task Nothing_is_joined_or_fetched_through_a_lookup_the_Site_lacks()
    {
        var (_, on) = Fake();
        await using var context = on(Old);

        var plan = await context.Rooms.Include(r => r.Contact).Include(r => r.Guests).ToQueryPlanAsync();

        Assert.DoesNotContain("<Join", Assert.Single(plan.Steps).Caml);
    }

    [Fact]
    public async Task The_Site_says_whether_it_has_the_column_also_one_just_added()
    {
        var (gateway, on) = Fake();
        await using var old = on(Old);
        await using var @new = on(New);

        Assert.True(await @new.Rooms.HasColumnAsync(r => r.Color));
        Assert.True(await @new.Rooms.HasColumnAsync(r => r.Contact));
        Assert.True(await @new.Rooms.HasColumnAsync(r => r.GuestIds));
        Assert.False(await old.Rooms.HasColumnAsync(r => r.Color));
        Assert.False(await old.Rooms.HasColumnAsync(r => r.ContactId));

        ListOf(gateway, Old, "Rooms").Column("RoomColor", FieldType.Text);
        Assert.True(await old.Rooms.HasColumnAsync(r => r.Color));
        await Assert.ThrowsAsync<ArgumentException>(() => old.Rooms.HasColumnAsync(r => r.Title));
    }

    [Fact]
    public async Task An_Add_and_a_whole_Update_leave_out_what_the_Site_lacks_if_it_is_empty()
    {
        var (gateway, on) = Fake();
        await using var context = on(Old);
        var room = await context.Rooms.SingleAsync();
        room.Title = "changed";
        context.Rooms.Update(room);
        context.Rooms.Add(new Room { Title = "added", GuestIds = [] });

        await context.SaveChangesAsync();

        var bodies = gateway.WriteBatches.Single().Requests.Select(r => JsonNode.Parse(r.Body!)!.AsObject());
        Assert.All(bodies, body => Assert.Equal(["Title"], body.Select(p => p.Key)));
    }

    /// <summary>
    /// The contact came along with a room while the kept columns were from before the List got the column, so the query did not ask for it. The version is right, since the value was there
    /// before the query. By the save the column is known, and an empty property would empty it.
    /// </summary>
    [Fact]
    public async Task A_whole_Update_leaves_alone_an_Optional_Column_that_the_query_did_not_ask_for()
    {
        var clock = new FakeTimeProvider(DateTimeOffset.UtcNow);
        var gateway = new FakeSharePointGateway();
        var people = gateway.AddList(New, "Lists/People").Column("Title", FieldType.Text).Row(7, ("Title", "Ann"), ("owshiddenversion", 1));
        AddWholeRooms(gateway, New).Row(1, ("Title", "r"), ("Contact", new FieldLookupValue(7)), ("Contact_Title", new Projected(7, "Ann")),
            ("Contact_owshiddenversion", new Projected(7, "2")), ("owshiddenversion", 1));
        await using var context = new RoomsContext(new ListContextOptions().BindSiteRole("CustomerSite", new Uri(New)).UseGateway(gateway).UseClock(clock));
        await context.Rooms.Include(r => r.Contact).ToListAsync();
        people.Column("Phone", FieldType.Text).ChangeElsewhere(7, ("Phone", "555"));
        var ann = (await context.Rooms.Include(r => r.Contact).SingleAsync()).Contact!;
        clock.Advance(ListContextOptions.DefaultSchemaLifetime);

        // Nor does the save make it known.
        foreach (var title in new[] { "Ann B", "Ann C" })
        {
            ann.Title = title;
            context.People.Update(ann);
            await context.SaveChangesAsync();
            Assert.Equal((title, "555"), Saved());
        }

        // What the application sets is saved, and it can be emptied from then on.
        foreach (var phone in new[] { "556", null })
        {
            ann.Phone = phone;
            context.People.Update(ann);
            await context.SaveChangesAsync();
            Assert.Equal(("Ann C", phone), Saved());
        }

        (object?, object?) Saved() => (people.Rows[0].Values["Title"], people.Rows[0].Values["Phone"]);
    }

    /// <summary>The application says that it is to be empty, or has read what it is.</summary>
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task An_Optional_Column_is_emptied_if_the_Update_names_it_or_a_query_on_its_own_List_read_it(bool named)
    {
        var gateway = new FakeSharePointGateway();
        var people = gateway.AddList(New, "Lists/People").Column("Title", FieldType.Text).Row(7, ("Title", "Ann"), ("owshiddenversion", 1));
        AddWholeRooms(gateway, New).Row(1, ("Title", "r"), ("Contact", new FieldLookupValue(7)), ("Contact_Title", new Projected(7, "Ann")),
            ("Contact_owshiddenversion", new Projected(7, "2")), ("owshiddenversion", 1));
        await using var context = new RoomsContext(new ListContextOptions().BindSiteRole("CustomerSite", new Uri(New)).UseGateway(gateway));
        await context.People.ToListAsync();
        people.Column("Phone", FieldType.Text).ChangeElsewhere(7, ("Phone", "555"));
        var ann = named ? (await context.Rooms.Include(r => r.Contact).SingleAsync()).Contact! : await context.People.SingleAsync();
        Assert.Equal(named ? null : "555", ann.Phone);

        ann.Phone = null;
        if (named)
        {
            context.People.Update(ann, p => p.Phone);
        }
        else
        {
            await context.ValidateModelAsync(); // It reads the columns again.
            context.People.Update(ann);
        }

        await context.SaveChangesAsync();

        Assert.Null(people.Rows[0].Values["Phone"]);
    }

    [Fact]
    public async Task A_value_for_a_column_the_Site_lacks_is_refused_not_lost_unless_the_column_was_just_added()
    {
        var (gateway, on) = Fake();
        await using var context = on(Old);
        var room = new Room { Title = "added", Color = "blue" };
        context.Rooms.Add(room);

        var error = await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync());
        Assert.Contains("maps Optional Column 'RoomColor', which the List lacks on this Site, but holds a value", error.Message);
        Assert.Contains(Old, error.Message);

        ListOf(gateway, Old, "Rooms").Column("RoomColor", FieldType.Text);
        await context.SaveChangesAsync();
        Assert.Equal("blue", ListOf(gateway, Old, "Rooms").Rows.Last().Values["RoomColor"]);
    }

    [Fact]
    public async Task An_Update_naming_a_column_the_Site_lacks_is_refused()
    {
        var (gateway, on) = Fake();
        await using var context = on(Old);
        var room = await context.Rooms.SingleAsync();
        context.Rooms.Update(room, r => r.ContactId!);

        var error = await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync());

        Assert.Contains("Optional Column 'Contact'", error.Message);
        Assert.Empty(gateway.WriteBatches);
    }

    [Fact]
    public async Task Filtering_on_or_ordering_by_a_column_the_Site_lacks_fails_before_it_is_sent()
    {
        var (gateway, on) = Fake();
        await using var context = on(Old);

        foreach (var query in new Func<Task>[]
                 {
                     () => context.Rooms.Where(r => r.Color == "red").ToListAsync(),
                     () => context.Rooms.OrderBy(r => r.Color).ToListAsync(),
                     () => context.Rooms.OrderBy(r => r.Color).AnyAsync(),
                     () => context.Rooms.Where(r => r.ContactId == 7).ToListAsync(),
                     () => context.Rooms.Where(r => r.Contact!.Title == "Ann").ToListAsync(),
                     () => context.People.Where(p => p.Phone == null).ToListAsync(),
                 })
        {
            Assert.Contains("lacks. Ask HasColumnAsync first", (await Assert.ThrowsAsync<InvalidOperationException>(query)).Message);
        }

        Assert.Empty(gateway.CamlRequests);
        await using var @new = on(New);
        await @new.Rooms.Where(r => r.Color == "red" && r.Contact!.Title == "Ann").OrderBy(r => r.Color).ToListAsync();
    }

    [Theory]
    [InlineData(New, Old)]
    [InlineData(Old, New)]
    public async Task A_query_on_a_Site_lacking_a_column_that_is_not_optional_is_refused_every_time_and_on_one_that_has_it_never(string first, string second)
    {
        var (gateway, _) = Fake();
        foreach (var site in new[] { first, second, first, second })
        {
            await using var context = new StrictPeopleContext(new ListContextOptions().BindSiteRole("CustomerSite", new Uri(site)).UseGateway(gateway.ForAnotherListContext()));
            if (site == New)
            {
                Assert.Equal("1", (await context.People.SingleAsync()).Phone);
                continue;
            }

            var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.People.ToListAsync());
            Assert.Contains($"'Person.Phone' maps to column 'Phone', but List Lists/People on Site {Old}", error.Message);
            Assert.Contains("If only some Sites have the column, mark it with HasOptionalColumn(e => e.Phone).", error.Message);
        }

        Assert.All(gateway.CamlRequests, r => Assert.Equal(new Uri(New), r.Site));

        // Only the Site that lacks it is asked again for each query, since somebody may have added it by now.
        Assert.Single(gateway.SchemaRequests, r => r.Site == new Uri(New));
    }

    [Theory]
    [InlineData(New, Old)]
    [InlineData(Old, New)]
    public async Task So_is_a_query_that_reaches_the_List_lacking_it_through_a_lookup(string first, string second)
    {
        var gateway = new FakeSharePointGateway();
        AddWholeRooms(gateway, New);
        AddWholeRooms(gateway, Old);
        gateway.AddList(New, "Lists/People").Column("Title", FieldType.Text).Column("Phone", FieldType.Text);
        gateway.AddList(Old, "Lists/People").Column("Title", FieldType.Text);

        foreach (var site in new[] { first, second, first, second })
        {
            await using var context = new StrictRoomsContext(new ListContextOptions().BindSiteRole("CustomerSite", new Uri(site)).UseGateway(gateway.ForAnotherListContext()));
            foreach (var query in new[] { context.Rooms.Include(r => r.Contact), context.Rooms.Include(r => r.Guests), context.Rooms.Where(r => r.Contact!.Title == "Ann") })
            {
                if (site == New)
                {
                    await query.ToListAsync();
                    continue;
                }

                var error = await Assert.ThrowsAsync<InvalidOperationException>(() => query.ToListAsync());
                Assert.Contains($"'Person.Phone' maps to column 'Phone', but List Lists/People on Site {Old}", error.Message);
            }
        }

        Assert.All(gateway.CamlRequests, r => Assert.Equal(new Uri(New), r.Site));
    }

    [Theory]
    [InlineData("RoomColor", "Color", "Color")]
    [InlineData("Contact", "Contact", "ContactId")]
    [InlineData("Guests", "Guests", "GuestIds")]
    public async Task A_query_and_a_save_on_a_Site_lacking_any_kind_of_column_say_how_to_mark_it(string column, string inQuery, string inSave)
    {
        var gateway = new FakeSharePointGateway();
        AddWholeRooms(gateway, Old).Columns.RemoveAll(c => c.InternalName == column);
        await using var context = new StrictRoomsContext(new ListContextOptions().BindSiteRole("CustomerSite", new Uri(Old)).UseGateway(gateway));

        var query = await Assert.ThrowsAsync<InvalidOperationException>(() => context.Rooms.ToListAsync());
        context.Rooms.Add(new Room { Title = "added" });
        var save = await Assert.ThrowsAsync<InvalidOperationException>(() => context.SaveChangesAsync());

        Assert.All([query, save], error => Assert.Contains($"'{column}', but List Lists/Rooms on Site {Old}", error.Message));
        Assert.All([query, save], error => Assert.Contains("has no such column. ", error.Message));
        Assert.Contains($"If only some Sites have the column, mark it with HasOptionalColumn(e => e.{inQuery}).", query.Message);
        Assert.Contains($"If only some Sites have the column, mark it with HasOptionalColumn(e => e.{inSave}).", save.Message);
        Assert.Empty(gateway.CamlRequests);
        Assert.Empty(gateway.WriteBatches);
    }

    /// <summary>The model refuses an Optional Column as the key that a Relationship finds its items by, and has none to find them by if the property is ignored.</summary>
    [Fact]
    public async Task A_Site_lacking_the_key_that_a_Relationship_finds_its_items_by_is_not_told_to_mark_it_as_optional_or_to_ignore_it()
    {
        var (gateway, _, clients, _) = Engagements.Fake();
        clients.Columns.RemoveAll(c => c.InternalName == "ClientNumber");
        await using var context = Engagements.Context(gateway);

        var direct = await Assert.ThrowsAsync<InvalidOperationException>(() => context.Clients.Select(c => c.ClientNumber).ToListAsync());
        var included = await Assert.ThrowsAsync<InvalidOperationException>(() => context.Engagements.Where(e => e.Client!.ClientNumber == "C-1").ToListAsync());
        context.Clients.Add(new HubClient { Title = "New", ClientNumber = "C-1" }, c => c.ClientNumber);
        var save = await Assert.ThrowsAsync<InvalidOperationException>(() => context.SaveChangesAsync());

        Assert.All([direct, included, save], error =>
        {
            Assert.StartsWith("Property 'HubClient.ClientNumber' maps to column 'ClientNumber', but List Lists/Clients on Site ", error.Message);
            Assert.Contains(
                "Map the property to the column's internal name with HasColumnName(e => e.ClientNumber, \"InternalName\"). Every Site has to have the column, " +
                "since Logical Relationship 'Engagement.Client' finds its items by it.",
                error.Message);
        });
    }

    public sealed class Bad
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public int Rank { get; set; }
    }

    public sealed class NotNullableContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Bad> Items { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model) =>
            model.Entity<Bad>().ToList("Lists/Bad").InSiteRole("CustomerSite").HasOptionalColumn(b => b.Rank);
    }

    public sealed class NotMappedContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Bad> Items { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model) =>
            model.Entity<Bad>().ToList("Lists/Bad").InSiteRole("CustomerSite").HasOptionalColumn(b => b.Id);
    }

    [Fact]
    public void The_model_refuses_an_Optional_Column_on_a_property_that_cannot_hold_null_or_maps_to_no_column()
    {
        var options = new ListContextOptions().BindSiteRole("CustomerSite", new Uri(New)).UseGateway(new FakeSharePointGateway());

        Assert.Contains("Make the property nullable", Assert.Throws<InvalidOperationException>(() => new NotNullableContext(options)).Message);
        Assert.Contains("maps to no column", Assert.Throws<InvalidOperationException>(() => new NotMappedContext(options)).Message);
    }
}
