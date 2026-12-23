using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.Tests;

/// <summary>
/// SharePoint's REST API enforces neither a Choice column's choices nor a required column (verified on a tenant): the library
/// refuses such a change once the List's schema is read, before anything is sent, naming the Entity, the item, the property, the
/// column, the List and the Site.
/// </summary>
public sealed class ChoiceAndRequiredTests
{
    public static TheoryData<string> ValuesNotAmongTheChoices => ["text", "enum", "MultiChoice entry"];

    [Theory]
    [MemberData(nameof(ValuesNotAmongTheChoices))]
    public async Task A_value_not_among_a_Choice_columns_choices_fails_the_save_before_any_write(string value)
    {
        var (gateway, list) = Typed.Fake();
        if (value == "enum")
        {
            list.Columns[list.Columns.FindIndex(c => c.InternalName == "Stage")] = new("Stage", FieldType.Choice) { Choices = ["Planned", "Active"] };
        }

        await using var context = new LooseTypedContext(Options(gateway));
        await using var typed = Typed.Context(gateway.ForAnotherListContext());
        context.Items.Add(new LooseTypedItem { Title = "Fine", Stage = "Active", Tags = ["Red", "Blue"] });
        switch (value)
        {
            case "text": context.Items.Add(new LooseTypedItem { Title = "Bad", Stage = "Bogus" }); break;
            case "enum": typed.Items.Add(new TypedItem { Title = "Bad", Stage = Stage.Closed }); break;
            default: context.Items.Add(new LooseTypedItem { Title = "Bad", Tags = ["Red", "Bogus"] }); break;
        }

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => value == "enum" ? typed.SaveChangesAsync() : context.SaveChangesAsync());

        var (entity, property, column) = value switch
        {
            "text" => ("LooseTypedItem", "Stage", "Choice column 'Stage'"),
            "enum" => ("TypedItem", "Stage", "Choice column 'Stage'"),
            _ => ("LooseTypedItem", "Tags", "MultiChoice column 'Tags'"),
        };
        Assert.Contains($"a new {entity}", error.Message);
        Assert.Contains($"'{entity}.{property}'", error.Message);
        Assert.Contains(column, error.Message);
        Assert.Contains(value == "enum" ? "'Closed'" : "'Bogus'", error.Message);
        Assert.Contains(value == "enum" ? "Planned, Active" : value == "text" ? "Planned, Active, Closed" : "Red, Green, Blue", error.Message);
        Assert.Contains("Lists/Typed", error.Message);
        Assert.Contains(Typed.CustomerSiteUrl, error.Message);
        Assert.Contains("Nothing was sent", error.Message);
        Assert.Empty(gateway.WriteBatches);
    }

    [Fact]
    public async Task A_value_not_among_the_choices_of_a_column_taking_fill_in_choices_is_sent()
    {
        var (gateway, list) = Typed.Fake();
        list.Columns[list.Columns.FindIndex(c => c.InternalName == "Stage")] = new("Stage", FieldType.Choice) { Choices = ["Planned"], FillInChoice = true };
        await using var context = new LooseTypedContext(Options(gateway));
        context.Items.Add(new LooseTypedItem { Title = "Filled in", Stage = "Bogus" });

        Assert.Equal(1, await context.SaveChangesAsync());
        Assert.Equal("Bogus", list.Rows.Single().Values["Stage"]);
    }

    [Fact]
    public async Task An_Update_naming_a_Choice_value_not_among_the_choices_fails_but_one_naming_other_columns_is_sent()
    {
        var (gateway, list) = Typed.Fake();
        list.Row(4, ("Title", "Read"), ("Stage", "Stored elsewhere"), ("owshiddenversion", 1));
        await using var context = new LooseTypedContext(Options(gateway));
        var read = Assert.Single(await context.Items.ToListAsync());

        context.Items.Update(read, i => i.Stage);
        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.SaveChangesAsync());
        Assert.Contains("LooseTypedItem item 4", error.Message);
        Assert.Contains("'Stored elsewhere'", error.Message);
        Assert.Empty(gateway.WriteBatches);

        Assert.True(context.DiscardPendingChange(read));
        read.Title = "Renamed";
        context.Items.Update(read, i => i.Title);
        Assert.Equal(1, await context.SaveChangesAsync());
    }

    public static TheoryData<string> EmptyRequiredColumns => ["null text", "empty text", "empty MultiChoice", "null lookup id", "empty multi-value lookup"];

    [Theory]
    [MemberData(nameof(EmptyRequiredColumns))]
    public async Task An_Add_leaving_a_required_column_empty_fails_the_save_before_any_write(string empty)
    {
        var (gateway, _) = Tickets.Fake();
        await using var context = Tickets.Context(gateway);
        var ticket = Tickets.Valid();
        switch (empty)
        {
            case "null text": ticket.Reference = null; break;
            case "empty text": ticket.Reference = ""; break;
            case "empty MultiChoice": ticket.Labels = []; break;
            case "null lookup id": ticket.NoteId = null; break;
            default: ticket.RelatedIds = []; break;
        }

        context.Tickets.Add(Tickets.Valid());
        context.Tickets.Add(ticket);
        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.SaveChangesAsync());

        var (property, column) = empty switch
        {
            "empty MultiChoice" => ("Labels", "Labels"),
            "null lookup id" => ("NoteId", "TicketNote"),
            "empty multi-value lookup" => ("RelatedIds", "TicketRelated"),
            _ => ("Reference", "Reference"),
        };
        Assert.Contains("a new Ticket", error.Message);
        Assert.Contains($"'Ticket.{property}'", error.Message);
        Assert.Contains($"required column '{column}'", error.Message);
        Assert.Contains("Lists/Tickets", error.Message);
        Assert.Contains(Notes.CustomerSiteUrl, error.Message);
        Assert.Contains("Nothing was sent", error.Message);
        Assert.Empty(gateway.WriteBatches);
    }

    [Fact]
    public async Task An_Add_of_an_Entity_not_mapping_a_required_column_fails_the_save_before_any_write_but_hidden_and_read_only_ones_are_not_required()
    {
        var (gateway, list) = Tickets.Fake();
        list.Column("Hidden", FieldType.Text, required: true, hidden: true)
            .Column("Stamp", FieldType.Text, required: true, readOnlyField: true)
            .Column("Approver", FieldType.Text, required: true);
        await using var context = Tickets.Context(gateway);
        context.Tickets.Add(Tickets.Valid());

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.SaveChangesAsync());

        Assert.Contains("a new Ticket", error.Message);
        Assert.Contains("required column 'Approver'", error.Message);
        Assert.Contains("maps no property", error.Message);
        Assert.DoesNotContain("Hidden", error.Message);
        Assert.DoesNotContain("Stamp", error.Message);
        Assert.Empty(gateway.WriteBatches);

        list.Columns.RemoveAt(list.Columns.Count - 1);
        await using var other = Tickets.Context(gateway.ForAnotherListContext());
        other.Tickets.Add(Tickets.Valid());
        Assert.Equal(1, await other.SaveChangesAsync());
    }

    [Fact]
    public async Task An_Add_of_an_Entity_not_mapping_a_required_column_with_a_default_is_sent_and_SharePoint_fills_the_default()
    {
        var (gateway, list) = Tickets.Fake();
        list.Column("Kind", FieldType.Choice, required: true, choices: ["Bug", "Idea"], defaultValue: "Idea");
        await using var context = Tickets.Context(gateway);
        context.Tickets.Add(Tickets.Valid());

        Assert.Equal(1, await context.SaveChangesAsync());
        Assert.Equal("Idea", list.Rows.Single().Values["Kind"]);
    }

    [Fact]
    public async Task Title_is_checked_only_when_the_List_makes_it_required()
    {
        var (gateway, list) = Tickets.Fake();
        await using var context = Tickets.Context(gateway);
        var untitled = Tickets.Valid();
        untitled.Title = null;
        context.Tickets.Add(untitled);

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.SaveChangesAsync());
        Assert.Contains("required column 'Title'", error.Message);
        Assert.Empty(gateway.WriteBatches);

        list.Columns[list.Columns.FindIndex(c => c.InternalName == "Title")] = new("Title", FieldType.Text) { Required = false };
        await using var optional = Tickets.Context(gateway.ForAnotherListContext());
        var alsoUntitled = Tickets.Valid();
        alsoUntitled.Title = null;
        optional.Tickets.Add(alsoUntitled);

        Assert.Equal(1, await optional.SaveChangesAsync());
    }

    [Fact]
    public async Task An_Update_emptying_a_required_column_it_writes_fails_but_one_naming_only_other_columns_is_sent()
    {
        var (gateway, list) = Tickets.Fake();
        list.Row(5, ("Title", "Read"), ("Reference", null), ("Labels", null), ("TicketNote", new FieldLookupValue(-1)),
            ("TicketRelated", Catalog.Lookups()), ("owshiddenversion", 1));
        await using var context = Tickets.Context(gateway);
        var read = Assert.Single(await context.Tickets.ToListAsync());

        context.Tickets.Update(read);
        var whole = await Assert.ThrowsAsync<InvalidOperationException>(() => context.SaveChangesAsync());
        Assert.Contains("Ticket item 5", whole.Message);
        Assert.Contains("required column 'Reference'", whole.Message);

        Assert.True(context.DiscardPendingChange(read));
        context.Tickets.Update(read, t => new { t.Title, t.Labels });
        var named = await Assert.ThrowsAsync<InvalidOperationException>(() => context.SaveChangesAsync());
        Assert.Contains("required column 'Labels'", named.Message);
        Assert.Empty(gateway.WriteBatches);

        Assert.True(context.DiscardPendingChange(read));
        read.Title = "Renamed";
        context.Tickets.Update(read, t => t.Title);
        Assert.Equal(1, await context.SaveChangesAsync());
        Assert.Equal("""{"Title":"Renamed"}""", Assert.Single(gateway.WriteBatches).Requests.Single().Body);
    }

    private static ListContextOptions Options(FakeSharePointGateway gateway) =>
        new ListContextOptions().BindSiteRole("CustomerSite", new Uri(Typed.CustomerSiteUrl)).UseGateway(gateway);

    /// <summary>The Typed List with its Choice column read and written as text.</summary>
    public sealed class LooseTypedItem
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public string? Stage { get; set; }
        public IReadOnlyList<string>? Tags { get; set; }
    }

    private sealed class LooseTypedContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<LooseTypedItem> Items { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model) =>
            model.Entity<LooseTypedItem>().ToList("Lists/Typed").InSiteRole("CustomerSite");
    }

    /// <summary>A ticket whose every column is required: Title, Reference, Labels, and its note and related notes.</summary>
    public sealed class Ticket
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public string? Reference { get; set; }
        public IReadOnlyList<string>? Labels { get; set; }
        public int? NoteId { get; set; }
        public Note? Note { get; set; }
        public IReadOnlyList<int>? RelatedIds { get; set; }
        public IReadOnlyList<Note>? Related { get; set; }
    }

    private sealed class TicketsContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Ticket> Tickets { get; set; } = null!;
        public ListSet<Note> Notes { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model)
        {
            model.Entity<Note>().ToList("Lists/Notes").InSiteRole("CustomerSite");
            model.Entity<Ticket>()
                .ToList("Lists/Tickets")
                .InSiteRole("CustomerSite")
                .HasOne(t => t.Note).ViaLookup("TicketNote", t => t.NoteId)
                .HasMany(t => t.Related).ViaLookup("TicketRelated", t => t.RelatedIds);
        }
    }

    private static class Tickets
    {
        public static (FakeSharePointGateway Gateway, FakeSharePointGateway.FakeList List) Fake()
        {
            var (gateway, _) = Lists.Tests.Notes.Fake();
            var list = gateway.AddList(Lists.Tests.Notes.CustomerSiteUrl, "Lists/Tickets")
                .Column("Title", FieldType.Text, required: true)
                .Column("Reference", FieldType.Text, required: true)
                .Column("Labels", FieldType.MultiChoice, required: true, choices: ["Bug", "Idea"])
                .Column("TicketNote", FieldType.Lookup, required: true)
                .Column("TicketRelated", FieldType.Lookup, allowsMultipleValues: true, required: true);
            return (gateway, list);
        }

        public static TicketsContext Context(FakeSharePointGateway gateway) =>
            new(new ListContextOptions().BindSiteRole("CustomerSite", new Uri(Lists.Tests.Notes.CustomerSiteUrl)).UseGateway(gateway));

        public static Ticket Valid() => new() { Title = "Valid", Reference = "R-1", Labels = ["Bug"], NoteId = 1, RelatedIds = [1, 2] };
    }
}
