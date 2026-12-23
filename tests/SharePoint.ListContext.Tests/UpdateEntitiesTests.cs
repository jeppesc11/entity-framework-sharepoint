using PnP.Core.Model.SharePoint;
using SharePoint.Lists.Gateway;

namespace SharePoint.Lists.Tests;

/// <summary>
/// Updating Entities: each Update is a <c>PATCH</c> carrying the Item Version as <c>If-Match</c>, so SharePoint
/// refuses it with a Version Conflict if the item changed since it was read.
/// </summary>
public sealed class UpdateEntitiesTests
{
    [Fact]
    public async Task An_Update_of_an_Entity_read_through_the_List_Context_sends_every_column_with_its_Item_Version_and_stores_the_new_one()
    {
        var (gateway, list) = Notes.Fake();
        list.Row(7, ("Title", "Draft"), ("Amount", 1d), ("owshiddenversion", 3));
        await using var context = Notes.Context(gateway);
        var note = Assert.Single(await context.Notes.ToListAsync());

        note.Title = "Final";
        context.Notes.Update(note);
        var saved = await context.SaveChangesAsync();

        Assert.Equal(1, saved);
        var request = Assert.Single(Assert.Single(gateway.WriteBatches).Requests);
        Assert.Equal(new WriteRequest.Update(list.Id, 7, new ItemVersion(3), """{"Title":"Final","Amount":1}"""), request);
        Assert.Equal(7, note.Id);
        Assert.Equal("Final", list.Rows.Single().Values["Title"]);
        Assert.True(context.TryGetVersion(note, out var version));
        Assert.Equal(4, version);
    }

    [Fact]
    public async Task An_Update_of_an_item_changed_since_it_was_read_is_a_Version_Conflict_that_overwrites_nothing_and_leaves_the_other_changes_alone()
    {
        var (gateway, list) = Notes.Fake();
        list.Row(1, ("Title", "First"), ("owshiddenversion", 1)).Row(2, ("Title", "Second"), ("owshiddenversion", 5));
        await using var context = Notes.Context(gateway);
        var notes = await context.Notes.ToListAsync();
        list.ChangeElsewhere(2, ("Title", "Changed elsewhere"));
        var added = new Note { Title = "Added" };

        notes[0].Title = "First, edited";
        notes[1].Title = "Second, edited";
        context.Notes.Update(notes[0]);
        context.Notes.Update(notes[1]);
        context.Notes.Add(added);
        var error = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        Assert.Single(gateway.WriteBatches);
        Assert.Equal([ChangeOutcome.Succeeded, ChangeOutcome.Failed, ChangeOutcome.Succeeded], error.Changes.Select(c => c.Outcome));
        Assert.Equal([false, true, false], error.Changes.Select(c => c.IsVersionConflict));
        Assert.Equal([ChangeKind.Update, ChangeKind.Update, ChangeKind.Add], error.Changes.Select(c => c.Kind));
        Assert.Equal(412, error.Changes[1].Error!.StatusCode);
        Assert.Contains("Version Conflict", error.Message);
        Assert.Equal(["First, edited", "Changed elsewhere", "Added"], list.Rows.Select(r => r.Values["Title"]));

        // Only the conflicting Update stays queued, and it conflicts again until the item is read again.
        var again = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());
        Assert.Equal([notes[1]], again.Changes.Select(c => c.Entity));
        Assert.True(again.Changes[0].IsVersionConflict);
        Assert.Equal("Changed elsewhere", list.Rows[1].Values["Title"]);
    }

    [Fact]
    public async Task An_Entity_carrying_its_version_in_a_mapped_version_property_is_updated_by_another_List_Context_twice_in_a_row()
    {
        var gateway = new FakeSharePointGateway();
        var list = gateway.AddList(Projects.CustomerSiteUrl, "Lists/Tasks").Column("Title", FieldType.Text);
        list.Row(1, ("Title", "Read in an earlier request"), ("owshiddenversion", 6));
        await using var context = new VersionedTasksContext(new ListContextOptions()
            .BindSiteRole("CustomerSite", new Uri(Projects.CustomerSiteUrl)).UseGateway(gateway));
        var task = new VersionedTask { Id = 1, Title = "Posted back", Version = 6 };

        context.Tasks.Update(task);
        await context.SaveChangesAsync();
        task.Title = "Posted back again";
        context.Tasks.Update(task);
        await context.SaveChangesAsync();

        Assert.Equal(
            [
                new WriteRequest.Update(list.Id, 1, new ItemVersion(6), """{"Title":"Posted back"}"""),
                new WriteRequest.Update(list.Id, 1, new ItemVersion(7), """{"Title":"Posted back again"}"""),
            ],
            gateway.WriteBatches.Select(b => Assert.Single(b.Requests)));
        Assert.Equal(8, task.Version);
        Assert.Equal(8, list.Rows.Single().Values["owshiddenversion"]);
    }

    [Fact]
    public async Task An_Update_whose_Item_Version_is_unknown_fails_the_save_before_anything_is_sent_naming_the_Entity_item_and_List()
    {
        var (gateway, list) = Notes.Fake();
        list.Row(4, ("Title", "Existing"), ("owshiddenversion", 2));
        await using var context = Notes.Context(gateway);
        context.Notes.Add(new Note { Title = "Would be sent first" });
        context.Notes.Update(new Note { Id = 4, Title = "Never read" });

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.SaveChangesAsync());

        Assert.Contains("Note", error.Message);
        Assert.Contains("item 4", error.Message);
        Assert.Contains("Lists/Notes", error.Message);
        Assert.Contains("Item Version", error.Message);
        Assert.Contains("HasVersion", error.Message);
        Assert.Empty(gateway.Requests);
        Assert.Equal("Existing", list.Rows.Single().Values["Title"]);
    }

    [Fact]
    public async Task An_Update_of_an_Entity_without_an_Id_fails_the_save_before_anything_is_sent()
    {
        var (gateway, _) = Notes.Fake();
        await using var context = Notes.Context(gateway);
        context.Notes.Update(new Note { Title = "Not added yet" });

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.SaveChangesAsync());

        Assert.Contains("Note", error.Message);
        Assert.Contains("Id", error.Message);
        Assert.Contains("Lists/Notes", error.Message);
        Assert.Contains("Add", error.Message);
        Assert.Empty(gateway.Requests);
    }

    [Fact]
    public async Task An_Update_naming_columns_sends_only_those()
    {
        var (gateway, list) = Notes.Fake();
        list.Row(1, ("Title", "A"), ("Amount", 1d), ("owshiddenversion", 1)).Row(2, ("Title", "B"), ("Amount", 2d), ("owshiddenversion", 1));
        await using var context = Notes.Context(gateway);
        var notes = await context.Notes.ToListAsync();
        list.ChangeElsewhere(1, ("Amount", 10d));

        notes[0].Title = "A, edited";
        notes[0].Amount = null;
        notes[1].Amount = 20;
        context.Notes.Update(notes[0], n => new { n.Title });
        context.Notes.Update(notes[1], n => n.Amount);
        var error = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        Assert.Equal(["""{"Title":"A, edited"}""", """{"Amount":20}"""], Assert.Single(gateway.WriteBatches).Requests.Select(r => r.Body));

        // Naming columns does not skip the version check: the first item changed since it was read.
        Assert.Equal([true, false], error.Changes.Select(c => c.IsVersionConflict));
        Assert.Equal([("A", (object?)10d), ("B", 20d)], list.Rows.Select(r => ((string)r.Values["Title"]!, r.Values["Amount"])));
    }

    /// <summary>
    /// SharePoint checks the version before it saves. Those that all pass that check, since they save at the very same moment, it tells apart when it
    /// saves: all but one get a <c>409</c> with one of these two codes (verified on a tenant, where it was the most common answer).
    /// </summary>
    [Theory]
    [InlineData("-2130575305, Microsoft.SharePoint.SPException", true)]
    [InlineData("-2130246326, Microsoft.SharePoint.SPException", true)]
    [InlineData("-2130575169, Microsoft.SharePoint.SPDuplicateValuesFoundException", false)]
    public async Task A_change_that_loses_to_one_saved_at_the_very_same_time_is_a_Version_Conflict_too(string code, bool isConflict)
    {
        var (gateway, list) = Notes.Fake();
        list.Row(1, ("Title", "A"), ("owshiddenversion", 1)).RefusesChange = _ => new SharePointError(409, code, "Save Conflict.");
        await using var context = Notes.Context(gateway);
        var note = await context.Notes.SingleAsync();
        context.Notes.Update(note, n => n.Title);

        var change = Assert.Single((await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync())).Changes);

        Assert.Equal(ChangeOutcome.Failed, change.Outcome);
        Assert.Equal(isConflict, change.IsVersionConflict);
        Assert.Equal(isConflict, change.ToString().Contains("Version Conflict"));
    }

    [Fact]
    public async Task A_whole_Update_of_an_instance_read_only_partly_through_a_Select_fails_before_anything_is_sent_but_naming_columns_works()
    {
        var gateway = new FakeSharePointGateway();
        var notes = gateway.AddList(Notes.CustomerSiteUrl, "Lists/Notes").Column("Title", FieldType.Text).Column("Amount", FieldType.Number)
            .Row(5, ("Title", "N5"), ("Amount", 9d), ("owshiddenversion", 3));
        gateway.AddList(Notes.CustomerSiteUrl, "Lists/NoteComments").Column("Title", FieldType.Text).Column("CommentNote", FieldType.Lookup)
            .Row(1, ("Title", "C1"), ("CommentNote", Relations.Lookup(5)), ("owshiddenversion", 1),
                ("Note_owshiddenversion", new Projected(5, "3")), ("Note_Title", new Projected(5, "N5")));
        await using var context = Notes.Context(gateway);

        // The comment is read whole, but of its note only the Title: its Amount reads as null.
        var read = Assert.Single(await context.Comments.Select(c => new { Comment = c, NoteTitle = c.Note!.Title }).ToListAsync());
        var note = read.Comment.Note!;
        Assert.Null(note.Amount);
        note.Title = "N5, edited";
        context.Notes.Update(note);

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.SaveChangesAsync());

        Assert.Contains("Note item 5", error.Message);
        Assert.Contains("Lists/Notes", error.Message);
        Assert.Contains("Select", error.Message);
        Assert.Empty(gateway.WriteBatches);

        await using var other = Notes.Context(gateway);
        var partly = Assert.Single(await other.Comments.Select(c => new { Comment = c, NoteTitle = c.Note!.Title }).ToListAsync()).Comment.Note!;
        partly.Title = "N5, edited";
        other.Notes.Update(partly, n => new { n.Title });
        await other.SaveChangesAsync();
        Assert.Equal("""{"Title":"N5, edited"}""", Assert.Single(Assert.Single(gateway.WriteBatches).Requests).Body);
        Assert.Equal(9d, notes.Rows.Single().Values["Amount"]);
    }

    [Theory]
    [InlineData("Id")]
    [InlineData("Computed")]
    [InlineData("Navigation")]
    public async Task Naming_anything_but_mapped_columns_to_update_fails_when_registering_it(string named)
    {
        var (gateway, _) = Notes.Fake();
        await using var context = Notes.Context(gateway);
        var comment = new NoteComment { Id = 1, Title = "x" };

        var error = Assert.Throws<ArgumentException>(() =>
        {
            switch (named)
            {
                case "Id": context.Comments.Update(comment, c => new { c.Id, c.Title }); break;
                case "Computed": context.Comments.Update(comment, c => c.Title + "!"); break;
                default: context.Comments.Update(comment, c => new { c.Title, c.Note }); break;
            }
        });

        Assert.Contains("NoteComment", error.Message);
        Assert.Equal("columns", error.ParamName);
        await context.SaveChangesAsync();
        Assert.Empty(gateway.WriteBatches);
    }

    [Fact]
    public async Task Naming_a_column_declared_on_a_base_class_sends_it()
    {
        var gateway = new FakeSharePointGateway();
        var list = gateway.AddList(Notes.CustomerSiteUrl, "Lists/Notes").Column("Title", FieldType.Text).Column("Amount", FieldType.Number)
            .Row(3, ("Title", "Base"), ("Amount", 1d), ("owshiddenversion", 2));
        await using var context = new DerivedNotesContext(new ListContextOptions()
            .BindSiteRole("CustomerSite", new Uri(Notes.CustomerSiteUrl)).UseGateway(gateway));
        var note = Assert.Single(await context.Notes.ToListAsync());

        note.Title = "Derived";
        context.Notes.Update(note, n => new { n.Title });
        await context.SaveChangesAsync();

        Assert.Equal("""{"Title":"Derived"}""", Assert.Single(Assert.Single(gateway.WriteBatches).Requests).Body);
        Assert.Equal("Derived", list.Rows.Single().Values["Title"]);
    }

    public abstract class NoteBase
    {
        public int Id { get; set; }
        public string? Title { get; set; }
    }

    public sealed class DerivedNote : NoteBase
    {
        public double? Amount { get; set; }
    }

    public sealed class DerivedNotesContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<DerivedNote> Notes { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model) =>
            model.Entity<DerivedNote>().ToList("Lists/Notes").InSiteRole("CustomerSite");
    }
}
