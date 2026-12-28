using PnP.Core.Model.SharePoint;
using SharePoint.Lists.Gateway;

namespace SharePoint.Lists.Tests;

/// <summary>
/// Removing Entities: <c>Remove</c> recycles the item, which SharePoint cannot version-check;
/// <c>Remove(entity, permanently: true)</c> deletes it with its Item Version as <c>If-Match</c>, refused as a Version
/// Conflict if the item changed since it was read.
/// </summary>
public sealed class RemoveEntitiesTests
{
    /// <summary>Removing writes no column, so the List may lack one. A kept schema that lacks it is read again, but not for every item.</summary>
    [Fact]
    public async Task Removing_many_items_of_a_List_that_lacks_a_mapped_column_reads_its_schema_again_once()
    {
        var (gateway, list) = Notes.Fake();
        list.Columns.RemoveAll(c => c.InternalName == "Amount");
        await using var context = Notes.Context(gateway);
        foreach (var id in Enumerable.Range(1, 50))
        {
            list.Row(id, ("Title", $"Note {id}"));
            context.Notes.Remove(new Note { Id = id });
        }

        Assert.Equal(50, await context.SaveChangesAsync());

        Assert.Equal(2, gateway.SchemaRequests.Count());
    }

    [Fact]
    public async Task Remove_recycles_the_item_without_a_version_check_even_when_it_changed_since_it_was_read()
    {
        var (gateway, list) = Notes.Fake();
        list.Row(7, ("Title", "Draft"), ("Amount", 1d), ("owshiddenversion", 3));
        await using var context = Notes.Context(gateway);
        var note = Assert.Single(await context.Notes.ToListAsync());
        list.ChangeElsewhere(7, ("Title", "Changed elsewhere"));

        context.Notes.Remove(note);
        var saved = await context.SaveChangesAsync();

        Assert.Equal(1, saved);
        var request = Assert.Single(Assert.Single(gateway.WriteBatches).Requests);
        Assert.Equal(new WriteRequest.Recycle(list.Id, 7), request);
        Assert.Empty(list.Rows);
        Assert.Equal("Changed elsewhere", Assert.Single(list.Recycled).Values["Title"]);
    }

    [Fact]
    public async Task Remove_permanently_deletes_with_the_Item_Version_and_an_item_changed_since_it_was_read_is_a_Version_Conflict_that_deletes_nothing()
    {
        var (gateway, list) = Notes.Fake();
        list.Row(1, ("Title", "Kept"), ("owshiddenversion", 2))
            .Row(2, ("Title", "Deleted"), ("owshiddenversion", 4))
            .Row(3, ("Title", "Recycled"), ("owshiddenversion", 1))
            .Row(4, ("Title", "Updated"), ("owshiddenversion", 1));
        await using var context = Notes.Context(gateway);
        var notes = await context.Notes.ToListAsync();
        list.ChangeElsewhere(1, ("Title", "Changed elsewhere"));

        context.Notes.Add(new Note { Title = "Added" });
        context.Notes.Remove(notes[0], permanently: true);
        context.Notes.Remove(notes[1], permanently: true);
        context.Notes.Remove(notes[2]);
        notes[3].Title = "Updated, edited";
        context.Notes.Update(notes[3]);
        var error = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        Assert.Equal(
            [
                new WriteRequest.Add(list.Id, """{"Title":"Added","Amount":null}"""),
                new WriteRequest.Delete(list.Id, 1, new ItemVersion(2)),
                new WriteRequest.Delete(list.Id, 2, new ItemVersion(4)),
                new WriteRequest.Recycle(list.Id, 3),
                new WriteRequest.Update(list.Id, 4, new ItemVersion(1), """{"Title":"Updated, edited","Amount":null}"""),
            ],
            Assert.Single(gateway.WriteBatches).Requests);
        Assert.Equal([ChangeKind.Add, ChangeKind.Delete, ChangeKind.Delete, ChangeKind.Recycle, ChangeKind.Update], error.Changes.Select(c => c.Kind));
        Assert.Equal(
            [ChangeOutcome.Succeeded, ChangeOutcome.Failed, ChangeOutcome.Succeeded, ChangeOutcome.Succeeded, ChangeOutcome.Succeeded],
            error.Changes.Select(c => c.Outcome));
        Assert.True(error.Changes[1].IsVersionConflict);
        Assert.Equal(["Changed elsewhere", "Updated, edited", "Added"], list.Rows.Select(r => r.Values["Title"]));
        Assert.Equal("Recycled", Assert.Single(list.Recycled).Values["Title"]);

        // Only the conflicting delete stays queued, and it conflicts again until the item is read again.
        var again = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());
        Assert.Equal([notes[0]], again.Changes.Select(c => c.Entity));
        Assert.True(again.Changes[0].IsVersionConflict);
        Assert.Equal(3, list.Rows.Count);
    }

    /// <summary>Otherwise SharePoint would be asked to change an item that is gone, or one that has been restored since.</summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task An_Update_of_an_object_whose_item_was_removed_is_refused_before_anything_is_sent(bool permanently)
    {
        var (gateway, list) = Notes.Fake();
        list.Row(1, ("Title", "A"), ("owshiddenversion", 2));
        await using var context = Notes.Context(gateway);
        var note = Assert.Single(await context.Notes.ToListAsync());
        context.Notes.Remove(note, permanently);
        Assert.Equal(1, await context.SaveChangesAsync());

        context.Notes.Update(note, n => n.Title);
        var error = await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync());

        Assert.Contains("its Item Version is unknown", error.Message);
        Assert.Single(gateway.WriteBatches);
    }

    [Fact]
    public async Task A_permanent_delete_whose_Item_Version_is_unknown_fails_the_save_before_anything_is_sent_but_a_recycle_needs_none()
    {
        var (gateway, list) = Notes.Fake();
        list.Row(4, ("Title", "Existing"), ("owshiddenversion", 2)).Row(5, ("Title", "Other"), ("owshiddenversion", 1));
        await using var context = Notes.Context(gateway);
        context.Notes.Add(new Note { Title = "Would be sent first" });
        context.Notes.Remove(new Note { Id = 4 }, permanently: true);

        var error = await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync());

        Assert.Contains("delete Note item 4", error.Message);
        Assert.Contains("Lists/Notes", error.Message);
        Assert.Contains("Item Version", error.Message);
        Assert.Contains("HasVersion", error.Message);
        Assert.Contains("Remove(entity)", error.Message);
        Assert.Empty(gateway.Requests);
        Assert.Equal(2, list.Rows.Count);

        // An Entity never read, carrying only its Id, can be recycled: a recycle is not version-checked.
        await using var other = Notes.Context(gateway);
        other.Notes.Remove(new Note { Id = 5 });
        Assert.Equal(1, await other.SaveChangesAsync());
        Assert.Equal(5, Assert.Single(list.Recycled).Id);
    }

    /// <summary>A lookup with Cascade delete has SharePoint remove the items that point at the removed one too, and its answer does not tell of them.</summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task Items_that_SharePoint_removes_along_with_another_are_not_counted(bool permanently)
    {
        var gateway = new FakeSharePointGateway();
        gateway.AddList(Notes.CustomerSiteUrl, "Lists/Notes").Column("Title", FieldType.Text).Column("Amount", FieldType.Number)
            .Row(7, ("Title", "Removed"), ("owshiddenversion", 1));
        var comments = gateway.AddList(Notes.CustomerSiteUrl, "Lists/NoteComments").Column("Title", FieldType.Text).Column("CommentNote", FieldType.Lookup)
            .Row(1, ("Title", "First"), ("CommentNote", new FieldLookupValue(7)))
            .Row(2, ("Title", "Second"), ("CommentNote", new FieldLookupValue(7)));
        gateway.OnWriteBatch = _ => comments.Rows.Clear();
        await using var context = Notes.Context(gateway);

        context.Notes.Remove(await context.Notes.SingleAsync(), permanently);

        Assert.Equal(1, await context.SaveChangesAsync());
        Assert.Empty(await context.Comments.ToListAsync());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task Removing_an_Entity_without_an_Id_fails_the_save_before_anything_is_sent(bool permanently)
    {
        var (gateway, _) = Notes.Fake();
        await using var context = Notes.Context(gateway);
        context.Notes.Remove(new Note { Title = "Not added yet" }, permanently);

        var error = await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync());

        Assert.Contains(permanently ? "Cannot permanently delete Note" : "Cannot recycle Note", error.Message);
        Assert.Contains("Id is 0", error.Message);
        Assert.Contains("Lists/Notes", error.Message);
        Assert.Empty(gateway.Requests);
    }

    [Fact]
    public async Task An_Entity_mapping_columns_that_cannot_be_written_can_be_removed()
    {
        var (gateway, list) = People.Fake();
        list.Row(1, ("Title", "A"), ("Owner", People.Person(8)), ("owshiddenversion", 1))
            .Row(2, ("Title", "B"), ("Owner", People.Person(8)), ("owshiddenversion", 1));
        await using var context = new PersonValueAssignmentsContext(People.Options(gateway));
        var assignments = await context.Assignments.ToListAsync();

        context.Assignments.Remove(assignments[0]);
        context.Assignments.Remove(assignments[1], permanently: true);

        Assert.Equal(2, await context.SaveChangesAsync());
        Assert.Empty(list.Rows);
        Assert.Equal(1, Assert.Single(list.Recycled).Id);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task A_removed_Entity_keeps_its_Id_but_loses_its_Item_Version_so_a_later_Update_fails_before_anything_is_sent(bool permanently)
    {
        var gateway = new FakeSharePointGateway();
        gateway.AddList(Projects.CustomerSiteUrl, "Lists/Tasks").Column("Title", FieldType.Text)
            .Row(3, ("Title", "Read"), ("owshiddenversion", 6));
        await using var context = new VersionedTasksContext(new ListContextOptions()
            .BindSiteRole("CustomerSite", new Uri(Projects.CustomerSiteUrl)).UseGateway(gateway));
        var task = Assert.Single(await context.Tasks.ToListAsync());
        Assert.Equal(6, task.Version);

        context.Tasks.Remove(task, permanently);
        await context.SaveChangesAsync();

        Assert.Equal(3, task.Id);
        Assert.Null(task.Version);
        Assert.False(context.TryGetVersion(task, out _));
        task.Title = "Edited after removal";
        context.Tasks.Update(task);
        var error = await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync());
        Assert.Contains("Item Version is unknown", error.Message);
        Assert.Single(gateway.WriteBatches);
    }

    [Fact]
    public async Task Recycling_an_item_that_no_longer_exists_fails_with_SharePoints_error_and_stays_queued()
    {
        var (gateway, list) = Notes.Fake();
        list.Row(1, ("Title", "Gone"), ("owshiddenversion", 1)).Row(2, ("Title", "Recycled"), ("owshiddenversion", 1));
        await using var context = Notes.Context(gateway);
        var notes = await context.Notes.ToListAsync();
        list.Rows.RemoveAt(0);

        context.Notes.Remove(notes[0]);
        context.Notes.Remove(notes[1]);
        var error = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        Assert.Equal([ChangeOutcome.Failed, ChangeOutcome.Succeeded], error.Changes.Select(c => c.Outcome));
        Assert.Equal(400, error.Changes[0].Error!.StatusCode);
        Assert.False(error.Changes[0].IsVersionConflict);
        var again = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());
        Assert.Equal([notes[0]], again.Changes.Select(c => c.Entity));
    }
}
