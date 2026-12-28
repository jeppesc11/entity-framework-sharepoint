using Microsoft.Extensions.Logging;
using SharePoint.Lists.Gateway;

namespace SharePoint.Lists.Tests;

public sealed class AddEntitiesTests
{
    [Fact]
    public async Task SaveChangesAsync_sends_an_added_Entity_as_a_POST_of_its_columns_and_gives_it_its_new_Id_and_Item_Version()
    {
        var (gateway, list) = Notes.Fake();
        list.Row(4, ("Title", "Existing"), ("Amount", 1d));
        await using var context = Notes.Context(gateway);
        var note = new Note { Title = "Write the spec", Amount = 2.5 };

        context.Notes.Add(note);
        var saved = await context.SaveChangesAsync();

        Assert.Equal(1, saved);
        var batch = Assert.Single(gateway.WriteBatches);
        Assert.Equal(new Uri(Notes.CustomerSiteUrl), batch.Site);
        var request = Assert.Single(batch.Requests);
        Assert.Equal(new WriteRequest.Add(list.Id, """{"Title":"Write the spec","Amount":2.5}"""), request);
        Assert.Equal(5, note.Id);

        // Not public before a version property can be mapped; an Update sends it.
        Assert.True(context.TryGetVersion(note, out var version));
        Assert.Equal(1, version);
    }

    [Fact]
    public async Task Added_Entities_are_sent_in_registration_order_in_batches_of_at_most_100()
    {
        var (gateway, list) = Notes.Fake();
        await using var context = Notes.Context(gateway);
        var notes = Enumerable.Range(1, 250).Select(i => new Note { Title = $"Note {i}" }).ToList();

        notes.ForEach(context.Notes.Add);
        var saved = await context.SaveChangesAsync();

        Assert.Equal(250, saved);
        Assert.Equal([100, 100, 50], gateway.WriteBatches.Select(b => b.Requests.Count));
        Assert.Equal(
            notes.Select(n => $$"""{"Title":"{{n.Title}}","Amount":null}"""),
            gateway.WriteBatches.SelectMany(b => b.Requests).Select(r => r.Body));
        Assert.Equal(Enumerable.Range(1, 250), notes.Select(n => n.Id));
        Assert.Equal(notes.Select(n => n.Title), list.Rows.Select(r => r.Values["Title"]));
    }

    [Fact]
    public async Task When_one_Add_of_a_batch_fails_the_others_are_created_and_the_exception_reports_every_change()
    {
        var (gateway, list) = Notes.Fake();
        var duplicate = new SharePointError(409, "-2130575169, Microsoft.SharePoint.SPDuplicateValuesFoundException", "This value already exists in the list.");
        list.RefusesAdd = values => (string?)values["Title"] == "Duplicate" ? duplicate : null;
        await using var context = Notes.Context(gateway);
        Note first = new() { Title = "First" }, failing = new() { Title = "Duplicate" }, third = new() { Title = "Third", Amount = 3 };

        context.Notes.Add(first);
        context.Notes.Add(failing);
        context.Notes.Add(third);
        var error = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        Assert.Single(gateway.WriteBatches);
        Assert.Equal(["First", "Third"], list.Rows.Select(r => r.Values["Title"]));
        Assert.Equal([first, failing, third], error.Changes.Select(c => c.Entity));
        Assert.Equal([ChangeOutcome.Succeeded, ChangeOutcome.Failed, ChangeOutcome.Succeeded], error.Changes.Select(c => c.Outcome));
        Assert.All(error.Changes, c => Assert.Equal(ChangeKind.Add, c.Kind));
        Assert.All(error.Changes, c => Assert.Equal("Lists/Notes", c.List));
        Assert.All(error.Changes, c => Assert.Equal(new Uri(Notes.CustomerSiteUrl), c.Site));
        Assert.Same(duplicate, error.Changes[1].Error);
        Assert.Null(error.Changes[0].Error);
        Assert.Contains("1 of 3 changes were not saved", error.Message);
        Assert.Contains("(409 -2130575169, Microsoft.SharePoint.SPDuplicateValuesFoundException)", error.Message);
        Assert.Equal([1, 0, 2], new[] { first, failing, third }.Select(n => n.Id));
    }

    [Fact]
    public async Task Saving_again_after_fixing_the_cause_sends_only_the_changes_still_queued_with_their_values_as_they_are_now()
    {
        var (gateway, list) = Notes.Fake();
        list.RefusesAdd = values => (string?)values["Title"] == "Duplicate" ? new SharePointError(409, null, "This value already exists in the list.") : null;
        await using var context = Notes.Context(gateway);
        Note first = new() { Title = "First" }, failing = new() { Title = "Duplicate" };
        context.Notes.Add(first);
        context.Notes.Add(failing);
        await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        failing.Title = "Second";
        var saved = await context.SaveChangesAsync();

        Assert.Equal(1, saved);
        var retry = Assert.Single(gateway.WriteBatches.Skip(1).SelectMany(b => b.Requests));
        Assert.Equal("""{"Title":"Second","Amount":null}""", retry.Body);
        Assert.Equal(2, failing.Id);
        Assert.Equal(["First", "Second"], list.Rows.Select(r => r.Values["Title"]));
        Assert.Equal(0, await context.SaveChangesAsync());
        Assert.Equal(2, gateway.WriteBatches.Count());
    }

    /// <summary>Not 0, which is what a save returns that had nothing to save.</summary>
    [Fact]
    public async Task A_save_cancelled_while_it_waits_for_its_turn_on_the_Site_throws_and_the_next_one_sends_its_changes()
    {
        var (gateway, list) = Notes.Fake();
        var log = new RecordingLoggerProvider();
        using var loggerFactory = LoggerFactory.Create(logging => logging.AddProvider(log).SetMinimumLevel(LogLevel.Debug));
        await using var context = Notes.Context(gateway, loggerFactory);
        await context.Notes.ToListAsync();
        var answered = new TaskCompletionSource();
        gateway.AnswersQueriesAfter = answered.Task;
        var query = context.Notes.ToListAsync();
        var note = new Note { Title = "Later" };
        context.Notes.Add(note);
        using var cancellation = new CancellationTokenSource();

        var saving = context.SaveChangesAsync(cancellation.Token);
        Assert.Contains(log.Entries, entry => entry.EventId.Name == "SendingWriteBatch");
        await cancellation.CancelAsync();
        var error = await Assert.ThrowsAnyAsync<OperationCanceledException>(() => saving.WaitAsync(TimeSpan.FromSeconds(10)));

        Assert.Equal(cancellation.Token, error.CancellationToken);
        Assert.Empty(gateway.WriteBatches);
        answered.SetResult();
        Assert.Empty(await query);
        Assert.Equal(1, await context.SaveChangesAsync());
        Assert.Equal(note.Id, Assert.Single(list.Rows).Id);
    }

    [Fact]
    public async Task SaveChangesAsync_with_nothing_pending_sends_nothing()
    {
        var (gateway, _) = Notes.Fake();
        await using var context = Notes.Context(gateway);

        Assert.Equal(0, await context.SaveChangesAsync());

        Assert.Empty(gateway.Requests);
    }

    [Fact]
    public async Task Cancelling_between_batches_reports_the_sent_changes_and_leaves_the_others_NotSent_and_queued()
    {
        var (gateway, list) = Notes.Fake();
        using var cancellation = new CancellationTokenSource();
        gateway.OnWriteBatch = _ => cancellation.Cancel();
        await using var context = Notes.Context(gateway);
        var notes = Enumerable.Range(1, 150).Select(i => new Note { Title = $"Note {i}" }).ToList();
        notes.ForEach(context.Notes.Add);

        var error = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync(cancellation.Token));

        Assert.IsAssignableFrom<OperationCanceledException>(error.InnerException);
        Assert.Equal(
            Enumerable.Repeat(ChangeOutcome.Succeeded, 100).Concat(Enumerable.Repeat(ChangeOutcome.NotSent, 50)),
            error.Changes.Select(c => c.Outcome));
        gateway.OnWriteBatch = null;
        Assert.Equal(50, await context.SaveChangesAsync());
        Assert.Equal(150, list.Rows.Count);
    }

    [Fact]
    public async Task A_saved_Entity_gets_its_Item_Version_on_its_mapped_version_property_which_is_never_sent()
    {
        var gateway = new FakeSharePointGateway();
        gateway.AddList(Notes.CustomerSiteUrl, "Lists/Tasks").Column("Title", PnP.Core.Model.SharePoint.FieldType.Text);
        await using var context = new VersionedTasksContext(new ListContextOptions()
            .BindSiteRole("CustomerSite", new Uri(Notes.CustomerSiteUrl))
            .UseGateway(gateway));
        var task = new VersionedTask { Title = "Plan" };

        context.Tasks.Add(task);
        await context.SaveChangesAsync();

        Assert.Equal(1, task.Version);
        Assert.Equal("""{"Title":"Plan"}""", Assert.Single(gateway.WriteBatches.SelectMany(b => b.Requests)).Body);
    }

    [Fact]
    public async Task Text_is_sent_as_ASCII_JSON_with_every_other_character_escaped()
    {
        var (gateway, list) = Notes.Fake();
        await using var context = Notes.Context(gateway);
        var awkward = "Blåbær \"quoted\" {Id} \U0001F600 <b>&";

        context.Notes.Add(new Note { Title = awkward });
        await context.SaveChangesAsync();

        // PnP.Core's REST batch states a request body's length in characters, which equals its bytes only for ASCII.
        Assert.Equal(
            """{"Title":"Bl\u00E5b\u00E6r \u0022quoted\u0022 {Id} \uD83D\uDE00 \u003Cb\u003E\u0026","Amount":null}""",
            Assert.Single(gateway.WriteBatches.SelectMany(b => b.Requests)).Body);
        Assert.Equal(awkward, list.Rows.Single().Values["Title"]);
    }
}
