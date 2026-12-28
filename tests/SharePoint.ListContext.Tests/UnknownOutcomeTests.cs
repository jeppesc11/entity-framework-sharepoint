using Microsoft.Extensions.Logging;
using SharePoint.Lists.Gateway;

namespace SharePoint.Lists.Tests;

/// <summary>
/// Unknown Outcomes: a write batch whose response never arrived may or may not have been carried out, so its
/// changes are reported as such, never resent by the library, and refused by later saves until the developer resolves them.
/// </summary>
public sealed class UnknownOutcomeTests
{
    [Fact]
    public async Task When_a_batchs_response_never_arrives_its_changes_are_Unknown_it_is_not_resent_and_the_Sites_later_batches_are_NotSent()
    {
        var (gateway, list) = Notes.Fake();
        var lost = new HttpRequestException("The connection was reset.");
        gateway.OnWriteBatch = _ =>
        {
            if (gateway.WriteBatches.Count() == 2)
            {
                throw lost;
            }
        };
        await using var context = Notes.Context(gateway);
        var notes = Enumerable.Range(1, 250).Select(i => new Note { Title = $"Note {i}" }).ToList();
        notes.ForEach(context.Notes.Add);

        var error = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        Assert.Equal(2, gateway.WriteBatches.Count());
        Assert.Equal(
            Enumerable.Repeat(ChangeOutcome.Succeeded, 100)
                .Concat(Enumerable.Repeat(ChangeOutcome.Unknown, 100))
                .Concat(Enumerable.Repeat(ChangeOutcome.NotSent, 50)),
            error.Changes.Select(c => c.Outcome));
        Assert.Same(lost, error.InnerException);
        Assert.All(error.Changes.Where(c => c.Outcome == ChangeOutcome.Unknown), c => Assert.Null(c.Error));
        Assert.All(notes.Skip(100), n => Assert.Equal(0, n.Id));
        Assert.Equal(100, list.Rows.Count);
        Assert.Contains("150 of 250 changes were not saved", error.Message);
        Assert.Contains("100 have an Unknown Outcome", error.Message);
    }

    [Fact]
    public async Task A_batch_that_never_left_is_NotSent_and_stays_queued_to_be_sent_by_the_next_save()
    {
        // E.g. no access token could be acquired: nothing reached SharePoint, so nothing is ambiguous.
        var (gateway, list) = Notes.Fake();
        var cause = new InvalidOperationException("No access token.");
        gateway.OnWriteBatch = _ => throw new WriteBatchNotSentException(cause);
        await using var context = Notes.Context(gateway);
        var note = new Note { Title = "Not yet" };
        context.Notes.Add(note);

        var error = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        Assert.Equal(ChangeOutcome.NotSent, Assert.Single(error.Changes).Outcome);
        Assert.Same(cause, error.InnerException);
        gateway.OnWriteBatch = null;
        Assert.Equal(1, await context.SaveChangesAsync());
        Assert.Equal(["Not yet"], list.Rows.Select(r => r.Values["Title"]));
    }

    [Fact]
    public async Task When_a_batch_is_answered_with_too_few_responses_the_answered_changes_are_applied_and_only_the_others_are_Unknown()
    {
        var (gateway, list) = Notes.Fake();
        gateway.AnswerWith = responses => responses.Take(2).ToList();
        await using var context = Notes.Context(gateway);
        var notes = Enumerable.Range(1, 3).Select(i => new Note { Title = $"Note {i}" }).ToList();
        notes.ForEach(context.Notes.Add);

        var error = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        Assert.Equal([ChangeOutcome.Succeeded, ChangeOutcome.Succeeded, ChangeOutcome.Unknown], error.Changes.Select(c => c.Outcome));
        Assert.Equal([1, 2, 0], notes.Select(n => n.Id));
        Assert.Contains("3 requests", error.InnerException!.Message);
        Assert.Contains("2 responses", error.InnerException.Message);

        // Only the unanswered change is pending, with its Unknown Outcome.
        gateway.AnswerWith = null;
        await Assert.ThrowsAsync<InvalidOperationException>(() => context.SaveChangesAsync());
        Assert.True(context.DiscardPendingChange(notes[2]));
        Assert.Equal(0, await context.SaveChangesAsync());
        Assert.Single(gateway.WriteBatches);
    }

    [Fact]
    public async Task A_change_left_unanswered_among_others_is_the_only_one_with_an_Unknown_Outcome_and_the_Sites_later_batches_are_NotSent()
    {
        var log = new RecordingLoggerProvider();
        using var loggerFactory = LoggerFactory.Create(logging => logging.AddProvider(log).SetMinimumLevel(LogLevel.Debug));
        var (gateway, _) = Notes.Fake();
        gateway.AnswerWith = responses => [responses[0], new WriteResponse.Unanswered(), .. responses.Skip(2)];
        await using var context = Notes.Context(gateway, loggerFactory);
        var notes = Enumerable.Range(1, 101).Select(i => new Note { Title = $"Note {i}" }).ToList();
        notes.ForEach(context.Notes.Add);

        var error = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        Assert.Equal(
            [ChangeOutcome.Succeeded, ChangeOutcome.Unknown, .. Enumerable.Repeat(ChangeOutcome.Succeeded, 98), ChangeOutcome.NotSent],
            error.Changes.Select(c => c.Outcome));
        Assert.Equal([1, 0, 3], notes.Take(3).Select(n => n.Id));
        Assert.Contains("a write batch of 100 requests", error.InnerException!.Message);
        Assert.Contains("with 99 responses", error.InnerException.Message);
        Assert.Contains(log.Entries, e => e.Message.Contains("Add of Note to List Lists/Notes: Unknown, no response", StringComparison.Ordinal));
        Assert.Contains("Unknown Outcome", (await Assert.ThrowsAsync<InvalidOperationException>(() => context.SaveChangesAsync())).Message);
        Assert.Single(gateway.WriteBatches);
    }

    [Fact]
    public async Task Changes_that_took_SharePoint_too_long_are_the_only_ones_with_an_Unknown_Outcome_and_the_error_says_with_which_statuses_it_answered_how_many()
    {
        var (gateway, _) = Notes.Fake();
        gateway.AnswerWith = responses => [responses[0], TookTooLong(504), TookTooLong(408), TookTooLong(504), .. responses.Skip(4)];
        await using var context = Notes.Context(gateway);
        context.Notes.AddRange(Enumerable.Range(1, 101).Select(i => new Note { Title = $"Note {i}" }));

        var error = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        Assert.Equal(
            [ChangeOutcome.Succeeded, .. Enumerable.Repeat(ChangeOutcome.Unknown, 3), .. Enumerable.Repeat(ChangeOutcome.Succeeded, 96), ChangeOutcome.NotSent],
            error.Changes.Select(c => c.Outcome));
        Assert.Contains("3 have an Unknown Outcome: SharePoint's answer never arrived, or does not tell whether it carried them out", error.Message);
        Assert.Contains($"SharePoint answered 3 of 100 changes to Site {Notes.CustomerSiteUrl} with 504 and 408", error.InnerException!.Message);

        // It is no refusal, and SharePoint's message may quote what was sent.
        Assert.All(error.Changes, c => Assert.Null(c.Error));
        Assert.DoesNotContain("Secret", error.ToString());

        static WriteResponse.TimedOut TookTooLong(int status) => new(new SharePointError(status, null, "Secret"));
    }

    [Fact]
    public async Task When_a_successful_response_cannot_be_applied_the_change_is_still_Succeeded_never_resent_and_the_rest_are_applied()
    {
        var (gateway, list) = Notes.Fake();
        await using var context = new NeverFirstContext(new ListContextOptions().BindSiteRole("CustomerSite", new Uri(Notes.CustomerSiteUrl)).UseGateway(gateway));
        var notes = Enumerable.Range(1, 103).Select(i => new NeverFirst { Title = $"Note {i}" }).ToList();
        notes.ForEach(context.Notes.Add);

        var error = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        Assert.Equal(
            Enumerable.Repeat(ChangeOutcome.Succeeded, 100).Concat(Enumerable.Repeat(ChangeOutcome.NotSent, 3)),
            error.Changes.Select(c => c.Outcome));
        Assert.Equal("Not the first item.", error.InnerException?.InnerException?.Message);
        Assert.Equal(Enumerable.Range(2, 99), notes.Skip(1).Take(99).Select(n => n.Id));

        // The change whose response could not be applied was carried out: it left the queue, so it is not sent again.
        Assert.Equal(3, await context.SaveChangesAsync());
        Assert.Equal(103, list.Rows.Count);
    }

    [Fact]
    public async Task A_batch_whose_Site_cannot_be_connected_to_is_NotSent()
    {
        // The List's metadata is cached by an earlier List Context, so the save connects only to send the batch.
        var (warm, list) = Notes.Fake();
        await using (var earlier = Notes.Context(warm))
        {
            earlier.Notes.Add(new Note { Title = "Earlier" });
            await earlier.SaveChangesAsync();
        }

        var gateway = warm.ForAnotherListContext();
        gateway.FailNextConnect = true;
        await using var context = Notes.Context(gateway);
        context.Notes.Add(new Note { Title = "Later" });

        var error = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        Assert.Equal(ChangeOutcome.NotSent, Assert.Single(error.Changes).Outcome);
        Assert.IsType<HttpRequestException>(error.InnerException);
        Assert.Equal(1, await context.SaveChangesAsync());
        Assert.Equal(["Earlier", "Later"], list.Rows.Select(r => r.Values["Title"]));
    }

    /// <summary>A cancellation may carry no token, and a save may be given none: the one is not the other's for that.</summary>
    [Fact]
    public async Task A_batch_whose_Site_gave_up_opening_by_itself_is_NotSent_also_when_the_save_has_no_token()
    {
        var (warm, _) = Notes.Fake();
        await using (var earlier = Notes.Context(warm))
        {
            await earlier.Notes.ToListAsync();
        }

        var gateway = warm.ForAnotherListContext();
        gateway.OpensAfter = Task.FromException(new OperationCanceledException("Timed out."));
        await using var context = Notes.Context(gateway);
        context.Notes.Add(new Note { Title = "Later" });

        var error = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        Assert.Equal(ChangeOutcome.NotSent, Assert.Single(error.Changes).Outcome);
        gateway.OpensAfter = null;
        Assert.Equal(1, await context.SaveChangesAsync());
    }

    [Fact]
    public async Task Batches_a_disposed_List_Context_no_longer_sends_are_NotSent_and_the_one_under_way_keeps_its_outcomes()
    {
        var (gateway, _) = Notes.Fake();
        var context = Notes.Context(gateway);
        gateway.OnWriteBatch = _ => context.Dispose();
        foreach (var i in Enumerable.Range(1, 101))
        {
            context.Notes.Add(new Note { Title = $"Note {i}" });
        }

        var error = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        Assert.Equal([.. Enumerable.Repeat(ChangeOutcome.Succeeded, 100), ChangeOutcome.NotSent], error.Changes.Select(c => c.Outcome));
        Assert.IsType<ObjectDisposedException>(error.InnerException);
        Assert.Single(gateway.WriteBatches);
    }

    [Fact]
    public async Task SaveChangesAsync_refuses_to_send_anything_while_a_queued_change_has_an_Unknown_Outcome()
    {
        var (gateway, _) = Notes.Fake();
        await using var context = Notes.Context(gateway);
        Note lost = new() { Title = "Lost" }, other = new() { Title = "Other" };
        await LoseAsync(gateway, context, lost);
        context.Notes.Add(other);

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.SaveChangesAsync());

        Assert.Single(gateway.WriteBatches);
        Assert.Contains("1 Pending Changes have an Unknown Outcome: they were sent, but SharePoint's answer never arrived, or does not tell whether it carried them out", error.Message);
        Assert.Contains("Add of Note to List Lists/Notes", error.Message);
        Assert.Contains(Notes.CustomerSiteUrl, error.Message);
        Assert.Contains("DiscardPendingChange", error.Message);
        Assert.Contains("Nothing was sent", error.Message);
        Assert.DoesNotContain("Lost", error.Message);
    }

    /// <summary>To read its items again, as the error says to, takes their ids. A new item has none.</summary>
    [Fact]
    public async Task The_error_that_no_save_goes_on_names_the_item_of_each_change()
    {
        var (gateway, list) = Notes.Fake();
        list.Row(3, ("Title", "A"), ("owshiddenversion", 1)).Row(4, ("Title", "B"), ("owshiddenversion", 1));
        await using var context = Notes.Context(gateway);
        var notes = await context.Notes.ToListAsync();
        context.Notes.Update(notes[0], n => n.Title);
        context.Notes.Remove(notes[1]);
        context.Notes.Add(new Note { Title = "C" });
        gateway.OnWriteBatch = _ => throw new HttpRequestException("The connection was reset.");
        var lost = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());
        Assert.Equal([3, 4, null], lost.Changes.Select(change => change.ItemId));

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.SaveChangesAsync());

        Assert.Equal(
            [
                $"- Update of Note item 3 to List Lists/Notes on Site {Notes.CustomerSiteUrl}",
                $"- Recycle of Note item 4 to List Lists/Notes on Site {Notes.CustomerSiteUrl}",
                $"- Add of Note to List Lists/Notes on Site {Notes.CustomerSiteUrl}",
            ],
            error.Message.Split(Environment.NewLine).Skip(1));
    }

    [Fact]
    public async Task Discarding_a_change_with_an_Unknown_Outcome_resolves_it_and_the_other_changes_are_sent()
    {
        var (gateway, list) = Notes.Fake();
        await using var context = Notes.Context(gateway);
        Note lost = new() { Title = "Lost" }, other = new() { Title = "Other" };
        await LoseAsync(gateway, context, lost);
        context.Notes.Add(other);

        Assert.True(context.DiscardPendingChange(lost));
        var saved = await context.SaveChangesAsync();

        Assert.Equal(1, saved);
        Assert.Equal("""{"Title":"Other","Amount":null}""", Assert.Single(gateway.WriteBatches.Skip(1).SelectMany(b => b.Requests)).Body);
        Assert.Equal(["Other"], list.Rows.Select(r => r.Values["Title"]));
        Assert.False(context.DiscardPendingChange(lost));
    }

    [Fact]
    public async Task A_discarded_change_registered_again_is_sent_again()
    {
        // The developer read the List and found the item was not created: adding it again is their decision.
        var (gateway, list) = Notes.Fake();
        await using var context = Notes.Context(gateway);
        var lost = new Note { Title = "Lost" };
        await LoseAsync(gateway, context, lost);

        context.DiscardPendingChange(lost);
        context.Notes.Add(lost);

        Assert.Equal(1, await context.SaveChangesAsync());
        Assert.Equal(1, lost.Id);
        Assert.Equal(["Lost"], list.Rows.Select(r => r.Values["Title"]));
    }

    [Fact]
    public async Task Discarding_drops_a_change_whatever_its_outcome_and_reports_whether_one_was_queued()
    {
        var (gateway, _) = Notes.Fake();
        await using var context = Notes.Context(gateway);
        Note queued = new() { Title = "Changed my mind" }, never = new() { Title = "Never registered" };
        context.Notes.Add(queued);

        Assert.True(context.DiscardPendingChange(queued));
        Assert.False(context.DiscardPendingChange(never));
        Assert.Equal(0, await context.SaveChangesAsync());
        Assert.Empty(gateway.WriteBatches);
    }

    /// <summary>
    /// Two changes of one object can be one, but not with one that SharePoint may have carried out: that would be sent again as part of the other, or forgotten
    /// though the item is there.
    /// </summary>
    [Theory]
    [InlineData("Update", false)]
    [InlineData("Update", true)]
    [InlineData("Remove", false)]
    [InlineData("Remove", true)]
    [InlineData("Remove permanently", false)]
    [InlineData("Remove permanently", true)]
    public async Task Another_change_of_the_object_does_not_resolve_it_also_if_it_was_registered_while_the_save_ran(string another, bool whileItRan)
    {
        var (gateway, list) = Notes.Fake();
        list.Row(3, ("Title", "Read"), ("owshiddenversion", 1));
        await using var context = Notes.Context(gateway);
        var note = another == "Update" ? Assert.Single(await context.Notes.ToListAsync()) : new Note { Title = "New" };
        if (another == "Update")
        {
            context.Notes.Update(note, n => n.Title);
        }
        else
        {
            context.Notes.Add(note);
        }

        gateway.OnWriteBatch = _ =>
        {
            if (whileItRan)
            {
                Register();
            }

            throw new HttpRequestException("The connection was reset.");
        };
        await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());
        gateway.OnWriteBatch = null;
        if (!whileItRan)
        {
            Register();
        }

        foreach (var _ in Enumerable.Range(0, 2))
        {
            var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.SaveChangesAsync());
            Assert.Contains("1 Pending Changes have an Unknown Outcome", error.Message);
            Assert.Contains("DiscardPendingChange(entity) for each, which drops all that is registered for the object, and register again what should still be made", error.Message);
        }

        Assert.True(context.DiscardPendingChange(note));
        Assert.Equal(0, await context.SaveChangesAsync());
        Assert.Single(gateway.WriteBatches);

        void Register()
        {
            switch (another)
            {
                case "Update": context.Notes.Update(note, n => n.Amount); break;
                case "Remove": context.Notes.Remove(note); break;
                default: context.Notes.Remove(note, permanently: true); break;
            }
        }
    }

    /// <summary>Saves <paramref name="note"/> in a batch whose response never arrives.</summary>
    private static async Task LoseAsync(FakeSharePointGateway gateway, NotesContext context, Note note)
    {
        gateway.OnWriteBatch = _ => throw new HttpRequestException("The connection was reset.");
        context.Notes.Add(note);
        var error = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());
        Assert.Equal(ChangeOutcome.Unknown, Assert.Single(error.Changes).Outcome);
        gateway.OnWriteBatch = null;
    }

    /// <summary>An Entity that cannot be told it was added as the first item of its List.</summary>
    private sealed class NeverFirst
    {
        private int _id;

        public int Id
        {
            get => _id;
            set => _id = value == 1 ? throw new InvalidOperationException("Not the first item.") : value;
        }

        public string? Title { get; set; }
    }

    private sealed class NeverFirstContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<NeverFirst> Notes { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model) =>
            model.Entity<NeverFirst>().ToList("Lists/Notes").InSiteRole("CustomerSite");
    }
}
