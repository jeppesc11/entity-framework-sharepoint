using PnP.Core.Model.SharePoint;
using SharePoint.Lists.Gateway;

namespace SharePoint.Lists.Tests;

/// <summary>A note on the hub, saved in the same unit of work as the customer Site's <see cref="Note"/>s.</summary>
public sealed class HubNote
{
    public int Id { get; set; }
    public string? Title { get; set; }
}

public sealed class NotesAcrossSitesContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<Note> Notes { get; set; } = null!;
    public ListSet<HubNote> HubNotes { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model)
    {
        model.Entity<Note>().ToList("Lists/Notes").InSiteRole("CustomerSite");
        model.Entity<HubNote>().ToList("Lists/HubNotes").InSiteRole("Hub");
    }
}

public sealed class MultiSiteSaveTests
{
    private const string HubUrl = "https://contoso.sharepoint.com/sites/hub";

    [Fact]
    public async Task One_save_sends_the_changes_of_two_Sites_concurrently_each_Sites_in_registration_order_one_batch_at_a_time()
    {
        var (gateway, customerNotes, hubNotes) = Fake();
        gateway.Latency = TimeSpan.FromMilliseconds(30);
        gateway.AnswersInCompany = request => request is FakeSharePointGateway.WriteBatchRequest;
        await using var context = Context(gateway);
        var notes = Enumerable.Range(1, 150).Select(i => new Note { Title = $"Customer {i}" }).ToList();
        var announcements = Enumerable.Range(1, 150).Select(i => new HubNote { Title = $"Hub {i}" }).ToList();
        for (var i = 0; i < 150; i++)
        {
            context.Notes.Add(notes[i]);
            context.HubNotes.Add(announcements[i]);
        }

        var saved = await context.SaveChangesAsync();

        Assert.Equal(300, saved);
        Assert.Equal(2, gateway.MostRequestsInFlight);
        Assert.Equal(1, gateway.MostRequestsInFlightToOneSite);
        Assert.Equal([100, 50], gateway.WriteBatches.Where(b => b.Site == new Uri(Notes.CustomerSiteUrl)).Select(b => b.Requests.Count));
        Assert.Equal([100, 50], gateway.WriteBatches.Where(b => b.Site == new Uri(HubUrl)).Select(b => b.Requests.Count));
        Assert.Equal(notes.Select(n => n.Title), customerNotes.Rows.Select(r => r.Values["Title"]));
        Assert.Equal(announcements.Select(n => n.Title), hubNotes.Rows.Select(r => r.Values["Title"]));
        Assert.Equal(Enumerable.Range(1, 150), notes.Select(n => n.Id));
        Assert.Equal(Enumerable.Range(1, 150), announcements.Select(n => n.Id));
    }

    [Fact]
    public async Task A_change_failing_on_one_Site_stops_nothing_and_the_exception_reports_every_change_of_both_Sites_in_registration_order()
    {
        var (gateway, customerNotes, hubNotes) = Fake();
        gateway.Latency = TimeSpan.FromMilliseconds(10);
        var duplicate = new SharePointError(500, "-2130575169, Microsoft.SharePoint.SPDuplicateValuesFoundException", "This value already exists in the list.");
        hubNotes.RefusesAdd = values => (string?)values["Title"] == "Duplicate" ? duplicate : null;
        await using var context = Context(gateway);
        HubNote hubFirst = new() { Title = "Hub first" }, hubFailing = new() { Title = "Duplicate" }, hubLast = new() { Title = "Hub last" };
        Note customerFirst = new() { Title = "Customer first" }, customerLast = new() { Title = "Customer last" };

        context.HubNotes.Add(hubFirst);
        context.Notes.Add(customerFirst);
        context.HubNotes.Add(hubFailing);
        context.Notes.Add(customerLast);
        context.HubNotes.Add(hubLast);
        var error = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        Assert.Equal([hubFirst, customerFirst, hubFailing, customerLast, hubLast], error.Changes.Select(c => c.Entity));
        Assert.Equal(
            [ChangeOutcome.Succeeded, ChangeOutcome.Succeeded, ChangeOutcome.Failed, ChangeOutcome.Succeeded, ChangeOutcome.Succeeded],
            error.Changes.Select(c => c.Outcome));
        Assert.Equal(
            [HubUrl, Notes.CustomerSiteUrl, HubUrl, Notes.CustomerSiteUrl, HubUrl],
            error.Changes.Select(c => c.Site.AbsoluteUri));
        Assert.Equal(["Lists/HubNotes", "Lists/Notes", "Lists/HubNotes", "Lists/Notes", "Lists/HubNotes"], error.Changes.Select(c => c.List));
        Assert.Same(duplicate, error.Changes[2].Error);
        Assert.Equal(["Hub first", "Hub last"], hubNotes.Rows.Select(r => r.Values["Title"]));
        Assert.Equal(["Customer first", "Customer last"], customerNotes.Rows.Select(r => r.Values["Title"]));

        // Only the failed change is still pending.
        hubFailing.Title = "Fixed";
        Assert.Equal(1, await context.SaveChangesAsync());
        Assert.Equal(["Hub first", "Hub last", "Fixed"], hubNotes.Rows.Select(r => r.Values["Title"]));
    }

    [Fact]
    public async Task When_one_Sites_batch_gets_no_response_its_changes_are_Unknown_and_the_other_Sites_changes_are_saved()
    {
        var (gateway, customerNotes, _) = Fake();
        gateway.Latency = TimeSpan.FromMilliseconds(10);
        var lost = new HttpRequestException("The connection was reset.");
        gateway.OnWriteBatch = batch =>
        {
            if (batch.Site == new Uri(HubUrl))
            {
                throw lost;
            }
        };
        await using var context = Context(gateway);
        var notes = Enumerable.Range(1, 150).Select(i => new Note { Title = $"Customer {i}" }).ToList();
        var hubNote = new HubNote { Title = "Lost" };
        context.HubNotes.Add(hubNote);
        notes.ForEach(context.Notes.Add);

        var error = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        Assert.Same(lost, error.InnerException);
        Assert.Equal([hubNote, .. notes], error.Changes.Select(c => c.Entity));
        Assert.Equal(
            Enumerable.Repeat(ChangeOutcome.Unknown, 1).Concat(Enumerable.Repeat(ChangeOutcome.Succeeded, 150)),
            error.Changes.Select(c => c.Outcome));
        Assert.Equal(150, customerNotes.Rows.Count);
        Assert.All(notes, n => Assert.True(n.Id > 0));
        gateway.OnWriteBatch = null;
        Assert.True(context.DiscardPendingChange(hubNote));
        Assert.Equal(0, await context.SaveChangesAsync());
    }

    /// <summary>What became of those changes has to be looked up. Those that were refused can just be sent again.</summary>
    [Fact]
    public async Task When_one_Sites_batch_is_refused_since_SharePoint_throttles_and_the_others_gets_no_response_the_reason_is_why_it_got_none()
    {
        var (gateway, _, _) = Fake();
        var lost = new HttpRequestException("The connection was reset.");
        var throttled = new WriteResponse.Throttled(new SharePointError(429, null, "Throttled."), new InvalidOperationException("Given up."));
        gateway.AnswerWith = responses => responses.Count == 2 ? [throttled, throttled] : throw lost;
        await using var context = Context(gateway);
        context.Notes.AddRange([new Note { Title = "Refused" }, new Note { Title = "Refused too" }]);
        context.HubNotes.Add(new HubNote { Title = "Lost" });

        var error = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        Assert.Equal([ChangeOutcome.Failed, ChangeOutcome.Failed, ChangeOutcome.Unknown], error.Changes.Select(c => c.Outcome));
        Assert.Equal([429, 429, null], error.Changes.Select(c => c.Error?.StatusCode));
        Assert.Same(lost, error.InnerException);
    }

    /// <summary>An application may ignore a cancellation, since it knows that the user has left. What became of the lost change has to be looked up all the same.</summary>
    [Fact]
    public async Task When_a_save_is_cancelled_and_one_Sites_batch_gets_no_response_the_reason_is_why_it_got_none()
    {
        var (gateway, _, _) = Fake();
        gateway.AnswersInCompany = request => request is FakeSharePointGateway.WriteBatchRequest;
        using var cancellation = new CancellationTokenSource();
        var lost = new HttpRequestException("The connection was reset.");
        gateway.OnWriteBatch = batch =>
        {
            if (batch.Site == new Uri(HubUrl))
            {
                throw lost;
            }

            cancellation.Cancel();
        };
        await using var context = Context(gateway);
        context.Notes.AddRange(Enumerable.Range(1, 101).Select(i => new Note { Title = $"Customer {i}" }));
        context.HubNotes.Add(new HubNote { Title = "Lost" });

        var error = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync(cancellation.Token));

        Assert.Equal(
            [.. Enumerable.Repeat(ChangeOutcome.Succeeded, 100), ChangeOutcome.NotSent, ChangeOutcome.Unknown],
            error.Changes.Select(c => c.Outcome));
        Assert.Same(lost, error.InnerException);
    }

    /// <summary>Those that never left can just be sent again, whichever Site was registered first.</summary>
    [Fact]
    public async Task When_one_Sites_batch_never_leaves_and_the_others_gets_no_response_the_reason_is_why_it_got_none()
    {
        var (gateway, _, _) = Fake();
        gateway.AnswersInCompany = request => request is FakeSharePointGateway.WriteBatchRequest;
        var lost = new HttpRequestException("The connection was reset.");
        gateway.OnWriteBatch = batch => throw (batch.Site == new Uri(HubUrl) ? lost : new WriteBatchNotSentException(new InvalidOperationException("No token.")));
        await using var context = Context(gateway);
        context.Notes.Add(new Note { Title = "Never left" });
        context.HubNotes.Add(new HubNote { Title = "Lost" });

        var error = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        Assert.Equal([ChangeOutcome.NotSent, ChangeOutcome.Unknown], error.Changes.Select(c => c.Outcome));
        Assert.Same(lost, error.InnerException);
    }

    [Fact]
    public async Task Cancelling_while_one_Site_is_saving_reports_what_every_Site_sent_and_leaves_the_rest_NotSent_and_queued()
    {
        var (gateway, customerNotes, hubNotes) = Fake();
        gateway.AnswersInCompany = request => request is FakeSharePointGateway.WriteBatchRequest;
        using var cancellation = new CancellationTokenSource();

        // Cancelled while the customer Site's first batch and the hub's only batch are in flight.
        gateway.OnWriteBatch = batch =>
        {
            if (batch.Site == new Uri(Notes.CustomerSiteUrl))
            {
                cancellation.Cancel();
            }
        };
        await using var context = Context(gateway);
        var notes = Enumerable.Range(1, 150).Select(i => new Note { Title = $"Customer {i}" }).ToList();
        var hubNote = new HubNote { Title = "Hub" };
        notes.ForEach(context.Notes.Add);
        context.HubNotes.Add(hubNote);

        var error = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync(cancellation.Token));

        Assert.IsAssignableFrom<OperationCanceledException>(error.InnerException);
        Assert.Equal([.. notes, hubNote], error.Changes.Select(c => c.Entity));
        Assert.Equal(
            Enumerable.Repeat(ChangeOutcome.Succeeded, 100).Concat(Enumerable.Repeat(ChangeOutcome.NotSent, 50)).Append(ChangeOutcome.Succeeded),
            error.Changes.Select(c => c.Outcome));
        gateway.OnWriteBatch = null;
        Assert.Equal(50, await context.SaveChangesAsync());
        Assert.Equal(150, customerNotes.Rows.Count);
        Assert.Single(hubNotes.Rows);
    }

    [Fact]
    public async Task A_Site_whose_gateway_sees_the_cancellation_before_sending_has_its_changes_NotSent_and_the_other_Sites_are_reported()
    {
        var (gateway, customerNotes, hubNotes) = Fake();
        gateway.AnswersInCompany = request => request is FakeSharePointGateway.WriteBatchRequest;
        using var cancellation = new CancellationTokenSource();
        gateway.OnWriteBatch = batch =>
        {
            if (batch.Site == new Uri(HubUrl))
            {
                // As the production gateway does when the save is cancelled before it sends a batch.
                cancellation.Cancel();
                cancellation.Token.ThrowIfCancellationRequested();
            }
        };
        await using var context = Context(gateway);
        var hubNote = new HubNote { Title = "Hub" };
        var notes = Enumerable.Range(1, 100).Select(i => new Note { Title = $"Customer {i}" }).ToList();
        context.HubNotes.Add(hubNote);
        notes.ForEach(context.Notes.Add);

        var error = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync(cancellation.Token));

        Assert.IsAssignableFrom<OperationCanceledException>(error.InnerException);
        Assert.Equal([hubNote, .. notes], error.Changes.Select(c => c.Entity));
        Assert.Equal(
            Enumerable.Repeat(ChangeOutcome.NotSent, 1).Concat(Enumerable.Repeat(ChangeOutcome.Succeeded, 100)),
            error.Changes.Select(c => c.Outcome));
        Assert.Empty(hubNotes.Rows);
        Assert.Equal(100, customerNotes.Rows.Count);
    }

    [Fact]
    public async Task A_cancellation_exception_not_from_the_saves_token_is_an_Unknown_Outcome_even_when_the_save_is_cancelled()
    {
        // A timeout surfaces as a TaskCanceledException, after the batch may have been carried out: never NotSent.
        var (gateway, customerNotes, _) = Fake();
        gateway.AnswersInCompany = request => request is FakeSharePointGateway.WriteBatchRequest;
        using var cancellation = new CancellationTokenSource();
        var timeout = new TaskCanceledException("The request timed out.");
        gateway.OnWriteBatch = batch =>
        {
            if (batch.Site == new Uri(HubUrl))
            {
                cancellation.Cancel();
                throw timeout;
            }
        };
        await using var context = Context(gateway);
        context.HubNotes.Add(new HubNote { Title = "Hub" });
        context.Notes.Add(new Note { Title = "Customer" });

        var error = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync(cancellation.Token));

        Assert.Same(timeout, error.InnerException);
        Assert.Equal([ChangeOutcome.Unknown, ChangeOutcome.Succeeded], error.Changes.Select(c => c.Outcome));
        Assert.Single(customerNotes.Rows);
    }

    /// <summary>Also if the process knows the Lists of both, so that the save needs nothing of a Site but to send its changes.</summary>
    [Theory]
    [InlineData(false, HubUrl)]
    [InlineData(false, Notes.CustomerSiteUrl)]
    [InlineData(true, HubUrl)]
    [InlineData(true, Notes.CustomerSiteUrl)]
    public async Task When_one_Site_cannot_be_opened_nothing_is_sent_to_either(bool areKnown, string closed)
    {
        var (known, customerNotes, hubNotes) = Fake();
        if (areKnown)
        {
            await using var earlier = Context(known);
            await earlier.Notes.ToListAsync();
            await earlier.HubNotes.ToListAsync();
        }

        var gateway = known.ForAnotherListContext();
        var refusal = new HttpRequestException("The Site is locked.");
        gateway.RefusesToOpen = site => site == new Uri(closed) ? refusal : null;
        await using var context = Context(gateway);
        context.Notes.Add(new Note { Title = "Customer" });
        context.HubNotes.Add(new HubNote { Title = "Hub" });

        var error = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        Assert.Same(refusal, error.InnerException);
        Assert.Equal([ChangeOutcome.NotSent, ChangeOutcome.NotSent], error.Changes.Select(c => c.Outcome));
        Assert.Equal([Notes.CustomerSiteUrl, HubUrl], error.Changes.Select(c => c.Site.AbsoluteUri));
        Assert.Empty(gateway.WriteBatches);
        gateway.RefusesToOpen = null;
        Assert.Equal(2, await context.SaveChangesAsync());
        Assert.Single(customerNotes.Rows);
        Assert.Single(hubNotes.Rows);
    }

    private static (FakeSharePointGateway Gateway, FakeSharePointGateway.FakeList Notes, FakeSharePointGateway.FakeList HubNotes) Fake()
    {
        var gateway = new FakeSharePointGateway();
        var notes = gateway.AddList(Notes.CustomerSiteUrl, "Lists/Notes")
            .Column("Title", FieldType.Text)
            .Column("Amount", FieldType.Number);
        var hubNotes = gateway.AddList(HubUrl, "Lists/HubNotes").Column("Title", FieldType.Text);
        return (gateway, notes, hubNotes);
    }

    private static NotesAcrossSitesContext Context(FakeSharePointGateway gateway) =>
        new(new ListContextOptions()
            .BindSiteRole("CustomerSite", new Uri(Notes.CustomerSiteUrl))
            .BindSiteRole("Hub", new Uri(HubUrl))
            .UseGateway(gateway));
}
