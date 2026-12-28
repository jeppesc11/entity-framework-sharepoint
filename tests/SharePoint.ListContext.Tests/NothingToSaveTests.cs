using Microsoft.Extensions.Logging;
using SharePoint.Lists.Gateway;

namespace SharePoint.Lists.Tests;

/// <summary>
/// What becomes of an item that was changed without an Update. Changes are not tracked, unlike in Entity Framework, so it is not saved, and no error tells of it. If nothing else is
/// registered, the save returns 0 and writes a line to the log.
/// </summary>
public sealed class NothingToSaveTests
{
    /// <summary>The event id of the line.</summary>
    private static readonly EventId NothingToSave = new(9);

    [Fact]
    public async Task A_save_with_nothing_registered_returns_0_sends_nothing_and_writes_one_line_at_Information_level()
    {
        var (gateway, list, log, context) = Fake();
        await using var _1 = context;
        var note = await context.Notes.FindAsync(5);
        var sent = gateway.Requests.Count;

        note!.Title = "Changed";

        Assert.Equal(0, await context.SaveChangesAsync());
        Assert.Equal(sent, gateway.Requests.Count);
        Assert.Equal("As it was", Assert.Single(list.Rows).Values["Title"]);
        Assert.Equal(
            (LogLevel.Information,
                "SharePoint.Lists.Save",
                "Nothing to save in List Context NotesContext: no Add, Update or Remove is registered. Changes are not tracked, so an item that was changed needs an Update.",
                NothingToSave),
            Assert.Single(log.Entries, entry => entry.Category != "SharePoint.Lists.Query"));
    }

    /// <summary>An application that saves at the end of every request may have dropped the only change, taken it back or saved it by then.</summary>
    [Theory]
    [InlineData("dropped")]
    [InlineData("taken back")]
    [InlineData("saved")]
    public async Task A_save_writes_the_line_too_if_nothing_is_registered_any_more(string change)
    {
        var (gateway, _, log, context) = Fake();
        await using var _1 = context;
        var note = new Note { Title = "New" };
        context.Notes.Add(note);
        switch (change)
        {
            case "dropped":
                context.DiscardPendingChange(note);
                break;
            case "taken back":
                context.Notes.Remove(note);
                break;
            default:
                await context.SaveChangesAsync();
                break;
        }

        var sent = gateway.Requests.Count;

        Assert.Equal(0, await context.SaveChangesAsync());
        Assert.Equal(sent, gateway.Requests.Count);
        Assert.Single(log.Entries, entry => entry.EventId == NothingToSave);
    }

    [Fact]
    public async Task A_save_that_is_cancelled_before_it_begins_writes_the_line_too_and_throws()
    {
        var (gateway, _, log, context) = Fake();
        await using var _1 = context;

        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => context.SaveChangesAsync(new CancellationToken(canceled: true)));

        Assert.Empty(gateway.Requests);
        Assert.Equal((LogLevel.Information, NothingToSave), Assert.Single(log.Entries.Select(entry => (entry.Level, entry.EventId))));
    }

    /// <summary>What was registered is saved then, or an exception says what became of it.</summary>
    [Theory]
    [InlineData("SharePoint makes the change", null)]
    [InlineData("SharePoint refuses it", typeof(SaveChangesException))]
    [InlineData("The library refuses it", typeof(InvalidOperationException))]
    [InlineData("It never leaves", typeof(SaveChangesException))]
    [InlineData("No answer arrives", typeof(SaveChangesException))]
    [InlineData("The save is cancelled", typeof(OperationCanceledException))]
    public async Task A_save_with_something_registered_does_not_write_the_line_whatever_comes_of_it(string end, Type? exception)
    {
        var (gateway, list, log, context) = Fake();
        await using var _1 = context;
        context.Notes.Add(new Note { Id = end == "The library refuses it" ? 5 : 0, Title = "New" });
        list.RefusesAdd = _ => end == "SharePoint refuses it" ? new SharePointError(400, null, "Refused.") : null;
        gateway.OnWriteBatch = end switch
        {
            "It never leaves" => _ => throw new WriteBatchNotSentException(new InvalidOperationException("No access token.")),
            "No answer arrives" => _ => throw new HttpRequestException("The connection was reset."),
            _ => null,
        };
        var cancellation = new CancellationToken(canceled: end == "The save is cancelled");

        Assert.Equal(exception, (await Record.ExceptionAsync(() => context.SaveChangesAsync(cancellation)))?.GetType());
        if (exception is not null)
        {
            // It is still registered. If no answer arrived, that is what this one is refused for.
            await Assert.ThrowsAnyAsync<Exception>(() => context.SaveChangesAsync(cancellation));
        }

        Assert.DoesNotContain(log.Entries, entry => entry.EventId == NothingToSave);
    }

    /// <summary>The guide to saving says so, since the log does not tell of it.</summary>
    [Fact]
    public async Task An_item_that_was_changed_without_an_Update_is_neither_saved_nor_counted_beside_one_that_has_an_Update()
    {
        var (_, list, log, context) = Fake();
        await using var _1 = context;
        list.Row(6, ("Title", "As it was"), ("Amount", null), ("owshiddenversion", 1));
        var notes = await context.Notes.ToListAsync();

        notes.ForEach(note => note.Title = "Changed");
        context.Notes.Update(notes[1], note => note.Title);

        Assert.Equal(1, await context.SaveChangesAsync());
        Assert.Equal(["As it was", "Changed"], list.Rows.Select(row => row.Values["Title"]));
        Assert.DoesNotContain(log.Entries, entry => entry.EventId == NothingToSave);
    }

    /// <summary>A Site with note 5, and a List Context that logs at every level.</summary>
    private static (FakeSharePointGateway Gateway, FakeSharePointGateway.FakeList List, RecordingLoggerProvider Log, NotesContext Context) Fake()
    {
        var (gateway, list) = Notes.Fake();
        list.Row(5, ("Title", "As it was"), ("Amount", null), ("owshiddenversion", 1));
        var log = new RecordingLoggerProvider();
        var loggerFactory = LoggerFactory.Create(logging => logging.AddProvider(log).SetMinimumLevel(LogLevel.Debug));
        return (gateway, list, log, Notes.Context(gateway, loggerFactory));
    }
}
