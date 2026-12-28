using Microsoft.Extensions.Logging;

namespace SharePoint.Lists.Tests;

public sealed class SaveLoggingTests
{
    [Fact]
    public async Task A_save_logs_each_batch_and_each_changes_outcome_at_Debug_level_naming_Site_and_List()
    {
        var log = new RecordingLoggerProvider();
        using var loggerFactory = LoggerFactory.Create(logging => logging.AddProvider(log).SetMinimumLevel(LogLevel.Debug));
        var (gateway, list) = Notes.Fake();
        list.RefusesAdd = values => (string?)values["Title"] switch
        {
            "Secret duplicate" => new SharePointError(409, "-2130575169, Microsoft.SharePoint.SPDuplicateValuesFoundException", "The value 'Secret duplicate' already exists."),
            "Secret forbidden" => new SharePointError(403, null, "Access denied to 'Secret forbidden'."),
            _ => null,
        };
        await using var context = Notes.Context(gateway, loggerFactory);
        foreach (var i in Enumerable.Range(1, 101))
        {
            context.Notes.Add(new Note { Title = i switch { 2 => "Secret duplicate", 3 => "Secret forbidden", _ => $"Secret {i}" }, Amount = 987654.321 });
        }

        await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        var entries = log.Entries.Where(e => e is { Category: "SharePoint.Lists.Save", Level: LogLevel.Debug }).ToList();
        Assert.Equal(4, entries.Count);
        Assert.All(entries, e => Assert.Contains(Notes.CustomerSiteUrl, e.Message));
        Assert.Contains("batch 1 of 2", entries[0].Message);
        Assert.Contains("100 Add to List Lists/Notes", entries[0].Message);
        Assert.Contains("batch 1 of 2", entries[1].Message);
        Assert.Contains("Add of Note to List Lists/Notes: Succeeded, item 1", entries[1].Message);
        Assert.Contains("Add of Note to List Lists/Notes: Failed, 409 -2130575169, Microsoft.SharePoint.SPDuplicateValuesFoundException", entries[1].Message);
        Assert.Contains("Add of Note to List Lists/Notes: Failed, 403" + Environment.NewLine, entries[1].Message);
        Assert.Contains("batch 2 of 2", entries[2].Message);
        Assert.Contains("1 Add to List Lists/Notes", entries[2].Message);
        Assert.Contains("Succeeded, item 99", entries[3].Message);
        Assert.All(log.Entries, e => Assert.DoesNotContain("Secret", e.Message));
        Assert.All(log.Entries, e => Assert.DoesNotContain("987654", e.Message));
    }

    [Fact]
    public async Task Each_changes_outcome_is_logged_for_a_batch_whose_response_never_arrived_and_for_the_Sites_batches_not_sent_after_it()
    {
        var log = new RecordingLoggerProvider();
        using var loggerFactory = LoggerFactory.Create(logging => logging.AddProvider(log).SetMinimumLevel(LogLevel.Debug));
        var (gateway, _) = Notes.Fake();
        gateway.OnWriteBatch = _ => throw new HttpRequestException("The connection to Secret 1 was reset.");
        await using var context = Notes.Context(gateway, loggerFactory);
        foreach (var i in Enumerable.Range(1, 101))
        {
            context.Notes.Add(new Note { Title = $"Secret {i}" });
        }

        await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        var entries = log.Entries.Where(e => e is { Category: "SharePoint.Lists.Save", Level: LogLevel.Debug }).ToList();
        Assert.Equal(3, entries.Count);
        Assert.Contains("batch 1 of 2", entries[1].Message);
        Assert.Contains("HttpRequestException", entries[1].Message);
        Assert.Equal(100, Lines(entries[1].Message).Count(l => l == "Add of Note to List Lists/Notes: Unknown"));
        Assert.Contains("batch 2 of 2", entries[2].Message);
        Assert.Contains("was not sent", entries[2].Message);
        Assert.Equal(["Add of Note to List Lists/Notes: NotSent"], Lines(entries[2].Message).Where(l => l.StartsWith("Add", StringComparison.Ordinal)));
        Assert.All(log.Entries, e => Assert.DoesNotContain("Secret", e.Message));
    }

    [Fact]
    public async Task Each_changes_outcome_is_logged_for_a_batch_that_never_left()
    {
        var log = new RecordingLoggerProvider();
        using var loggerFactory = LoggerFactory.Create(logging => logging.AddProvider(log).SetMinimumLevel(LogLevel.Debug));
        var (gateway, list) = Notes.Fake();
        list.Row(4, ("Title", "Secret"), ("owshiddenversion", 1));
        gateway.OnWriteBatch = _ => throw new Gateway.WriteBatchNotSentException(new InvalidOperationException("No access token."));
        await using var context = Notes.Context(gateway, loggerFactory);
        var read = Assert.Single(await context.Notes.ToListAsync());
        context.Notes.Add(new Note { Title = "Secret" });
        context.Notes.Remove(read);

        await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        var entries = log.Entries.Where(e => e is { Category: "SharePoint.Lists.Save", Level: LogLevel.Debug }).ToList();
        Assert.Equal(2, entries.Count);
        Assert.Contains("was not sent", entries[1].Message);
        Assert.Contains("InvalidOperationException", entries[1].Message);
        Assert.Equal(
            ["Add of Note to List Lists/Notes: NotSent", "Recycle of Note item 4 to List Lists/Notes: NotSent"],
            Lines(entries[1].Message).Skip(1));
        Assert.All(log.Entries, e => Assert.DoesNotContain("Secret", e.Message));
    }

    [Fact]
    public async Task Each_changes_outcome_is_logged_for_a_batch_that_SharePoint_refused_each_time_since_it_throttles()
    {
        var log = new RecordingLoggerProvider();
        using var loggerFactory = LoggerFactory.Create(logging => logging.AddProvider(log).SetMinimumLevel(LogLevel.Debug));
        var (gateway, _) = Notes.Fake();
        gateway.AnswerWith = responses =>
            [.. responses.Select(_ => new Gateway.WriteResponse.Throttled(new SharePointError(429, null, "Secret"), new InvalidOperationException("Secret")))];
        await using var context = Notes.Context(gateway, loggerFactory);
        context.Notes.Add(new Note { Title = "Secret" });

        await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        var entries = log.Entries.Where(e => e is { Category: "SharePoint.Lists.Save", Level: LogLevel.Debug }).ToList();
        Assert.Equal(["Add of Note to List Lists/Notes: Failed, 429"], Lines(entries[^1].Message).Skip(1));
        Assert.All(log.Entries, e => Assert.DoesNotContain("Secret", e.Message));
    }

    [Fact]
    public async Task A_change_that_took_SharePoint_too_long_is_logged_as_Unknown_with_the_status_that_said_so()
    {
        var log = new RecordingLoggerProvider();
        using var loggerFactory = LoggerFactory.Create(logging => logging.AddProvider(log).SetMinimumLevel(LogLevel.Debug));
        var (gateway, _) = Notes.Fake();
        gateway.AnswerWith = responses => [new Gateway.WriteResponse.TimedOut(new SharePointError(504, null, "Secret")), .. responses.Skip(1)];
        await using var context = Notes.Context(gateway, loggerFactory);
        context.Notes.AddRange([new Note { Title = "Secret" }, new Note { Title = "Secret" }]);

        await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        var entries = log.Entries.Where(e => e is { Category: "SharePoint.Lists.Save", Level: LogLevel.Debug }).ToList();
        Assert.Equal(
            ["Add of Note to List Lists/Notes: Unknown, 504", "Add of Note to List Lists/Notes: Succeeded, item 2, Item Version 1"],
            Lines(entries[^1].Message).Skip(1));
        Assert.All(log.Entries, e => Assert.DoesNotContain("Secret", e.Message));
    }

    [Fact]
    public async Task A_save_that_could_not_open_a_Site_logs_that_none_of_its_changes_were_sent_and_why()
    {
        var log = new RecordingLoggerProvider();
        using var loggerFactory = LoggerFactory.Create(logging => logging.AddProvider(log).SetMinimumLevel(LogLevel.Debug));
        var (gateway, _) = Notes.Fake();
        gateway.RefusesToOpen = _ => new InvalidOperationException("Secret");
        await using var context = Notes.Context(gateway, loggerFactory);
        context.Notes.Add(new Note { Title = "Secret" });
        context.Notes.Remove(new Note { Id = 7 });

        await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        var entry = Assert.Single(log.Entries, e => e is { Category: "SharePoint.Lists.Save", Level: LogLevel.Debug });
        Assert.Equal("UnsentSave", entry.EventId.Name);
        Assert.Equal(
            [
                "Nothing was sent, since a Site could not be asked for what the save needs (InvalidOperationException):",
                "Add of Note to List Lists/Notes: NotSent",
                "Recycle of Note item 7 to List Lists/Notes: NotSent",
            ],
            Lines(entry.Message));
        Assert.DoesNotContain("Secret", entry.Message);
    }

    private static string[] Lines(string message) => message.Split(Environment.NewLine);

    [Fact]
    public async Task A_save_writes_only_the_line_with_how_it_ended_when_Debug_is_disabled()
    {
        var log = new RecordingLoggerProvider();
        using var loggerFactory = LoggerFactory.Create(logging => logging.AddProvider(log).SetMinimumLevel(LogLevel.Information));
        var (gateway, _) = Notes.Fake();
        await using var context = Notes.Context(gateway, loggerFactory);
        context.Notes.Add(new Note { Title = "A" });

        await context.SaveChangesAsync();

        Assert.Equal((LogLevel.Information, "EndedSave"), Assert.Single(log.Entries.Select(e => (e.Level, e.EventId.Name))));
    }

    /// <summary>Whoever saves has to know what was saved: it has left the queue, and nothing else tells. .NET's own loggers do not throw, but one of an application's may, as when a disk is full.</summary>
    [Theory]
    [InlineData("SendingWriteBatch")]
    [InlineData("SentWriteBatch")]
    [InlineData("LostWriteBatch")]
    [InlineData("UnknownOutcomes")]
    [InlineData("SkippedWriteBatch")]
    [InlineData("UnsentChanges")]
    [InlineData("EndedSave")]
    public async Task A_logger_that_throws_does_not_hide_what_was_saved(string at)
    {
        using var loggerFactory = LoggerFactory.Create(logging => logging.AddProvider(new ThrowsAt(at)).SetMinimumLevel(LogLevel.Debug));
        var (gateway, list) = Notes.Fake();
        var batches = 0;
        gateway.OnWriteBatch = _ =>
        {
            if (++batches == 2)
            {
                throw new HttpRequestException("The connection was reset.");
            }
        };
        await using var context = Notes.Context(gateway, loggerFactory);
        context.Notes.AddRange(Enumerable.Range(1, 201).Select(i => new Note { Title = $"Note {i}" }));

        var error = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        Assert.Equal(
            [.. Enumerable.Repeat(ChangeOutcome.Succeeded, 100), .. Enumerable.Repeat(ChangeOutcome.Unknown, 100), ChangeOutcome.NotSent],
            error.Changes.Select(change => change.Outcome));
        Assert.IsType<HttpRequestException>(error.InnerException);
        Assert.Equal(100, list.Rows.Count);
    }

    [Fact]
    public async Task A_removed_items_outcome_is_logged_without_an_Item_Version()
    {
        var log = new RecordingLoggerProvider();
        using var loggerFactory = LoggerFactory.Create(logging => logging.AddProvider(log).SetMinimumLevel(LogLevel.Debug));
        var (gateway, list) = Notes.Fake();
        list.Row(7, ("Title", "Secret"), ("owshiddenversion", 3)).Row(8, ("Title", "Secret"), ("owshiddenversion", 1));
        await using var context = Notes.Context(gateway, loggerFactory);
        var notes = await context.Notes.ToListAsync();

        context.Notes.Remove(notes[0]);
        context.Notes.Remove(notes[1], permanently: true);
        await context.SaveChangesAsync();

        var entries = log.Entries.Where(e => e is { Category: "SharePoint.Lists.Save", Level: LogLevel.Debug }).ToList();
        Assert.Contains("1 Recycle to List Lists/Notes, 1 Delete to List Lists/Notes", entries[0].Message);
        Assert.Contains("Recycle of Note item 7 to List Lists/Notes: Succeeded, item 7" + Environment.NewLine, entries[1].Message);
        Assert.EndsWith("Delete of Note item 8 to List Lists/Notes: Succeeded, item 8", entries[1].Message);
        Assert.All(log.Entries, e => Assert.DoesNotContain("Secret", e.Message));
    }

    private sealed class ThrowsAt(string line) : ILoggerProvider, ILogger
    {
        public ILogger CreateLogger(string categoryName) => this;

        public IDisposable? BeginScope<TState>(TState state)
            where TState : notnull => null;

        public bool IsEnabled(LogLevel logLevel) => true;

        public void Log<TState>(LogLevel logLevel, EventId eventId, TState state, Exception? exception, Func<TState, Exception?, string> formatter)
        {
            if (eventId.Name == line)
            {
                throw new IOException("The disk is full.");
            }
        }

        public void Dispose()
        {
        }
    }
}
