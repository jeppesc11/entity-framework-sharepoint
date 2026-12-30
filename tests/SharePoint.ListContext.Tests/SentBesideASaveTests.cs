using System.Globalization;
using System.Net;
using Microsoft.Extensions.DependencyInjection;
using PnP.Core;
using PnP.Core.Services;
using PnP.Core.Services.Builder.Configuration;

namespace SharePoint.Lists.Tests;

/// <summary>
/// What the application sends over PnP.Core while a save sends its batch, such as a logger that writes to a List. .NET has it go on in the flow that it was started in, here that of
/// the batch. A handler of the application's own starts it, which PnP.Core's client has between its own and the library's.
/// </summary>
public sealed class SentBesideASaveTests
{
    private const string Batch = "_api/$batch";

    private const string LoadsTheLog = "_api/web/lists/getbytitle('Notes')";

    /// <summary>When the application sends its own, seen from the batch of the save.</summary>
    public enum Moment
    {
        Before,
        Meanwhile,
        After,
    }

    [Theory]
    [InlineData(Moment.Before, ChangeKind.Add)]
    [InlineData(Moment.Before, ChangeKind.Update)]
    [InlineData(Moment.Meanwhile, ChangeKind.Add)]
    [InlineData(Moment.Meanwhile, ChangeKind.Update)]
    [InlineData(Moment.After, ChangeKind.Add)]
    [InlineData(Moment.After, ChangeKind.Update)]
    public async Task It_is_sent_as_it_is_and_the_save_succeeds(Moment moment, ChangeKind kind)
    {
        var logger = new Logger();
        await using var sharePoint = With(logger);
        await using var context = await WithOneChangeAsync(sharePoint, kind);
        using var own = await sharePoint.CreatePnPContextAsync();
        logger.WritesAt(moment, sharePoint, () => LogAsync(own));

        Assert.Equal(1, await context.SaveChangesAsync());

        Assert.Equal(moment == Moment.Before ? [LoadsTheLog, Batch, Batch] : [Batch, LoadsTheLog, Batch], sharePoint.Sent);
        Assert.Equal(moment == Moment.After ? ["Saved", "Logged"] : ["Logged", "Saved"], Written(sharePoint)); // What comes meanwhile is carried out first here.
    }

    /// <summary>What came of the application's own says nothing of the batch, which can be sent again without harm.</summary>
    [Fact]
    public async Task A_batch_that_fails_to_leave_after_it_is_NotSent()
    {
        var logger = new Logger();
        await using var sharePoint = With(logger);
        await using var context = await WithOneChangeAsync(sharePoint, ChangeKind.Add);
        using var own = await sharePoint.CreatePnPContextAsync();
        logger.WritesAt(Moment.Before, sharePoint, async () =>
        {
            await LogAsync(own);
            throw new InvalidOperationException("The log is full.");
        });

        var error = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        Assert.Equal(ChangeOutcome.NotSent, Assert.Single(error.Changes).Outcome);
        Assert.Equal(["Logged"], Written(sharePoint));
    }

    /// <summary>The application may catch that already, as it does for what it sends at any other time.</summary>
    [Theory]
    [InlineData(Moment.Before)]
    [InlineData(Moment.Meanwhile)]
    [InlineData(Moment.After)]
    public async Task One_that_SharePoint_refuses_is_sent_again_and_ends_with_PnP_Cores_own_exception(Moment moment)
    {
        var logger = new Logger();
        await using var sharePoint = With(logger);
        await using var context = await WithOneChangeAsync(sharePoint, ChangeKind.Add);
        using var own = await sharePoint.CreatePnPContextAsync();
        var tried = 0;
        sharePoint.Refuses = url =>
        {
            if (url != LoadsTheLog)
            {
                return null;
            }

            tried++;
            return (HttpStatusCode.TooManyRequests, null);
        };
        Exception? failure = null;
        logger.WritesAt(moment, sharePoint, async () => failure = await Record.ExceptionAsync(() => LogAsync(own)));

        Assert.Equal(1, await context.SaveChangesAsync());

        Assert.IsType<ServiceException>(failure);
        Assert.Equal(3, tried);
    }

    /// <summary>PnP.Core sends a batch again whose answer breaks off while a handler reads it, and that could add its items twice.</summary>
    [Fact]
    public async Task A_batch_of_the_applications_whose_answer_breaks_off_is_sent_once()
    {
        var logger = new Logger();
        await using var sharePoint = With(logger);
        await using var context = await WithOneChangeAsync(sharePoint, ChangeKind.Add);
        using var own = await sharePoint.CreatePnPContextAsync();
        Exception? failure = null;
        logger.WritesAt(Moment.After, sharePoint, async () =>
        {
            sharePoint.Arrives = url => url == Batch ? Arrival.BreaksOff : Arrival.Whole;
            failure = await Record.ExceptionAsync(() => LogAsync(own));
        });

        Assert.Equal(1, await context.SaveChangesAsync());

        Assert.IsType<IOException>(failure);
        Assert.Equal(["Saved", "Logged"], Written(sharePoint));
    }

    private static HttpSharePoint With(Logger logger)
    {
        var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts(services =>
        {
            services.PostConfigure<PnPCoreOptions>(options => (options.HttpRequests.SharePointRest.MaxRetries, options.HttpRequests.SharePointRest.DelayInSeconds) = (2, 0));
            services.AddHttpClient(nameof(SharePointRestClient)).AddHttpMessageHandler(() => new LoggingHandler(logger));
        }));
        sharePoint.Items = """{"_ObjectType_":"SP.ListItem","FileSystemObjectType":0,"Id":1,"Title":"A","owshiddenversion":3}""";
        return sharePoint;
    }

    private static async Task<NotesContext> WithOneChangeAsync(HttpSharePoint sharePoint, ChangeKind kind)
    {
        var context = await TimeLimitTests.OpenAsync(sharePoint);
        if (kind == ChangeKind.Add)
        {
            context.Notes.Add(new Note { Title = "Saved" });
        }
        else
        {
            var note = Assert.Single(await context.Notes.ToListAsync());
            note.Title = "Saved";
            context.Notes.Update(note, n => n.Title);
        }

        return context;
    }

    /// <summary>Reads the List of the log, and adds an item to it in a batch.</summary>
    private static async Task LogAsync(PnPContext own)
    {
        CultureInfo.CurrentCulture = CultureInfo.InvariantCulture; // PnP.Core sends a batch to a wrong address in Thai.
        var log = await own.Web.Lists.GetByTitleAsync("Notes");
        await log.Items.AddBatchAsync(new Dictionary<string, object> { ["Title"] = "Logged" });
        await own.ExecuteAsync();
    }

    /// <summary>The titles that were sent to be written, in their order.</summary>
    private static IEnumerable<string> Written(HttpSharePoint sharePoint) =>
        sharePoint.Batched.Select(request => new[] { "Logged", "Saved" }.Single(title => request.Body.Contains(title, StringComparison.Ordinal)));

    /// <summary>The application's log, which is written to once.</summary>
    private sealed class Logger
    {
        private Moment _moment;
        private Func<Task>? _write;

        /// <summary>From now on, the next batch that is sent has the log written to.</summary>
        public void WritesAt(Moment moment, HttpSharePoint sharePoint, Func<Task> write)
        {
            (_moment, _write) = (moment, write);
            sharePoint.AnswersAfter = url => url == Batch ? WriteAtAsync(Moment.Meanwhile) : Task.CompletedTask;
            sharePoint.Sent.Clear();
            sharePoint.Batched.Clear();
        }

        public Task WriteAtAsync(Moment moment) => moment == _moment && Interlocked.Exchange(ref _write, null) is { } write ? write() : Task.CompletedTask;
    }

    private sealed class LoggingHandler(Logger logger) : DelegatingHandler
    {
        protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
        {
            if (!request.RequestUri!.AbsolutePath.EndsWith(Batch, StringComparison.Ordinal))
            {
                return await base.SendAsync(request, cancellationToken);
            }

            await logger.WriteAtAsync(Moment.Before);
            var response = await base.SendAsync(request, cancellationToken);
            await logger.WriteAtAsync(Moment.After);
            return response;
        }
    }
}
