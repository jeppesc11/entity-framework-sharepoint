using System.Net;
using System.Security.Cryptography.X509Certificates;
using System.Text.RegularExpressions;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Logging;
using Microsoft.Identity.Client;
using PnP.Core.Auth;
using PnP.Core.Model.SharePoint;
using PnP.Core.Services.Builder.Configuration;
using SharePoint.Lists.Gateway;
using SharePoint.Lists.Tests;
using LogLevel = Microsoft.Extensions.Logging.LogLevel;

namespace SharePoint.Lists.Scaffolding.Tests;

/// <summary>The table of the guide to production that says what an error means. Whoever finds an exception at night looks for its words there, so they have to be those that it has.</summary>
public sealed partial class ProductionGuideTests
{
    private const string Query = "_vti_bin/client.svc/ProcessQuery";

    /// <summary>An error for each of the texts of the table, by the text. A row without one goes by the type of its exception.</summary>
    private static readonly IReadOnlyDictionary<string, Func<Task>> Failures = new Dictionary<string, Func<Task>>
    {
        ["(Parameter 'certificate')"] = () =>
        {
            _ = new X509CertificateAuthenticationProvider("00000000-0000-0000-0000-000000000000", "contoso.onmicrosoft.com", StoreName.My, StoreLocation.CurrentUser, new string('0', 40));
            return Task.CompletedTask;
        },

        // Microsoft's documentation has this code for a certificate that has expired. What the library does is hand on what the sign-in throws.
        ["AADSTS"] = () => QueryAsync(sharePoint => sharePoint.User = () => throw new MsalServiceException("invalid_client", "AADSTS700027: The certificate has expired.")),
        ["HttpRequestException"] = () => QueryAsync(
            sharePoint => sharePoint.AnswersAfter = _ => throw new HttpRequestException(HttpRequestError.NameResolutionError, "No such host is known. (contoso.sharepoint.com:443)")),
        ["SharePoint Rest service exception"] = () => QueryAsync(sharePoint => sharePoint.Refuses = _ => (HttpStatusCode.Forbidden, null)),
        ["CsomServiceException"] = () => QueryAsync(sharePoint => sharePoint.RefusesQueriesWith = "Refused."),
        ["SharePoint throttles the application"] = () => QueryAsync(sharePoint => sharePoint.Refuses = _ => (HttpStatusCode.TooManyRequests, TimeSpan.FromMinutes(5)), seconds: 1),
        ["TimeoutException"] = () => QueryAsync(sharePoint => sharePoint.Takes = url => url == Query ? TimeSpan.FromMinutes(1) : TimeSpan.Zero, seconds: 2),
        ["exceeds the list view threshold"] = async () =>
        {
            var (gateway, notes) = Notes.Fake();
            notes.FailsOverThreshold = _ => true;
            await using var context = Notes.Context(gateway);
            await context.Notes.OrderBy(note => note.Title).ToListAsync();
        },
        ["more than"] = async () =>
        {
            var words = Enumerable.Range(1, 501).Select(i => $"{i}").ToList();
            await using var context = Notes.Context(Notes.Fake().Gateway);
            await context.Notes.Where(note => words.Any(word => note.Title!.Contains(word))).ToListAsync();
        },
        ["DateTimeKind.Unspecified"] = async () =>
        {
            var gateway = new FakeSharePointGateway();
            gateway.AddList(Notes.CustomerSiteUrl, "Lists/Reminders").Column("Due", FieldType.DateTime);
            await using var context = new RemindersContext(new ListContextOptions().BindSiteRole("CustomerSite", new Uri(Notes.CustomerSiteUrl)).UseGateway(gateway));
            context.Reminders.Add(new Reminder { Due = new DateTime(2026, 12, 31) });
            await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync()); // The guide says that of a save.
            await context.Reminders.Where(reminder => reminder.Due <= new DateTime(2026, 12, 31)).ToListAsync();
        },
        ["does not exist on Site"] = async () =>
        {
            var (gateway, notes) = Notes.Fake();
            gateway.DeleteList(notes);
            await using var context = Notes.Context(gateway);
            await context.Notes.ToListAsync();
        },
        ["has no such column"] = () => InvoicesAsync(["Number", "Payer"], []),
        ["cannot hold null"] = () => InvoicesAsync(["Number", "Payer", "Lines"], [new() { ["Number"] = "A" }]),
        ["more than one item with the same key"] = () => InvoicesAsync(
            ["Number", "Payer", "Lines"], [new() { ["Number"] = "A", ["Payer"] = "A", ["Lines"] = 1d }, new() { ["Number"] = "A", ["Lines"] = 1d }]),
        ["Run the query again"] = async () =>
        {
            var (gateway, notes) = Notes.Fake();
            notes.Row(1, ("Title", "A")).Row(2, ("Title", "B")).PageSize = 1;
            await using var context = Notes.Context(gateway);
            await foreach (var _ in context.Notes.AsAsyncEnumerable())
            {
                gateway.DeleteList(notes);
                gateway.AddList(Notes.CustomerSiteUrl, "Lists/Notes").Column("Title", FieldType.Text).Column("Amount", FieldType.Number);
            }
        },
        ["SharePoint's answer"] = () => QueryAsync(sharePoint => sharePoint.ComesInstead = url => url == Query ? "" : null),
        ["is missing"] = () => QueryAsync(sharePoint => sharePoint.ComesInstead = url => url == Query ? "<html>Sign in</html>" : null),
        ["Version Conflict"] = async () =>
        {
            var (gateway, notes) = Notes.Fake();
            notes.Rows.Add(new SharePointRow(1, new Dictionary<string, object?> { ["Title"] = "A", ["owshiddenversion"] = 1 }));
            await using var context = Notes.Context(gateway);
            var note = await context.Notes.SingleAsync();
            notes.Rows[0] = new SharePointRow(1, new Dictionary<string, object?> { ["Title"] = "B", ["owshiddenversion"] = 2 }); // Somebody else saves it.
            note.Title = "C";
            context.Notes.Update(note, n => n.Title);
            var error = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

            // The guide says that nothing is overwritten.
            Assert.True(Assert.Single(error.Changes).IsVersionConflict);
            Assert.Equal("B", notes.Rows[0].Values["Title"]);
            throw error;
        },
        ["SaveChangesException"] = async () =>
        {
            await using var sharePoint = Serving(seconds: 100);
            sharePoint.Refuses = _ => (HttpStatusCode.Forbidden, null);
            await using var context = sharePoint.CreateListContext();
            context.Notes.Add(new Note { Title = "A" });
            var error = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

            // The guide says that these go together.
            Assert.Equal(ChangeOutcome.NotSent, Assert.Single(error.Changes).Outcome);
            Assert.IsType<PnP.Core.SharePointRestServiceException>(error.InnerException);
            Assert.Contains(error.Changes[0].ToString(), error.Message);
            throw error;
        },
        ["InvalidChangeException"] = async () =>
        {
            await using var context = Notes.Context(Notes.Fake().Gateway);
            context.Notes.Add(new Note { Amount = double.NaN });
            await context.SaveChangesAsync();
        },
    };

    [Fact]
    public async Task Each_error_in_the_guide_to_production_has_the_type_and_the_words_that_it_gives()
    {
        var rows = Row().Matches(Guides.Prose(Guides.Production)).Select(row => (Type: row.Groups[1].Value, Texts: Quoted().Matches(row.Groups[2].Value).Select(text => text.Groups[1].Value).ToList())).ToList();
        var said = rows.SelectMany(row => row.Texts.DefaultIfEmpty(row.Type).Select(text => (row.Type, Text: text))).ToList();

        Assert.Equal(Failures.Keys, said.Select(error => error.Text));
        foreach (var (type, text) in said)
        {
            var error = await Record.ExceptionAsync(Failures[text]);
            Assert.True(type == error?.GetType().Name, $"{text}: {error}");
            Assert.True(text == type || error!.Message.Contains(text, StringComparison.Ordinal), $"{text}: {error}");
        }
    }

    [Fact]
    public void The_guide_has_every_category_of_the_log() =>
        Assert.Equal(
            [ListContext.QueryLogCategory, ListContext.SaveLogCategory, ListContext.ThrottlingLogCategory],
            Category().Matches(Guides.Section(Guides.Production, "What the log says")).Select(row => row.Groups[1].Value));

    /// <summary>Whoever wonders why an application stands still looks for the line, so the guide shows it.</summary>
    [Fact]
    public async Task The_line_of_the_log_that_the_guide_shows_of_a_wait_is_the_one_that_SharePoint_asking_for_it_writes()
    {
        var log = new RecordingLoggerProvider();
        await using var sharePoint = Serving(seconds: 1, services => services.AddLogging(logging => logging.AddProvider(log)));
        sharePoint.Refuses = _ => (HttpStatusCode.TooManyRequests, TimeSpan.FromSeconds(30));
        await using var context = sharePoint.CreateListContext();

        await Assert.ThrowsAsync<ThrottledException>(() => context.Notes.ToListAsync());

        var line = log.Entries.First(entry => entry.Category == ListContext.ThrottlingLogCategory);
        Assert.Equal(LogLevel.Warning, line.Level);
        Assert.Equal(Assert.Single(Guides.Samples(Guides.Production, "text"), sample => sample.StartsWith("SharePoint is throttling", StringComparison.Ordinal)), line.Message);
    }

    /// <summary>The guide begins with that: PnP.Core's own exception says none of it.</summary>
    [Theory]
    [InlineData(HttpStatusCode.Unauthorized)]
    [InlineData(HttpStatusCode.Forbidden)]
    [InlineData(HttpStatusCode.NotFound)]
    [InlineData(HttpStatusCode.InternalServerError)]
    public async Task The_log_has_the_List_the_Site_and_the_status_of_a_refused_request_which_PnP_Cores_exception_does_not_say(HttpStatusCode status)
    {
        var log = new RecordingLoggerProvider();
        await using var sharePoint = Serving(seconds: 100, services => services.AddLogging(logging => logging.AddProvider(log)));
        sharePoint.Refuses = _ => (status, null);
        await using var context = sharePoint.CreateListContext();

        var error = await Assert.ThrowsAsync<PnP.Core.SharePointRestServiceException>(() => context.Notes.ToListAsync());

        Assert.Equal("SharePoint Rest service exception", error.Message);
        var line = Assert.Single(log.Entries, entry => entry.Category == "SharePoint.Lists.Query");
        Assert.Equal(LogLevel.Error, line.Level);
        Assert.StartsWith($"A query on List Lists/Notes on Site {HttpSharePoint.Site} failed after ", line.Message, StringComparison.Ordinal);
        Assert.Contains($"SharePoint answered with status {(int)status}", line.Message, StringComparison.Ordinal);
    }

    private static async Task QueryAsync(Action<HttpSharePoint> goesWrong, int seconds = 100)
    {
        await using var sharePoint = Serving(seconds);
        goesWrong(sharePoint);
        await using var context = sharePoint.CreateListContext();
        await context.Notes.ToListAsync();
    }

    private static HttpSharePoint Serving(int seconds, Action<IServiceCollection>? register = null)
    {
        var sharePoint = HttpSharePoint.ForListContexts(services =>
        {
            services.PostConfigure<PnPCoreOptions>(options => options.HttpRequests.Timeout = seconds);
            register?.Invoke(services);
        });
        var id = Guid.NewGuid();
        sharePoint.Lists[id] = HttpSharePoint.ListOf(id, new("Title", FieldType.Text), new("Amount", FieldType.Number)); // Asked for once more when a query on it is refused.
        var comments = HttpSharePoint.ListOf(Guid.NewGuid());
        sharePoint.Answer = request => (HttpStatusCode.OK, request.Url.Contains("NoteComments", StringComparison.Ordinal) ? comments : sharePoint.Lists[id]);
        return sharePoint;
    }

    /// <summary>Reads the invoices and who pays them from a List with these columns and items.</summary>
    private static async Task InvoicesAsync(IReadOnlyList<string> columns, IReadOnlyList<Dictionary<string, object?>> items)
    {
        var gateway = new FakeSharePointGateway();
        var list = gateway.AddList(Notes.CustomerSiteUrl, "Lists/Invoices");
        foreach (var column in columns)
        {
            list.Column(column, column == "Lines" ? FieldType.Number : FieldType.Text);
        }

        list.Rows.AddRange(items.Select((item, i) => new SharePointRow(i + 1, item)));
        await using var context = new InvoicesContext(new ListContextOptions().BindSiteRole("CustomerSite", new Uri(Notes.CustomerSiteUrl)).UseGateway(gateway));
        await context.Invoices.Include(invoice => invoice.PaidWith).ToListAsync();
    }

    public sealed class Invoice
    {
        public int Id { get; set; }
        public string? Number { get; set; }
        public string? Payer { get; set; }
        public int Lines { get; set; }
        public Invoice? PaidWith { get; set; }
    }

    public sealed class InvoicesContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Invoice> Invoices { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model) =>
            model.Entity<Invoice>().ToList("Lists/Invoices").InSiteRole("CustomerSite").HasOne(invoice => invoice.PaidWith).ViaKey(invoice => invoice.Payer, paid => paid.Number);
    }

    public sealed class Reminder
    {
        public int Id { get; set; }
        public DateTime? Due { get; set; }
    }

    public sealed class RemindersContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Reminder> Reminders { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model) => model.Entity<Reminder>().ToList("Lists/Reminders").InSiteRole("CustomerSite");
    }

    /// <summary>A row about a category of the log.</summary>
    [GeneratedRegex(@"^\| `(SharePoint\.Lists\.\w+)` \|", RegexOptions.Multiline)]
    private static partial Regex Category();

    /// <summary>A row about an exception: its type, and what else the first cell says.</summary>
    [GeneratedRegex(@"^\| `(\w+Exception)`([^|]*) \|", RegexOptions.Multiline)]
    private static partial Regex Row();

    [GeneratedRegex("\"([^\"]+)\"")]
    private static partial Regex Quoted();
}
