using System.Collections.Concurrent;
using System.Globalization;
using System.Net;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Logging;
using PnP.Core.Services;

namespace SharePoint.Lists.Tests;

/// <summary>
/// The library does the same in every culture, with PnP.Core over a stubbed connection: PnP.Core writes SharePoint's error numbers, and cuts out the address of the Site,
/// by the culture of the thread. In a web application that may be the user's.
/// </summary>
public sealed class CultureTests
{
    private const string Batch = "_api/$batch";
    private const string Query = "_vti_bin/client.svc/ProcessQuery";

    /// <summary>One that writes a minus as U+2212, one that puts an invisible mark before it, and one by whose rules PnP.Core finds no <c>/_api</c> in an address.</summary>
    public static TheoryData<string> Cultures => ["sv-SE", "ar-SA", "th-TH"];

    [Theory]
    [MemberData(nameof(Cultures))]
    public async Task A_save_at_the_very_same_moment_as_anothers_is_a_Version_Conflict(string culture)
    {
        CultureInfo.CurrentCulture = new CultureInfo(culture);
        await using var sharePoint = Serving();
        await using var context = await WithAChangeAsync(sharePoint);
        AnswerUpdates(sharePoint, _ => (HttpStatusCode.Conflict, HttpSharePoint.Error("-2130575305, Microsoft.SharePoint.SPException", "Save Conflict.")));

        var change = Assert.Single((await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync())).Changes);

        Assert.True(change.IsVersionConflict);
        Assert.Equal("-2130575305, Microsoft.SharePoint.SPException", change.Error?.Code);
    }

    [Theory]
    [MemberData(nameof(Cultures))]
    public async Task A_change_that_SharePoint_says_to_try_again_is_sent_again(string culture)
    {
        CultureInfo.CurrentCulture = new CultureInfo(culture);
        await using var sharePoint = Serving();
        await using var context = await WithAChangeAsync(sharePoint);
        AnswerUpdates(sharePoint, sent => sent == 1 ? (HttpStatusCode.InternalServerError, PnPCoreGatewayTests.TryAgain) : (HttpStatusCode.NoContent, ""));

        Assert.Equal(1, await context.SaveChangesAsync());

        AssertSent(sharePoint, Batch, Batch);
    }

    [Theory]
    [MemberData(nameof(Cultures))]
    public async Task Of_several_persons_only_the_one_SharePoint_does_not_know_is_left_out(string culture)
    {
        CultureInfo.CurrentCulture = new CultureInfo(culture);
        await using var sharePoint = Serving();
        await using var context = sharePoint.CreateListContext();
        sharePoint.Answer = request => request.Body.Contains("ann@", StringComparison.Ordinal)
            ? (HttpStatusCode.OK, """{"Id":12}""")
            : (HttpStatusCode.BadRequest, HttpSharePoint.Error("-2146232832, Microsoft.SharePoint.SPException", "The specified user could not be found."));

        var ids = await context.EnsureUsersAsync("CustomerSite", ["ann@contoso.com", "gone@contoso.com"]);

        Assert.Equal(("ann@contoso.com", 12), Assert.Single(ids.Select(id => (id.Key, id.Value))));
    }

    [Theory]
    [MemberData(nameof(Cultures))]
    public async Task Every_batch_goes_to_the_address_of_the_Site(string culture)
    {
        CultureInfo.CurrentCulture = new CultureInfo(culture);
        await using var sharePoint = Serving();
        await using var context = sharePoint.CreateListContext();

        await context.Notes.ToListAsync(); // Finds both Lists of the model in one batch.
        context.Notes.Add(new Note { Title = "B" });
        await context.SaveChangesAsync();

        AssertSent(sharePoint, "_api/Web", "_api/Site", Batch, Query, Batch);
    }

    /// <summary>The culture of numbers and dates is another there, since nothing else has PnP.Core write to the right address. The language of texts is not.</summary>
    [Fact]
    public async Task A_sign_in_an_HTTP_handler_and_a_logger_of_the_applications_see_the_invariant_culture_and_the_callers_language()
    {
        CultureInfo.CurrentCulture = new CultureInfo("sv-SE");
        CultureInfo.CurrentUICulture = new CultureInfo("da-DK");
        var seen = new ConcurrentQueue<(string By, string Culture, string Language)>();
        void See(string by) => seen.Enqueue((by, CultureInfo.CurrentCulture.Name, CultureInfo.CurrentUICulture.Name));
        await using var sharePoint = Serving(services =>
        {
            services.AddHttpClient(nameof(SharePointRestClient)).AddHttpMessageHandler(() => new Seeing(() => See("handler")));
            services.AddLogging(logging => logging.SetMinimumLevel(LogLevel.Trace).AddProvider(new Seeing.Logger(() => See("logger"))));
        });
        sharePoint.User = () =>
        {
            See("sign-in");
            return "app";
        };
        await using var context = await WithAChangeAsync(sharePoint);
        await context.SaveChangesAsync();

        Assert.Equal([("handler", "", "da-DK"), ("logger", "", "da-DK"), ("sign-in", "", "da-DK")], seen.Distinct().Order());
    }

    /// <summary>The documentation of <c>AddListContext</c> says so. .NET gives a culture along to what is started in it, and has nothing that ends it there.</summary>
    [Fact]
    public async Task What_a_sign_in_of_the_applications_starts_keeps_the_invariant_culture_after_the_query()
    {
        CultureInfo.CurrentCulture = new CultureInfo("sv-SE");
        await using var sharePoint = Serving();
        var queried = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        Task<string>? writes = null;
        sharePoint.User = () =>
        {
            writes ??= Task.Run(async () =>
            {
                await queried.Task;
                return $"{2.5}";
            });
            return "app";
        };
        await using var context = sharePoint.CreateListContext();
        await context.Notes.ToListAsync();

        queried.SetResult();

        Assert.Equal("2.5", await writes!);
    }

    [Fact]
    public async Task All_other_code_of_the_application_keeps_its_culture()
    {
        var culture = CultureInfo.CurrentCulture = new CultureInfo("sv-SE");
        await using var sharePoint = Serving();
        sharePoint.NextPages = [sharePoint.Items.Replace("\"Id\":1", "\"Id\":2", StringComparison.Ordinal)];
        await using var context = sharePoint.CreateListContext();

        Assert.Equal(["2,5", "2,5"], await context.Notes.Select(note => $"{note.Amount}").ToListAsync());
        Assert.Same(culture, CultureInfo.CurrentCulture);

        var inTheLoop = new List<CultureInfo>();
        await foreach (var note in context.Notes.AsAsyncEnumerable())
        {
            inTheLoop.Add(CultureInfo.CurrentCulture);
        }

        Assert.Equal([culture, culture], inTheLoop);
        Assert.Same(culture, CultureInfo.CurrentCulture);

        context.Notes.Add(new Note { Title = "B" });
        await context.SaveChangesAsync();
        Assert.Same(culture, CultureInfo.CurrentCulture);

        sharePoint.RefusesSignIn = true;
        context.Notes.Add(new Note { Title = "C" });
        await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());
        Assert.Same(culture, CultureInfo.CurrentCulture);
        await Assert.ThrowsAsync<InvalidOperationException>(() => context.Notes.ToListAsync());
        Assert.Same(culture, CultureInfo.CurrentCulture);
    }

    /// <summary>By the characters: xUnit compares the texts of a collection by the culture, and in Thai <c>_/_api</c> is the same as <c>_api</c>.</summary>
    private static void AssertSent(HttpSharePoint sharePoint, params string[] urls) => Assert.Equal(urls, sharePoint.Sent, StringComparer.Ordinal);

    private static HttpSharePoint Serving(Action<IServiceCollection>? register = null)
    {
        var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts(register));
        sharePoint.Items = """{"_ObjectType_":"SP.ListItem","FileSystemObjectType":0,"Id":1,"Title":"A","Amount":2.5,"owshiddenversion":3}""";
        return sharePoint;
    }

    /// <summary>A List Context with an Update to save, which takes nothing but its batch.</summary>
    private static async Task<NotesContext> WithAChangeAsync(HttpSharePoint sharePoint)
    {
        var context = sharePoint.CreateListContext();
        var note = Assert.Single(await context.Notes.ToListAsync());
        note.Title = "B";
        context.Notes.Update(note, n => n.Title);
        AnswerUpdates(sharePoint, _ => (HttpStatusCode.NoContent, ""));
        sharePoint.Sent.Clear();
        return context;
    }

    /// <summary>Answers each Update as told, by how many have been sent.</summary>
    private static void AnswerUpdates(HttpSharePoint sharePoint, Func<int, (HttpStatusCode, string)> answer)
    {
        var sent = 0;
        sharePoint.Answer = _ => answer(++sent);
    }

    /// <summary>An HTTP handler of the application's.</summary>
    private sealed class Seeing(Action see) : DelegatingHandler
    {
        protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
        {
            see();
            return base.SendAsync(request, cancellationToken);
        }

        /// <summary>A logger of the application's, for what PnP.Core writes.</summary>
        public sealed class Logger(Action see) : ILoggerProvider, ILogger
        {
            public ILogger CreateLogger(string categoryName) =>
                categoryName.StartsWith("PnP.Core", StringComparison.Ordinal) ? this : Microsoft.Extensions.Logging.Abstractions.NullLogger.Instance;

            public IDisposable? BeginScope<TState>(TState state)
                where TState : notnull => null;

            public bool IsEnabled(LogLevel logLevel) => true;

            public void Log<TState>(LogLevel logLevel, EventId eventId, TState state, Exception? exception, Func<TState, Exception?, string> formatter) => see();

            public void Dispose()
            {
            }
        }
    }
}
