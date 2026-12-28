using System.Globalization;
using System.Net;
using Microsoft.Extensions.DependencyInjection;
using PnP.Core;
using PnP.Core.Model.SharePoint;
using PnP.Core.QueryModel;
using PnP.Core.Services;
using PnP.Core.Services.Builder.Configuration;

namespace SharePoint.Lists.Tests;

/// <summary>
/// What the application sends over PnP.Core while the library sends a request that is no save, such as a sign-in that reads a List. .NET has it go on in the flow that it was started in, here
/// that of the library's request. For a save, <see cref="SentBesideASaveTests"/> has the same.
/// </summary>
public sealed class SentBesideAQueryTests
{
    private const string Query = "_vti_bin/client.svc/ProcessQuery";

    private const string LoadsTheLog = "_api/web/lists/getbytitle('Notes')";

    private const string Download = "_layouts/15/download.aspx";

    /// <summary>When the application sends its own, seen from the request of the library.</summary>
    public enum Moment
    {
        Before,
        Meanwhile,
        After,
    }

    /// <summary>The library reads a List with a text column that has the name of a date column in the application's own List.</summary>
    [Theory]
    [InlineData(Moment.Before)]
    [InlineData(Moment.Meanwhile)]
    [InlineData(Moment.After)]
    public async Task A_query_of_the_applications_reads_its_own_answer_as_it_is(Moment moment)
    {
        var own = new Own();
        await using var sharePoint = With(own);
        await using var context = await TimeLimitTests.OpenAsync(sharePoint);
        using var pnp = await sharePoint.CreatePnPContextAsync();
        var log = await LogAsync(sharePoint, pnp);
        object? due = null;
        own.SendsAt(moment, Query, sharePoint, async () => due = await DueAsync(log));

        Assert.Single(await context.Notes.ToListAsync());

        Assert.IsType<DateTime>(due);
    }

    [Fact]
    public async Task So_does_one_that_goes_on_after_the_query_that_it_was_started_in()
    {
        var own = new Own();
        await using var sharePoint = With(own);
        await using var context = await TimeLimitTests.OpenAsync(sharePoint);
        using var pnp = await sharePoint.CreatePnPContextAsync();
        var log = await LogAsync(sharePoint, pnp);
        var queried = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        Task<object>? reads = null;
        own.SendsAt(Moment.Meanwhile, Query, sharePoint, () =>
        {
            reads = Task.Run(async () =>
            {
                await queried.Task;
                return await DueAsync(log);
            });
            return Task.CompletedTask;
        });
        await context.Notes.ToListAsync();

        queried.SetResult();

        Assert.IsType<DateTime>(await reads!);
    }

    [Theory]
    [InlineData(Moment.Before)]
    [InlineData(Moment.Meanwhile)]
    [InlineData(Moment.After)]
    public async Task A_file_that_the_application_streams_is_handed_over_before_all_of_it_has_come(Moment moment)
    {
        var own = new Own();
        await using var sharePoint = With(own);
        await using var context = await TimeLimitTests.OpenAsync(sharePoint);
        var others = sharePoint.AnswerAlone;
        sharePoint.AnswerAlone = url => url.EndsWith(Download, StringComparison.Ordinal) ? (HttpStatusCode.OK, "The beginning, and the end.") : others(url);
        sharePoint.Arrives = url => url == Download ? Arrival.Stalls : Arrival.Whole;
        HttpStatusCode? came = null;
        own.SendsAt(moment, Query, sharePoint, async () =>
        {
            using var request = new HttpRequestMessage(HttpMethod.Get, $"{HttpSharePoint.Site}/{Download}");
            using var response = await sharePoint.Services.GetRequiredService<SharePointRestClient>().Client
                .SendAsync(request, HttpCompletionOption.ResponseHeadersRead);
            came = response.StatusCode;
        });

        Assert.Single(await context.Notes.ToListAsync().WaitAsync(TimeSpan.FromSeconds(60)));

        Assert.Equal(HttpStatusCode.OK, came);
    }

    /// <summary>Whether the library's own query was answered, only the answer to that tells, also if the application reads the very same List.</summary>
    [Theory]
    [InlineData(Moment.Before)]
    [InlineData(Moment.Meanwhile)]
    [InlineData(Moment.After)]
    public async Task An_empty_answer_to_a_query_of_the_applications_does_not_fail_that_of_the_library(Moment moment)
    {
        var own = new Own();
        await using var sharePoint = With(own);
        await using var context = await TimeLimitTests.OpenAsync(sharePoint);
        using var pnp = await sharePoint.CreatePnPContextAsync();
        var log = await LogAsync(sharePoint, pnp);
        own.SendsAt(moment, Query, sharePoint, async () =>
        {
            var instead = sharePoint.ComesInstead;
            sharePoint.ComesInstead = url => url == Query ? "" : null;
            await Record.ExceptionAsync(() => DueAsync(log));
            sharePoint.ComesInstead = instead;
        });

        Assert.Single(await context.Notes.ToListAsync());
    }

    /// <summary>The application may catch that already, as it does for what it sends at any other time.</summary>
    [Theory]
    [InlineData("_api/Web")]
    [InlineData("_api/Site")]
    [InlineData("_api/$batch")]
    [InlineData("_api/web/lists")]
    [InlineData(Query)]
    public async Task A_request_of_the_applications_that_SharePoint_refuses_ends_with_PnP_Cores_own_exception_whatever_the_library_sends(string beside)
    {
        var own = new Own();
        await using var sharePoint = With(own);
        await using var first = sharePoint.CreateListContext();
        await using var second = sharePoint.CreateListContext(); // It loads the List by itself, over a connection of its own.
        var failure = RefusedBeside(beside, own, sharePoint);

        await first.Notes.ToListAsync();
        Assert.Single(await second.Notes.ToListAsync());

        Assert.IsType<ServiceException>(failure());
    }

    [Fact]
    public async Task So_it_does_beside_looking_up_users()
    {
        var own = new Own();
        await using var sharePoint = With(own);
        await using var context = await TimeLimitTests.OpenAsync(sharePoint);
        var failure = RefusedBeside("_api/$batch", own, sharePoint);

        Assert.Equal(2, Assert.Single(await context.EnsureUsersAsync("CustomerSite", ["ann@contoso.com"])).Value);

        Assert.IsType<ServiceException>(failure());
    }

    /// <summary>Has the application ask for a List by its title right before the library sends a request, and SharePoint refuse that each time.</summary>
    /// <returns>What the application caught.</returns>
    private static Func<Exception?> RefusedBeside(string request, Own own, HttpSharePoint sharePoint)
    {
        sharePoint.Refuses = url => url == LoadsTheLog ? (HttpStatusCode.TooManyRequests, null) : null;
        Exception? failure = null;
        own.SendsAt(Moment.Before, request, sharePoint, async () => failure = await Record.ExceptionAsync(async () =>
        {
            using var asks = new HttpRequestMessage(HttpMethod.Get, $"{HttpSharePoint.Site}/{LoadsTheLog}");
            await sharePoint.Services.GetRequiredService<SharePointRestClient>().Client.SendAsync(asks);
        }));
        return () => failure;
    }

    /// <summary>With a List of notes that has a text column of the name <c>Due</c>.</summary>
    private static HttpSharePoint With(Own own)
    {
        var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts(services =>
        {
            services.PostConfigure<PnPCoreOptions>(options => (options.HttpRequests.SharePointRest.MaxRetries, options.HttpRequests.SharePointRest.DelayInSeconds) = (2, 0));
            services.AddHttpClient(nameof(SharePointRestClient)).AddHttpMessageHandler(() => new OwnHandler(own));
        }));
        ReusedConnectionTests.GiveNotes(sharePoint, new("Title", FieldType.Text), new("Amount", FieldType.Number), new("Due", FieldType.Text));
        return sharePoint;
    }

    /// <summary>The List as the application has loaded it, in which <c>Due</c> is a date, where the library knows a text.</summary>
    private static async Task<IList> LogAsync(HttpSharePoint sharePoint, PnPContext pnp)
    {
        ReusedConnectionTests.GiveNotes(sharePoint, new("Title", FieldType.Text), new("Amount", FieldType.Number), new("Due", FieldType.DateTime));
        var log = await pnp.Web.Lists.GetByTitleAsync(
            "Notes", l => l.Id, l => l.Fields.QueryProperties(f => f.InternalName, f => f.FieldTypeKind, f => f.TypeAsString, f => f.Title));
        sharePoint.Items = """{"_ObjectType_":"SP.ListItem","Id":1,"Title":"A","Due":"\/Date(1700000000000)\/"}""";
        return log;
    }

    private static async Task<object> DueAsync(IList log)
    {
        CultureInfo.CurrentCulture = CultureInfo.InvariantCulture; // PnP.Core finds the Site in an address by the culture.
        var found = await log.LoadItemsByCamlQueryViaCsomAsync(new CamlQueryOptions { ViewXml = "<View/>", DatesInUtc = true });
        return Assert.Single(found.Items).Values["Due"];
    }

    /// <summary>What the application sends of its own, once.</summary>
    private sealed class Own
    {
        private Moment _moment;
        private string? _beside;
        private Func<Task>? _send;

        /// <summary>From now on, the next request of the library's to an address has the application send its own.</summary>
        public void SendsAt(Moment moment, string beside, HttpSharePoint sharePoint, Func<Task> send)
        {
            (_moment, _beside, _send) = (moment, beside, send);
            sharePoint.AnswersAfter = url => SendAtAsync(Moment.Meanwhile, url);
        }

        public Task SendAtAsync(Moment moment, string url) =>
            moment == _moment && url == _beside && Interlocked.Exchange(ref _send, null) is { } send ? send() : Task.CompletedTask;
    }

    private sealed class OwnHandler(Own own) : DelegatingHandler
    {
        protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
        {
            var url = request.RequestUri!.AbsoluteUri[$"{HttpSharePoint.Site}/".Length..].Split('?')[0];
            await own.SendAtAsync(Moment.Before, url);
            var response = await base.SendAsync(request, cancellationToken);
            await own.SendAtAsync(Moment.After, url);
            return response;
        }
    }
}
