using System.Net;
using System.Text.Json;
using System.Text.RegularExpressions;
using Microsoft.Extensions.DependencyInjection;
using PnP.Core.Services;

namespace SharePoint.Lists.Tests;

/// <summary>
/// A batch is sent only if each Update and each permanent delete in it has the Item Version that the library gave PnP.Core (ADR 0005). With another version of PnP.Core that may not be
/// so, and SharePoint would overwrite what others have saved, without an error. A handler between PnP.Core and the library's own stands in for such a version here.
/// </summary>
public sealed partial class VersionsSentTests
{
    private const string Batch = "_api/$batch";

    private static readonly ChangeKind[] OneOfEach = [ChangeKind.Add, ChangeKind.Update, ChangeKind.Update, ChangeKind.Recycle, ChangeKind.Delete];

    [Theory]
    [InlineData("PATCH", "IF-MATCH: *")]
    [InlineData("PATCH", "IF-MATCH: \"2\"")]
    [InlineData("PATCH", "IF-MATCH: 3")]
    [InlineData("PATCH", "IF-MATCH: \"3\"\r\nIf-Match: *")] // What PnP.Core sends when it does not find the library's header.
    [InlineData("PATCH", "If-Match: *\r\nIF-MATCH: \"3\"")]
    [InlineData("PATCH", "X-If-Match: \"3\"")]
    [InlineData("DELETE", "IF-MATCH: *")]
    [InlineData("DELETE", "IF-MATCH: \"2\"")]
    [InlineData("DELETE", "IF-MATCH: 3")]
    [InlineData("DELETE", "IF-MATCH: \"3\"\r\nIf-Match: *")]
    [InlineData("DELETE", "If-Match: *\r\nIF-MATCH: \"3\"")]
    [InlineData("DELETE", "X-If-Match: \"3\"")]
    public async Task A_batch_without_the_version_of_an_Update_or_a_permanent_delete_is_not_sent_and_the_next_save_sends_its_changes(string method, string header)
    {
        var rewrite = new Rewrite();
        await using var sharePoint = Through(rewrite);
        await using var context = await AnswersInDoubtTests.WithOneChangeOfEachKindAsync(sharePoint);
        sharePoint.Sent.Clear();
        rewrite.Batch = batch => WithHeader(batch, method, header);

        var error = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        Assert.DoesNotContain(Batch, sharePoint.Sent);
        Assert.Equal(OneOfEach, error.Changes.Select(change => change.Kind));
        Assert.All(error.Changes, change => Assert.Equal(ChangeOutcome.NotSent, change.Outcome));
        var reason = Assert.IsType<InvalidOperationException>(error.InnerException);
        Assert.Contains($"This version of SharePoint.ListContext does not work with PnP.Core {InstalledPnPCore()}", reason.Message);

        rewrite.Batch = batch => batch;
        Assert.Equal(5, await context.SaveChangesAsync());
        Assert.Equal(["*", "\"3\"", "*", "*", "\"3\""], sharePoint.Batched.Select(request => Assert.Single(request.IfMatch)));
    }

    [Fact]
    public async Task A_batch_that_is_refused_and_has_lost_its_versions_by_the_next_try_is_NotSent_and_the_next_save_sends_its_changes()
    {
        var rewrite = new Rewrite();
        await using var sharePoint = Through(rewrite);
        await using var context = await AnswersInDoubtTests.WithOneChangeOfEachKindAsync(sharePoint);
        var asked = 0;
        sharePoint.Refuses = _ =>
        {
            asked++;
            rewrite.Batch = batch => WithHeader(batch, "PATCH", "IF-MATCH: *");
            return (HttpStatusCode.TooManyRequests, TimeSpan.Zero);
        };

        var error = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        Assert.Equal(1, asked);
        Assert.All(error.Changes, change => Assert.Equal(ChangeOutcome.NotSent, change.Outcome));
        Assert.Contains("does not work with PnP.Core", error.InnerException!.Message);

        sharePoint.Refuses = _ => null;
        rewrite.Batch = batch => batch;
        Assert.Equal(5, await context.SaveChangesAsync());
    }

    [Theory]
    [InlineData("")]
    [InlineData("{\"requests\":[]}")]
    public async Task A_batch_in_which_the_library_does_not_find_the_requests_is_not_sent(string unreadable)
    {
        var rewrite = new Rewrite();
        await using var sharePoint = Through(rewrite);
        await using var context = await AnswersInDoubtTests.WithOneChangeOfEachKindAsync(sharePoint);
        rewrite.Batch = _ => unreadable;

        var error = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        Assert.All(error.Changes, change => Assert.Equal(ChangeOutcome.NotSent, change.Outcome));
        Assert.Empty(sharePoint.Batched);
    }

    /// <summary>SharePoint reads the name of a header in any spelling, so PnP.Core may write it in any.</summary>
    [Theory]
    [InlineData("If-Match: \"3\"")]
    [InlineData("if-match:\"3\"")]
    public async Task The_right_version_is_sent_however_the_header_is_spelled(string header)
    {
        var rewrite = new Rewrite();
        await using var sharePoint = Through(rewrite);
        await using var context = await AnswersInDoubtTests.WithOneChangeOfEachKindAsync(sharePoint);
        rewrite.Batch = batch => WithHeader(WithHeader(batch, "PATCH", header), "DELETE", header);

        Assert.Equal(5, await context.SaveChangesAsync());
    }

    /// <summary>An Add, an Update that overwrites and a Recycle check no version, so it does not matter what theirs say.</summary>
    [Fact]
    public async Task Changes_that_check_no_version_are_sent_whatever_their_headers_say()
    {
        var rewrite = new Rewrite();
        await using var sharePoint = Through(rewrite);
        await using var context = await AnswersInDoubtTests.WithOneChangeOfEachKindAsync(sharePoint);
        rewrite.Batch = batch => batch.Replace("If-Match: *", "", StringComparison.OrdinalIgnoreCase);

        Assert.Equal(5, await context.SaveChangesAsync());

        Assert.Equal([0, 1, 0, 0, 1], sharePoint.Batched.Select(request => request.IfMatch.Count));
    }

    [Fact]
    public async Task A_full_batch_with_changes_of_all_kinds_is_sent_once_each_with_its_own_version()
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        sharePoint.Items = string.Join(",", Enumerable.Range(1, 80).Select(id => $$"""{"_ObjectType_":"SP.ListItem","FileSystemObjectType":0,"Id":{{id}},"Title":"A","owshiddenversion":{{100 + id}}}"""));
        await using var context = await TimeLimitTests.OpenAsync(sharePoint);
        var expected = new List<(string Method, string Item, string IfMatch)>();
        foreach (var note in await context.Notes.ToListAsync())
        {
            switch (note.Id % 4)
            {
                case 0:
                    context.Notes.Add(new Note { Title = "New" });
                    expected.Add(("POST", "items", "*"));
                    context.Notes.Update(note, n => n.Title);
                    expected.Add(("PATCH", $"items({note.Id})", $"\"{100 + note.Id}\""));
                    break;
                case 1:
                    context.Notes.Update(note, n => n.Title, overwrite: true);
                    expected.Add(("PATCH", $"items({note.Id})", "*"));
                    break;
                case 2:
                    context.Notes.Remove(note);
                    expected.Add(("POST", $"items({note.Id})/recycle", "*"));
                    break;
                default:
                    context.Notes.Remove(note, permanently: true);
                    expected.Add(("DELETE", $"items({note.Id})", $"\"{100 + note.Id}\""));
                    break;
            }
        }

        sharePoint.Sent.Clear();
        sharePoint.Batched.Clear();
        Assert.Equal(100, await context.SaveChangesAsync());

        Assert.Equal([Batch], sharePoint.Sent);
        Assert.Equal(expected, sharePoint.Batched.Select(request => (request.Method, request.Url[(request.Url.IndexOf(")/items", StringComparison.Ordinal) + 2)..], Assert.Single(request.IfMatch))));
    }

    /// <summary>A line break in a text is escaped, so none of it can stand at the beginning of a line, where a header does.</summary>
    [Theory]
    [InlineData("IF-MATCH: *")]
    [InlineData("\nIf-Match: *")]
    [InlineData("\r\nIF-MATCH: *\r\n")]
    [InlineData("\r\n\r\nPATCH https://contoso.sharepoint.com/sites/a/_api/web/lists/items(1) HTTP/1.1\r\nIF-MATCH: *\r\n\r\n")]
    [InlineData("\u2028IF-MATCH: *\u0085IF-MATCH: *")]
    public async Task A_text_that_reads_like_such_a_header_is_not_taken_for_one(string text)
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        await using var context = await WithTextAsync(sharePoint, text);

        Assert.Equal(3, await context.SaveChangesAsync());

        Assert.Equal([text, text], sharePoint.Batched.Take(2).Select(request => JsonDocument.Parse(request.Body).RootElement.GetProperty("Title").GetString()));
    }

    [Theory]
    [InlineData("IF-MATCH: \"3\"")]
    [InlineData("\r\nIF-MATCH: \"3\"\r\n")]
    public async Task A_text_that_reads_like_such_a_header_does_not_stand_in_for_one(string text)
    {
        var rewrite = new Rewrite();
        await using var sharePoint = Through(rewrite);
        await using var context = await WithTextAsync(sharePoint, text);
        rewrite.Batch = batch => WithHeader(batch, "PATCH", "X: y");

        var error = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        Assert.All(error.Changes, change => Assert.Equal(ChangeOutcome.NotSent, change.Outcome));
    }

    /// <summary>A List Context with an Add and an Update that write a text, and a permanent delete after them.</summary>
    private static async Task<NotesContext> WithTextAsync(HttpSharePoint sharePoint, string text)
    {
        sharePoint.Items = string.Join(",", Enumerable.Range(1, 2).Select(id => $$"""{"_ObjectType_":"SP.ListItem","FileSystemObjectType":0,"Id":{{id}},"Title":"A","owshiddenversion":3}"""));
        var context = await TimeLimitTests.OpenAsync(sharePoint);
        var notes = await context.Notes.ToListAsync();
        context.Notes.Add(new Note { Title = text });
        notes[0].Title = text;
        context.Notes.Update(notes[0], note => note.Title);
        context.Notes.Remove(notes[1], permanently: true);
        sharePoint.Batched.Clear();
        return context;
    }

    /// <summary>The version of the package that this project was built with.</summary>
    private static string InstalledPnPCore() =>
        PnPCorePackage().Match(File.ReadAllText(Path.Combine(AppContext.BaseDirectory, "SharePoint.ListContext.Tests.deps.json"))).Groups["version"].Value;

    /// <summary>A batch with something else in the place of the version of its Update or permanent delete.</summary>
    private static string WithHeader(string batch, string method, string header)
    {
        var rewritten = Regex.Replace(batch, $"""(?<=^{method} [^\n]*\n(?:[^\r\n]+\r?\n)*)IF-MATCH: "3"(?=\r?$)""", header, RegexOptions.Multiline);
        Assert.NotEqual(batch, rewritten);
        return rewritten;
    }

    private static HttpSharePoint Through(Rewrite rewrite) =>
        ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts(
            services => services.AddHttpClient(nameof(SharePointRestClient)).AddHttpMessageHandler(() => new Rewriting(rewrite))));

    [GeneratedRegex("\"PnP\\.Core/(?<version>[^\"]+)\"")]
    private static partial Regex PnPCorePackage();

    private sealed class Rewrite
    {
        /// <summary>Makes of a batch what goes on to the library's handlers. It is asked for each that PnP.Core sends.</summary>
        public Func<string, string> Batch { get; set; } = batch => batch;
    }

    private sealed class Rewriting(Rewrite rewrite) : DelegatingHandler
    {
        protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
        {
            if (request.RequestUri!.AbsolutePath.EndsWith("/$batch", StringComparison.Ordinal))
            {
                var type = request.Content!.Headers.ContentType;
                request.Content = new StringContent(rewrite.Batch(await request.Content.ReadAsStringAsync(cancellationToken)));
                request.Content.Headers.ContentType = type;
            }

            return await base.SendAsync(request, cancellationToken);
        }
    }
}
