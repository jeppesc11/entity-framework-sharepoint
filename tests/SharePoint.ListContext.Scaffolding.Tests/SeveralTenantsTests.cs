using System.Net;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Http;
using PnP.Core.Auth;
using PnP.Core.Model.SharePoint;
using PnP.Core.Services;
using PnP.Core.Services.Builder.Configuration;
using SharePoint.Lists.Tests;

namespace SharePoint.Lists.Scaffolding.Tests;

/// <summary>
/// One application for Sites in several tenants, which signs in with the class that the guide to signing in shows. PnP.Core is the real one, over a stubbed connection, which tells by its
/// token whom a request was sent as.
/// </summary>
public sealed class SeveralTenantsTests
{
    private const string Contoso = "contoso.sharepoint.com";
    private const string Fabrikam = "fabrikam.sharepoint.com";
    private const string Query = "_vti_bin/client.svc/ProcessQuery";

    /// <summary>
    /// The Sites of both have the same paths, and the same ids, so nothing but the host tells them apart. Had Microsoft Graph been asked for anything, there would have been no sign-in for it.
    /// </summary>
    [Fact]
    public async Task Many_List_Contexts_on_Sites_of_two_tenants_at_the_same_time_each_send_the_token_for_their_own_host_only()
    {
        await using var sharePoint = Application();

        await Task.WhenAll(Enumerable.Range(0, 40).Select(number => Task.Run(async () =>
        {
            var host = number % 2 == 0 ? Contoso : Fabrikam;
            await using var context = On(sharePoint, host, $"sites/{number / 2 % 5}");
            await context.Notes.Where(note => note.Title == $"of {host}").ToListAsync();
            context.Notes.Add(new Note { Title = $"of {host}" });
            await context.SaveChangesAsync();
        })));

        Assert.Equal([Contoso, Fabrikam], sharePoint.SentAs.Select(sent => sent.Host).Distinct().Order());
        Assert.All(sharePoint.SentAs, sent => Assert.Equal($"token-for-{sent.Host}", sent.User));
        var theirs = sharePoint.SentAs.Where(sent => sent.Body.Contains("of ", StringComparison.Ordinal)).ToList();
        Assert.Equal(80, theirs.Count);
        Assert.All(theirs, sent => Assert.Contains($"of {sent.Host}", sent.Body));
    }

    /// <summary>The token of another tenant would go to a host that it is not for.</summary>
    [Fact]
    public async Task A_Site_on_a_host_without_a_sign_in_fails_with_its_first_query_or_save_which_names_the_host_and_sends_nothing()
    {
        await using var sharePoint = Application();
        await using var known = On(sharePoint, Contoso);
        await known.Notes.ToListAsync();
        sharePoint.Sent.Clear();
        await using var queries = On(sharePoint, "northwind.sharepoint.com");
        await using var saves = On(sharePoint, "northwind.sharepoint.com");
        saves.Notes.Add(new Note { Title = "A" });

        var query = await Assert.ThrowsAsync<InvalidOperationException>(() => queries.Notes.ToListAsync());
        var save = await Assert.ThrowsAsync<SaveChangesException>(() => saves.SaveChangesAsync());

        Assert.Contains("northwind.sharepoint.com", query.Message);
        Assert.Contains("northwind.sharepoint.com", save.ToString());
        Assert.Equal(ChangeOutcome.NotSent, Assert.Single(save.Changes).Outcome);
        Assert.Empty(sharePoint.Sent);
    }

    [Fact]
    public async Task While_the_application_waits_for_one_tenant_it_goes_on_with_the_other()
    {
        await using var sharePoint = Application(response =>
        {
            response.StatusCode = HttpStatusCode.TooManyRequests;
            response.Headers.RetryAfter = new(TimeSpan.FromMinutes(1));
        });
        await using var contoso = On(sharePoint, Contoso);
        await using var fabrikam = On(sharePoint, Fabrikam);

        var waits = contoso.Notes.ToListAsync();
        await ContosoAnsweredAsync(sharePoint);
        await fabrikam.Notes.ToListAsync();

        Assert.False(waits.IsCompleted);
        await Assert.ThrowsAsync<ThrottledException>(() => waits);
    }

    /// <summary>
    /// An answer may tell how much is left of what the application may send, though Microsoft writes that SharePoint Online does not. PnP.Core (1.18) goes by the last one it got, from whichever host, before each request to any.
    /// </summary>
    /// <param name="leastLeft">PnP.Core's option, in percent; <c>null</c> for its default.</param>
    [Theory]
    [InlineData(null)]
    [InlineData(0)]
    public async Task When_little_is_left_in_one_tenant_PnP_Core_holds_back_the_requests_to_the_other_too_unless_it_is_told_not_to(int? leastLeft)
    {
        await using var sharePoint = Application(
            response =>
            {
                response.Headers.Add("RateLimit-Limit", "100");
                response.Headers.Add("RateLimit-Remaining", "9");
                response.Headers.Add("RateLimit-Reset", "60");
            },
            leastLeft);
        await using var contoso = On(sharePoint, Contoso);
        await using var fabrikam = On(sharePoint, Fabrikam);
        await contoso.Notes.ToListAsync();

        var error = await Record.ExceptionAsync(() => fabrikam.Notes.ToListAsync());

        Assert.Equal(leastLeft is null ? typeof(ThrottledException) : null, error?.GetType());
        if (error is not null)
        {
            Assert.DoesNotContain("SharePoint throttles", error.Message);
            Assert.StartsWith($"A request to {Fabrikam} was given up before it was sent", error.Message);
            Assert.Contains("for all hosts together, so another tenant may have said it", error.Message);
            Assert.Contains("RateLimiterMinimumCapacityLeft", error.Message);
        }

        Assert.Equal(leastLeft is null ? [Contoso] : [Contoso, Fabrikam], sharePoint.SentAs.Select(sent => sent.Host).Distinct());
    }

    [Fact]
    public async Task Microsoft_Graph_whose_address_is_that_of_every_tenant_gets_no_token()
    {
        var signIn = SignInOfTheGuide(new Dictionary<string, IAuthenticationProvider> { [Contoso] = new ExternalAuthenticationProvider((_, _) => Task.FromResult("token")) });

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => signIn.GetAccessTokenAsync(new Uri("https://graph.microsoft.com"), []));

        Assert.Contains("graph.microsoft.com", error.Message);
    }

    /// <summary>Waits until Contoso has answered a query, which takes no longer than a query does.</summary>
    private static async Task ContosoAnsweredAsync(HttpSharePoint sharePoint)
    {
        using var patience = new CancellationTokenSource(TimeSpan.FromSeconds(60));
        while (!sharePoint.Sent.Contains(Query))
        {
            await Task.Delay(1, patience.Token);
        }
    }

    private static NotesContext On(HttpSharePoint sharePoint, string host, string site = "sites/a") =>
        sharePoint.CreateListContext(options => options.BindSiteRole("CustomerSite", new Uri($"https://{host}/{site}")));

    /// <summary>SharePoint with the List of notes on every Site, and an application that has a sign-in for each of the two tenants.</summary>
    /// <param name="contosoAnswers">Changes what Contoso answers a query with. A request then has only a few seconds for all its tries.</param>
    /// <param name="leastLeft">The percentage of what SharePoint allows from which on PnP.Core holds requests back; <c>null</c> for its default.</param>
    private static HttpSharePoint Application(Action<HttpResponseMessage>? contosoAnswers = null, int? leastLeft = null)
    {
        var signIn = SignInOfTheGuide(new Dictionary<string, IAuthenticationProvider>
        {
            [Contoso] = new ExternalAuthenticationProvider((_, _) => Task.FromResult($"token-for-{Contoso}")),
            [Fabrikam] = new ExternalAuthenticationProvider((_, _) => Task.FromResult($"token-for-{Fabrikam}")),
        });
        var sharePoint = HttpSharePoint.ForListContexts(services =>
        {
            services.PostConfigure<PnPCoreOptions>(options => options.DefaultAuthenticationProvider = signIn);
            if (contosoAnswers is not null)
            {
                services.PostConfigure<PnPCoreOptions>(options =>
                {
                    options.HttpRequests.Timeout = 3;
                    options.HttpRequests.RateLimiterMinimumCapacityLeft = leastLeft ?? options.HttpRequests.RateLimiterMinimumCapacityLeft;
                });

                // Nearest to SharePoint, so that all handlers of PnP.Core and of the library get the answer as it is then.
                services.PostConfigure<HttpClientFactoryOptions>(
                    nameof(SharePointRestClient), options => options.HttpMessageHandlerBuilderActions.Add(builder => builder.AdditionalHandlers.Add(new Answering(contosoAnswers))));
            }
        });
        var notes = HttpSharePoint.ListOf(Guid.NewGuid(), new("Title", FieldType.Text), new("Amount", FieldType.Number));
        var comments = HttpSharePoint.ListOf(Guid.NewGuid(), new("Title", FieldType.Text), new("CommentNote", FieldType.Lookup));
        sharePoint.Answer = request => request.Method == "POST"
            ? (HttpStatusCode.Created, """{"odata.etag":"\"1\"","Id":2}""")
            : (HttpStatusCode.OK, request.Url.Contains("NoteComments", StringComparison.Ordinal) ? comments : notes);
        sharePoint.AnswerAlone = path =>
            path.EndsWith("/_api/web/lists", StringComparison.Ordinal) ? (HttpStatusCode.OK, $$"""{"value":[{{notes}}]}""")
            : path.EndsWith("/Lists/Notes')", StringComparison.Ordinal) ? (HttpStatusCode.OK, notes)
            : null;
        return sharePoint;
    }

    /// <summary>The guide's own class, compiled as it stands.</summary>
    private static IAuthenticationProvider SignInOfTheGuide(IReadOnlyDictionary<string, IAuthenticationProvider> tenants)
    {
        var application = NewApplication.Console(Guides.PackagesIn(Guides.Text(Guides.Readme)));
        var assembly = GeneratedAssembly.Compile(application, [], NewApplication.ForEveryFile(NewApplication.ConsoleUsings), $"#pragma warning disable CS1591\n{Guides.SignInByHost}");
        return (IAuthenticationProvider)Activator.CreateInstance(assembly.Type("Contoso.Sales.SignInByHost"), tenants)!;
    }

    private sealed class Answering(Action<HttpResponseMessage> contosoAnswers) : DelegatingHandler
    {
        protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
        {
            var response = await base.SendAsync(request, cancellationToken);
            if (request.RequestUri!.Host == Contoso && request.RequestUri.AbsolutePath.EndsWith(Query, StringComparison.Ordinal))
            {
                contosoAnswers(response);
            }

            return response;
        }
    }
}
