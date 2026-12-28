using System.Net.Http.Headers;
using System.Net.Http.Json;
using System.Security.Cryptography.X509Certificates;
using Microsoft.AspNetCore.Builder;
using Microsoft.AspNetCore.Hosting;
using Microsoft.AspNetCore.Http;
using Microsoft.Extensions.Configuration;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Hosting;
using Microsoft.Extensions.Logging;
using Microsoft.Extensions.Options;
using Microsoft.Identity.Client;
using PnP.Core.Auth;
using PnP.Core.Model.SharePoint;
using PnP.Core.Services;
using PnP.Core.Services.Builder.Configuration;
using LogLevel = Microsoft.Extensions.Logging.LogLevel;

namespace SharePoint.Lists.IntegrationTests;

/// <summary>A test that two people sign in for in the browser, so it is skipped unless they are named, also when the other tests against a tenant run.</summary>
public sealed class TwoUsersFactAttribute : FactAttribute
{
    public const string Variable = "LISTCONTEXT_TWO_USERS";

    public TwoUsersFactAttribute()
    {
        if (Environment.GetEnvironmentVariable(TenantFactAttribute.Variable) != "1" || Users.Count != 2)
        {
            Skip = $"Two people sign in for it in the browser; set {TenantFactAttribute.Variable}=1, and {Variable} to their user names, with a comma between them, to run it.";
        }
    }

    public static IReadOnlyList<string> Users =>
        (Environment.GetEnvironmentVariable(Variable) ?? "").Split(',', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries);
}

/// <summary>A note of the hub's ItNotes, with who made it.</summary>
public sealed class ItSignedNote
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public string? Code { get; set; }
    public int? AuthorId { get; set; }
}

public sealed class ItSignedNotesContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<ItSignedNote> Notes { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model) =>
        model.Entity<ItSignedNote>().ToList("Lists/ItNotes").InSiteRole("Hub").HasColumnName(n => n.AuthorId, "Author");
}

/// <summary>
/// Two users of one web application, which reads and saves on behalf of whoever sends it a web request: what they save has their name, and they see what they have
/// access to. README.md says what it takes.
/// </summary>
[Collection(CrossSitesCollection.Name)]
public sealed class TwoUsersTests(CrossSites sites, ITestOutputHelper output) : IAsyncLifetime
{
    /// <summary>The application itself, which has access to everything.</summary>
    private readonly Tenant _tenant = new(output, services => services
        .AddListContext<ItSignedNotesContext>(options => options.BindSiteRole("Hub", sites.Hub))
        .AddListContext<ItFilesContext>(options => options.BindSiteRole("CustomerSite", sites.Customer1)));

    private readonly string _run = Guid.NewGuid().ToString("N")[..8];

    private IConfigurationSection SignIn => _tenant.Configuration.GetSection("SignIn");

    public Task InitializeAsync() => Task.CompletedTask;

    public async Task DisposeAsync() => await _tenant.DisposeAsync();

    [TwoUsersFact]
    public async Task Each_user_of_a_web_application_reads_and_saves_as_themselves()
    {
        var users = new List<User>();
        foreach (var name in TwoUsersFactAttribute.Users)
        {
            users.Add(await SignInAsync(name));
        }

        var secret = $"{_run} only for the first";
        await AddForAsync(users[0], secret);
        foreach (var environment in new[] { Environments.Development, Environments.Production })
        {
            await AssertEachIsThemselvesAsync(users, secret, environment, ServiceLifetime.Singleton, OneProviderThatAsksWhoseRequestItIs);
            await AssertEachIsThemselvesAsync(users, secret, environment, ServiceLifetime.Scoped, OneProviderForEachRequest);
        }

        // Read by the application, who sees them all: ten web requests of each user, each with two notes, four times.
        await using var all = _tenant.Context<ItSignedNotesContext>();
        var made = await all.Notes.Where(n => n.Title!.StartsWith($"{_run} by ")).ToListAsync();
        Assert.All(users, user => Assert.Equal(80, made.Count(n => n.AuthorId == user.Id && n.Title == TitleOf(user))));
        Assert.Equal(160, made.Count);
    }

    /// <summary>What the guide to files leaves open: an update by the application of a file that one of the users has checked out.</summary>
    /// <remarks>Not verified on a tenant yet. That SharePoint refuses it, and that it is no Version Conflict, is a guess, and the guide says that it has not been tried.</remarks>
    [TwoUsersFact]
    public async Task A_file_that_somebody_has_checked_out_is_not_updated()
    {
        var user = await SignInAsync(TwoUsersFactAttribute.Users[0]);
        var name = $"{_run}.txt";
        var url = $"{sites.Customer1.AbsolutePath}/Shared Documents";
        using (var site = await _tenant.PnPContextAsync(sites.Customer1))
        {
            await site.Web.LoadAsync(w => w.AssociatedMemberGroup);
            await site.Web.AssociatedMemberGroup.AddUserAsync((await site.Web.EnsureUserAsync(user.Name)).LoginName);
            var library = await site.Web.Lists.GetByServerRelativeUrlAsync(url, l => l.RootFolder);
            using var content = new MemoryStream("checked out"u8.ToArray());
            await library.RootFolder.Files.AddAsync(name, content);
        }

        using (var theirs = await _tenant.PnPContextAsync(sites.Customer1, OnBehalfOf(() => user.Token)))
        {
            await (await theirs.Web.GetFileByServerRelativeUrlAsync($"{url}/{name}")).CheckoutAsync();
        }

        await using var context = _tenant.Context<ItFilesContext>();
        var item = await context.Files.SingleAsync(f => f.FileName == name);
        item.Title = "Changed while somebody has it";
        context.Files.Update(item, f => f.Title);
        var failure = await Record.ExceptionAsync(() => context.SaveChangesAsync());
        var change = (failure as SaveChangesException)?.Changes.Single();
        output.WriteLine($"The update: {failure?.ToString() ?? "saved"}\n{change?.Error?.Message}");

        Assert.Equal((ChangeOutcome.Failed, false), (change?.Outcome, change?.IsVersionConflict));
    }

    /// <summary>As the guide to signing in has it.</summary>
    private void OneProviderThatAsksWhoseRequestItIs(IServiceCollection services) =>
        services.AddOptions<PnPCoreOptions>().Configure<IHttpContextAccessor>((options, web) =>
            options.DefaultAuthenticationProvider = OnBehalfOf(() => TokenOf(web)));

    private void OneProviderForEachRequest(IServiceCollection services) =>
        services.AddScoped(scope =>
        {
            var token = TokenOf(scope.GetRequiredService<IHttpContextAccessor>());
            return Options.Create(new PnPContextFactoryOptions { DefaultAuthenticationProvider = OnBehalfOf(() => token) });
        });

    private OnBehalfOfAuthenticationProvider OnBehalfOf(Func<string> user) =>
        new(SignIn["ClientId"], SignIn["TenantId"], StoreName.My, StoreLocation.CurrentUser, SignIn["CertificateThumbprint"], user);

    private static string TokenOf(IHttpContextAccessor web) => AuthenticationHeaderValue.Parse(web.HttpContext!.Request.Headers.Authorization!).Parameter!;

    /// <summary>Starts the application, and has the users send it many web requests at the same time.</summary>
    private async Task AssertEachIsThemselvesAsync(
        List<User> users, string secret, string environment, ServiceLifetime factoryLifetime, Action<IServiceCollection> signInUsers)
    {
        var builder = WebApplication.CreateBuilder(new WebApplicationOptions { EnvironmentName = environment });
        builder.WebHost.UseUrls("http://127.0.0.1:0");
        builder.Logging.ClearProviders().AddProvider(new TestOutputLoggerProvider(output)).SetMinimumLevel(LogLevel.Warning);
        builder.Services.AddHttpContextAccessor();
        builder.Services.AddPnPCore(options => options.DisableTelemetry = true);
        builder.Services.AddListContext<ItSignedNotesContext>(factoryLifetime, configure: options => options.BindSiteRole("Hub", sites.Hub));
        signInUsers(builder.Services);
        await using var application = builder.Build();
        application.MapPost("/notes", SaveAndReadAsync);
        await application.StartAsync();
        using var client = new HttpClient { BaseAddress = new Uri(application.Urls.Single()), Timeout = TimeSpan.FromMinutes(5) };

        await Task.WhenAll(Enumerable.Range(0, 20).Select(async number =>
        {
            var user = users[number % 2];
            using var request = new HttpRequestMessage(HttpMethod.Post, $"/notes?title={Uri.EscapeDataString(TitleOf(user))}&run={_run}");
            request.Headers.Authorization = new AuthenticationHeaderValue("Bearer", user.Token);
            using var response = await client.SendAsync(request);
            Assert.True(response.IsSuccessStatusCode, $"{(int)response.StatusCode}: {await response.Content.ReadAsStringAsync()}");
            var seen = await response.Content.ReadFromJsonAsync<List<ItSignedNote>>();

            Assert.Equal(user == users[0], seen!.Exists(n => n.Title == secret));
            Assert.Contains(seen, n => n.Title == TitleOf(user));
            Assert.All(users, maker => Assert.All(seen.Where(n => n.Title == TitleOf(maker)), n => Assert.Equal(maker.Id, n.AuthorId)));
        }));
    }

    /// <summary>What the application does for a web request: it saves a note with an injected List Context and one with another, and gives all of the run that the user sees.</summary>
    private static async Task<IResult> SaveAndReadAsync(string title, string run, ItSignedNotesContext injected, IListContextFactory<ItSignedNotesContext> factory)
    {
        await using var created = factory.Create();
        foreach (var context in new[] { injected, created })
        {
            context.Notes.Add(new ItSignedNote { Title = title, Code = Guid.NewGuid().ToString("N") });
            await context.SaveChangesAsync();
        }

        return Results.Ok(await injected.Notes.Where(n => n.Title!.StartsWith(run)).ToListAsync());
    }

    private string TitleOf(User user) => $"{_run} by {user.Name}";

    /// <summary>Has a user sign in to the application in the browser, and lets them change the items of the hub.</summary>
    private async Task<User> SignInAsync(string name)
    {
        output.WriteLine($"Sign in as {name}.");
        var signedIn = await PublicClientApplicationBuilder.Create(SignIn["ClientId"]).WithTenantId(SignIn["TenantId"]).WithRedirectUri("http://localhost").Build()
            .AcquireTokenInteractive([$"{SignIn["ClientId"]}/.default"])
            .WithLoginHint(name)
            .WithPrompt(Prompt.SelectAccount)
            .ExecuteAsync();
        Assert.Equal(name, signedIn.Account.Username, ignoreCase: true);

        using var hub = await _tenant.PnPContextAsync(sites.Hub);
        await hub.Web.LoadAsync(w => w.AssociatedMemberGroup);
        var user = await hub.Web.EnsureUserAsync(name);
        await hub.Web.AssociatedMemberGroup.AddUserAsync(user.LoginName);
        return new User(name, user.Id, signedIn.AccessToken);
    }

    /// <summary>Adds a note that nobody but this user has access to.</summary>
    private async Task AddForAsync(User user, string title)
    {
        using var hub = await _tenant.PnPContextAsync(sites.Hub);
        var notes = await hub.Web.Lists.GetByTitleAsync("ItNotes", l => l.Id);
        var note = await notes.Items.AddAsync(new Dictionary<string, object> { ["Title"] = title, ["Code"] = title });
        await note.BreakRoleInheritanceAsync(copyRoleAssignments: false, clearSubscopes: true);
        await note.AddRoleDefinitionsAsync(user.Id, "Contribute");
    }

    /// <param name="Name">Their user name.</param>
    /// <param name="Id">Their id on the hub.</param>
    /// <param name="Token">What they send to the web application with each request.</param>
    private sealed record User(string Name, int Id, string Token);
}
