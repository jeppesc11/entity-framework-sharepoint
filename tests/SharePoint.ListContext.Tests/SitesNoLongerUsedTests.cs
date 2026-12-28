using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Options;
using Microsoft.Extensions.Time.Testing;
using PnP.Core.Model.SharePoint;
using PnP.Core.Services;
using SharePoint.Lists.Gateway;

namespace SharePoint.Lists.Tests;

/// <summary>
/// What is kept of the Sites that an application goes through, with PnP.Core over a stubbed connection. It saves requests, until it is too old to be used. Then it
/// goes, or an application that goes through thousands of Sites would grow with each of them until it ends.
/// </summary>
[Collection(nameof(ReusedConnectionTests))]
public sealed class SitesNoLongerUsedTests
{
    /// <summary>So long that the memory of the process tells how many of them are kept: 2 MB each.</summary>
    private static readonly string Long = new('x', 1_000_000);

    private readonly FakeTimeProvider _clock = new(DateTimeOffset.UtcNow);

    /// <summary>Whoever opened them: an application may keep a provider for each of its users, who mostly come once.</summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task What_Sites_were_opened_from_goes_once_their_time_has_passed_and_another_is_opened(bool eachByAUserOfItsOwn)
    {
        await using var sharePoint = Serving();
        sharePoint.Morning = Long;

        Assert.InRange(await MemoryTakenByAHundredSitesAsync(sharePoint, eachByAUserOfItsOwn), long.MinValue, 1_000_000);
    }

    [Fact]
    public async Task The_columns_of_the_Lists_of_Sites_go_once_their_time_has_passed_and_another_is_opened()
    {
        await using var sharePoint = Serving();
        ReusedConnectionTests.GiveNotes(sharePoint, new("Title", FieldType.Text, TypeAsString: Long), new("Amount", FieldType.Number));

        Assert.InRange(await MemoryTakenByAHundredSitesAsync(sharePoint), long.MinValue, 1_000_000);
    }

    /// <summary>The ids take little, but the URL of the Site that they are kept for can be long.</summary>
    [Fact]
    public async Task The_ids_of_the_Lists_of_Sites_go_once_their_time_has_passed_and_another_is_opened()
    {
        await using var sharePoint = Serving();

        Assert.InRange(await MemoryTakenByAHundredSitesAsync(sharePoint, path: new string('x', 30_000)), long.MinValue, 1_000_000);
    }

    /// <summary>
    /// A Site is opened every second, and drops what the one from two minutes ago was opened from. By the time that each is opened again, its connection has given way
    /// to others, of which only so many are kept.
    /// </summary>
    [Fact]
    public async Task Until_its_time_has_passed_nothing_is_asked_to_open_a_Site_again_however_many_others_are_opened_and_dropped_in_the_meantime()
    {
        await using var sharePoint = Serving();
        for (var second = 0; second < 300; second++)
        {
            await ReadAsync(sharePoint, site: second);
            sharePoint.Sent.Clear();
            if (second >= 119)
            {
                await ReadAsync(sharePoint, site: second - 119);
                Assert.Equal(["_api/web/lists", "_vti_bin/client.svc/ProcessQuery"], sharePoint.Sent);
            }

            _clock.Advance(TimeSpan.FromSeconds(1));
        }
    }

    /// <summary>Its connection still has the List as it was loaded long ago, and PnP.Core would go on giving that.</summary>
    [Fact]
    public async Task A_List_Context_that_was_open_all_the_while_refuses_a_choice_that_was_taken_away_though_the_columns_it_had_read_were_dropped()
    {
        await using var sharePoint = Serving();
        ReusedConnectionTests.GiveNotes(sharePoint, new("Title", FieldType.Choice) { Choices = ["Idea", "Draft"] }, new("Amount", FieldType.Number));
        await using var open = CreateListContext(sharePoint, site: 0);
        await open.Notes.ToListAsync();

        ReusedConnectionTests.GiveNotes(sharePoint, new("Title", FieldType.Choice) { Choices = ["Idea"] }, new("Amount", FieldType.Number));
        _clock.Advance(ListContextOptions.DefaultSchemaLifetime);
        await ReadAsync(sharePoint, site: 1);
        open.Notes.Add(new Note { Title = "Draft" });

        var error = await Assert.ThrowsAsync<InvalidChangeException>(() => open.SaveChangesAsync());
        Assert.Contains("'Note.Title' holds a value that is not among the choices of Choice column 'Title': Idea.", error.Message);
    }

    private HttpSharePoint Serving() =>
        ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts(services => services.AddSingleton(new PnPCoreMetadataScope(_clock))));

    /// <summary>How much more memory is in use than with one Site, once a hundred have been opened, their time has passed, and one more has been opened.</summary>
    private async Task<long> MemoryTakenByAHundredSitesAsync(HttpSharePoint sharePoint, bool eachByAUserOfItsOwn = false, string path = "customer")
    {
        var users = Enumerable.Range(0, eachByAUserOfItsOwn ? 102 : 1).Select(number => new SignedInAs($"user{number}")).ToList();
        await ReadAsync(sharePoint, site: 0);
        var withOne = MemoryInUse(sharePoint);
        for (var site = 1; site <= 100; site++)
        {
            SignInWith(sharePoint, users[site % users.Count]);
            await ReadAsync(sharePoint, site, path);
        }

        // The ids are kept for as long after their time as somebody may be handed a connection from before.
        _clock.Advance(ListContextOptions.DefaultSchemaLifetime + PnPContextTemplates.Lifetime);
        SignInWith(sharePoint, users[^1]);
        await ReadAsync(sharePoint, site: 101);
        var taken = MemoryInUse(sharePoint) - withOne;
        GC.KeepAlive(users);
        return taken;
    }

    private async Task ReadAsync(HttpSharePoint sharePoint, int site, string path = "customer")
    {
        await using var context = CreateListContext(sharePoint, site, path);
        Assert.Equal("A", Assert.Single(await context.Notes.ToListAsync()).Title);
    }

    private NotesContext CreateListContext(HttpSharePoint sharePoint, int site, string path = "customer") =>
        sharePoint.CreateListContext(options => options
            .UseClock(_clock)
            .BindSiteRole("CustomerSite", new Uri($"https://contoso.sharepoint.com/sites/{path}-{site}")));

    private static void SignInWith(HttpSharePoint sharePoint, IAuthenticationProvider user) =>
        sharePoint.Services.GetRequiredService<IOptions<PnPContextFactoryOptions>>().Value.DefaultAuthenticationProvider = user;

    /// <summary>Without what the stub has recorded of the requests, some 10 KB for each Site.</summary>
    private static long MemoryInUse(HttpSharePoint sharePoint)
    {
        sharePoint.Sent.Clear();
        sharePoint.SentAs.Clear();
        sharePoint.Batched.Clear();
        for (var i = 0; i < 3; i++)
        {
            GC.Collect();
            GC.WaitForPendingFinalizers();
        }

        return GC.GetTotalMemory(forceFullCollection: true);
    }
}
