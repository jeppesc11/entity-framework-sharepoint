using System.Runtime.CompilerServices;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Options;
using Microsoft.Extensions.Time.Testing;
using PnP.Core.Model.SharePoint;
using PnP.Core.Services;
using SharePoint.Lists.Gateway;
using SharePoint.Lists.Metadata;

namespace SharePoint.Lists.Tests;

/// <summary>
/// What is kept of the Sites that an application goes through, with PnP.Core over a stubbed connection. It saves requests, until it is too old to be used. Then it
/// goes, or an application that goes through thousands of Sites would grow with each of them until it ends.
/// </summary>
public sealed class SitesNoLongerUsedTests
{
    private readonly FakeTimeProvider _clock = new(DateTimeOffset.UtcNow);

    /// <summary>Whoever opened them: an application may keep a provider for each of its users, who mostly come once.</summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task What_Sites_were_opened_from_goes_once_their_time_has_passed_and_another_is_opened(bool eachByAUserOfItsOwn)
    {
        await using var sharePoint = Serving();

        await AssertGoesOnceItsTimeHasPassedAsync(sharePoint, site => WhatItWasOpenedFromAsync(sharePoint, site), eachByAUserOfItsOwn);
    }

    [Fact]
    public async Task The_columns_of_the_Lists_of_Sites_go_once_their_time_has_passed_and_another_is_opened()
    {
        await using var sharePoint = Serving();

        await AssertGoesOnceItsTimeHasPassedAsync(sharePoint, site => ColumnsOfItsListAsync(sharePoint, site));
    }

    /// <summary>They are kept by the URL of their Site, as all is that is kept of it.</summary>
    [Fact]
    public async Task The_ids_of_the_Lists_of_Sites_go_once_their_time_has_passed_and_another_is_opened()
    {
        await using var sharePoint = Serving();

        await AssertGoesOnceItsTimeHasPassedAsync(sharePoint, site => Task.FromResult<object>(site));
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
        await using var open = CreateListContext(sharePoint, SiteNumber(0));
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

    /// <summary>
    /// Opens a hundred Sites, more than connections are kept, lets their time pass, and opens one more. Of each, the garbage collector then tells whether anything still holds what was kept.
    /// The memory that the process takes would not tell: .NET lends each thread the arrays that answers are read with, and takes them back only after a while.
    /// </summary>
    /// <param name="sharePoint">SharePoint.</param>
    /// <param name="keptOf">What is kept of a Site that has been read: the very object.</param>
    /// <param name="eachByAUserOfItsOwn">Whether another user opens each, whom the application goes on knowing.</param>
    private async Task AssertGoesOnceItsTimeHasPassedAsync(HttpSharePoint sharePoint, Func<Uri, Task<object>> keptOf, bool eachByAUserOfItsOwn = false)
    {
        var users = Enumerable.Range(0, eachByAUserOfItsOwn ? 101 : 1).Select(number => new SignedInAs($"user{number}")).ToList();
        var kept = new List<WeakReference>();
        for (var site = 0; site < 100; site++)
        {
            SignInWith(sharePoint, users[site % users.Count]);
            kept.Add(await ReadAsync(sharePoint, site, keptOf));
        }

        Assert.Equal(100, StillThere(kept));

        // The ids are kept for as long after their time as somebody may be handed a connection from before.
        _clock.Advance(ListContextOptions.DefaultSchemaLifetime + PnPContextTemplates.Lifetime);
        SignInWith(sharePoint, users[^1]);
        await ReadAsync(sharePoint, site: 100);

        Assert.Equal(0, StillThere(kept));
        GC.KeepAlive(users);
    }

    private static int StillThere(IReadOnlyList<WeakReference> kept)
    {
        for (var i = 0; i < 3; i++)
        {
            GC.Collect();
            GC.WaitForPendingFinalizers();
        }

        return kept.Count(one => one.IsAlive);
    }

    /// <summary>Reads a Site, and holds nothing of it afterwards: a method of its own, since a caller's locals live until it returns.</summary>
    [MethodImpl(MethodImplOptions.NoInlining)]
    private async Task<WeakReference> ReadAsync(HttpSharePoint sharePoint, int number, Func<Uri, Task<object>> keptOf)
    {
        var site = SiteNumber(number);
        await ReadAsync(sharePoint, site);
        sharePoint.Sent.Clear();
        var kept = new WeakReference(await keptOf(site));
        Assert.Empty(sharePoint.Sent);
        return kept;
    }

    /// <summary>A text that came with the Site when it was opened, which every connection to it shares.</summary>
    private static async Task<object> WhatItWasOpenedFromAsync(HttpSharePoint sharePoint, Uri site)
    {
        var factory = sharePoint.Services.GetRequiredService<IPnPContextFactory>();
        var scope = sharePoint.Services.GetRequiredService<PnPCoreMetadataScope>();
        using var context = await PnPContextTemplates.CreateAsync(factory, PnPContextTemplates.ProviderOf(factory), site, scope, CancellationToken.None);
        return context.Web.RegionalSettings.AM;
    }

    /// <summary>A text that came with a column, which the connection that read the List shares.</summary>
    private async Task<object> ColumnsOfItsListAsync(HttpSharePoint sharePoint, Uri site)
    {
        var gateway = sharePoint.CreateGateway();
        var notes = new ResolvedList(ReusedConnectionTests.NotesId, ListIdentity.Url("Lists/Notes"));
        var schema = await ListMetadataCache.For(gateway).GetSchemaAsync(
            gateway, site, notes, ListContextOptions.DefaultSchemaLifetime, _clock.GetUtcNow(), CancellationToken.None);
        return schema!.Columns[0].TypeAsString!;
    }

    private Task ReadAsync(HttpSharePoint sharePoint, int site) => ReadAsync(sharePoint, SiteNumber(site));

    private async Task ReadAsync(HttpSharePoint sharePoint, Uri site)
    {
        await using var context = CreateListContext(sharePoint, site);
        Assert.Equal("A", Assert.Single(await context.Notes.ToListAsync()).Title);
    }

    private NotesContext CreateListContext(HttpSharePoint sharePoint, Uri site) =>
        sharePoint.CreateListContext(options => options.UseClock(_clock).BindSiteRole("CustomerSite", site));

    private static Uri SiteNumber(int number) => new($"https://contoso.sharepoint.com/sites/customer-{number}");

    private static void SignInWith(HttpSharePoint sharePoint, IAuthenticationProvider user) =>
        sharePoint.Services.GetRequiredService<IOptions<PnPContextFactoryOptions>>().Value.DefaultAuthenticationProvider = user;
}
