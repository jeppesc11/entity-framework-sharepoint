using Microsoft.Extensions.DependencyInjection;
using PnP.Core.QueryModel;

namespace SharePoint.Lists.IntegrationTests;

/// <summary>
/// Removing Entities, on the hub's ItNotes List, which the run provisions: <c>Remove</c> recycles the item to
/// the Site's recycle bin without a version check; <c>Remove(entity, permanently: true)</c> deletes it for good with its
/// Item Version as <c>If-Match</c>, refused as a Version Conflict if the item changed since it was read.
/// </summary>
[Collection(CrossSitesCollection.Name)]
public sealed class RemoveEntitiesTests(CrossSites sites, ITestOutputHelper output) : IAsyncLifetime
{
    private readonly Tenant _tenant = new(output, services =>
    {
        services.AddListContext<ItNotesContext>(options => options.BindSiteRole("Hub", sites.Hub));
        services.AddListContext<ItVersionedNotesContext>(options => options.BindSiteRole("Hub", sites.Hub));
    });

    public Task InitializeAsync() => Task.CompletedTask;

    public async Task DisposeAsync() => await _tenant.DisposeAsync();

    [TenantFact]
    public async Task Remove_moves_the_item_to_the_Sites_recycle_bin_even_when_it_changed_since_it_was_read()
    {
        var run = Guid.NewGuid().ToString("N")[..8];
        await AddAsync(new ItNote { Title = $"{run} recycled", Code = $"{run}-1" }, new ItNote { Title = $"{run} kept", Code = $"{run}-2" });
        await using var mine = _tenant.Context<ItNotesContext>();
        var note = Assert.Single(await mine.Notes.Where(n => n.Code == $"{run}-1").ToListAsync());

        // Someone else changes the item after it was read: a recycle cannot be version-checked, so it still goes through.
        await using (var theirs = _tenant.Context<ItNotesContext>())
        {
            var their = Assert.Single(await theirs.Notes.Where(n => n.Code == $"{run}-1").ToListAsync());
            their.Title = $"{run} changed by someone else";
            theirs.Notes.Update(their);
            await theirs.SaveChangesAsync();
        }

        mine.Notes.Remove(note);
        Assert.Equal(1, await mine.SaveChangesAsync());

        await using var reader = _tenant.Context<ItNotesContext>();
        Assert.Equal([$"{run}-2"], (await reader.Notes.Where(n => n.Code!.StartsWith(run)).ToListAsync()).Select(n => n.Code));
        var recycled = Assert.Single(await RecycleBinAsync(run));
        Assert.Equal(($"{run} changed by someone else", $"{note.Id}_.000"), (recycled.Title, recycled.LeafName));
        Assert.EndsWith("/Lists/ItNotes", recycled.DirName);
    }

    [TenantFact]
    public async Task Remove_permanently_deletes_the_item_not_to_the_recycle_bin_and_a_stale_Item_Version_is_a_Version_Conflict_that_deletes_nothing()
    {
        var run = Guid.NewGuid().ToString("N")[..8];
        await AddAsync(
            new ItNote { Title = $"{run} deleted", Code = $"{run}-1" },
            new ItNote { Title = $"{run} conflicting", Code = $"{run}-2" },
            new ItNote { Title = $"{run} recycled", Code = $"{run}-3" },
            new ItNote { Title = $"{run} updated", Code = $"{run}-4" });
        await using var mine = _tenant.Context<ItNotesContext>();
        var notes = await mine.Notes.Where(n => n.Code!.StartsWith(run)).OrderBy(n => n.Code).ToListAsync();
        await using (var theirs = _tenant.Context<ItNotesContext>())
        {
            var their = Assert.Single(await theirs.Notes.Where(n => n.Code == $"{run}-2").ToListAsync());
            their.Amount = 42;
            theirs.Notes.Update(their);
            await theirs.SaveChangesAsync();
        }

        // One batch: an Add, a permanent delete, a stale permanent delete, a recycle and an Update.
        mine.Notes.Add(new ItNote { Title = $"{run} added", Code = $"{run}-5" });
        mine.Notes.Remove(notes[0], permanently: true);
        mine.Notes.Remove(notes[1], permanently: true);
        mine.Notes.Remove(notes[2]);
        notes[3].Title = $"{run} updated, edited";
        mine.Notes.Update(notes[3]);
        var error = await Assert.ThrowsAsync<SaveChangesException>(() => mine.SaveChangesAsync());

        output.WriteLine(error.Message);
        Assert.Equal([ChangeKind.Add, ChangeKind.Delete, ChangeKind.Delete, ChangeKind.Recycle, ChangeKind.Update], error.Changes.Select(c => c.Kind));
        Assert.Equal(
            [ChangeOutcome.Succeeded, ChangeOutcome.Succeeded, ChangeOutcome.Failed, ChangeOutcome.Succeeded, ChangeOutcome.Succeeded],
            error.Changes.Select(c => c.Outcome));
        Assert.True(error.Changes[2].IsVersionConflict);
        await using var reader = _tenant.Context<ItNotesContext>();
        var left = await reader.Notes.Where(n => n.Code!.StartsWith(run)).OrderBy(n => n.Code).ToListAsync();
        Assert.Equal([($"{run}-2", (double?)42), ($"{run}-4", null), ($"{run}-5", null)], left.Select(n => (n.Code!, n.Amount)));
        Assert.Equal($"{run} updated, edited", left[1].Title);

        // The recycled item is in the recycle bin; the deleted one is not, nor the one whose delete conflicted.
        Assert.Equal([$"{notes[2].Id}_.000"], (await RecycleBinAsync(run)).Select(i => i.LeafName));
    }

    [TenantFact]
    public async Task An_Entity_carrying_its_Item_Version_in_a_mapped_property_is_deleted_permanently_by_another_List_Context()
    {
        var run = Guid.NewGuid().ToString("N")[..8];
        await AddAsync(new ItNote { Title = $"{run} posted back", Code = $"{run}-1" });
        int id, version;
        await using (var reading = _tenant.Context<ItVersionedNotesContext>())
        {
            var read = Assert.Single(await reading.Notes.Where(n => n.Code == $"{run}-1").ToListAsync());
            (id, version) = (read.Id, read.Version!.Value);
        }

        var again = new ItVersionedNote { Id = id, Version = version };
        await using (var saving = _tenant.Context<ItVersionedNotesContext>())
        {
            var posted = new ItVersionedNote { Id = id, Version = version };
            saving.Notes.Remove(posted, permanently: true);
            Assert.Equal(1, await saving.SaveChangesAsync());
            Assert.Equal((id, (int?)null), (posted.Id, posted.Version));
        }

        // Deleting it again, from a copy still carrying its version: the item is gone.
        await using (var late = _tenant.Context<ItVersionedNotesContext>())
        {
            late.Notes.Remove(again, permanently: true);
            var error = await Assert.ThrowsAsync<SaveChangesException>(() => late.SaveChangesAsync());
            Assert.Equal(404, Assert.Single(error.Changes).Error!.StatusCode);
        }

        await using var reader = _tenant.Context<ItNotesContext>();
        Assert.Empty(await reader.Notes.Where(n => n.Code == $"{run}-1").ToListAsync());
        Assert.Empty(await RecycleBinAsync(run));
    }

    /// <summary>The hub's recycle bin items whose title holds <paramref name="run"/>.</summary>
    private async Task<List<(string Title, string LeafName, string DirName)>> RecycleBinAsync(string run)
    {
        using var hub = await _tenant.PnPContextAsync(sites.Hub);
        var web = await hub.Web.GetAsync(w => w.RecycleBin);
        return web.RecycleBin.AsRequested()
            .Where(i => i.Title?.Contains(run, StringComparison.Ordinal) == true)
            .Select(i => (i.Title, i.LeafName, i.DirName))
            .ToList();
    }

    private async Task AddAsync(params ItNote[] notes)
    {
        await using var context = _tenant.Context<ItNotesContext>();
        foreach (var note in notes)
        {
            context.Notes.Add(note);
        }

        await context.SaveChangesAsync();
    }
}
