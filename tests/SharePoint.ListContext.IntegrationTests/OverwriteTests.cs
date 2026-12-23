using Microsoft.Extensions.DependencyInjection;

namespace SharePoint.Lists.IntegrationTests;

/// <summary>Updates told to overwrite, on the hub's ItNotes.</summary>
[Collection(CrossSitesCollection.Name)]
public sealed class OverwriteTests(CrossSites sites, ITestOutputHelper output) : IAsyncLifetime
{
    private readonly Tenant _tenant = new(output, services => services
        .AddListContext<ItVersionedNotesContext>(options => options.BindSiteRole("Hub", sites.Hub)));

    public Task InitializeAsync() => Task.CompletedTask;

    public async Task DisposeAsync() => await _tenant.DisposeAsync();

    [TenantFact]
    public async Task Named_columns_are_written_by_id_whatever_others_changed_and_a_checked_Update_is_still_refused()
    {
        var run = Guid.NewGuid().ToString("N")[..8];
        var note = new ItVersionedNote { Title = run, Code = $"{run}-1", Amount = 1 };
        await using var mine = _tenant.Context<ItVersionedNotesContext>();
        mine.Notes.Add(note);
        await mine.SaveChangesAsync();

        // Somebody else changes the item, twice.
        await using (var theirs = _tenant.Context<ItVersionedNotesContext>())
        {
            var same = await theirs.Notes.SingleAsync(n => n.Id == note.Id);
            foreach (var amount in new[] { 2, 3 })
            {
                same.Amount = amount;
                theirs.Notes.Update(same, n => n.Amount);
                await theirs.SaveChangesAsync();
            }
        }

        // Checked, the Update is refused; told to overwrite, by the id alone, it is not, and leaves the other columns.
        note.Title = $"{run} checked";
        mine.Notes.Update(note, n => n.Title);
        Assert.True(Assert.Single((await Assert.ThrowsAsync<SaveChangesException>(() => mine.SaveChangesAsync())).Changes).IsVersionConflict);
        mine.DiscardPendingChange(note);
        var byId = new ItVersionedNote { Id = note.Id, Title = $"{run} overwritten" };
        mine.Notes.Update(byId, n => n.Title, overwrite: true);
        Assert.Equal(1, await mine.SaveChangesAsync());
        Assert.Null(byId.Version);

        var read = await mine.Notes.SingleAsync(n => n.Id == note.Id);
        Assert.Equal(($"{run} overwritten", $"{run}-1", 3d, 4), (read.Title, read.Code, read.Amount, read.Version));

        mine.Notes.Update(new ItVersionedNote { Id = 999_999, Title = "gone" }, n => n.Title, overwrite: true);
        Assert.Equal(404, Assert.Single((await Assert.ThrowsAsync<SaveChangesException>(() => mine.SaveChangesAsync())).Changes).Error!.StatusCode);
    }
}
