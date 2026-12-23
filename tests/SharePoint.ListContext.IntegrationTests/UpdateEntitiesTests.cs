using Microsoft.Extensions.DependencyInjection;

namespace SharePoint.Lists.IntegrationTests;

/// <summary>
/// Updating Entities, on the hub's ItNotes List, which the run provisions: each Update a <c>PATCH</c> carrying
/// the Item Version as <c>If-Match</c>, refused by SharePoint as a Version Conflict if the item changed since it was read.
/// </summary>
[Collection(CrossSitesCollection.Name)]
public sealed class UpdateEntitiesTests(CrossSites sites, ITestOutputHelper output) : IAsyncLifetime
{
    private readonly Tenant _tenant = new(output, services =>
    {
        services.AddListContext<ItNotesContext>(options => options.BindSiteRole("Hub", sites.Hub));
        services.AddListContext<ItVersionedNotesContext>(options => options.BindSiteRole("Hub", sites.Hub));
    });

    public Task InitializeAsync() => Task.CompletedTask;

    public async Task DisposeAsync() => await _tenant.DisposeAsync();

    [TenantFact]
    public async Task An_Entity_read_through_the_List_Context_is_updated_whole_then_by_named_columns_each_with_the_Item_Version_the_last_save_left()
    {
        var run = Guid.NewGuid().ToString("N")[..8];
        await AddAsync(new ItNote { Title = "Draft", Code = $"{run}-1", Amount = 1 });
        await using var context = _tenant.Context<ItNotesContext>();
        var note = Assert.Single(await context.Notes.Where(n => n.Code == $"{run}-1").ToListAsync());

        note.Title = "Final";
        note.Amount = 2.5;
        context.Notes.Update(note);
        Assert.Equal(1, await context.SaveChangesAsync());

        // The second Update carries the Item Version the first left: SharePoint would refuse a stale one.
        note.Title = "Not sent";
        note.Amount = 3;
        context.Notes.Update(note, n => new { n.Amount });
        Assert.Equal(1, await context.SaveChangesAsync());

        await using var reader = _tenant.Context<ItNotesContext>();
        var read = Assert.Single(await reader.Notes.Where(n => n.Code == $"{run}-1").ToListAsync());
        Assert.Equal((note.Id, "Final", 3d), (read.Id, read.Title, read.Amount));
    }

    [TenantFact]
    public async Task An_Update_of_an_item_changed_since_it_was_read_is_a_Version_Conflict_that_overwrites_nothing_and_leaves_the_rest_of_the_batch_alone()
    {
        var run = Guid.NewGuid().ToString("N")[..8];
        await AddAsync(new ItNote { Title = "Shared", Code = $"{run}-1" }, new ItNote { Title = "Other", Code = $"{run}-2" });
        await using var mine = _tenant.Context<ItNotesContext>();
        await using var theirs = _tenant.Context<ItNotesContext>();
        var myNotes = await mine.Notes.Where(n => n.Code!.StartsWith(run)).OrderBy(n => n.Code).ToListAsync();
        var their = Assert.Single(await theirs.Notes.Where(n => n.Code == $"{run}-1").ToListAsync());

        their.Title = "Theirs";
        theirs.Notes.Update(their);
        await theirs.SaveChangesAsync();

        myNotes[0].Title = "Mine";
        myNotes[1].Title = "Other, edited";
        var added = new ItNote { Title = "Added", Code = $"{run}-3" };
        mine.Notes.Update(myNotes[0]);
        mine.Notes.Update(myNotes[1]);
        mine.Notes.Add(added);
        var error = await Assert.ThrowsAsync<SaveChangesException>(() => mine.SaveChangesAsync());

        output.WriteLine(error.Message);
        Assert.Equal([ChangeOutcome.Failed, ChangeOutcome.Succeeded, ChangeOutcome.Succeeded], error.Changes.Select(c => c.Outcome));
        Assert.Equal([true, false, false], error.Changes.Select(c => c.IsVersionConflict));
        Assert.Equal(412, error.Changes[0].Error!.StatusCode);
        await using var reader = _tenant.Context<ItNotesContext>();
        var read = await reader.Notes.Where(n => n.Code!.StartsWith(run)).OrderBy(n => n.Code).ToListAsync();
        Assert.Equal(["Theirs", "Other, edited", "Added"], read.Select(n => n.Title));
    }

    [TenantFact]
    public async Task An_Entity_carrying_its_Item_Version_in_a_mapped_property_is_updated_by_another_List_Context_and_a_stale_one_conflicts()
    {
        var run = Guid.NewGuid().ToString("N")[..8];
        await AddAsync(new ItNote { Title = "Read in one request", Code = $"{run}-1" });
        ItVersionedNote posted;
        await using (var reading = _tenant.Context<ItVersionedNotesContext>())
        {
            var read = Assert.Single(await reading.Notes.Where(n => n.Code == $"{run}-1").ToListAsync());
            Assert.Equal(1, read.Version);

            // As a web form would post it back: the id, the version and the edited values, on a new instance.
            posted = new ItVersionedNote { Id = read.Id, Version = read.Version, Title = "Saved in another", Code = read.Code };
        }

        var stale = new ItVersionedNote { Id = posted.Id, Version = posted.Version, Title = "Stale", Code = posted.Code };
        await using (var saving = _tenant.Context<ItVersionedNotesContext>())
        {
            saving.Notes.Update(posted);
            await saving.SaveChangesAsync();
            Assert.Equal(2, posted.Version);

            posted.Amount = 7;
            saving.Notes.Update(posted, n => n.Amount);
            await saving.SaveChangesAsync();
            Assert.Equal(3, posted.Version);
        }

        await using (var late = _tenant.Context<ItVersionedNotesContext>())
        {
            late.Notes.Update(stale);
            var error = await Assert.ThrowsAsync<SaveChangesException>(() => late.SaveChangesAsync());
            Assert.True(Assert.Single(error.Changes).IsVersionConflict);
        }

        await using var reader = _tenant.Context<ItVersionedNotesContext>();
        var final = Assert.Single(await reader.Notes.Where(n => n.Code == $"{run}-1").ToListAsync());
        Assert.Equal(("Saved in another", 7d, 3), (final.Title, final.Amount, final.Version));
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
