using Microsoft.Extensions.DependencyInjection;

namespace SharePoint.Lists.IntegrationTests;

/// <summary>
/// Adding Entities, on the hub's ItNotes List, which the run provisions empty: REST requests sent through
/// PnP.Core's batch API, each change's outcome reported.
/// </summary>
[Collection(CrossSitesCollection.Name)]
public sealed class AddEntitiesTests(CrossSites sites, ITestOutputHelper output) : IAsyncLifetime
{
    private readonly Tenant _tenant = new(output, services => services.AddListContext<ItNotesContext>(options => options.BindSiteRole("Hub", sites.Hub)));

    public Task InitializeAsync() => Task.CompletedTask;

    public async Task DisposeAsync() => await _tenant.DisposeAsync();

    [TenantFact]
    public async Task Added_Entities_are_created_in_registration_order_and_get_their_new_Ids()
    {
        var run = Guid.NewGuid().ToString("N")[..8];
        var notes = new[]
        {
            new ItNote { Title = "First", Code = $"{run}-1", Amount = 1.5 },
            new ItNote { Title = "Second", Code = $"{run}-2", Amount = -20 },
            new ItNote { Title = "Third", Code = $"{run}-3" },
        };
        await using (var context = _tenant.Context<ItNotesContext>())
        {
            foreach (var note in notes)
            {
                context.Notes.Add(note);
            }

            Assert.Equal(3, await context.SaveChangesAsync());
        }

        Assert.All(notes, n => Assert.True(n.Id > 0));
        Assert.Equal(notes.Select(n => n.Id).Order(), notes.Select(n => n.Id));
        await using var reader = _tenant.Context<ItNotesContext>();
        var read = await reader.Notes.Where(n => n.Code!.StartsWith(run)).ToListAsync();
        Assert.Equal(
            notes.Select(n => (n.Id, n.Title, n.Code, n.Amount)),
            read.OrderBy(n => n.Id).Select(n => (n.Id, n.Title, n.Code, n.Amount)));
    }

    [TenantFact]
    public async Task When_SharePoint_refuses_one_Add_the_others_are_created_and_saving_again_after_fixing_it_sends_only_that_one()
    {
        var run = Guid.NewGuid().ToString("N")[..8];
        ItNote first = new() { Title = "First", Code = $"{run}-1" }, duplicate = new() { Title = "Duplicate", Code = $"{run}-1" }, third = new() { Title = "Third", Code = $"{run}-3" };
        await using var context = _tenant.Context<ItNotesContext>();
        context.Notes.Add(first);
        context.Notes.Add(duplicate);
        context.Notes.Add(third);

        var error = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        output.WriteLine(error.Message);
        Assert.Equal([ChangeOutcome.Succeeded, ChangeOutcome.Failed, ChangeOutcome.Succeeded], error.Changes.Select(c => c.Outcome));
        Assert.True(Guid.TryParse(error.Changes[1].Error?.RequestId, out _), "SharePoint gave the request no id.");
        Assert.Equal(0, duplicate.Id);
        Assert.True(first.Id > 0 && third.Id > first.Id);

        duplicate.Code = $"{run}-2";
        Assert.Equal(1, await context.SaveChangesAsync());

        await using var reader = _tenant.Context<ItNotesContext>();
        var read = await reader.Notes.Where(n => n.Code!.StartsWith(run)).ToListAsync();
        Assert.Equal(
            [(first.Id, "First"), (third.Id, "Third"), (duplicate.Id, "Duplicate")],
            read.OrderBy(n => n.Id).Select(n => (n.Id, n.Title)));
    }

    /// <summary>What the guide to saving has an application do whose first try got no answer: a column that requires unique values keeps it from adding the item twice.</summary>
    [TenantFact]
    public async Task An_item_is_found_by_its_unique_key_and_SharePoint_refuses_a_second_one_with_that_key_in_a_later_save()
    {
        var key = Guid.NewGuid().ToString();
        ItNote first = new() { Title = "First try", Code = key }, second = new() { Title = "Second try", Code = key };
        await using (var context = _tenant.Context<ItNotesContext>())
        {
            context.Notes.Add(first);
            await context.SaveChangesAsync();
        }

        await using var again = _tenant.Context<ItNotesContext>();
        again.Notes.Add(second);
        var error = await Assert.ThrowsAsync<SaveChangesException>(() => again.SaveChangesAsync());

        var refused = Assert.Single(error.Changes);
        Assert.Equal(ChangeOutcome.Failed, refused.Outcome);
        Assert.Equal("-2130575169, Microsoft.SharePoint.SPDuplicateValuesFoundException", refused.Error!.Code);
        var found = await again.Notes.SingleAsync(n => n.Code == key);
        Assert.Equal((first.Id, "First try"), (found.Id, found.Title));
    }

    [TenantFact]
    public async Task A_save_of_101_Adds_is_sent_as_two_batches_and_creates_them_in_registration_order()
    {
        var run = Guid.NewGuid().ToString("N")[..8];
        var notes = Enumerable.Range(1, 101).Select(i => new ItNote { Title = $"Note {i}", Code = $"{run}-{i:D3}", Amount = i }).ToList();
        await using var context = _tenant.Context<ItNotesContext>();
        notes.ForEach(context.Notes.Add);

        Assert.Equal(101, await context.SaveChangesAsync());

        Assert.Equal(notes.Select(n => n.Id).Order(), notes.Select(n => n.Id));
        Assert.Equal(101, notes.Select(n => n.Id).Distinct().Count());
        await using var reader = _tenant.Context<ItNotesContext>();
        var read = await reader.Notes.Where(n => n.Code!.StartsWith(run)).ToListAsync();
        Assert.Equal(
            notes.Select(n => (n.Id, n.Code, n.Amount)),
            read.OrderBy(n => n.Id).Select(n => (n.Id, n.Code, n.Amount)));
    }

    [TenantFact]
    public async Task Text_with_non_ASCII_characters_quotes_and_braces_is_written_exactly()
    {
        var run = Guid.NewGuid().ToString("N")[..8];
        var note = new ItNote { Title = "Blåbær \"quoted\" {Id} \U0001F600 <b>&", Code = $"{run}-ÆØÅ", Amount = 1234567.891 };
        await using var context = _tenant.Context<ItNotesContext>();
        context.Notes.Add(note);

        await context.SaveChangesAsync();

        await using var reader = _tenant.Context<ItNotesContext>();
        var read = Assert.Single(await reader.Notes.Where(n => n.Code!.StartsWith(run)).ToListAsync());
        Assert.Equal((note.Id, note.Title, note.Code, note.Amount), (read.Id, read.Title, read.Code, read.Amount));
    }
}
