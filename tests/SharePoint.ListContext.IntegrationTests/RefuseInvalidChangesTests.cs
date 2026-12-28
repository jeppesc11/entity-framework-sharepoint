using Microsoft.Extensions.DependencyInjection;
using PnP.Core.QueryModel;

namespace SharePoint.Lists.IntegrationTests;

/// <summary>
/// A required column left empty is refused by the library, on the hub's ItTickets, which the run
/// provisions empty: SharePoint's REST API does not enforce it.
/// </summary>
[Collection(CrossSitesCollection.Name)]
public sealed class RefuseInvalidChangesTests(CrossSites sites, ITestOutputHelper output) : IAsyncLifetime
{
    private readonly Tenant _tenant = new(output, services => services
        .AddListContext<ItAuditedNotesContext>(options => options.BindSiteRole("Hub", sites.Hub))
        .AddListContext<ItTicketsContext>(options => options.BindSiteRole("Hub", sites.Hub))
        .AddListContext<ItTicketsBeforeReferenceContext>(options => options.BindSiteRole("Hub", sites.Hub)));

    public Task InitializeAsync() => Task.CompletedTask;

    public async Task DisposeAsync() => await _tenant.DisposeAsync();

    /// <summary>
    /// Verified live: SharePoint's REST API does not enforce a required column. An Add sending it as null and an
    /// Update emptying it are both carried out; only SharePoint's own forms enforce it. So the library refuses such a
    /// change before anything is sent, from the column's Required flag read with the List's schema.
    /// </summary>
    [TenantFact]
    public async Task A_required_column_left_empty_fails_the_save_before_anything_is_sent()
    {
        using (var hub = await _tenant.PnPContextAsync(sites.Hub))
        {
            var list = await hub.Web.Lists.GetByTitleAsync("ItTickets", l => l.Fields.QueryProperties(f => f.InternalName, f => f.Required));
            Assert.True(list.Fields.AsRequested().Single(f => f.InternalName == "Reference").Required);
        }

        var run = Guid.NewGuid().ToString("N")[..8];
        ItTicket first = new() { Title = $"{run} first", Reference = "R-1" }, empty = new() { Title = $"{run} empty" };
        await using var context = _tenant.Context<ItTicketsContext>();
        context.Tickets.Add(first);
        context.Tickets.Add(empty);
        var add = await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync());
        output.WriteLine(add.Message);
        Assert.Contains("a new ItTicket", add.Message);
        Assert.Contains("'ItTicket.Reference' leaves required column 'Reference' empty", add.Message);
        Assert.Contains(sites.Hub.ToString(), add.Message);

        Assert.True(context.DiscardPendingChange(empty));
        Assert.Equal(1, await context.SaveChangesAsync());

        first.Reference = null;
        context.Tickets.Update(first);
        var update = await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync());
        Assert.Contains($"ItTicket item {first.Id}", update.Message);

        await using var reader = _tenant.Context<ItTicketsContext>();
        var tickets = await reader.Tickets.Where(t => t.Title!.StartsWith(run)).ToListAsync();
        Assert.Equal([(first.Id, "R-1")], tickets.Select(t => (t.Id, t.Reference)));
    }

    /// <summary>Not verified on a tenant yet: that no other column of a List is required, visible and without a default value, as SharePoint makes it.</summary>
    [TenantFact]
    public async Task A_required_column_that_the_class_does_not_have_is_a_deviation_that_stops_only_Adds_and_the_only_one()
    {
        await using var complete = _tenant.Context<ItTicketsContext>();
        Assert.Empty(await complete.GetModelDeviationsAsync());

        await using var context = _tenant.Context<ItTicketsBeforeReferenceContext>();
        var deviation = Assert.Single(await context.GetModelDeviationsAsync());
        output.WriteLine(deviation.ToString());
        Assert.Equal((sites.Hub, "Lists/ItTickets", "Reference", true), (deviation.Site, deviation.List, deviation.Column, deviation.StopsOnlyAdds));
        await context.ValidateModelAsync();

        context.Tickets.Add(new ItTicket { Title = "No reference" });
        Assert.Contains("required column 'Reference' is left empty", (await Assert.ThrowsAsync<InvalidOperationException>(() => context.SaveChangesAsync())).Message);
    }

    /// <summary>
    /// An Entity may map the columns SharePoint sets itself to read them: a whole Add or Update leaves them out, and
    /// so it does a column SharePoint marks read-only (_UIVersionString); naming one in an Update fails before sending.
    /// </summary>
    [TenantFact]
    public async Task An_Entity_mapping_system_and_read_only_columns_to_read_them_is_added_and_updated_whole_without_them()
    {
        var run = Guid.NewGuid().ToString("N")[..8];
        var note = new ItAuditedNote { Title = run, Code = $"{run}-a", Created = new DateTime(2001, 1, 1, 0, 0, 0, DateTimeKind.Utc), AuthorId = 987654, UiVersion = "9.0" };
        await using (var context = _tenant.Context<ItAuditedNotesContext>())
        {
            context.Notes.Add(note);
            Assert.Equal(1, await context.SaveChangesAsync());
        }

        await using (var context = _tenant.Context<ItAuditedNotesContext>())
        {
            var read = Assert.Single(await context.Notes.Where(n => n.Code == $"{run}-a").ToListAsync());
            Assert.True(read.Created > new DateTime(2020, 1, 1, 0, 0, 0, DateTimeKind.Utc));
            Assert.NotEqual(987654, read.AuthorId);
            Assert.Equal("1.0", read.UiVersion);

            read.Title = $"{run} edited";
            read.Modified = new DateTime(2001, 1, 1, 0, 0, 0, DateTimeKind.Utc);
            context.Notes.Update(read);
            Assert.Equal(1, await context.SaveChangesAsync());

            context.Notes.Update(read, n => new { n.Title, n.Modified });
            var error = await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync());
            Assert.Contains("system column 'Modified'", error.Message);
            Assert.True(context.DiscardPendingChange(read));

            context.Notes.Update(read, n => n.UiVersion);
            error = await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync());
            output.WriteLine(error.Message);
            Assert.Contains("column '_UIVersionString', which is read-only", error.Message);
        }

        await using var reader = _tenant.Context<ItAuditedNotesContext>();
        var saved = Assert.Single(await reader.Notes.Where(n => n.Code == $"{run}-a").ToListAsync());
        Assert.Equal($"{run} edited", saved.Title);
        Assert.True(saved.Modified > new DateTime(2020, 1, 1, 0, 0, 0, DateTimeKind.Utc));
    }
}

/// <summary>A note of the hub's ItNotes mapping columns SharePoint sets itself, to read them.</summary>
public sealed class ItAuditedNote
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public string? Code { get; set; }
    public DateTime? Created { get; set; }
    public DateTime? Modified { get; set; }
    public int? AuthorId { get; set; }
    public string? UiVersion { get; set; }
}

public sealed class ItAuditedNotesContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<ItAuditedNote> Notes { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model) =>
        model.Entity<ItAuditedNote>()
            .ToList("Lists/ItNotes")
            .InSiteRole("Hub")
            .HasColumnName(n => n.AuthorId, "Author")
            .HasColumnName(n => n.UiVersion, "_UIVersionString");
}
