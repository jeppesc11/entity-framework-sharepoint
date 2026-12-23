using Microsoft.Extensions.DependencyInjection;
using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.IntegrationTests;

/// <summary>An item of ItRooms, a List of both customer Sites; only customer Site 1 has the columns Color and Contact.</summary>
public sealed class ItRoom
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public string? Color { get; set; }
    public int? ContactId { get; set; }
    public ItTypedEngagement? Contact { get; set; }
}

public sealed class ItRoomsContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<ItRoom> Rooms { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model)
    {
        model.Entity<ItTypedEngagement>().ToList("Lists/ItEngagements").InSiteRole("CustomerSite");
        model.Entity<ItRoom>()
            .ToList("Lists/ItRooms")
            .InSiteRole("CustomerSite")
            .HasOptionalColumn(r => r.Color)
            .HasOne(r => r.Contact).ViaLookup("Contact")
            .HasOptionalColumn(r => r.Contact);
    }
}

/// <summary>A List whose columns differ between two Sites of one Site Role.</summary>
[Collection(CrossSitesCollection.Name)]
public sealed class OptionalColumnTests(CrossSites sites, ITestOutputHelper output) : IAsyncLifetime
{
    private readonly Tenant _tenant = new(output, services => services.AddListContext<ItRoomsContext>());

    public Task InitializeAsync() => Task.CompletedTask;

    public async Task DisposeAsync() => await _tenant.DisposeAsync();

    [TenantFact]
    public async Task Each_Site_is_read_and_written_as_it_is_and_a_column_added_later_is_used_at_once()
    {
        foreach (var site in new[] { sites.Customer1, sites.Customer2 })
        {
            using var context = await _tenant.PnPContextAsync(site);
            var list = await context.Web.Lists.AddAsync("ItRooms", ListTemplateType.GenericList);
            if (site == sites.Customer1)
            {
                await list.Fields.AddTextAsync("Color", new FieldTextOptions());
                await list.Fields.AddLookupAsync("Contact", new FieldLookupOptions
                {
                    LookupListId = (await context.Web.Lists.GetByTitleAsync("ItEngagements", l => l.Id)).Id,
                    LookupFieldName = "Title",
                });
            }
        }

        // The Site without the columns is read first.
        await using var old = _tenant.Context<ItRoomsContext>(s => s.BindSiteRole("CustomerSite", sites.Customer2));
        await using var @new = _tenant.Context<ItRoomsContext>(s => s.BindSiteRole("CustomerSite", sites.Customer1));
        await old.ValidateModelAsync();
        await @new.ValidateModelAsync();
        Assert.False(await old.Rooms.HasColumnAsync(r => r.Color));
        Assert.False(await old.Rooms.HasColumnAsync(r => r.Contact));
        Assert.True(await @new.Rooms.HasColumnAsync(r => r.Contact));

        old.Rooms.Add(new ItRoom { Title = "old" });
        @new.Rooms.Add(new ItRoom { Title = "new", Color = "red", ContactId = 1 });
        await old.SaveChangesAsync();
        await @new.SaveChangesAsync();

        var oldRoom = await old.Rooms.Include(r => r.Contact).SingleAsync();
        Assert.Equal(("old", null, null, null), (oldRoom.Title, oldRoom.Color, oldRoom.ContactId, oldRoom.Contact));
        var newRoom = await @new.Rooms.Include(r => r.Contact).Where(r => r.Color == "red" && r.Contact!.Title == "Contoso audit").SingleAsync();
        Assert.Equal((1, "Contoso audit"), (newRoom.ContactId, newRoom.Contact!.Title));

        oldRoom.Title = "old, changed";
        old.Rooms.Update(oldRoom);
        await old.SaveChangesAsync();
        Assert.Contains("HasColumnAsync", (await Assert.ThrowsAsync<InvalidOperationException>(() => old.Rooms.Where(r => r.Color == null).ToListAsync())).Message);

        // The same List Context, whose kept schema has no Color, once the column is added.
        using (var context = await _tenant.PnPContextAsync(sites.Customer2))
        {
            await (await context.Web.Lists.GetByTitleAsync("ItRooms", l => l.Fields)).Fields.AddTextAsync("Color", new FieldTextOptions());
        }

        oldRoom.Color = "blue";
        old.Rooms.Update(oldRoom, r => r.Color!);
        await old.SaveChangesAsync();
        Assert.True(await old.Rooms.HasColumnAsync(r => r.Color));
        Assert.Equal("old, changed", (await old.Rooms.SingleAsync(r => r.Color == "blue")).Title);
    }
}
