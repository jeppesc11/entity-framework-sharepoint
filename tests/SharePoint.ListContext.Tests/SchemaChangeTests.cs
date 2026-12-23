using Microsoft.Extensions.Time.Testing;
using PnP.Core.Model.SharePoint;
using SharePoint.Lists.Gateway;

namespace SharePoint.Lists.Tests;

/// <summary>
/// A List's owner changes its columns while the application runs: the schema kept for the process is read again before a
/// change is refused because of it, and once it is older than <see cref="ListContextOptions.KeepListSchemasFor"/>.
/// </summary>
public sealed class SchemaChangeTests
{
    private const string FirstSite = "https://contoso.sharepoint.com/sites/customer-1";
    private const string OtherSite = "https://contoso.sharepoint.com/sites/customer-2";

    private readonly FakeSharePointGateway _gateway = new();
    private readonly FakeTimeProvider _clock = new(new DateTimeOffset(2026, 12, 22, 8, 0, 0, TimeSpan.Zero));

    [Fact]
    public async Task A_column_made_optional_is_not_refused_even_by_a_List_Context_that_read_the_List_before()
    {
        var list = AddList(FirstSite);
        await using var context = Context(FirstSite);
        await context.Items.ToListAsync();

        Change(list, Title(required: false));
        context.Items.Add(new Item { Stage = "Active" });

        Assert.Equal(1, await context.SaveChangesAsync());
        Assert.Equal([false, true], _gateway.SchemaRequests.Select(r => r.Again));

        // The schema read again is the one kept: the next save, of any List Context, reads none.
        await using var next = Context(FirstSite);
        next.Items.Add(new Item { Stage = "Active" });
        Assert.Equal(1, await next.SaveChangesAsync());
        Assert.Equal(2, _gateway.SchemaRequests.Count());
    }

    [Fact]
    public async Task A_choice_added_to_a_column_is_not_refused()
    {
        var list = AddList(FirstSite);
        await using var context = Context(FirstSite);
        await context.Items.ToListAsync();

        Change(list, StageOf("Planned", "Active", "Closed"));
        context.Items.Add(new Item { Title = "New choice", Stage = "Closed" });

        Assert.Equal(1, await context.SaveChangesAsync());
    }

    [Fact]
    public async Task A_change_the_List_still_refuses_is_refused_after_reading_its_schema_again_once_per_save()
    {
        AddList(FirstSite);
        await using var context = Context(FirstSite);
        await context.Items.ToListAsync();
        var bad = new Item { Title = "Bad", Stage = "Bogus" };
        context.Items.Add(bad);

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.SaveChangesAsync());

        Assert.Contains("'Bogus'", error.Message);
        Assert.Empty(_gateway.WriteBatches);
        Assert.Equal(2, _gateway.SchemaRequests.Count());
    }

    [Fact]
    public async Task Many_changes_the_kept_schema_refuses_read_it_again_once()
    {
        var list = AddList(FirstSite);
        await using var context = Context(FirstSite);
        await context.Items.ToListAsync();
        Change(list, Title(required: false));
        for (var i = 0; i < 5; i++)
        {
            context.Items.Add(new Item { Stage = "Active" });
        }

        Assert.Equal(5, await context.SaveChangesAsync());
        Assert.Equal(2, _gateway.SchemaRequests.Count());
    }

    [Fact]
    public async Task Changes_the_kept_schema_accepts_read_no_schema_again()
    {
        AddList(FirstSite);
        await using var context = Context(FirstSite);
        await context.Items.ToListAsync();
        context.Items.Add(new Item { Title = "Fine", Stage = "Active" });

        Assert.Equal(1, await context.SaveChangesAsync());
        Assert.Single(_gateway.SchemaRequests);
    }

    [Fact]
    public async Task A_change_is_refused_by_its_own_Sites_schema_which_does_not_become_the_other_Sites()
    {
        AddList(FirstSite);
        Change(AddList(OtherSite), Title(required: false));
        await using var first = Context(FirstSite);
        await first.Items.ToListAsync();

        await using var other = Context(OtherSite);
        other.Items.Add(new Item { Stage = "Active" });
        Assert.Equal(1, await other.SaveChangesAsync());
        Assert.Equal(new Uri(OtherSite), _gateway.SchemaRequests.Last().Site);

        first.Items.Add(new Item { Stage = "Active" });
        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => first.SaveChangesAsync());
        Assert.Contains("required column 'Title'", error.Message);
        Assert.Contains(FirstSite, error.Message);
    }

    [Fact]
    public async Task A_failure_to_read_the_schema_again_fails_the_save_with_nothing_sent_and_the_change_still_queued()
    {
        var list = AddList(FirstSite);
        await using var context = Context(FirstSite, gateway: _gateway);
        await context.Items.ToListAsync();
        Change(list, Title(required: false));
        context.Items.Add(new Item { Stage = "Active" });
        _gateway.FailNextSchema = true;

        await Assert.ThrowsAsync<HttpRequestException>(() => context.SaveChangesAsync());
        Assert.Empty(_gateway.WriteBatches);

        Assert.Equal(1, await context.SaveChangesAsync());
    }

    [Theory]
    [InlineData(null, 10)]
    [InlineData(3, 3)]
    public async Task A_column_made_required_is_enforced_once_the_kept_schema_is_too_old(int? configuredMinutes, int minutes)
    {
        var list = AddList(FirstSite);
        Change(list, Title(required: false));
        await using var context = Context(FirstSite, configuredMinutes is { } m ? TimeSpan.FromMinutes(m) : null);
        await context.Items.ToListAsync();
        Change(list, Title(required: true));

        _clock.Advance(TimeSpan.FromMinutes(minutes) - TimeSpan.FromSeconds(1));
        context.Items.Add(new Item { Stage = "Active" });
        Assert.Equal(1, await context.SaveChangesAsync());
        Assert.Single(_gateway.SchemaRequests);

        _clock.Advance(TimeSpan.FromSeconds(1));
        context.Items.Add(new Item { Stage = "Active" });
        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.SaveChangesAsync());
        Assert.Contains("required column 'Title'", error.Message);
        Assert.Single(_gateway.WriteBatches);
    }

    [Fact]
    public async Task Queries_read_a_schema_that_is_too_old_again_once_for_every_List_Context()
    {
        AddList(FirstSite);
        await using var context = Context(FirstSite, gateway: _gateway);
        await context.Items.ToListAsync();
        _clock.Advance(TimeSpan.FromMinutes(10));
        _gateway.FailNextSchema = true;
        await Assert.ThrowsAsync<HttpRequestException>(() => context.Items.ToListAsync());

        await context.Items.ToListAsync();
        await using var other = Context(FirstSite);
        await other.Items.ToListAsync();

        // The first load, the failed one, and the one that replaced it: never one the List Context had kept.
        Assert.Equal([false, true, true], _gateway.SchemaRequests.Select(r => r.Again));
        Assert.Single(_gateway.ResolveRequests);
    }

    [Fact]
    public async Task Schemas_can_be_kept_for_the_life_of_the_process()
    {
        AddList(FirstSite);
        await using var context = Context(FirstSite, TimeSpan.MaxValue);
        await context.Items.ToListAsync();
        _clock.Advance(TimeSpan.FromDays(400));
        await context.Items.ToListAsync();

        Assert.Single(_gateway.SchemaRequests);
    }

    [Theory]
    [InlineData(0)]
    [InlineData(-1)]
    public void Keeping_schemas_for_no_time_is_refused(int minutes) =>
        Assert.Throws<ArgumentOutOfRangeException>(() => new ListContextOptions().KeepListSchemasFor(TimeSpan.FromMinutes(minutes)));

    private FakeSharePointGateway.FakeList AddList(string site)
    {
        var list = _gateway.AddList(site, "Lists/Items");
        list.Columns.AddRange([Title(required: true), StageOf("Planned", "Active")]);
        return list;
    }

    private static ColumnSchema Title(bool required) => new("Title", FieldType.Text) { Required = required };

    private static ColumnSchema StageOf(params string[] choices) => new("Stage", FieldType.Choice) { Choices = choices };

    /// <summary>The List's owner changes a column in SharePoint.</summary>
    private static void Change(FakeSharePointGateway.FakeList list, ColumnSchema column) =>
        list.Columns[list.Columns.FindIndex(c => c.InternalName == column.InternalName)] = column;

    private ItemsContext Context(string site, TimeSpan? keepSchemasFor = null, FakeSharePointGateway? gateway = null)
    {
        var options = new ListContextOptions().BindSiteRole("CustomerSite", new Uri(site)).UseGateway(gateway ?? _gateway.ForAnotherListContext()).UseClock(_clock);
        return new ItemsContext(keepSchemasFor is { } lifetime ? options.KeepListSchemasFor(lifetime) : options);
    }

    public sealed class Item
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public string? Stage { get; set; }
    }

    private sealed class ItemsContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Item> Items { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model) =>
            model.Entity<Item>().ToList("Lists/Items").InSiteRole("CustomerSite");
    }
}
