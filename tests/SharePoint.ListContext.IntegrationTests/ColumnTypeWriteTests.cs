using Microsoft.Extensions.DependencyInjection;

namespace SharePoint.Lists.IntegrationTests;

/// <summary>
/// Writing every verified column type to the ItTyped List of each customer Site, which the run provisions
/// empty, which look up the Site's engagements (ids 1 to 4 on customer Site 1, 1 and 2 on customer Site 2): customer
/// Site 1 in English (United States) and Pacific time, customer Site 2 in Danish (a decimal comma) and
/// Auckland time (UTC+13 in December).
/// </summary>
[Collection(CrossSitesCollection.Name)]
public sealed class ColumnTypeWriteTests(CrossSites sites, ITestOutputHelper output) : IAsyncLifetime
{
    private readonly Tenant _tenant = new(output, services => services.AddListContext<ItTypedContext>());

    public Task InitializeAsync() => Task.CompletedTask;

    public async Task DisposeAsync() => await _tenant.DisposeAsync();

    [TenantFact]
    public async Task The_Danish_customer_Site_has_a_decimal_comma_and_a_time_zone_where_midnight_UTC_is_another_day()
    {
        using var context = await _tenant.PnPContextAsync(sites.Customer2);
        await context.Web.LoadAsync(w => w.RegionalSettings);
        var settings = context.Web.RegionalSettings;
        await settings.LoadAsync(r => r.LocaleId, r => r.DecimalSeparator, r => r.TimeZone);

        Assert.Equal((1030, ","), (settings.LocaleId, settings.DecimalSeparator));
        Assert.Contains("Auckland", settings.TimeZone.Description);
    }

    [TenantTheory]
    [InlineData(1)]
    [InlineData(2)]
    public async Task Every_column_type_added_then_updated_reads_back_as_written_and_each_Update_raises_the_Item_Version_by_exactly_one(int customer)
    {
        var site = Customer(customer);
        var run = Guid.NewGuid().ToString("N")[..8];
        var item = new ItTypedItem
        {
            Title = run,
            Body = "line one\nline two, æøå",
            Amount = 1234567.25,
            Price = 1234.56m,
            Quantity = 42,
            Done = true,
            Due = new DateTime(2026, 12, 21, 23, 59, 59, DateTimeKind.Utc),
            Stage = ItStage.Active,
            Tags = ["Red", "Blue"],
            EngagementId = 2,
            EngagementIds = [1, 2],
        };
        await using (var adding = Context(site))
        {
            adding.Items.Add(item);
            Assert.Equal(1, await adding.SaveChangesAsync());
        }

        Assert.Equal(1, item.Version);
        await using var context = Context(site);
        var read = await ReadAsync(context, run);
        Assert.Equivalent(item, read, strict: true);

        read.Body = null;
        read.Amount = -0.1;
        read.Price = 0.01m;
        read.Quantity = -3;
        read.Done = false;
        read.Due = new DateTime(2026, 12, 22, 0, 0, 0, DateTimeKind.Utc);
        read.Stage = ItStage.Closed;
        read.Tags = ["Green"];
        read.EngagementId = 1;
        read.EngagementIds = [2];
        context.Items.Update(read);
        await context.SaveChangesAsync();
        Assert.Equal(2, read.Version);
        Assert.Equivalent(read, await ReadFreshAsync(site, run), strict: true);

        // Emptied: a MultiChoice and a multi-value lookup are emptied with [], which SharePoint takes where it refuses null.
        read.Tags = null;
        read.EngagementId = null;
        read.EngagementIds = [];
        read.Stage = null;
        read.Due = null;
        context.Items.Update(read, t => new { t.Tags, t.EngagementId, t.EngagementIds, t.Stage, t.Due });
        await context.SaveChangesAsync();
        Assert.Equal(3, read.Version);
        var emptied = await ReadFreshAsync(site, run);
        Assert.Equivalent(read, emptied, strict: true);
    }

    [TenantTheory]
    [InlineData(1)]
    [InlineData(2)]
    public async Task DateTimes_near_midnight_UTC_read_back_as_the_same_instants_a_local_one_converted_and_one_of_unspecified_kind_refused_before_sending(int customer)
    {
        var site = Customer(customer);
        var run = Guid.NewGuid().ToString("N")[..8];
        DateTime[] instants =
        [
            new(2026, 12, 21, 23, 59, 59, DateTimeKind.Utc),
            new(2026, 12, 22, 0, 0, 0, DateTimeKind.Utc),
            new(2026, 12, 22, 0, 0, 1, DateTimeKind.Utc),
            new(2026, 6, 30, 23, 30, 0, DateTimeKind.Utc),
        ];
        await using (var context = Context(site))
        {
            context.Items.Add(new ItTypedItem { Title = run, Due = new DateTime(2026, 12, 22, 0, 0, 0) });
            var refused = await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync());
            output.WriteLine(refused.Message);
            Assert.Contains("Unspecified", refused.Message);
        }

        await using (var context = Context(site))
        {
            for (var i = 0; i < instants.Length; i++)
            {
                // Every other one as the machine's local time of the same instant.
                context.Items.Add(new ItTypedItem { Title = run, Quantity = i, Due = i % 2 == 0 ? instants[i] : instants[i].ToLocalTime() });
            }

            await context.SaveChangesAsync();
        }

        await using var reader = Context(site);
        var read = (await reader.Items.Where(t => t.Title == run).ToListAsync()).OrderBy(t => t.Quantity).ToList();
        Assert.Equal(instants, read.Select(t => t.Due!.Value));
        Assert.All(read, t => Assert.Equal(DateTimeKind.Utc, t.Due!.Value.Kind));
    }

    [TenantTheory]
    [InlineData(1)]
    [InlineData(2)]
    public async Task A_value_SharePoint_refuses_for_its_column_is_reported_for_that_change_and_the_others_are_saved(int customer)
    {
        var site = Customer(customer);
        var run = Guid.NewGuid().ToString("N")[..8];
        await using var context = Context(site);
        var whole = new ItLooseTypedItem { Title = run, Quantity = 3 };
        var fraction = new ItLooseTypedItem { Title = run, Quantity = 2.5 };
        context.LooseItems.Add(whole);
        context.LooseItems.Add(fraction);

        var error = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        output.WriteLine(error.Message);
        Assert.Equal([ChangeOutcome.Succeeded, ChangeOutcome.Failed], error.Changes.Select(c => c.Outcome));
        Assert.Equal(400, error.Changes[1].Error!.StatusCode);
        await using var reader = Context(site);
        Assert.Equal([3d], (await reader.LooseItems.Where(t => t.Title == run).ToListAsync()).Select(t => t.Quantity));
    }

    [TenantFact]
    public async Task A_Choice_value_not_among_the_columns_choices_fails_the_save_before_anything_is_sent()
    {
        // SharePoint's REST API stores a value not among the choices as it is (verified on a tenant), so the library
        // checks the column's choices, read with its schema, itself.
        var run = Guid.NewGuid().ToString("N")[..8];
        await using (var context = Context(sites.Customer1))
        {
            context.LooseItems.Add(new ItLooseTypedItem { Title = run, Stage = "Active" });
            context.LooseItems.Add(new ItLooseTypedItem { Title = run, Stage = "Not a choice" });
            var error = await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync());

            output.WriteLine(error.Message);
            Assert.Contains("'ItLooseTypedItem.Stage'", error.Message);
            Assert.DoesNotContain("Not a choice", error.Message);
            Assert.Contains("Choice column 'Stage': Planned, Active, Closed", error.Message);
            Assert.Contains(sites.Customer1.ToString(), error.Message);
        }

        await using var reader = Context(sites.Customer1);
        Assert.Empty(await reader.LooseItems.Where(t => t.Title == run).ToListAsync());
    }

    private Uri Customer(int customer) => customer == 1 ? sites.Customer1 : sites.Customer2;

    [TenantFact]
    public async Task A_save_over_the_2_MB_SharePoint_takes_in_one_request_creates_every_item_and_says_so()
    {
        // It once was sent as one batch: SharePoint created the first third, and the save said none was.
        var run = Guid.NewGuid().ToString("N")[..8];
        var items = Enumerable.Range(0, 60).Select(i => new ItTypedItem { Title = run, Body = new string('a', 60 * 1024), Quantity = i }).ToList();
        await using var context = Context(sites.Customer1);
        context.Items.AddRange(items);

        Assert.Equal(60, await context.SaveChangesAsync());

        var stored = await context.Items.Where(i => i.Title == run).Select(i => new { i.Id, i.Quantity }).ToListAsync();
        Assert.Equal(items.Select(i => (i.Id, i.Quantity)), stored.OrderBy(i => i.Quantity).Select(i => (i.Id, i.Quantity)));

        items.ForEach(i => i.Quantity += 1000);
        context.Items.UpdateRange(items, i => i.Quantity);
        Assert.Equal(60, await context.SaveChangesAsync());
        Assert.Equal(items.Select(i => i.Quantity), (await context.Items.Where(i => i.Title == run).ToListAsync()).Select(i => i.Quantity).Order());

        context.Items.RemoveRange(items, permanently: true);
        Assert.Equal(60, await context.SaveChangesAsync());
        Assert.False(await context.Items.AnyAsync(i => i.Title == run));
    }

    [TenantFact]
    public async Task An_item_too_big_for_any_request_fails_alone()
    {
        var run = Guid.NewGuid().ToString("N")[..8];
        await using var context = Context(sites.Customer1);
        string[] bodies = ["before", new('a', 2_200_000), "after"];
        foreach (var body in bodies)
        {
            context.Items.Add(new ItTypedItem { Title = run, Body = body });
        }

        var error = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        output.WriteLine($"{error.Changes[1].Error}: {error.Changes[1].Error!.Message}");
        Assert.Equal([ChangeOutcome.Succeeded, ChangeOutcome.Failed, ChangeOutcome.Succeeded], error.Changes.Select(c => c.Outcome));
        Assert.Equal(["after", "before"], (await context.Items.Where(i => i.Title == run).ToListAsync()).Select(i => i.Body).Order());
    }

    private ItTypedContext Context(Uri site) => _tenant.Context<ItTypedContext>(options => options.BindSiteRole("CustomerSite", site));

    private async Task<ItTypedItem> ReadFreshAsync(Uri site, string run)
    {
        await using var context = Context(site);
        return await ReadAsync(context, run);
    }

    private static async Task<ItTypedItem> ReadAsync(ItTypedContext context, string run) =>
        Assert.Single(await context.Items.Where(t => t.Title == run).ToListAsync());
}
