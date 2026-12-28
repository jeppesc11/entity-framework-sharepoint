using Microsoft.Extensions.DependencyInjection;

namespace SharePoint.Lists.IntegrationTests;

/// <summary>An item of the hub's ItPeople, its Person columns mapped to user ids.</summary>
public sealed class ItPerson
{
    public int Id { get; set; }
    public string? Title { get; set; }

    /// <summary>The Person column Owner, by the user's id.</summary>
    public int? OwnerId { get; set; }

    /// <summary>The multi-person column Reviewers, by the users' ids.</summary>
    public IReadOnlyList<int>? Reviewers { get; set; }

    /// <summary>The item's Item Version, mapped with HasVersion.</summary>
    public int? Version { get; set; }
}

public sealed class ItPeopleContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<ItPerson> People { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model) =>
        model.Entity<ItPerson>()
            .ToList("Lists/ItPeople")
            .InSiteRole("Hub")
            .HasColumnName(p => p.OwnerId, "Owner")
            .HasVersion(p => p.Version);
}

/// <summary>An item of the same List, with the names of the people: what the guide to scaffolding has you add beside the ids.</summary>
public sealed class ItNamedPeople
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public LookupItemValue? Owner { get; set; }
    public IReadOnlyList<LookupItemValue>? Reviewers { get; set; }
}

public sealed class ItNamedPeopleContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<ItNamedPeople> People { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model) => model.Entity<ItNamedPeople>().ToList("Lists/ItPeople").InSiteRole("Hub");
}

/// <summary>
/// Person columns mapped to user ids, on the hub's ItPeople List, which the run provisions empty: written by id
/// as <c>&lt;Column&gt;Id</c>, read back as ids, and filtered by id.
/// </summary>
[Collection(CrossSitesCollection.Name)]
public sealed class PersonIdTests(CrossSites sites, ITestOutputHelper output) : IAsyncLifetime
{
    private readonly Tenant _tenant = new(output, services => services
        .AddListContext<ItPeopleContext>(options => options.BindSiteRole("Hub", sites.Hub))
        .AddListContext<ItNamedPeopleContext>(options => options.BindSiteRole("Hub", sites.Hub)));

    public Task InitializeAsync() => Task.CompletedTask;

    public async Task DisposeAsync() => await _tenant.DisposeAsync();

    [TenantFact]
    public async Task The_model_mapping_Person_columns_to_user_ids_matches_the_hub()
    {
        await using var context = _tenant.Context<ItPeopleContext>();

        await context.ValidateModelAsync();
    }

    [TenantFact]
    public async Task People_added_by_user_id_read_back_as_the_same_ids_and_a_filter_on_a_user_id_finds_them()
    {
        var (first, second) = (sites.People[0], sites.People[1]);
        var run = Guid.NewGuid().ToString("N")[..8];
        var added = new[]
        {
            new ItPerson { Title = $"{run} both", OwnerId = first, Reviewers = [second, first] },
            new ItPerson { Title = $"{run} nobody" },
            new ItPerson { Title = $"{run} one reviewer", OwnerId = second, Reviewers = [second] },
        };
        await using (var context = _tenant.Context<ItPeopleContext>())
        {
            foreach (var person in added)
            {
                context.People.Add(person);
            }

            Assert.Equal(3, await context.SaveChangesAsync());
        }

        await using var reader = _tenant.Context<ItPeopleContext>();
        var read = (await reader.People.Where(p => p.Title!.StartsWith(run)).ToListAsync()).OrderBy(p => p.Id).ToList();
        Assert.Equal(added.Select(p => p.Id), read.Select(p => p.Id));
        Assert.Equal([first, null, second], read.Select(p => p.OwnerId));
        Assert.Equal([[second, first], [], [second]], read.Select(p => p.Reviewers!.ToArray()));

        var owned = await reader.People.Where(p => p.Title!.StartsWith(run) && p.OwnerId == first).ToListAsync();
        Assert.Equal([added[0].Id], owned.Select(p => p.Id));
        var unowned = await reader.People.Where(p => p.Title!.StartsWith(run) && p.OwnerId == null).ToListAsync();
        Assert.Equal([added[1].Id], unowned.Select(p => p.Id));
    }

    /// <remarks>Not verified on a tenant yet. That a person is read as a lookup to the Site's users, which shows the name, is what PnP.Core makes of the answer.</remarks>
    [TenantFact]
    public async Task People_are_read_with_their_names_and_nobody_as_null_or_an_empty_list()
    {
        var (first, second) = (sites.People[0], sites.People[1]);
        var run = Guid.NewGuid().ToString("N")[..8];
        await using (var context = _tenant.Context<ItPeopleContext>())
        {
            context.People.AddRange([new ItPerson { Title = $"{run} both", OwnerId = first, Reviewers = [second, first] }, new ItPerson { Title = $"{run} nobody" }]);
            await context.SaveChangesAsync();
        }

        string firstName, secondName;
        using (var hub = await _tenant.PnPContextAsync(sites.Hub))
        {
            (firstName, secondName) = ((await hub.Web.GetUserByIdAsync(first)).Title, (await hub.Web.GetUserByIdAsync(second)).Title);
        }

        await using var reader = _tenant.Context<ItNamedPeopleContext>();
        await reader.ValidateModelAsync();
        var read = await reader.People.Where(p => p.Title!.StartsWith(run)).OrderBy(p => p.Id).ToListAsync();
        Assert.Equal([new LookupItemValue(first, firstName), null], read.Select(p => p.Owner));
        Assert.Equal([[new(second, secondName), new(first, firstName)], []], read.Select(p => p.Reviewers!.ToArray()));
    }

    [TenantFact]
    public async Task An_Update_of_people_by_id_sets_and_clears_them_and_raises_the_Item_Version_by_one()
    {
        var (first, second) = (sites.People[0], sites.People[1]);
        var run = Guid.NewGuid().ToString("N")[..8];
        var person = new ItPerson { Title = $"{run} updated", OwnerId = first, Reviewers = [first] };
        await using (var context = _tenant.Context<ItPeopleContext>())
        {
            context.People.Add(person);
            await context.SaveChangesAsync();
        }

        Assert.Equal(1, person.Version);
        await using (var context = _tenant.Context<ItPeopleContext>())
        {
            person.OwnerId = second;
            person.Reviewers = [second, first];
            context.People.Update(person, p => new { p.OwnerId, p.Reviewers });
            await context.SaveChangesAsync();
            Assert.Equal(2, person.Version);

            person.OwnerId = null;
            person.Reviewers = [];
            context.People.Update(person);
            await context.SaveChangesAsync();
            Assert.Equal(3, person.Version);
        }

        await using var reader = _tenant.Context<ItPeopleContext>();
        var read = Assert.Single(await reader.People.Where(p => p.Title!.StartsWith(run)).ToListAsync());
        Assert.Equal(3, read.Version);
        Assert.Null(read.OwnerId);
        Assert.Empty(read.Reviewers!);
    }
}
