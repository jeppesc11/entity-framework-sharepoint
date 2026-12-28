using System.Linq.Expressions;
using PnP.Core.Model.SharePoint;
using SharePoint.Lists.Tests.RandomQueries;

namespace SharePoint.Lists.Tests;

/// <summary>
/// Selects that take items from more than one source, such as jobs and the jobs that they need. The classes lead back to themselves, so a type does not tell where an item came from.
/// </summary>
public sealed class SelectThroughSeveralTests
{
    private static readonly Uri Site = new("https://contoso.sharepoint.com/sites/plans");

    [Fact]
    public async Task What_the_second_of_two_froms_gives_is_followed_by_its_own_navigation()
    {
        await AssertGivesAsync(["Paint, Clean, Bo"], p => (from j in p.Jobs! from n in j.Needs! select j.Title + ", " + n.Title + ", " + n.Owner!.Title).ToList());
        await AssertGivesAsync(["Ann, Clean"], p => (from j in p.Jobs! from n in j.Needs! select j.Owner!.Title + ", " + n.Title).ToList());
        await AssertGivesAsync(["Bo"], p => p.Jobs!.AsQueryable().SelectMany(j => j.Needs!, (j, n) => n.Owner!.Title).ToList());
    }

    [Fact]
    public async Task What_items_are_grouped_by_is_followed_by_its_own_navigation()
    {
        await AssertGivesAsync(["Bo"], p => p.Jobs!.GroupBy(j => j.Parent, (parent, jobs) => parent!.Owner!.Title).ToList());
        await AssertGivesAsync(["Ann"], p => p.Jobs!.GroupBy(j => j.Parent, (parent, jobs) => jobs.First().Owner!.Title).ToList());
        await AssertGivesAsync(["Clean, Ann"], p => p.Jobs!.GroupBy(j => j.Parent, j => j.Owner, (parent, owners) => parent!.Title + ", " + owners.First()!.Title).ToList());
    }

    [Fact]
    public async Task Each_of_two_sources_that_are_put_together_is_followed_by_its_own_navigation()
    {
        await AssertGivesAsync(["Ann, Bo"], p => p.Jobs!.Zip(p.Jobs!.Select(j => j.Parent), (job, parent) => job.Owner!.Title + ", " + parent!.Owner!.Title).ToList());
        await AssertGivesAsync(
            ["Ann, Bo"],
            p => p.Jobs!.Join(p.Jobs!.SelectMany(j => j.Needs!), j => j.Parent!.Id, n => n.Id, (j, n) => j.Owner!.Title + ", " + n.Owner!.Title).ToList());
        await AssertGivesAsync(
            ["Paint, Bo"],
            p => p.Jobs!.GroupJoin(p.Jobs!.SelectMany(j => j.Needs!), j => j.Parent!.Id, n => n.Id, (j, needs) => j.Title + ", " + needs.First().Owner!.Title).ToList());
        await AssertGivesAsync(["Ann"], p => new List<string?> { p.Jobs!.Aggregate("", (titles, j) => titles + j.Owner!.Title) });
    }

    /// <summary>C# has an object of its own take the variables on after a let, and after a second from.</summary>
    [Fact]
    public async Task What_a_let_and_a_from_take_on_is_followed_by_its_own_navigation()
    {
        await AssertGivesAsync(["Paint, Ann"], p => (from j in p.Jobs! let title = j.Title select title + ", " + j.Owner!.Title).ToList());
        await AssertGivesAsync(["Bo"], p => (from j in p.Jobs! let parent = j.Parent where parent!.Owner!.Title == "Bo" orderby j.Title select parent!.Owner!.Title).ToList());
        await AssertGivesAsync(
            ["Paint, Ann, Clean, Bo"],
            p => (from j in p.Jobs! from n in j.Needs! let title = n.Title let both = j.Title + ", " + j.Owner!.Title select both + ", " + title + ", " + n.Owner!.Title).ToList());
        await AssertGivesAsync(["Bo"], p => (from j in p.Jobs! let needs = j.Needs from n in needs select n.Owner!.Title).ToList());
        await AssertGivesAsync(["Ann, Bo"], p => (from j in p.Jobs! join n in p.Jobs!.SelectMany(j => j.Needs!) on j.Parent!.Id equals n.Id into needs from n in needs select j.Owner!.Title + ", " + n.Owner!.Title).ToList());
        await AssertGivesAsync(["Ann, Bo"], p => new List<string?> { p.Jobs!.Select(j => new { Job = j, j.Parent }).First().Job.Owner!.Title + ", " + p.Jobs!.Select(j => new { Job = j, j.Parent }).First().Parent!.Owner!.Title });
    }

    /// <summary>What the application has read before holds its navigations itself.</summary>
    [Fact]
    public async Task An_item_of_the_applications_own_that_is_joined_with_those_of_the_query_is_read_as_it_is()
    {
        var known = new List<Job> { new() { Id = 1, Title = "Known", Owner = new Person { Title = "Cy" } } };

        await AssertGivesAsync(["Cy, Ann"], p => known.Join(p.Jobs!, k => k.Id, j => j.Id, (k, j) => k.Owner!.Title + ", " + j.Owner!.Title).ToList());
        await AssertGivesAsync(["Cy, Ann"], p => (from j in p.Jobs! from k in known select k.Owner!.Title + ", " + j.Owner!.Title).ToList());
    }

    /// <summary>It would read null where nothing was fetched.</summary>
    [Theory]
    [InlineData("a pair")]
    [InlineData("a key")]
    [InlineData("a union")]
    [InlineData("what is carried on")]
    public async Task An_item_of_either_of_two_sources_cannot_be_followed(string read)
    {
        var sharePoint = new SimulatedSharePoint();
        await using var context = Open(sharePoint);
        Expression<Func<Plan, IEnumerable<string?>>> selector = read switch
        {
            "a pair" => p => p.Jobs!.Zip(p.Jobs!.Append(p.Main!), (j, either) => either.Owner!.Title).ToList(),
            "a key" => p => p.Jobs!.GroupBy(j => j.Parent ?? j, (either, jobs) => either.Owner!.Title).ToList(),
            "a union" => p => p.Jobs!.UnionBy(p.Jobs!.SelectMany(j => j.Needs!), either => either.Owner!.Title).Select(j => j.Title).ToList(),
            _ => p => new List<string?> { p.Jobs!.Aggregate((either, j) => either.Owner!.Title == "Bo" ? either : j).Title },
        };

        var error = await Assert.ThrowsAsync<NotSupportedException>(() => context.Plans.Select(selector).ToListAsync());

        Assert.Contains("The projection reads 'Job.Owner' of 'either'.", error.Message);
        Assert.Equal(0, sharePoint.Requests);
    }

    /// <summary>To plan each took some 2.5 times as long as to plan the one before it, so that this many would take most of an hour.</summary>
    [Fact]
    public async Task A_Select_with_many_lets_is_planned_at_once()
    {
        await using var context = Open();
        var query = context.Plans.Select(p =>
            from j in p.Jobs!
            let a = j.Title
            let b = a + "b"
            let c = b + "c"
            let d = c + "d"
            let e = d + "e"
            let f = e + "f"
            let g = f + "g"
            let h = g + "h"
            let i = h + "i"
            let k = i + "k"
            let l = k + "l"
            let m = l + "m"
            let n = m + "n"
            let o = n + "o"
            select a + o);

        await Task.Run(() => query.ToQueryPlanAsync()).WaitAsync(TimeSpan.FromMinutes(1));

        Assert.Equal(["PaintPaintbcdefghiklmno"], Assert.Single(await query.ToListAsync()));
    }

    [Fact]
    public async Task A_default_that_is_an_Entity_of_the_query_is_read_as_what_it_is()
    {
        await AssertGivesAsync(["Move in"], p => new List<string?> { p.Jobs!.Where(j => j.Id > 9).FirstOrDefault(p.Main!).Title });
        await AssertGivesAsync(["Move in"], p => new List<string?> { p.Jobs!.LastOrDefault(j => j.Id > 9, p.Main!).Title });
        await AssertGivesAsync(["Paint"], p => new List<string?> { p.Jobs!.SingleOrDefault(p.Main!).Title });
        await AssertGivesAsync(["Ann"], p => new List<string?> { p.Jobs!.FirstOrDefault(NoJob).Owner!.Title });
        await AssertGivesAsync(["nobody"], p => new List<string?> { p.Jobs!.FirstOrDefault(j => j.Id > 9, NoJob).Owner!.Title });
    }

    [Fact]
    public async Task A_result_that_may_be_a_default_of_the_query_cannot_be_followed()
    {
        var sharePoint = new SimulatedSharePoint();
        await using var context = Open(sharePoint);

        var error = await Assert.ThrowsAsync<NotSupportedException>(() => context.Plans.Select(p => p.Jobs!.FirstOrDefault(j => j.Id > 9, p.Main!).Owner!.Title).ToListAsync());

        Assert.Contains("The projection reads 'Job.Owner' of ", error.Message);
        Assert.Equal(0, sharePoint.Requests);
    }

    /// <summary>The lookup column of the plan holds an id all the same.</summary>
    [Fact]
    public async Task The_id_of_what_an_operator_does_not_find_is_none()
    {
        await using var context = Open();

        Assert.Equal<int?>([null], await context.Plans.Select(p => (int?)p.Jobs!.Where(j => j.Id > 9).Select(j => p.Owner).FirstOrDefault()!.Id).ToListAsync());
        Assert.Equal<int?>([1], await context.Plans.Select(p => (int?)p.Jobs!.Select(j => p.Owner).FirstOrDefault()!.Id).ToListAsync());
    }

    /// <summary>What was read before is looked up by a value of the item, which brings no item along.</summary>
    [Fact]
    public async Task What_the_application_looks_up_for_an_item_holds_its_navigations_itself()
    {
        var known = new Dictionary<int, Job> { [3] = new() { Id = 3, Title = "Known", Owner = new Person { Title = "Cy" } } };
        List<Job> listed = [.. known.Values];

        await AssertGivesAsync(["Cy"], p => new List<string?> { known[p.Main!.Id].Owner!.Title });
        await AssertGivesAsync(["Cy"], p => new List<string?> { Find(listed, p.Main!.Title)!.Owner!.Title });
        await AssertGivesAsync(["Cy"], p => FindAll(listed, p.Main!.Title).Select(k => k.Owner!.Title).ToList());
        await AssertGivesAsync(["Cy", null], p => new[] { p.Main!.Id, 9 }.Select(id => known.GetValueOrDefault(id)).Select(k => k == null ? null : k.Owner!.Title).ToList());

        // A text of the query is still one that may be missing.
        await AssertGivesAsync([null, "KITCHEN"], p => new[] { p.Jobs!.FirstOrDefault(j => j.Id > 9)!.Title, p.Title }.Select(title => title!.ToUpperInvariant()).ToList());
    }

    [Fact]
    public async Task What_the_application_looks_up_for_an_item_that_has_no_key_is_nothing()
    {
        var known = new Dictionary<int, Job> { [3] = new() { Id = 3, Title = "Known", Owner = new Person { Title = "Cy" } } };

        await AssertGivesAsync([null], p => new List<string?> { known[p.Jobs!.FirstOrDefault(j => j.Id > 9)!.Id].Title });
        await AssertGivesAsync([null], p => new List<string?> { known[p.Jobs!.FirstOrDefault(j => j.Id > 9)!.Id].Owner!.Title });
    }

    /// <summary>A query makes instances of its own, so none is ever the one that the application has: it would be false for the same person too, and nothing would say so.</summary>
    [Theory]
    [InlineData("==", "p.Owner.Id == id")]
    [InlineData("!=", "p.Main.Id == id")]
    [InlineData("the other way round", "p.Owner.Id == id")]
    [InlineData("Equals", "p.Owner.Id == id")]
    [InlineData("in a lambda", "j.Id == id")]
    [InlineData("in a lambda on what is known", "p.Main.Id == id")]
    [InlineData("after a let", "who.Id == id")]
    [InlineData("either of two", "(p.Main ?? p.Jobs.First()).Id == id")]
    [InlineData("one that is made", "p.Owner.Id == id")]
    [InlineData("Contains", "p.Jobs.Any(x => x.Id == id)")]
    [InlineData("Contains on a query", "p.Jobs.AsQueryable().Any(x => x.Id == id)")]
    [InlineData("Contains of the known", "p.Main.Id == id")]
    [InlineData("IndexOf", "p.Jobs.Any(x => x.Id == id)")]
    [InlineData("Except", "p.Jobs.Any(x => x.Id == id)")]
    [InlineData("Contains of an array", "p.Main.Id == id")]
    [InlineData("Contains without a comparer", "p.Main.Id == id")]
    [InlineData("Contains with .NET's own comparer", "p.Main.Id == id")]
    [InlineData("ReferenceEquals", "p.Owner.Id == id")]
    [InlineData("ContainsKey", "p.Owner.Id == id")]
    [InlineData("TryGetValue", "p.Owner.Id == id")]
    [InlineData("GetValueOrDefault", "p.Owner.Id == id")]
    [InlineData("the value of a key", "p.Owner.Id == id")]
    [InlineData("Overlaps", "p.Jobs.Any(x => x.Id == id)")]
    [InlineData("SetEquals", "p.Jobs.Any(x => x.Id == id)")]
    [InlineData("IsSubsetOf", "p.Jobs.Any(x => x.Id == id)")]
    [InlineData("IsSupersetOf", "p.Jobs.Any(x => x.Id == id)")]
    [InlineData("Union", "p.Jobs.Any(x => x.Id == id)")]
    [InlineData("join", "j.Owner.Id == id")]
    [InlineData("join into", "j.Owner.Id == id")]
    public async Task An_Entity_of_the_query_cannot_be_compared_with_one_from_elsewhere(string how, string instead)
    {
        var sharePoint = new SimulatedSharePoint();
        await using var context = Open(sharePoint);
        var (ann, job, jobs) = (new Person { Id = 1 }, new Job { Id = 1 }, new List<Job> { new() { Id = 3 } });
        var (array, set, people, names, name) = (jobs.ToArray(), jobs.ToHashSet(), new List<Person> { ann }, new Dictionary<Person, string> { [ann] = "Ann" }, "");
        Expression<Func<Plan, bool>> selector = how switch
        {
            "==" => p => p.Owner == ann,
            "!=" => p => p.Main != job,
            "the other way round" => p => ann == p.Owner,
            "Equals" => p => p.Owner!.Equals(ann),
            "in a lambda" => p => p.Jobs!.Any(j => j == job),
            "in a lambda on what is known" => p => jobs.Any(j => j == p.Main),
            "after a let" => p => (from j in p.Jobs! let who = j.Owner where who == ann select j).Any(),
            "either of two" => p => (p.Main ?? p.Jobs!.First()) == job,
            "one that is made" => p => p.Owner == new Person { Id = 1 },
            "Contains" => p => p.Jobs!.Contains(job),
            "Contains on a query" => p => p.Jobs!.AsQueryable().Contains(job),
            "Contains of the known" => p => jobs.Contains(p.Main!),
            "IndexOf" => p => p.Jobs!.IndexOf(job) > 0,
            "Except" => p => p.Jobs!.Except(jobs).Any(),
            "Contains of an array" => p => array.Contains(p.Main!),
            "Contains without a comparer" => p => jobs.Contains(p.Main!, null),
            "Contains with .NET's own comparer" => p => jobs.Contains(p.Main!, EqualityComparer<Job>.Default),
            "ReferenceEquals" => p => ReferenceEquals(p.Owner, ann),
            "ContainsKey" => p => names.ContainsKey(p.Owner!),
            "TryGetValue" => p => names.TryGetValue(p.Owner!, out name),
            "GetValueOrDefault" => p => names.GetValueOrDefault(p.Owner!, "") == "Ann",
            "the value of a key" => p => names[p.Owner!] == "Ann",
            "Overlaps" => p => set.Overlaps(p.Jobs!),
            "SetEquals" => p => set.SetEquals(p.Jobs!),
            "IsSubsetOf" => p => set.IsSubsetOf(p.Jobs!),
            "IsSupersetOf" => p => set.IsSupersetOf(p.Jobs!),
            "Union" => p => p.Jobs!.Union(jobs).Any(),
            "join" => p => (from j in p.Jobs! join who in people on j.Owner equals who select j).Any(),
            _ => p => (from j in p.Jobs! join who in people on j.Owner equals who into all select all.Count()).Any(),
        };

        var error = await Assert.ThrowsAsync<NotSupportedException>(() => context.Plans.Select(selector).ToListAsync());

        Assert.Contains("which is not of the query", error.Message);
        Assert.Contains($"Compare the ids, as in {instead}", error.Message);
        Assert.DoesNotContain("op_Implicit", error.Message);
        Assert.Equal(0, sharePoint.Requests);
    }

    [Fact]
    public async Task Entities_of_the_query_are_compared_with_each_other_and_with_null()
    {
        await using var context = Open();
        Person? nobody = null;
        var none = new Person { Title = "nobody" };

        Assert.Equal([true], await context.Plans.Select(p => p.Owner == p.Jobs!.First().Owner).ToListAsync());
        Assert.Equal([false], await context.Plans.Select(p => p.Owner == p.Main!.Owner).ToListAsync());
        Assert.Equal([false], await context.Plans.Select(p => p.Jobs!.Contains(p.Main!)).ToListAsync());
        Assert.Equal([true], await context.Plans.Select(p => p.Jobs!.Any(j => j.Owner == p.Owner)).ToListAsync());
        Assert.Equal([false], await context.Plans.Select(p => p.Owner == nobody).ToListAsync());
        Assert.Equal([false], await context.Plans.Select(p => p.Owner == null || p.Jobs!.Contains(null!)).ToListAsync());

        // One that is put in the place of what is not there is found again.
        Assert.Equal([true], await context.Plans.Select(p => (p.Jobs!.Where(j => j.Id > 9).Select(j => j.Owner).FirstOrDefault() ?? none) == none).ToListAsync());
    }

    /// <summary>A comparer of the application's tells which are the same, also one that a set or a dictionary was made with.</summary>
    [Fact]
    public async Task An_Entity_of_the_query_is_looked_for_among_others_by_a_comparer_of_the_applications()
    {
        await using var context = Open();
        var byId = EqualityComparer<Person>.Create((x, y) => x?.Id == y?.Id, person => person.Id);
        var people = new List<Person> { new() { Id = 1, Title = "Ann" } };
        var (set, names) = (people.ToHashSet(byId), people.ToDictionary(person => person, person => person.Title, byId));

        Assert.Equal([true], await context.Plans.Select(p => people.Contains(p.Owner!, byId)).ToListAsync());
        Assert.Equal([true], await context.Plans.Select(p => set.Contains(p.Owner!)).ToListAsync());
        Assert.Equal([true], await context.Plans.Select(p => names.ContainsKey(p.Owner!)).ToListAsync());
        Assert.Equal(["Ann"], await context.Plans.Select(p => names[p.Owner!]).ToListAsync());
        Assert.Equal([true], await context.Plans.Select(p => set.Overlaps(p.Jobs!.Select(j => j.Owner!))).ToListAsync());
        Assert.Equal([true], await context.Plans.Select(p => p.Jobs!.Select(j => j.Owner!).ToHashSet(byId).Contains(people[0])).ToListAsync());
        Assert.Equal([1], await context.Plans.Select(p => p.Jobs!.Join(people, j => j.Owner!, who => who, (j, who) => who.Title, byId).Count()).ToListAsync());
    }

    /// <summary>What is looked up by a number or a text may give an Entity instead of none, whoever's it is.</summary>
    [Fact]
    public async Task An_Entity_of_the_query_can_be_given_where_a_dictionary_has_none()
    {
        await using var context = Open();
        var people = new Dictionary<int, Person> { [9] = new() { Title = "Cy" } };

        Assert.Equal(["Ann"], await context.Plans.Select(p => people.GetValueOrDefault(p.Id, p.Owner!).Title).ToListAsync());
    }

    /// <summary>A class that says itself when two are the same is asked.</summary>
    [Fact]
    public async Task An_Entity_whose_class_compares_by_what_it_holds_can_be_compared_with_one_from_elsewhere()
    {
        await using var context = OpenBoxes();
        var (isNew, other) = (new Mark { Id = 1, Title = "New" }, new Mark { Id = 1, Title = "Other" });

        var found = await context.Boxes.Select(b => new[] { b.Marks!.Contains(isNew), b.Marks!.Contains(other), b.Marks!.Any(m => m == isNew), b.Marks!.First().Equals(isNew) }).ToListAsync();

        Assert.Equal([true, false, true, true], Assert.Single(found));
    }

    /// <summary>An item without navigations is read whole, so that an expression that nobody can look into has all that it can ask for.</summary>
    [Fact]
    public async Task An_expression_that_is_made_from_the_item_can_read_what_leads_nowhere()
    {
        await using var context = OpenBoxes();

        var found = await context.Boxes.Select(b => b.Marks!.AsQueryable().Where(After(b.Id)).Select(m => m.Title).ToList()).ToListAsync();

        Assert.Equal(["Old"], Assert.Single(found));
    }

    private static Expression<Func<Mark, bool>> After(int id) => m => m.Id > id;

    /// <summary>One box, with a new mark and an old one.</summary>
    private static BoxesContext OpenBoxes()
    {
        var gateway = new FakeSharePointGateway();
        gateway.AddList(Site.AbsoluteUri, "Lists/Marks").Column("Title", FieldType.Text).Row(1, ("Title", "New")).Row(2, ("Title", "Old"));
        gateway.AddList(Site.AbsoluteUri, "Lists/Boxes").Column("Marks", FieldType.Lookup, allowsMultipleValues: true).Row(1, ("Marks", Catalog.Lookups(1, 2)));
        return new BoxesContext(new ListContextOptions().BindSiteRole("Plans", Site).UseGateway(gateway));
    }

    private static Job? Find(List<Job> jobs, string? title) => title == "Move in" ? jobs[0] : null;

    private static List<Job> FindAll(List<Job> jobs, string? title) => title == "Move in" ? jobs : [];

    private static readonly Job NoJob = new() { Title = "nothing", Owner = new Person { Title = "nobody" } };

    private static async Task AssertGivesAsync(string?[] expected, Expression<Func<Plan, IEnumerable<string?>>> selector)
    {
        await using var context = Open();

        Assert.Equal(expected, Assert.Single(await context.Plans.Select(selector).ToListAsync()));
    }

    /// <summary>Plan 1 is Ann's. It has job 1, also Ann's, which needs job 2 and is part of it. Its main job is 3. Both 2 and 3 are Bo's.</summary>
    private static PlansContext Open(SimulatedSharePoint? sharePoint = null)
    {
        sharePoint ??= new SimulatedSharePoint();
        var context = new PlansContext(new ListContextOptions().BindSiteRole("Plans", Site).UseGateway(sharePoint));
        sharePoint.Hold(context.Model, _ => Site, entity => entity.Name switch
        {
            nameof(Person) => [Item(1, ("Title", "Ann")), Item(2, ("Title", "Bo"))],
            nameof(Job) =>
            [
                Item(1, ("Title", "Paint"), ("Owner", 1), ("Parent", 2), ("Needs", new[] { 2 })),
                Item(2, ("Title", "Clean"), ("Owner", 2)),
                Item(3, ("Title", "Move in"), ("Owner", 2)),
            ],
            _ => [Item(1, ("Title", "Kitchen"), ("Main", 3), ("Owner", 1), ("Jobs", new[] { 1 }))],
        });
        return context;

        static SimulatedItem Item(int id, params (string Column, object? Value)[] values) => new(id, 1, values.ToDictionary(v => v.Column, v => v.Value));
    }

    public sealed class Person
    {
        public int Id { get; set; }
        public string? Title { get; set; }
    }

    public sealed class Job
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public Person? Owner { get; set; }
        public Job? Parent { get; set; }
        public List<Job>? Needs { get; set; }
    }

    public sealed class Plan
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public Job? Main { get; set; }
        public Person? Owner { get; set; }
        public List<Job>? Jobs { get; set; }
    }

    public sealed record Mark
    {
        public int Id { get; init; }
        public string? Title { get; init; }
    }

    public sealed class Box
    {
        public int Id { get; set; }
        public List<Mark>? Marks { get; set; }
    }

    private sealed class BoxesContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Box> Boxes { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model)
        {
            model.Entity<Mark>().ToList("Lists/Marks").InSiteRole("Plans");
            model.Entity<Box>().ToList("Lists/Boxes").InSiteRole("Plans").HasMany(b => b.Marks).ViaLookup("Marks");
        }
    }

    private sealed class PlansContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Plan> Plans { get; set; } = null!;
        public ListSet<Job> Jobs { get; set; } = null!;
        public ListSet<Person> People { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model)
        {
            model.Entity<Person>().ToList("Lists/People").InSiteRole("Plans");
            model.Entity<Job>().ToList("Lists/Jobs").InSiteRole("Plans")
                .HasOne(j => j.Owner).ViaLookup("Owner").HasOne(j => j.Parent).ViaLookup("Parent").HasMany(j => j.Needs).ViaLookup("Needs");
            model.Entity<Plan>().ToList("Lists/Plans").InSiteRole("Plans")
                .HasOne(p => p.Main).ViaLookup("Main").HasOne(p => p.Owner).ViaLookup("Owner").HasMany(p => p.Jobs).ViaLookup("Jobs");
        }
    }
}
