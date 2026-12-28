using System.Linq.Expressions;
using SharePoint.Lists.Tests.RandomQueries;

namespace SharePoint.Lists.Tests;

/// <summary>
/// Filters with a guard, a part that does not depend on the item, as in a search whose form may not be there: <c>form != null &amp;&amp; c.City == form.City</c>.
/// They are asked of a SharePoint that answers from the items it holds, and held against what C# finds among the same items.
/// </summary>
public sealed class GuardedFilterTests
{
    /// <summary>What a user searches for.</summary>
    private sealed record Form(Level Level, bool Active, double Rate, string City);

    /// <summary>Whom a search is for: their roles, and the ids of the colleagues in their team.</summary>
    public sealed record User(string[] Roles, int[] Team);

    /// <summary>Gives a filter its values, and notes which of them it asks for.</summary>
    public sealed class Notes
    {
        public List<string> Asked { get; } = [];

        public T Give<T>(string name, T value)
        {
            Asked.Add(name);
            return value;
        }
    }

    /// <summary>
    /// A guard with two or three conditions after it, and with one before it and one after it, where there is what it asks for, and where there is not.
    /// Then the conditions after it cannot be evaluated.
    /// </summary>
    public static TheoryData<bool, Expression<Func<Colleague, bool>>> Guarded()
    {
        var filters = new TheoryData<bool, Expression<Func<Colleague, bool>>>();
        foreach (var isThere in new[] { true, false })
        {
            var form = isThere ? new Form(Level.Lead, Active: true, Rate: 8, City: "City 2") : null;
            filters.Add(isThere, c => form != null && c.Level == form.Level && c.Active == form.Active);
            filters.Add(isThere, c => form != null && c.Level == form.Level && c.Active == form.Active && c.Rate < form.Rate);
            filters.Add(isThere, c => form != null && c.Level == form.Level && c.Office != null && c.Office.City == form.City);
            filters.Add(isThere, c => c.Active == true && form != null && c.Level == form.Level);
            filters.Add(isThere, c => form == null || c.Level == form.Level || c.Active == form.Active);
            filters.Add(isThere, c => form == null || c.Level == form.Level || c.Active == form.Active || c.Rate < form.Rate);
            filters.Add(isThere, c => c.Active == true || form == null || c.Level == form.Level);

            DateTime? since = isThere ? new DateTime(2026, 1, 2, 0, 0, 0, DateTimeKind.Utc) : null;
            filters.Add(isThere, c => since.HasValue && c.Hired >= since.Value && c.Hired < since.Value.AddDays(2));
            filters.Add(isThere, c => since.HasValue && c.Hired >= since.Value && c.Hired < since.Value.AddDays(2) && c.Rate > since.Value.Day);
            filters.Add(isThere, c => c.Active == true && since.HasValue && c.Hired >= since.Value);
            filters.Add(isThere, c => !since.HasValue || c.Hired < since.Value || c.Hired >= since.Value.AddDays(2));
            filters.Add(isThere, c => !since.HasValue || c.Hired < since.Value || c.Hired >= since.Value.AddDays(2) || c.Rate == since.Value.Day);
            filters.Add(isThere, c => c.Active == true || !since.HasValue || c.Hired < since.Value);

            List<int>? skills = isThere ? [4, 9, 11, 12] : null;
            filters.Add(isThere, c => skills != null && c.SkillIds.Any(id => skills.Contains(id)) && c.Rate > skills.Count);
            filters.Add(isThere, c => skills != null && c.SkillIds.Any(id => skills.Contains(id)) && c.Rate > skills.Count && c.Id > skills.Count);
            filters.Add(isThere, c => c.Active == true && skills != null && c.SkillIds.Any(id => skills.Contains(id)));
            filters.Add(isThere, c => skills == null || c.SkillIds.Any(id => skills.Contains(id)) || c.Rate < skills.Count);
            filters.Add(isThere, c => skills == null || c.SkillIds.Any(id => skills.Contains(id)) || c.Rate < skills.Count || c.Id == skills.Count);
            filters.Add(isThere, c => c.Active == true || skills == null || c.SkillIds.Any(id => skills.Contains(id)));
            filters.Add(isThere, c => skills != null && skills.Any(id => c.Id == id || c.Rate > id) && c.Rate > skills.Count);
            filters.Add(isThere, c => skills == null || skills.All(id => c.Id != id && c.Rate < id) || c.Rate < skills.Count);
        }

        return filters;
    }

    [Theory]
    [MemberData(nameof(Guarded))]
    public async Task A_guard_protects_all_that_comes_after_it(bool isThere, Expression<Func<Colleague, bool>> filter)
    {
        var found = await FoundAsCSharpDoesAsync(filter);
        var others = await FoundAsCSharpDoesAsync(Not(filter));

        Assert.Equal(RandomItems.Each, found + others);
        Assert.Equal(isThere, found is > 0 and < RandomItems.Each);
    }

    /// <summary>SharePoint cannot be asked for those that a list does not have. Without a list there is nothing to ask, so there it can be negated too.</summary>
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task So_it_does_where_a_list_is_asked_for_a_column(bool isThere)
    {
        List<int>? ids = isThere ? [4, 9, 11, 12] : null;
        Expression<Func<Colleague, bool>>[] filters =
        [
            c => ids != null && ids.Contains(c.Id) && c.Rate > ids.Count,
            c => ids != null && c.Active == true && ids.Contains(c.Id) && c.Rate > ids.Count,
            c => c.Active == true && ids != null && ids.Contains(c.Id),
            c => ids == null || ids.Contains(c.Id) || c.Rate < ids.Count,
            c => ids == null || c.Active == true || ids.Contains(c.Id) || c.Rate < ids.Count,
            c => c.Active == true || ids == null || ids.Contains(c.Id),
        ];

        foreach (var filter in filters)
        {
            var found = await FoundAsCSharpDoesAsync(filter);

            Assert.Equal(isThere, found is > 0 and < RandomItems.Each);
            Assert.True(isThere || found + await FoundAsCSharpDoesAsync(Not(filter)) == RandomItems.Each);
        }
    }

    /// <summary>The same in a condition on one of several related items. One that none of those can meet finds nobody, and one that each of them meets whoever has any.</summary>
    public static TheoryData<bool, Expression<Func<Colleague, bool>>> GuardedInsideAny()
    {
        var filters = new TheoryData<bool, Expression<Func<Colleague, bool>>>();
        foreach (var isThere in new[] { true, false })
        {
            var like = isThere ? new Skill { Id = 11, Title = "Title 3", Kind = "Kind 2" } : null;
            filters.Add(isThere, c => c.Skills.Any(s => like != null && s.Title == like.Title && s.Kind == like.Kind));
            filters.Add(isThere, c => c.Skills.Any(s => like != null && s.Title == like.Title && s.Kind == like.Kind && s.Id > like.Id));
            filters.Add(isThere, c => c.Skills.Any(s => s.Kind == "Kind 2" && like != null && s.Title == like.Title));
            filters.Add(isThere, c => c.Skills.Any(s => like == null || s.Title == like.Title || s.Kind == like.Kind));
            filters.Add(isThere, c => c.Skills.Any(s => like == null || s.Title == like.Title || s.Kind == like.Kind || s.Id == like.Id));
            filters.Add(isThere, c => c.Skills.Any(s => s.Kind == "Kind 1" || like == null || s.Title == like.Title));
            filters.Add(isThere, c => c.Skills.Any(s => !(like == null || s.Title != like.Title || s.Kind != like.Kind)));

            int? from = isThere ? 9 : null;
            filters.Add(isThere, c => c.Skills.Any(s => from.HasValue && s.Id >= from.Value && s.Id < from.Value + 2));
            filters.Add(isThere, c => c.Skills.Any(s => !from.HasValue || s.Id < from.Value || s.Id > from.Value + 2));

            List<int>? ids = isThere ? [4, 9, 11, 12] : null;
            filters.Add(isThere, c => c.Skills.Any(s => ids != null && s.Kind == "Kind 2" && ids.Contains(s.Id)));
            filters.Add(isThere, c => c.Skills.Any(s => ids == null || s.Kind == "Kind 1" || ids.Contains(s.Id)));

            // Of ids alone, SharePoint can be asked for none of them as well.
            filters.Add(isThere, c => !c.Skills.Any(s => ids != null && (ids.Contains(s.Id) || s.Id == ids.Count)));
            filters.Add(isThere, c => !c.Skills.Any(s => ids == null || ids.Contains(s.Id) || s.Id == ids.Count));

            // And with the guard outside.
            filters.Add(isThere, c => like != null && c.Level == Level.Lead && c.Skills.Any(s => s.Title == like.Title));
            filters.Add(isThere, c => ids == null || c.Level == Level.Lead || c.Skills.Any(s => ids.Contains(s.Id)));
        }

        return filters;
    }

    [Theory]
    [MemberData(nameof(GuardedInsideAny))]
    public async Task So_it_does_inside_Any(bool isThere, Expression<Func<Colleague, bool>> filter)
    {
        var found = await FoundAsCSharpDoesAsync(filter);

        Assert.True(!isThere || found is > 0 and < RandomItems.Each);
    }

    /// <summary>Filters with a guard that decides, to the right of what cannot be evaluated then, and whether everybody meets them or nobody does.</summary>
    public static TheoryData<bool, Expression<Func<Colleague, bool>>> GuardedFromTheRight()
    {
        (string? text, Form? form, DateTime? since, List<int>? ids) = (null, null, null, null);
        return new()
        {
            { true, c => c.Title!.Contains(text!) || text == null },
            { true, c => c.Title!.Contains(text!) || c.DeputyName!.Contains(text!) || text == null },
            { true, c => c.Level == form!.Level || form == null || c.Active == form.Active },
            { true, c => !(c.Level == form!.Level && c.Active == form.Active && form != null) },
            { true, c => form!.Rate > 5 || form == null || c.Level == form.Level },
            { true, c => c.Rate > form!.Rate || (form.Active || form == null) },
            { false, c => c.Level == form!.Level && c.Active == form.Active && form != null },
            { false, c => c.Hired >= since!.Value && since.HasValue },
            { false, c => ids!.Contains(c.Id) && c.Rate > ids.Count && ids != null },
            { false, c => c.Skills.Any(s => s.Title == text!.Trim() && s.Kind == text.Trim() && text != null) },
            { false, c => c.Skills.Any(s => s.Title == text!.Trim()) && text != null },
        };
    }

    /// <summary>C# comes to what the guard protects first, and throws. But what is asked for is plain.</summary>
    [Theory]
    [MemberData(nameof(GuardedFromTheRight))]
    public async Task A_guard_to_the_right_of_what_it_protects_decides_too(bool everybody, Expression<Func<Colleague, bool>> filter)
    {
        var (found, all) = await AskAsync(filter);

        Assert.Equal(everybody ? all.Select(c => c.Id) : [], found);
    }

    /// <summary>Filters with a part that cannot be evaluated, and no guard that decides without it.</summary>
    public static TheoryData<Expression<Func<Colleague, bool>>> Unguarded()
    {
        (Form? form, DateTime? since, List<int> none) = (null, null, []);
        return
        [
            c => c.Hired >= since!.Value && c.Active != null,
            c => c.Hired >= since!.Value || since.HasValue,
            c => c.Hired >= since!.Value && form!.Active,
            c => c.Hired >= since!.Value && none.Contains(c.Id),
        ];
    }

    [Theory]
    [MemberData(nameof(Unguarded))]
    public async Task Without_a_guard_that_decides_the_query_throws_what_CSharp_does(Expression<Func<Colleague, bool>> filter)
    {
        Assert.Throws<InvalidOperationException>(() => filter.Compile()(new Colleague { Hired = DateTime.UtcNow }));

        await Assert.ThrowsAsync<InvalidOperationException>(() => AskAsync(filter));
    }

    /// <summary>
    /// Filters in which an array is asked for something that does not depend on the item, as in a check of roles. C# 14 makes a span of the array for that, which
    /// .NET's interpreter of expressions cannot handle.
    /// </summary>
    public static TheoryData<string, Func<User, Expression<Func<Colleague, bool>>>> OfArrays()
    {
        List<int> wanted = [4, 9, 11, 12];
        string[] all = ["reader", "editor"];
        return new()
        {
            { "beside ||", user => c => user.Roles.Contains("editor") || c.Level == Level.Lead },
            { "beside &&", user => c => user.Roles.Contains("editor") && c.Level == Level.Lead },
            { "after !", user => c => !user.Roles.Contains("editor") && c.Level == Level.Lead },
            { "in a value", user => c => c.Level == (user.Roles.Contains("editor") ? Level.Lead : Level.Junior) },
            { "in a lambda", user => c => wanted.Where(id => user.Team.Contains(id)).Contains(c.Id) },
            { "SequenceEqual", user => c => user.Roles.SequenceEqual(all) || c.Level == Level.Lead },
        };
    }

    [Theory]
    [MemberData(nameof(OfArrays))]
    public async Task An_array_answers_as_it_does_in_CSharp(string shape, Func<User, Expression<Func<Colleague, bool>>> filter)
    {
        _ = shape;

        var found = await FoundAsCSharpDoesAsync(filter(new(["reader", "editor"], [9, 12, 13])));

        // Without what is asked for, with nothing in it, and null, which C# makes an empty span of.
        Assert.NotEqual(found, await FoundAsCSharpDoesAsync(filter(new(["reader"], [13]))));
        Assert.NotEqual(found, await FoundAsCSharpDoesAsync(filter(new([], []))));
        Assert.NotEqual(found, await FoundAsCSharpDoesAsync(filter(new(null!, null!))));
    }

    /// <summary>A part may give another answer each time, as one that reads a clock does.</summary>
    [Fact]
    public async Task What_does_not_depend_on_the_item_is_evaluated_once_from_left_to_right()
    {
        var notes = new Notes();
        List<int> ids = [4, 9, 11, 12];

        await AskAsync(c => notes.Give("a", true)
            && c.Level != notes.Give("b", Level.Junior)
            && (notes.Give("c", false) || c.Title!.Contains(notes.Give("d", "Colleague")))
            && !(c.Rate > notes.Give("e", 9) && notes.Give("f", true))
            && notes.Give("g", ids).Contains(c.Id)
            && c.Skills.Any(s => notes.Give("h", true) && s.Title == notes.Give("i", "Title 3")));

        Assert.Equal(["a", "b", "c", "d", "e", "f", "g", "h", "i"], notes.Asked);
    }

#if NET10_0_OR_GREATER
    /// <summary>For an array, C# 14 takes the Contains of a span, which has a comparer. Where that is null, SharePoint can be asked.</summary>
    [Fact]
    public async Task So_is_a_comparer()
    {
        var notes = new Notes();
        string?[] titles = ["Colleague 1", "Colleague 2"];

        var (found, _) = await AskAsync(c => titles.Contains(c.Title, notes.Give<IEqualityComparer<string?>?>("comparer", null)));

        Assert.Equal([1, 2], found);
        Assert.Equal(["comparer"], notes.Asked);
    }
#endif

    /// <summary>Filters in which a part decides, and the names of the values that are asked for until it does.</summary>
    public static TheoryData<string, Func<Notes, Expression<Func<Colleague, bool>>>> Decided() => new()
    {
        { "a", n => c => n.Give("a", false) && c.Level == n.Give("b", Level.Lead) && n.Give("c", true) },
        { "a b", n => c => c.Level == n.Give("a", Level.Lead) && n.Give("b", false) && c.Active == n.Give("c", true) },
        { "a", n => c => n.Give("a", true) || c.Level == n.Give("b", Level.Lead) || n.Give("c", true) },
        { "a", n => c => !(n.Give("a", true) || c.Level == n.Give("b", Level.Lead)) },

        // Two may come to it together, and so may a list that holds nothing: nobody's id is in it.
        { "a c d", n => c => ((n.Give("a", false) && c.Level == n.Give("b", Level.Lead)) || (n.Give("c", true) && n.Give("d", false))) && n.Give("e", true) },
        { "a", n => c => n.Give("a", new List<int>()).Contains(c.Id) && n.Give("b", true) },
        { "a", n => c => !c.SkillIds.Any(id => n.Give("a", new List<int>()).Contains(id)) || n.Give("b", true) },
        { "a", n => c => c.Skills.Any(s => n.Give("a", false) && s.Title == n.Give("b", "Title 3")) && n.Give("c", true) },
    };

    [Theory]
    [MemberData(nameof(Decided))]
    public async Task What_comes_after_a_part_that_decides_is_never_evaluated(string evaluated, Func<Notes, Expression<Func<Colleague, bool>>> filter)
    {
        var notes = new Notes();

        await AskAsync(filter(notes));

        Assert.Equal(evaluated, string.Join(' ', notes.Asked));
        await FoundAsCSharpDoesAsync(filter(new Notes()));
    }

    private sealed class Search
    {
        public string? Title { get; set; }
    }

    /// <summary>Of a query that is put together step by step, as of one with <c>&amp;&amp;</c>.</summary>
    [Fact]
    public async Task What_one_Where_decides_counts_for_the_next()
    {
        var (gateway, _, _) = Accounts.Fake();
        await using var context = Accounts.Context(gateway);
        int[] none = [];
        Search? form = null;
        var nothing = context.Orders.Where(o => none.Contains(o.Id));

        Assert.Empty(await context.Orders.Where(o => form != null).Where(o => o.Title == form!.Title).ToListAsync());
        Assert.Empty(await context.Orders.Where(o => form != null).OrderBy(o => o.Title).Where(o => o.Title == form!.Title).ToListAsync());
        await Assert.ThrowsAsync<NullReferenceException>(() => context.Orders.Where(o => form == null).Where(o => o.Title == form!.Title).ToListAsync());

        // Neither looks for the accounts first, whichever comes first. With an Or to a column of the order, that is refused.
        Assert.Single((await nothing.Where(o => o.Account!.Tier == AccountTier.Gold).ToQueryPlanAsync()).Steps);
        Assert.Single((await context.Orders.Where(o => o.Account!.Tier == AccountTier.Gold).Where(o => none.Contains(o.Id)).ToQueryPlanAsync()).Steps);
        Assert.Single((await nothing.Where(o => o.Account!.Tier == AccountTier.Gold || o.Title == "a").ToQueryPlanAsync()).Steps);
    }

    private static Expression<Func<Colleague, bool>> Not(Expression<Func<Colleague, bool>> filter) =>
        Expression.Lambda<Func<Colleague, bool>>(Expression.Not(filter.Body), filter.Parameters);

    /// <summary>Checks that a filter finds what C# does, and returns how many that is.</summary>
    private static async Task<int> FoundAsCSharpDoesAsync(Expression<Func<Colleague, bool>> filter)
    {
        var (found, all) = await AskAsync(filter);

        Assert.Equal(all.Where(filter.Compile()).Select(c => c.Id), found);
        return found.Count;
    }

    /// <summary>The ids of the colleagues that a filter finds, and all that there are.</summary>
    private static async Task<(IReadOnlyList<int> Found, IReadOnlyList<Colleague> All)> AskAsync(Expression<Func<Colleague, bool>> filter)
    {
        var sharePoint = new SimulatedSharePoint();
        await using var context = new AgencyContext(new ListContextOptions()
            .BindSiteRole("Agency", new Uri("https://contoso.sharepoint.com/sites/agency"))
            .BindSiteRole("Hub", new Uri("https://contoso.sharepoint.com/sites/hub"))
            .UseGateway(sharePoint));
        var items = new RandomItems(context.Model, new Random(1), versionOf: (_, _, _) => 1);
        sharePoint.Hold(items, context.Model, context.SiteFor);

        var found = await context.Set<Colleague>().Where(filter).ToListAsync();
        return (found.Select(c => c.Id).ToList(), items.Of(context.Model.GetEntity(typeof(Colleague))).Cast<Colleague>().ToList());
    }
}
