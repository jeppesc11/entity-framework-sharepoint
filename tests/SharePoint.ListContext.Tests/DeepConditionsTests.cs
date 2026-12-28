using System.Linq.Expressions;
using System.Xml.Linq;
using PnP.Core.Model.SharePoint;
using static SharePoint.Lists.Tests.DayTests;

namespace SharePoint.Lists.Tests;

/// <summary>
/// SharePoint takes conditions that are nested 158 deep, and refuses 160 with an error that says something else, but nested in halves it takes many more (each verified on a
/// tenant). A chain of conditions nests each one deeper than the last.
/// </summary>
public sealed class DeepConditionsTests
{
    private const string Site = "https://contoso.sharepoint.com/sites/copenhagen";

    private static readonly DateOnly Monday = new(2026, 1, 5);

    /// <summary>Every place where the library joins many conditions, as a query of some of them, and how many conditions it sends for each.</summary>
    public static TheoryData<string, Func<JobsContext, int[], IListQueryable<Job>>, int> Places => new()
    {
        { "a chain of &&", (context, ids) => context.Jobs.Where(Chain(ids, id => j => j.Id != id, Expression.AndAlso)), 1 },
        { "a chain of ||", (context, ids) => context.Jobs.Where(Chain(ids, id => j => j.Id == id, Expression.OrElse)), 1 },
        { "a chain of || that begins at the end", (context, ids) => context.Jobs.Where(Chain(ids, id => j => j.Id == id, (all, part) => Expression.OrElse(part, all))), 1 },
        { "several Wheres", (context, ids) => ids.Aggregate((IListQueryable<Job>)context.Jobs, (query, id) => query.Where(j => j.Id != id)), 1 },
        { "none of some ids", (context, ids) => context.Jobs.Where(j => !ids.Contains(j.Id)), 1 },
        { "none of some texts", (context, ids) => context.Jobs.Where(j => !ids.Select(Title).ToList().Contains(j.Title!)), 2 },
        { "All", (context, ids) => context.Jobs.Where(j => ids.All(id => j.AfterId != id)), 1 },
        { "Any", (context, ids) => context.Jobs.Where(j => ids.Any(id => j.Title!.Contains(Title(id)))), 1 },
        { "one of some days", (context, ids) => context.Jobs.Where(j => ids.Select(Day).ToList().Contains(j.Due!.Value)), 2 },
        { "none of some days", (context, ids) => context.Jobs.Where(j => !ids.Select(Day).ToList().Contains(j.Due!.Value)), 3 },
        { "one of so many texts, in an order, that they are several Ins", (context, ids) => context.Jobs.Where(j => ids.SelectMany(id => Enumerable.Range(0, 500).Select(i => $"{id}-{i}")).Contains(j.Title)).OrderBy(j => j.Title), 1 },
        { "beside keys that the library finds", (context, ids) => context.Jobs.Where(j => !ids.Contains(j.Id)).Where(j => j.After!.Due == Monday), 1 },
        { "beside keys, or an item that leads to none", (context, ids) => context.Jobs.Where(j => j.After!.Due != Monday).Where(j => !ids.Contains(j.Id)), 1 },
        { "what the related items are found by", (context, ids) => context.Jobs.Where(j => ids.Any(id => j.After!.Due == Day(id))), 2 },
    };

    [Theory]
    [MemberData(nameof(Places))]
    public async Task Many_conditions_are_nested_no_deeper_than_SharePoint_takes(string place, Func<JobsContext, int[], IListQueryable<Job>> query, int each)
    {
        foreach (var conditions in new[] { 160, 498 })
        {
            // A condition on keys, or one that finds none, comes on top.
            var ids = Enumerable.Range(1, conditions / each).ToArray();
            var sent = await SentAsync(context => query(context, ids));

            Assert.True(sent.Max(ConditionsIn) >= ids.Length * each - 1, place);
            Assert.All(sent, view => Assert.InRange(DepthOf(view), 0, 100));
        }
    }

    /// <summary>Past 5,000 items SharePoint goes by the first condition that has an index, so what comes first stays first.</summary>
    [Theory]
    [MemberData(nameof(Places))]
    public async Task Conditions_keep_their_order_however_they_are_nested(string place, Func<JobsContext, int[], IListQueryable<Job>> query, int each)
    {
        int[] few = [.. Enumerable.Range(1, 30)], many = [.. Enumerable.Range(1, 498 / each)];
        if (place.EndsWith("at the end", StringComparison.Ordinal))
        {
            many = [.. many.Skip(30).Concat(few)];
        }

        var asWritten = await SentAsync(context => query(context, few));
        var inHalves = await SentAsync(context => query(context, many));

        Assert.Equal(asWritten.Count, inHalves.Count);
        Assert.All(asWritten.Zip(inHalves), views => Assert.Equal(Conditions(views.First).Take(28), Conditions(views.Second).Take(28)));
        Assert.All(inHalves, view => Assert.Equal(ConditionsIn(view), view.Descendants("Where").Descendants().Count(part => part.Name.LocalName is "And" or "Or") + 1));
    }

    [Fact]
    public async Task All_of_a_chain_that_is_nested_in_halves_stand_as_they_were_written()
    {
        var ids = Enumerable.Range(1, 500).ToArray();
        var sent = Assert.Single(await SentAsync(context => context.Jobs.Where(Chain(ids, id => j => j.Id == id, Expression.OrElse))));

        Assert.Equal(ids, sent.Descendants("Value").Select(value => (int)value));
        Assert.Equal(9, DepthOf(sent));
    }

    /// <summary>What an application has sent until now is known to work.</summary>
    [Fact]
    public async Task Conditions_that_are_not_nested_deep_are_sent_as_they_were()
    {
        var sent = Assert.Single(await SentAsync(context => context.Jobs.Where(j => !Enumerable.Range(1, 101).Contains(j.Id))));

        Assert.Equal(100, DepthOf(sent));
        var expected = Enumerable.Range(1, 101).Select(id => new XElement("Neq", new XElement("FieldRef", new XAttribute("Name", "ID")), new XElement("Value", new XAttribute("Type", "Counter"), id)))
            .Aggregate((all, next) => new XElement("And", all, next));
        Assert.Equal(expected.ToString(), sent.Descendants("Where").Elements().Single().ToString());
    }

    /// <summary>Of <c>&amp;&amp;</c> and <c>||</c> by turns there are no halves to make. SharePoint then says so.</summary>
    [Fact]
    public async Task What_the_conditions_mean_stays_where_a_part_joined_otherwise_stands_among_them()
    {
        var sent = Assert.Single(await SentAsync(context => context.Jobs.Where(j => j.Title == "a" && (j.AfterId == 1 || (j.AfterId == 2 && j.Title == "b")) && !Enumerable.Range(1, 200).Contains(j.Id))));

        var or = Assert.Single(sent.Descendants("Or"));
        Assert.Equal(["Eq", "And"], or.Elements().Select(part => part.Name.LocalName));
        Assert.Equal(["Eq", "Eq"], or.Elements("And").Elements().Select(part => part.Name.LocalName));
        Assert.InRange(DepthOf(sent), 8, 12);
    }

    private static string Title(int id) => $"No {id}";

    /// <summary>A day that does not follow that of another number, or both would be one condition.</summary>
    private static DateOnly Day(int id) => Monday.AddDays(2 * id);

    private static Expression<Func<Job, bool>> Chain(int[] ids, Func<int, Expression<Func<Job, bool>>> condition, Func<Expression, Expression, Expression> join)
    {
        var job = Expression.Parameter(typeof(Job), "j");
        return Expression.Lambda<Func<Job, bool>>(ids.Select(id => (Expression)Expression.Invoke(condition(id), job)).Select(Inlined).Aggregate(join), job);

        static Expression Inlined(Expression invoked)
        {
            var (lambda, parameter) = invoked is InvocationExpression { Expression: LambdaExpression one, Arguments: [ParameterExpression to] } ? (one, to) : throw new InvalidOperationException();
            return new Replacing(lambda.Parameters[0], parameter).Visit(lambda.Body);
        }
    }

    private sealed class Replacing(ParameterExpression from, ParameterExpression to) : ExpressionVisitor
    {
        protected override Expression VisitParameter(ParameterExpression node) => node == from ? to : node;
    }

    /// <summary>The views that a query sends.</summary>
    private static async Task<IReadOnlyList<XElement>> SentAsync(Func<JobsContext, IListQueryable<Job>> query)
    {
        var gateway = new FakeSharePointGateway { TimeZones = { [Site] = 3 } };
        gateway.AddList(Site, "Lists/Jobs").Column("Title", FieldType.Text).Column("Due", FieldType.DateTime, dateOnly: true).Column("After", FieldType.Lookup)
            .Row(1, ("Title", "a"), ("Due", new DateTime(2026, 1, 4, 23, 0, 0, DateTimeKind.Utc)));
        await using var context = new JobsContext(new ListContextOptions().BindSiteRole("CustomerSite", new Uri(Site)).UseGateway(gateway));
        await query(context).ToListAsync();
        return [.. gateway.CamlRequests.Select(request => XElement.Parse(request.ViewXml))];
    }

    private static List<string> Conditions(XElement view) =>
        [.. view.Descendants("Where").Descendants("FieldRef").Select(field => field.Parent!.ToString(SaveOptions.DisableFormatting))];

    private static int ConditionsIn(XElement view) => Conditions(view).Count;

    private static int DepthOf(XElement view) =>
        view.Descendants("Where").Descendants("FieldRef").Select(field => field.Ancestors().Count(above => above.Name.LocalName is "And" or "Or")).DefaultIfEmpty(0).Max();
}
