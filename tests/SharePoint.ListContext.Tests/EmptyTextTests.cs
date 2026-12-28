using System.Linq.Expressions;
using SharePoint.Lists.Tests.RandomQueries;
using AgencyOffice = SharePoint.Lists.Tests.RandomQueries.Office;

namespace SharePoint.Lists.Tests;

/// <summary>
/// A text of no characters. SharePoint keeps none in a column, but a calculated one whose formula gives <c>""</c> is read as that, while <c>IsNull</c> finds it
/// (verified on a tenant).
/// </summary>
public sealed class EmptyTextTests
{
    /// <summary>An office's label is calculated.</summary>
    public static TheoryData<Expression<Func<AgencyOffice, bool>>> OnTheLabel() =>
    [
        o => o.Label == null,
        o => o.Label != null,
        o => o.Label == "",
        o => o.Label != "",
        o => o.Label == null || o.Label == "",
        o => o.Label != null && o.Label != "",
        o => !(o.Label == ""),
        o => o.Label == "a!",
        o => o.Label != "a!",
        o => new[] { "", "a!" }.Contains(o.Label),
        o => !new[] { "", "a!" }.Contains(o.Label),
        o => new[] { "" }.Contains(o.Label),
        o => new[] { "", null }.Contains(o.Label),
    ];

    [Theory]
    [MemberData(nameof(OnTheLabel))]
    public async Task A_calculated_text_of_no_characters_is_read_as_null_and_found_as_that(Expression<Func<AgencyOffice, bool>> condition)
    {
        await using var context = WithLabels("a!", "");

        var all = await context.Set<AgencyOffice>().ToListAsync();

        Assert.Equal(["a!", null], all.Select(o => o.Label));
        Assert.Equal(all.Where(condition.Compile()).Select(o => o.Id), (await context.Set<AgencyOffice>().Where(condition).ToListAsync()).Select(o => o.Id));
    }

    [Fact]
    public async Task So_it_is_through_a_join()
    {
        await using var context = WithLabels("a!", "");
        var colleagues = context.Set<Colleague>();

        Assert.Equal(["a!", null], (await colleagues.Include(c => c.Office).ToListAsync()).Select(c => c.Office!.Label));
        Assert.Equal(["a!", null], await colleagues.Select(c => c.Office!.Label).ToListAsync());
        Assert.Equal([2], await colleagues.Where(c => c.Office!.Label == null).Select(c => c.Id).ToListAsync());
        Assert.Empty(await colleagues.Where(c => c.Office!.Label == "").ToListAsync());
        Assert.Equal([1, 2], await colleagues.Where(c => c.Office!.Label != "").Select(c => c.Id).ToListAsync());
    }

    /// <summary>A context of an office with each of some labels, and of a colleague in each of them.</summary>
    private static AgencyContext WithLabels(params string[] labels)
    {
        var sharePoint = new SimulatedSharePoint();
        var context = new AgencyContext(new ListContextOptions()
            .BindSiteRole("Agency", new Uri("https://contoso.sharepoint.com/sites/agency"))
            .BindSiteRole("Hub", new Uri("https://contoso.sharepoint.com/sites/hub"))
            .UseGateway(sharePoint));
        sharePoint.Hold(context.Model, context.SiteFor, entity => entity.Name switch
        {
            "Office" => labels.Select((label, i) => new SimulatedItem(i + 1, 1, new Dictionary<string, object?> { ["Title"] = $"Office {i + 1}", ["Label"] = label })),
            nameof(Colleague) => labels.Select((_, i) => new SimulatedItem(i + 1, 1, new Dictionary<string, object?> { ["Title"] = $"Colleague {i + 1}", ["IsRemote"] = false, ["ColleagueOffice"] = i + 1 })),
            _ => [],
        });
        return context;
    }
}
