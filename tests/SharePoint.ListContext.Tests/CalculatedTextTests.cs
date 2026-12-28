using System.Linq.Expressions;
using SharePoint.Lists.Gateway;
using SharePoint.Lists.Tests.RandomQueries;
using AgencyOffice = SharePoint.Lists.Tests.RandomQueries.Office;

namespace SharePoint.Lists.Tests;

/// <summary>
/// A calculated column whose type is a line of text, which is what SharePoint offers first. It keeps what the formula gives as what it is: <c>=YEAR([Due])</c> a number, and
/// <c>=[Stage]</c> of an empty stage the number 0. The property has each as text, so a filter has to find it by that. SharePoint compares a value with those of its own type alone, and
/// leaves out the others without a word (verified on a tenant).
/// </summary>
public sealed class CalculatedTextTests
{
    /// <summary>What the formula gives for each office, and what a property has of it. Two of them read alike where one is a text, and the other a number, or a yes or no.</summary>
    private static readonly object[] Results = ["red", "", 2.5, "2.5", 0d, "0", true, false, "1", 1d, -4d, 1e20, "1E+20", 0.001, "Red ", "blue 2"];

    private static readonly string?[] Read = ["red", null, "2.5", "2.5", "0", "0", "1", "0", "1", "1", "-4", "1E+20", "1E+20", "0.001", "Red ", "blue 2"];

    private static readonly string[] Several = ["red", "2.5", "0", "nothing"];
    private static readonly string?[] SeveralOrNone = ["1", "1E+20", null];
    private static readonly string[] Texts = ["red", "blue 2"];

    public static TheoryData<Expression<Func<AgencyOffice, bool>>> Conditions() =>
    [
        o => o.Label == "blue 2",
        o => o.Label != "blue 2",
        o => o.Label == "2.5",
        o => o.Label != "2.5",
        o => o.Label == "0",
        o => o.Label != "0",
        o => o.Label == "1",
        o => o.Label != "1",
        o => o.Label == "-4",
        o => o.Label != "-4",
        o => o.Label == "1E+20",
        o => o.Label != "1E+20",
        o => o.Label == "0.001",

        // Numbers that no item is read as, though SharePoint takes them for one that is there.
        o => o.Label == "2.50",
        o => o.Label != "2.50",
        o => o.Label == "-0",
        o => o.Label == "+1",
        o => o.Label == "100000000000000000000",
        o => o.Label == "1E-3",
        o => o.Label == " 1",
        o => o.Label == "1E+999",
        o => o.Label == "NaN",
        o => o.Label == null,
        o => o.Label != null,
        o => string.IsNullOrEmpty(o.Label),
        o => Several.Contains(o.Label),
        o => !Several.Contains(o.Label),
        o => SeveralOrNone.Contains(o.Label),
        o => !SeveralOrNone.Contains(o.Label),
        o => Texts.Contains(o.Label) || o.Label == "0",
        o => o.Label != "2.5" && o.Label != "red" && o.Label != null,
        o => o.Label!.Contains("blue"),
        o => o.Label!.StartsWith("r") || o.Label == "0.001",
    ];

    [Theory]
    [MemberData(nameof(Conditions))]
    public async Task An_item_is_found_by_the_text_that_its_property_has_whatever_the_formula_gives(Expression<Func<AgencyOffice, bool>> condition)
    {
        await using var context = With(Results);
        var isMet = Found(condition);

        var found = await context.Set<AgencyOffice>().Where(condition).OrderBy(o => o.Id).ToListAsync();

        Assert.Equal(Read.Select((label, i) => (Id: i + 1, Label: label)).Where(o => isMet(o.Label)), found.Select(o => (o.Id, o.Label)));
    }

    /// <summary>The library asks on the List of the offices, so nobody is found by what the join has of a number, such as <c>2.50000000000000</c>.</summary>
    [Theory]
    [MemberData(nameof(Conditions))]
    public async Task So_it_is_found_through_a_lookup(Expression<Func<AgencyOffice, bool>> condition)
    {
        await using var context = With(Results);
        var isMet = Found(condition);
        var colleague = Expression.Parameter(typeof(Colleague), "c");
        var ofOffice = Expression.Lambda<Func<Colleague, bool>>(
            new Replaced(condition.Parameters[0], Expression.Property(colleague, nameof(Colleague.Office))).Visit(condition.Body), colleague);

        var found = await context.Set<Colleague>().Where(ofOffice).Include(c => c.Office).ToListAsync();

        Assert.Equal(Read.Select((label, i) => (Id: i + 1, Label: label)).Where(o => isMet(o.Label)), found.OrderBy(c => c.Id).Select(c => (c.Id, c.Office!.Label)));
    }

    /// <summary>
    /// One that fails has no value, and SharePoint does not take it for empty. A condition can be met by all that is not one text, but not by all that is not one number, so
    /// <c>!= "2.5"</c> leaves it out. The guide says so.
    /// </summary>
    [Fact]
    public async Task A_formula_that_fails_is_found_as_one_that_is_not_empty_and_that_differs_from_a_text_that_is_no_number()
    {
        await using var context = With("red", new FailedFormula(), 2.5);
        var offices = context.Set<AgencyOffice>();

        Assert.Equal([1, 2, 3], await offices.Where(o => o.Label != null).Select(o => o.Id).ToListAsync());
        Assert.Equal([2, 3], await offices.Where(o => o.Label != "red").Select(o => o.Id).ToListAsync());
        Assert.Equal([2, 3], await offices.Where(o => !Texts.Contains(o.Label)).Select(o => o.Id).ToListAsync());
        Assert.Equal([1], await offices.Where(o => o.Label != "2.5").Select(o => o.Id).ToListAsync());
        Assert.Empty(await offices.Where(o => o.Label == null).Select(o => o.Id).ToListAsync());
    }

    /// <summary>A text that no number reads as takes one condition, as in any other column.</summary>
    [Fact]
    public async Task Only_for_a_text_that_a_number_reads_as_is_a_number_asked_for_too()
    {
        await using var context = With("red");
        var offices = context.Set<AgencyOffice>();

        Assert.Equal("""<Eq><FieldRef Name="Label" /><Value Type="Text">red</Value></Eq>""", await WhereAsync(offices.Where(o => o.Label == "red")));
        Assert.Equal(
            """<Or><Neq><FieldRef Name="Label" /><Value Type="Calculated">red</Value></Neq><IsNull><FieldRef Name="Label" /></IsNull></Or>""", await WhereAsync(offices.Where(o => o.Label != "red")));
        Assert.Equal(
            """<Or><Eq><FieldRef Name="Label" /><Value Type="Text">2026</Value></Eq><Eq><FieldRef Name="Label" /><Value Type="Number">2026</Value></Eq></Or>""",
            await WhereAsync(offices.Where(o => o.Label == "2026")));

        // A column that is no calculated one is asked as before.
        Assert.Equal("""<Eq><FieldRef Name="City" /><Value Type="Text">2026</Value></Eq>""", await WhereAsync(offices.Where(o => o.City == "2026")));
    }

    /// <summary>The application's own tests ask for a plan so. It cannot tell of a column what only the List knows.</summary>
    [Fact]
    public async Task A_plan_without_a_connection_takes_the_column_for_a_line_of_text()
    {
        await using var context = new AgencyContext(new ListContextOptions()
            .BindSiteRole("Agency", new Uri("https://contoso.sharepoint.com/sites/agency")).BindSiteRole("Hub", new Uri("https://contoso.sharepoint.com/sites/hub")));

        Assert.Equal("""<Eq><FieldRef Name="Label" /><Value Type="Text">2026</Value></Eq>""", await WhereAsync(context.Set<AgencyOffice>().Where(o => o.Label == "2026")));
    }

    /// <summary>Whether an office with a label meets a condition, as SharePoint compares texts: without regard to case, and to spaces at the end.</summary>
    private static Func<string?, bool> Found(Expression<Func<AgencyOffice, bool>> condition)
    {
        var isMet = condition.Compile();
        return label =>
        {
            try
            {
                return isMet(new AgencyOffice { Label = label is "Red " ? "red" : label });
            }
            catch (NullReferenceException)
            {
                return false; // No text has a part.
            }
        };
    }

    private static async Task<string> WhereAsync(IListQueryable<AgencyOffice> query)
    {
        var caml = Assert.Single((await query.ToQueryPlanAsync()).Steps).Caml;
        return caml[(caml.IndexOf("<Where>", StringComparison.Ordinal) + 7)..caml.IndexOf("</Where>", StringComparison.Ordinal)];
    }

    /// <summary>A context of an office for each result, and of a colleague in each of them.</summary>
    private static AgencyContext With(params object[] results)
    {
        var sharePoint = new SimulatedSharePoint();
        var context = new AgencyContext(new ListContextOptions()
            .BindSiteRole("Agency", new Uri("https://contoso.sharepoint.com/sites/agency"))
            .BindSiteRole("Hub", new Uri("https://contoso.sharepoint.com/sites/hub"))
            .UseGateway(sharePoint));
        sharePoint.Hold(context.Model, context.SiteFor, entity => entity.Name switch
        {
            "Office" => results.Select((result, i) => new SimulatedItem(i + 1, 1, new Dictionary<string, object?> { ["Title"] = $"Office {i + 1}", ["Label"] = result })),
            nameof(Colleague) => results.Select((_, i) => new SimulatedItem(i + 1, 1, new Dictionary<string, object?> { ["Title"] = $"Colleague {i + 1}", ["IsRemote"] = false, ["ColleagueOffice"] = i + 1 })),
            _ => [],
        });
        return context;
    }

    private sealed class Replaced(ParameterExpression parameter, Expression by) : ExpressionVisitor
    {
        protected override Expression VisitParameter(ParameterExpression node) => node == parameter ? by : base.VisitParameter(node);
    }
}
