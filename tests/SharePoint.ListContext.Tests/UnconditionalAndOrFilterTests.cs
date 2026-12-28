using System.Linq.Expressions;
using System.Xml.Linq;

namespace SharePoint.Lists.Tests;

/// <summary>
/// Conditions that are joined with <c>&amp;</c> and <c>|</c>, which in C# differ from <c>&amp;&amp;</c> and <c>||</c> only in that both sides are always evaluated. Entity Framework
/// takes them for the same.
/// </summary>
public sealed class UnconditionalAndOrFilterTests
{
    private const string Chairs = """<Eq><FieldRef Name="Title" /><Value Type="Text">chairs</Value></Eq>""";
    private const string After5 = """<Gt><FieldRef Name="ID" /><Value Type="Counter">5</Value></Gt>""";

    private static readonly int[] Ids = [1, 2];

    [Fact]
    public async Task They_are_sent_as_And_and_Or()
    {
        Assert.Equal($"<And>{Chairs}{After5}</And>", await WhereOfAsync(p => p.Title == "chairs" & p.Id > 5));
        Assert.Equal($"<Or>{Chairs}{After5}</Or>", await WhereOfAsync(p => p.Title == "chairs" | p.Id > 5));
    }

    public static TheoryData<Expression<Func<Product, bool>>, Expression<Func<Product, bool>>> Alike() => new()
    {
        { p => !(p.Title == "chairs" & p.Id > 5), p => !(p.Title == "chairs" && p.Id > 5) },
        { p => !(p.Title == "chairs" | p.Id > 5), p => !(p.Title == "chairs" || p.Id > 5) },
        { p => p.Title == "chairs" & p.Id > 5 | p.SupplierId == 6 && p.Id < 9, p => ((p.Title == "chairs" && p.Id > 5) || p.SupplierId == 6) && p.Id < 9 },
        { p => p.Title == "a" | p.Title == "b" || p.Title == "c", p => p.Title == "a" || p.Title == "b" || p.Title == "c" },
        { p => p.CategoryIds!.Any(id => id == 5 | Ids.Contains(id)), p => p.CategoryIds!.Any(id => id == 5 || Ids.Contains(id)) },
        { p => p.Categories!.Any(c => c.Id == 5 | c.Id == 6), p => p.Categories!.Any(c => c.Id == 5 || c.Id == 6) },
        { p => Ids.All(id => p.Id > id & p.SupplierId != id), p => Ids.All(id => p.Id > id && p.SupplierId != id) },
    };

    [Theory]
    [MemberData(nameof(Alike))]
    public async Task Wherever_they_stand_they_mean_what_the_others_do(Expression<Func<Product, bool>> filter, Expression<Func<Product, bool>> same) =>
        Assert.Equal(await WhereOfAsync(same), await WhereOfAsync(filter));

    /// <summary>A side that does not depend on the item is a guard, as it is before <c>||</c>: what it protects is not asked, on either side of it.</summary>
    [Fact]
    public async Task A_side_that_does_not_depend_on_the_item_can_decide()
    {
        string? none = null;
        var some = "chairs";

        Assert.Null(await WhereOfAsync(p => none == null | p.Title == none));
        Assert.Null(await WhereOfAsync(p => p.Title!.Contains(none!) | none == null));
        Assert.Equal(Chairs, await WhereOfAsync(p => some == null | p.Title == some));
        Assert.Equal(Chairs, await WhereOfAsync(p => some != null & p.Title == some));
        Assert.Equal("""<IsNull><FieldRef Name="ID" /></IsNull>""", await WhereOfAsync(p => none != null & p.Title == none));
        Assert.Equal(Chairs, await WhereOfAsync(p => (some == null | some == "lamps") | p.Title == some));
    }

    [Fact]
    public async Task Either_one_or_the_other_is_refused()
    {
        var error = await Assert.ThrowsAsync<NotSupportedException>(() => WhereOfAsync(p => p.Title == "chairs" ^ p.Id > 5));

        Assert.Contains("CAML has no equivalent", error.Message);
    }

    /// <summary>What stands in the <c>Where</c> of the query's first step; <c>null</c> for one without.</summary>
    private static async Task<string?> WhereOfAsync(Expression<Func<Product, bool>> filter)
    {
        var (gateway, _, _) = Catalog.Fake();
        await using var context = Catalog.Context(gateway);
        var plan = await context.Products.Where(filter).ToQueryPlanAsync();

        return XElement.Parse(plan.Steps[0].Caml).Descendants("Where").SingleOrDefault()?.Elements().Single().ToString(SaveOptions.DisableFormatting);
    }
}
