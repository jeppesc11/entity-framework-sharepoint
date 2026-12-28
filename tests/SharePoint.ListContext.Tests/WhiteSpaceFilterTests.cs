using System.Xml.Linq;
using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.Tests;

/// <summary>
/// Filters on a text with white space in it. A line break of Windows reaches SharePoint only as <c>&amp;#xD;</c>, and a value of nothing but white space only as
/// CDATA: its XML reader passes over any other (each verified on a tenant).
/// </summary>
public sealed class WhiteSpaceFilterTests
{
    [Theory]
    [InlineData("a\r\nb")]
    [InlineData("a\rb")]
    [InlineData("a\nb")]
    [InlineData("a & b\r")]
    [InlineData(" ")]
    [InlineData("  \t")]
    [InlineData("\n")]
    [InlineData(" x")]
    [InlineData("\u00A0")]
    public async Task SharePoint_is_asked_for_the_text_itself(string text)
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        await using var context = sharePoint.CreateListContext();

        await context.Notes.Where(n => n.Title!.Contains(text)).ToListAsync();
        await context.Notes.Where(n => n.Title!.StartsWith(text)).ToListAsync();

        Assert.Equal([text, text], sharePoint.SentAs.Select(sent => sent.Body).Where(body => body.Contains("ViewXml", StringComparison.Ordinal)).Select(ValueIn));
    }

    [Theory]
    [InlineData(" ")]
    [InlineData("\t  ")]
    public async Task No_item_is_read_as_a_text_of_spaces_alone_so_none_is_found_by_one(string text)
    {
        foreach (var (query, all) in new (Func<TypedContext, string, IListQueryable<TypedItem>> Of, bool FindsAll)[]
        {
            ((context, blank) => context.Items.Where(t => t.Title == blank), false),
            ((context, blank) => context.Items.Where(t => t.Title != blank), true),
            ((context, blank) => context.Items.Where(t => new[] { blank, "" }.Contains(t.Title)), false),
            ((context, blank) => context.Items.Where(t => !new[] { blank, "" }.Contains(t.Title)), true),
            ((context, blank) => context.Items.Where(t => t.Engagement!.Title == blank), false),
            ((context, blank) => context.Items.Where(t => t.Tags!.Contains(blank)), false),
        })
        {
            Assert.Equal(await WhereOfAsync(context => query(context, "")), await WhereOfAsync(context => query(context, text)));
            Assert.Equal(all ? "" : """<IsNull><FieldRef Name="ID" /></IsNull>""", await WhereOfAsync(context => query(context, text)));
        }

        Assert.Equal(
            await WhereOfAsync(context => context.Items.Where(t => new[] { "a", "b" }.Contains(t.Title))),
            await WhereOfAsync(context => context.Items.Where(t => new[] { "a", text, "b" }.Contains(t.Title))));
    }

    /// <summary>In CDATA there is no way to write a <c>\r</c>, and what is not in it is passed over.</summary>
    [Theory]
    [InlineData("\r\n")]
    [InlineData(" \r")]
    public async Task A_line_break_of_Windows_with_nothing_but_white_space_beside_it_is_refused(string text)
    {
        var (gateway, _) = Typed.Fake();
        await using var context = Typed.Context(gateway);

        var error = await Assert.ThrowsAsync<NotSupportedException>(() => context.Items.Where(t => t.Body!.Contains(text)).ToListAsync());

        Assert.Contains("compares property 'TypedItem.Body' with a text that has the character U+000D in it, and nothing but white space. No query can carry that character", error.Message);
        Assert.Empty(gateway.Requests);
    }

    private static async Task<string> WhereOfAsync(Func<TypedContext, IListQueryable<TypedItem>> query)
    {
        var (gateway, _) = Typed.Fake();
        await using var context = Typed.Context(gateway);
        return string.Concat(XElement.Parse((await query(context).ToQueryPlanAsync()).Steps[^1].Caml).Descendants("Where").Elements().Select(condition => condition.ToString(SaveOptions.DisableFormatting)));
    }

    /// <summary>Such a request is written anew from the view of the query.</summary>
    [Fact]
    public async Task So_it_is_in_a_query_that_fetches_some_lookups_in_requests_of_their_own()
    {
        var (gateway, context) = PeopleInLookupThresholdTests.Fake(FieldType.User);
        await using var _ = context;

        await context.Matters.Where(m => m.Title!.Contains("a\r\nb")).ToListAsync();

        Assert.Contains("""<FieldRef Name="P1" LookupId="TRUE" />""", gateway.CamlRequests.First().ViewXml);
        Assert.Equal("a\r\nb", XElement.Parse(gateway.CamlRequests.First().ViewXml).Descendants("Value").Single().Value);
    }

    /// <summary>The value that the view in a request asks for, as SharePoint reads it.</summary>
    private static string ValueIn(string body)
    {
        var view = XDocument.Parse(body).Descendants().Single(property => property.Name.LocalName == "Property" && (string?)property.Attribute("Name") == "ViewXml").Value;
        return XElement.Parse(view).Descendants("Value").Single().Value;
    }
}
