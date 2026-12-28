using System.Xml.Linq;

namespace SharePoint.Lists.Tests;

/// <summary>
/// A filter on a text with a character that XML cannot hold, so that no query can carry it, and a save of one that not even JSON can. Users paste such texts, or cut them in the middle of
/// an emoji.
/// </summary>
public sealed class UnsendableTextTests
{
    /// <summary>Each way a filter compares a text, and the property that it compares.</summary>
    public static TheoryData<string, string, Func<TypedContext, string, IListQueryable<TypedItem>>> Ways => new()
    {
        { "==", "TypedItem.Title", (context, text) => context.Items.Where(t => t.Title == text) },
        { "!=", "TypedItem.Title", (context, text) => context.Items.Where(t => t.Title != text) },
        { "Contains", "TypedItem.Body", (context, text) => context.Items.Where(t => t.Body!.Contains(text)) },
        { "StartsWith", "TypedItem.Title", (context, text) => context.Items.Where(t => t.Title!.StartsWith(text)) },
        { "one of several values", "TypedItem.Title", (context, text) => context.Items.Where(t => new[] { "a", text, "b" }.Contains(t.Title)) },
        { "one of several conditions", "TypedItem.Body", (context, text) => context.Items.Where(t => t.Title == "a" || t.Body == text) },
        { "a choice held", "TypedItem.Tags", (context, text) => context.Items.Where(t => t.Tags!.Contains(text)) },
        { "a choice not held", "TypedItem.Tags", (context, text) => context.Items.Where(t => !t.Tags!.Contains(text)) },
        { "one of several choices held", "TypedItem.Tags", (context, text) => context.Items.Where(t => t.Tags!.Any(tag => new[] { "a", text }.Contains(tag))) },
        { "a related item", "TypedEngagement.Title", (context, text) => context.Items.Where(t => t.Engagement!.Title == text) },
        { "one of several related items", "TypedEngagement.Title", (context, text) => context.Items.Where(t => t.Engagements!.Any(e => e.Title == text)) },
    };

    [Theory]
    [MemberData(nameof(Ways))]
    public async Task A_text_with_a_character_that_XML_cannot_hold_is_refused_by_property_and_code_and_nothing_is_sent(
        string way, string property, Func<TypedContext, string, IListQueryable<TypedItem>> query)
    {
        _ = way;
        var (gateway, _) = Typed.Fake();
        await using var context = Typed.Context(gateway);

        foreach (var (text, code) in new[]
        {
            ("Jane\0Doe", "U+0000"),
            ("Jane Doe\v", "U+000B"),
            ("\uFFFEJane Doe", "U+FFFE"),
            ("Jane Doe \uD83D", "U+D83D"), // The first half of an emoji, where the text was cut.
            ("\uDE00 Jane Doe", "U+DE00"),
            ("Jane \U0001F600\uD83D Doe", "U+D83D"),
        })
        {
            var planError = await Assert.ThrowsAsync<NotSupportedException>(() => query(context, text).ToQueryPlanAsync());
            var runError = await Assert.ThrowsAsync<NotSupportedException>(() => query(context, text).ToListAsync());

            Assert.Contains($"'{property}'", runError.Message);
            Assert.Contains(code + " ", runError.Message);
            Assert.Contains("No query can carry that character. Take it out of the text", runError.Message);
            Assert.DoesNotContain("Doe", runError.Message);
            Assert.Equal(runError.Message, planError.Message);
        }

        Assert.Empty(gateway.Requests);
    }

    /// <summary>UTF-8 has no half characters, so .NET would send another in its place, and the item would get a text that the application never set, without an error.</summary>
    [Theory]
    [InlineData("Title", "at the end")]
    [InlineData("Title", "at the start")]
    [InlineData("Title", "beside a whole one")]
    [InlineData("Body", "at the end")]
    [InlineData("Tags", "at the end")]
    public async Task Half_an_emoji_is_refused_by_a_save_too_by_property_and_code_and_nothing_is_sent(string property, string where)
    {
        // An attribute cannot hold one either.
        var (text, code) = where switch
        {
            "at the end" => ("Doe\uD83D", "U+D83D"),
            "at the start" => ("\uDE00Doe", "U+DE00"),
            _ => ("Doe \U0001F600\uD83D Doe", "U+D83D"),
        };
        var (gateway, items) = Typed.Fake();
        items.Row(1, ("Title", "Before"), ("owshiddenversion", 1));
        await using var context = Typed.Context(gateway);
        var item = await context.Items.SingleAsync();
        (item.Title, item.Body, item.Tags) = property switch
        {
            "Title" => (text, "a", ["b"]),
            "Body" => ("a", text, ["b"]),
            _ => ("a", "b", (string[])["c", text]),
        };
        context.Items.Update(item, i => new { i.Title, i.Body, i.Tags });

        var error = await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync());

        Assert.Equal((item, property), (error.Entity, error.PropertyName));
        Assert.Contains($"'TypedItem.{property}'", error.Message);
        Assert.Contains($"it has half of a character such as an emoji ({code}), as a text has that was cut in the middle of one. Take it out, or name the columns", error.Message);
        Assert.DoesNotContain("Doe", error.Message);
        Assert.Empty(gateway.WriteBatches);
    }

    /// <summary>JSON carries them, though a query cannot.</summary>
    [Fact]
    public async Task A_control_character_and_a_whole_emoji_are_saved_as_they_are()
    {
        var (gateway, items) = Typed.Fake();
        await using var context = Typed.Context(gateway);
        const string text = "a\u000Bb \U0001F600\uFFFE";

        context.Items.Add(new TypedItem { Title = text }, i => i.Title);
        await context.SaveChangesAsync();

        Assert.Equal(text, Assert.Single(items.Rows).Values["Title"]);
    }

    [Fact]
    public async Task The_error_does_not_quote_a_text_that_stands_in_the_filter_itself()
    {
        var (gateway, _) = Typed.Fake();
        await using var context = Typed.Context(gateway);

        var error = await Assert.ThrowsAsync<NotSupportedException>(() => context.Items.Where(t => t.Title == "Jane Doe\v").ToListAsync());

        Assert.DoesNotContain("Jane", error.Message);
    }

    [Fact]
    public async Task A_condition_that_a_guard_decides_against_is_not_refused()
    {
        var (gateway, _) = Typed.Fake();
        await using var context = Typed.Context(gateway);
        var (text, isSearch) = ("Jane Doe\v", false);

        await context.Items.Where(t => t.Quantity == 1 && (!isSearch || t.Title == text)).ToListAsync();

        Assert.DoesNotContain("Jane", Assert.Single(gateway.CamlRequests).ViewXml);
    }

    [Theory]
    [InlineData("a\tb")]
    [InlineData("a\nb")]
    [InlineData("a & b < c")]
    [InlineData("a \U0001F600")]
    public async Task A_text_with_a_character_that_XML_can_hold_is_sent_as_it_is(string text)
    {
        var (gateway, _) = Typed.Fake();
        await using var context = Typed.Context(gateway);

        await context.Items.Where(t => t.Title == text).ToListAsync();
        await context.Items.Where(t => t.Body!.Contains(text)).ToListAsync();
        await context.Items.Where(t => t.Tags!.Contains(text)).ToListAsync();

        Assert.Equal([text, text, text], gateway.CamlRequests.Select(request => XElement.Parse(request.ViewXml).Descendants("Value").Single().Value));
    }
}
