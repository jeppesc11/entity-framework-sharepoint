using System.Linq.Expressions;
using static SharePoint.Lists.Tests.Relations;

namespace SharePoint.Lists.Tests;

/// <summary>
/// A query inside a Select, which Entity Framework has the database run for each item. Here the Select runs in memory, where nothing waits for a query. So it is refused before
/// anything is sent, and not once there is an item to run it for.
/// </summary>
public sealed class QueryInSelectTests
{
    [Theory]
    [InlineData("first", "'Note'", "context.Notes.Where(n => ")]
    [InlineData("any", "'Note'", "context.Notes")]
    [InlineData("count", "'Note'", "context.Notes")]
    [InlineData("in a list", "'Note'", "context.Notes.Where(n => ")]
    [InlineData("in a text", "'Note'", "context.Notes.Select(n => n.Title)")]
    [InlineData("of a variable", "'NoteComment'", "query")]
    [InlineData("of a variable of .NET's type", "'Note'", "notes")]
    [InlineData("in a lambda", "'Note'", "context.Notes")]
    public async Task A_query_that_a_Select_runs_for_each_item_is_refused_before_anything_is_sent(string how, string of, string code)
    {
        var (gateway, _) = Notes.Fake();
        await using var context = Notes.Context(gateway);
        var query = context.Comments.Where(c => c.Title != null);
        IQueryable<Note> notes = context.Notes;
        Expression<Func<NoteComment, object?>> selector = how switch
        {
            "first" => c => new { c.Title, Note = context.Notes.Where(n => n.Id == c.NoteId).Select(n => n.Title).FirstOrDefault() },
            "any" => c => Enumerable.Any(context.Notes, n => n.Id == c.NoteId),
            "count" => c => Queryable.Count(context.Notes, n => n.Id == c.NoteId),
            "in a list" => c => context.Notes.Where(n => n.Id == c.NoteId).ToList(),
            "in a text" => c => string.Join(", ", context.Notes.Select(n => n.Title)),
            "of a variable" => c => query.OrderBy(other => other.Id).First().Title,
            "of a variable of .NET's type" => c => notes.Where(n => n.Id == c.NoteId).Count(),
            _ => c => new[] { c.NoteId }.Select(id => context.Notes.Single(n => n.Id == id)),
        };

        var error = await Assert.ThrowsAsync<NotSupportedException>(() => context.Comments.Select(selector).ToListAsync());

        Assert.StartsWith($"The projection runs a query on {of} for each item, in '", error.Message, StringComparison.Ordinal);
        Assert.Contains(code, error.Message);
        Assert.Contains("A query cannot hold another. Follow a relationship, as in o.Customer!.City, or read both Lists", error.Message);
        Assert.Empty(gateway.Requests);
    }

    private sealed class Held
    {
        public IQueryable<string> Texts { get; } = new[] { "a" }.AsQueryable();
        public Expression<Func<NoteComment, bool>> IsShort { get; } = c => c.Title!.Length < 3;
        public HashSet<Note> Notes { get; } = [];
    }

    /// <summary>What a variable gives is looked at before the query runs, and a condition may keep the selector from ever coming to it.</summary>
    [Fact]
    public async Task What_a_condition_keeps_the_selector_from_is_no_query()
    {
        var (gateway, _) = Notes.Fake();
        gateway.ListAt("Lists/NoteComments").Row(7, ("Title", "Four"), ("CommentNote", NoLookup()));
        await using var context = Notes.Context(gateway);
        Held? none = null;

        Assert.Equal(0, Assert.Single(await context.Comments.Select(c => none != null ? none.Texts.Count() : 0).ToListAsync()));
        Assert.False(Assert.Single(await context.Comments.Select(c => none != null && none.Notes.Contains(c.Note!)).ToListAsync()));
        Assert.Equal(0, Assert.Single(await context.Comments.Select(c => none != null ? new[] { c }.AsQueryable().Count(none.IsShort) : 0).ToListAsync()));
    }

    /// <summary>The caller waits for these, or runs them.</summary>
    [Fact]
    public async Task A_query_that_a_Select_only_starts_or_gives_is_not_run_in_it()
    {
        var (gateway, notes) = Notes.Fake();
        notes.Row(1, ("Title", "Chairs"));
        gateway.ListAt("Lists/NoteComments").Row(7, ("Title", "Four"), ("CommentNote", Lookup(1)));
        await using var context = Notes.Context(gateway);

        var started = await context.Comments.Select(c => context.Notes.Where(n => n.Id == c.NoteId).ToListAsync(default)).ToListAsync();
        var given = await context.Comments.Select(c => new { Notes = context.Notes.Where(n => n.Id == c.NoteId) }).ToListAsync();

        Assert.Equal("Chairs", Assert.Single(await Assert.Single(started)).Title);
        Assert.Equal("Chairs", Assert.Single(await Assert.Single(given).Notes.ToListAsync()).Title);
    }
}
