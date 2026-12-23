namespace SharePoint.Lists.Tests;

/// <summary><c>AddRange</c>, <c>UpdateRange</c> and <c>RemoveRange</c>: each registers what its single form does, in order.</summary>
public sealed class RangeTests
{
    [Fact]
    public async Task AddRange_creates_every_item_in_order_and_gives_each_Entity_its_id()
    {
        var (gateway, list) = Notes.Fake();
        await using var context = Notes.Context(gateway);
        var notes = Enumerable.Range(1, 3).Select(i => new Note { Title = $"Note {i}" }).ToList();

        context.Notes.AddRange(notes);
        Assert.Empty(gateway.WriteBatches);
        Assert.Equal(3, await context.SaveChangesAsync());

        Assert.Equal(["Note 1", "Note 2", "Note 3"], list.Rows.Select(r => r.Values["Title"]));
        Assert.Equal([1, 2, 3], notes.Select(n => n.Id));
        Assert.Single(gateway.WriteBatches);
    }

    [Fact]
    public async Task UpdateRange_writes_every_column_or_only_those_it_names()
    {
        var (gateway, _) = Notes.Fake();
        await using var context = Notes.Context(gateway);
        List<Note> notes = [new() { Title = "A", Amount = 1 }, new() { Title = "B", Amount = 2 }];
        context.Notes.AddRange(notes);
        await context.SaveChangesAsync();

        context.Notes.UpdateRange(notes);
        await context.SaveChangesAsync();
        context.Notes.UpdateRange(notes, n => n.Amount);
        await context.SaveChangesAsync();

        Assert.Equal(
            ["""{"Title":"A","Amount":1}""", """{"Title":"B","Amount":2}""", """{"Amount":1}""", """{"Amount":2}"""],
            gateway.WriteBatches.Skip(1).SelectMany(b => b.Requests).Select(r => r.Body));
    }

    [Theory]
    [InlineData(false, ChangeKind.Recycle)]
    [InlineData(true, ChangeKind.Delete)]
    public async Task RemoveRange_recycles_unless_told_to_delete_permanently(bool permanently, ChangeKind expected)
    {
        var (gateway, list) = Notes.Fake();
        await using var context = Notes.Context(gateway);
        List<Note> notes = [new() { Title = "A" }, new() { Title = "B" }];
        context.Notes.AddRange(notes);
        await context.SaveChangesAsync();

        context.Notes.RemoveRange(notes, permanently);
        await context.SaveChangesAsync();

        Assert.Empty(list.Rows);
        Assert.Equal([$"{expected}", $"{expected}"], gateway.WriteBatches.Last().Requests.Select(r => r.GetType().Name));
    }

    [Fact]
    public async Task A_null_among_the_Entities_or_a_column_that_is_not_mapped_registers_none_of_them()
    {
        var (gateway, _) = Notes.Fake();
        await using var context = Notes.Context(gateway);
        Note[] notes = [new() { Title = "A" }, null!];

        Assert.Throws<ArgumentNullException>(() => context.Notes.AddRange(null!));
        Assert.Throws<ArgumentException>(() => context.Notes.AddRange(notes));
        Assert.Throws<ArgumentException>(() => context.Notes.UpdateRange(notes));
        Assert.Throws<ArgumentException>(() => context.Notes.RemoveRange(notes));
        Assert.Throws<ArgumentException>(() => context.Notes.UpdateRange([new Note { Id = 1 }], n => n.Id));

        Assert.Equal(0, await context.SaveChangesAsync());
        Assert.Empty(gateway.Requests);
    }

    [Fact]
    public async Task No_Entities_register_nothing()
    {
        var (gateway, _) = Notes.Fake();
        await using var context = Notes.Context(gateway);

        context.Notes.AddRange([]);
        context.Notes.UpdateRange([]);
        context.Notes.RemoveRange([]);

        Assert.Equal(0, await context.SaveChangesAsync());
    }

    [Fact]
    public async Task The_Entities_of_a_query_that_is_enumerated_once_are_all_registered()
    {
        var (gateway, _) = Notes.Fake();
        await using var context = Notes.Context(gateway);
        var made = 0;

        context.Notes.AddRange(Enumerable.Range(1, 3).Select(i => new Note { Title = $"{++made}" }));
        await context.SaveChangesAsync();

        Assert.Equal(3, made);
    }
}
