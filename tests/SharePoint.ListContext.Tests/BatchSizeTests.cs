using SharePoint.Lists.Gateway;

namespace SharePoint.Lists.Tests;

/// <summary>
/// SharePoint takes no request over 2 MB. It carries out a batch while it reads it, so one that is too big is
/// refused after part of it is done: a save never sends one.
/// </summary>
public sealed class BatchSizeTests
{
    private const int Limit = 2 * 1024 * 1024;

    [Fact]
    public async Task Changes_that_together_are_too_big_for_one_request_are_sent_in_more_batches_in_registration_order()
    {
        var (gateway, _) = Notes.Fake();
        await using var context = Notes.Context(gateway);
        var notes = Enumerable.Range(0, 100).Select(i => new Note { Title = $"{i:000}{new string('a', 60 * 1024)}" }).ToList();
        notes.ForEach(context.Notes.Add);

        Assert.Equal(100, await context.SaveChangesAsync());

        var batches = gateway.WriteBatches.ToList();
        Assert.InRange(batches.Count, 4, 6);
        Assert.All(batches, batch => Assert.InRange(batch.Requests.Sum(r => r.Body!.Length), 1, Limit - (100 * 1024)));
        Assert.Equal(Enumerable.Range(1, 100), notes.Select(n => n.Id));
        Assert.Equal(notes.Select(n => n.Title![..3]), batches.SelectMany(b => b.Requests).Select(r => r.Body!.Split('"')[3][..3]));
    }

    [Fact]
    public async Task Letters_count_as_the_characters_they_are_sent_as()
    {
        // JSON writes æ as \u00e6: six characters for one.
        var (gateway, _) = Notes.Fake();
        await using var context = Notes.Context(gateway);
        for (var i = 0; i < 10; i++)
        {
            context.Notes.Add(new Note { Title = new string('æ', 60 * 1024) });
        }

        await context.SaveChangesAsync();

        Assert.All(gateway.WriteBatches, batch => Assert.InRange(batch.Requests.Sum(r => r.Body!.Length), 1, Limit - (100 * 1024)));
        Assert.Equal(2, gateway.WriteBatches.Count());
    }

    /// <summary>The addresses and headers of a hundred small changes come to more than their values.</summary>
    [Fact]
    public async Task What_each_change_takes_besides_its_values_counts_too()
    {
        var (gateway, _) = Notes.Fake();
        await using var context = Notes.Context(gateway);
        context.Notes.Add(new Note { Title = new string('a', 1_850_000) });
        context.Notes.AddRange(Enumerable.Range(1, 99).Select(_ => new Note { Title = "small" }));

        await context.SaveChangesAsync();

        Assert.InRange(gateway.WriteBatches.SelectMany(batch => batch.Requests).Sum(request => request.Body!.Length), 1_850_000, 1_860_000);
        Assert.Equal(2, gateway.WriteBatches.Count());
    }

    [Fact]
    public async Task A_change_too_big_for_any_request_is_sent_alone_so_its_refusal_says_nothing_about_the_others()
    {
        var (gateway, _) = Notes.Fake();
        await using var context = Notes.Context(gateway);
        context.Notes.Add(new Note { Title = "before" });
        context.Notes.Add(new Note { Title = new string('a', Limit + 1) });
        context.Notes.Add(new Note { Title = "after" });

        await context.SaveChangesAsync();

        Assert.Equal([1, 1, 1], gateway.WriteBatches.Select(b => b.Requests.Count));
    }

    /// <summary>
    /// The gateway fails every change of a batch refused as a whole only when SharePoint did nothing; for any other answer it
    /// throws, and they have an Unknown Outcome.
    /// </summary>
    [Theory]
    [InlineData(401, 100, true)]
    [InlineData(403, 100, true)]
    [InlineData(404, 100, true)]
    [InlineData(400, 100, false)] // Too big, or not understood from some request on: the ones before it are done.
    [InlineData(413, 100, false)]
    [InlineData(408, 100, false)]
    [InlineData(400, 1, true)] // There is no request before the one that was refused.
    [InlineData(413, 1, true)]
    [InlineData(408, 1, false)] // SharePoint gave up waiting, whatever it had done.
    [InlineData(500, 1, false)]
    public void A_batch_refused_as_a_whole_did_nothing_only_when_SharePoint_refuses_it_before_carrying_it_out(int status, int requests, bool nothingDone)
    {
        Assert.Equal(nothingDone, PnPCoreWriteBatch.DidNothing(status, requests));
    }
}
