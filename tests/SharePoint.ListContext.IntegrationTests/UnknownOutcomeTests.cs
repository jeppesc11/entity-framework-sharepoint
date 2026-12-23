using Microsoft.Extensions.DependencyInjection;

namespace SharePoint.Lists.IntegrationTests;

/// <summary>
/// Unknown Outcomes, through Dev Proxy against the real gateway, on the hub's ItNotes List: a write batch
/// whose response never arrives is sent exactly once and its changes reported Unknown; a batch refused before SharePoint
/// did anything is retried after the Throttle Gate.
/// </summary>
[Collection(CrossSitesCollection.Name)]
public sealed class UnknownOutcomeTests : IAsyncLifetime
{
    private readonly CrossSites _sites;
    private readonly ITestOutputHelper _output;
    private readonly Tenant _tenant;

    public UnknownOutcomeTests(CrossSites sites, ITestOutputHelper output)
    {
        _sites = sites;
        _output = output;
        _tenant = new Tenant(output, Register);
    }

    public Task InitializeAsync() => Task.CompletedTask;

    public async Task DisposeAsync() => await _tenant.DisposeAsync();

    [DevProxyFact]
    public async Task A_write_batch_answered_with_504_is_sent_once_and_its_changes_are_Unknown_while_the_earlier_batch_is_saved()
    {
        var run = Run();
        var batches = new BatchLog();
        await using var proxy = await DevProxy.StartAsync("write-504.json", _output);
        await using var tenant = new Tenant(_output, services => { Register(services); proxy.Route(services, batches); });
        var notes = Notes(run, count: 101, marker: "devproxy-write-504");
        await using var context = tenant.Context<ItNotesContext>();
        notes.ForEach(context.Notes.Add);

        var error = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        Log(error, batches);
        Assert.Single(batches.Containing("devproxy-write-504"));
        Assert.Equal(
            Enumerable.Repeat(ChangeOutcome.Succeeded, 100).Append(ChangeOutcome.Unknown),
            error.Changes.Select(c => c.Outcome));
        Assert.Contains("504", error.InnerException!.Message);
        Assert.Equal(notes.Take(100).Select(n => n.Code), await CodesAsync(run));
        Assert.Contains("Unknown Outcome", (await Assert.ThrowsAsync<InvalidOperationException>(() => context.SaveChangesAsync())).Message);
        Assert.Single(batches.Containing("devproxy-write-504"));
    }

    [DevProxyFact]
    public async Task A_write_batch_whose_connection_drops_mid_request_is_sent_once_and_its_changes_are_Unknown()
    {
        var run = Run();
        var batches = new BatchLog();
        await using var proxy = await DevProxy.StartAsync("passthrough.json", _output);
        await using var tenant = new Tenant(_output, services => { Register(services); proxy.Route(services, batches); });
        var notes = Notes(run, count: 200, marker: "devproxy-write-drop");
        batches.OnSending = batch =>
        {
            if (batch.Body.Contains("devproxy-write-drop", StringComparison.Ordinal))
            {
                // Drop the connection while SharePoint works on the batch: half as long as the first batch took.
                var first = batches.All.First(b => b.Body.Contains(run, StringComparison.Ordinal));
                var halfway = (first.AnsweredAt!.Value - first.SentAt) / 2;
                _output.WriteLine($"Dropping the connection {halfway.TotalMilliseconds:F0} ms into the second batch.");
                _ = Task.Delay(halfway).ContinueWith(_ => proxy.Kill(), TaskScheduler.Default);
            }
        };
        await using var context = tenant.Context<ItNotesContext>();
        notes.ForEach(context.Notes.Add);

        var error = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        Log(error, batches);
        Assert.Single(batches.Containing("devproxy-write-drop"));
        Assert.Equal(
            Enumerable.Repeat(ChangeOutcome.Succeeded, 100).Concat(Enumerable.Repeat(ChangeOutcome.Unknown, 100)),
            error.Changes.Select(c => c.Outcome));

        // Whether SharePoint carried out the second batch is what is unknown: report it, never resend it.
        var codes = await CodesAsync(run);
        _output.WriteLine($"SharePoint created {codes.Count - 100} of the 100 items of the dropped batch.");
        Assert.Equal(notes.Take(100).Select(n => n.Code), codes.Take(100));
        Assert.InRange(codes.Count, 100, 200);
    }

    [DevProxyFact]
    public async Task A_write_batch_refused_with_429_waits_out_Retry_After_and_is_sent_again()
    {
        var run = Run();
        var batches = new BatchLog();
        await using var proxy = await DevProxy.StartAsync("write-429.json", _output);
        await using var tenant = new Tenant(_output, services => { Register(services); proxy.Route(services, batches); });
        var notes = Notes(run, count: 3, marker: "devproxy-write-429");
        await using var context = tenant.Context<ItNotesContext>();
        notes.ForEach(context.Notes.Add);

        Assert.Equal(3, await context.SaveChangesAsync());

        var sent = batches.Containing("devproxy-write-429");
        foreach (var batch in sent)
        {
            _output.WriteLine(batch.ToString());
        }

        Assert.Equal(["429", "200"], sent.Select(b => b.Answer));
        Assert.True(sent[1].SentAt - sent[0].AnsweredAt!.Value >= TimeSpan.FromSeconds(2.5), "the resend must wait out Retry-After: 3");
        Assert.Equal(notes.Select(n => n.Code), await CodesAsync(run));
    }

    private void Register(IServiceCollection services) =>
        services.AddListContext<ItNotesContext>(options => options.BindSiteRole("Hub", _sites.Hub));

    private static string Run() => Guid.NewGuid().ToString("N")[..8];

    /// <summary><paramref name="count"/> notes; the last carries <paramref name="marker"/>, which Dev Proxy matches in its batch.</summary>
    private static List<ItNote> Notes(string run, int count, string marker) =>
        Enumerable.Range(1, count)
            .Select(i => new ItNote { Title = i == count ? marker : $"Note {i}", Code = $"{run}-{i:D3}", Amount = i })
            .ToList();

    /// <summary>The codes of the run's notes in SharePoint, in item order, read without the proxy.</summary>
    private async Task<List<string?>> CodesAsync(string run)
    {
        await using var reader = _tenant.Context<ItNotesContext>();
        return (await reader.Notes.Where(n => n.Code!.StartsWith(run)).ToListAsync()).OrderBy(n => n.Id).Select(n => n.Code).ToList();
    }

    private void Log(SaveChangesException error, BatchLog batches)
    {
        _output.WriteLine(error.InnerException?.ToString() ?? "(no inner exception)");
        foreach (var batch in batches.All)
        {
            _output.WriteLine(batch.ToString());
        }
    }
}
