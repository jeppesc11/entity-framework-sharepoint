namespace SharePoint.Lists.Benchmarks;

/// <summary>Counts the HTTP requests PnP.Core sends, through every HttpClient it gets from IHttpClientFactory.</summary>
public sealed class RequestCounter : DelegatingHandler
{
    private static int _count;

    public static int Count => Volatile.Read(ref _count);

    /// <summary>Set LISTCONTEXT_TRACE_REQUESTS=1 to print every request PnP.Core sends.</summary>
    private static readonly bool Trace = Environment.GetEnvironmentVariable("LISTCONTEXT_TRACE_REQUESTS") == "1";

    protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
    {
        Interlocked.Increment(ref _count);
        if (Trace)
        {
            var body = request.Content is null ? "" : await request.Content.ReadAsStringAsync(cancellationToken);
            Console.WriteLine($"  [request] {request.Method} {request.RequestUri?.PathAndQuery}");
            if (body.Length > 0)
            {
                Console.WriteLine($"            {(body.Length > 600 ? body[..600] + "…" : body).ReplaceLineEndings(" ")}");
            }
        }

        return await base.SendAsync(request, cancellationToken);
    }
}
