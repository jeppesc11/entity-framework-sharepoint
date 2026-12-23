using System.Collections.Concurrent;
using System.Diagnostics;
using System.Net;
using System.Net.Sockets;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Http;
using PnP.Core.Services;

namespace SharePoint.Lists.IntegrationTests;

/// <summary>
/// A tenant test that runs through Dev Proxy (3.3), which a test starts itself with one of the configs in
/// <c>DevProxy/</c>. Skipped unless <c>LISTCONTEXT_TENANT_TESTS=1</c> and Dev Proxy is installed.
/// </summary>
public sealed class DevProxyFactAttribute : FactAttribute
{
    public DevProxyFactAttribute()
    {
        if (Environment.GetEnvironmentVariable(TenantFactAttribute.Variable) != "1")
        {
            Skip = $"Runs against a real tenant through Dev Proxy; set {TenantFactAttribute.Variable}=1 to run it.";
        }
        else if (DevProxy.Executable is null)
        {
            Skip = $"Dev Proxy is not installed at {DevProxy.DefaultExecutable}; set DEVPROXY_PATH to its devproxy.exe.";
        }
    }
}

/// <summary>
/// A Dev Proxy process on free ports, for the services of one test only: <see cref="Route"/> sends PnP.Core's SharePoint
/// client through it, so other tests and token requests do not go through it. Killing it drops every connection through
/// it, which is how a connection is dropped mid-request.
/// </summary>
public sealed class DevProxy : IAsyncDisposable
{
    public static readonly string DefaultExecutable = Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Programs", "Dev Proxy", "devproxy.exe");

    private readonly Process _process;
    private readonly ITestOutputHelper _output;

    private DevProxy(Process process, int port, ITestOutputHelper output)
    {
        _process = process;
        _output = output;
        Address = new Uri($"http://127.0.0.1:{port}");
    }

    /// <summary>devproxy.exe: <c>DEVPROXY_PATH</c>, or the default per-user install; <c>null</c> when neither exists.</summary>
    public static string? Executable =>
        Environment.GetEnvironmentVariable("DEVPROXY_PATH") is { Length: > 0 } path ? path
        : File.Exists(DefaultExecutable) ? DefaultExecutable
        : null;

    public Uri Address { get; }

    /// <summary>Starts Dev Proxy with <c>DevProxy/<paramref name="config"/></c> and waits until it accepts connections.</summary>
    public static async Task<DevProxy> StartAsync(string config, ITestOutputHelper output)
    {
        var folder = Path.Combine(AppContext.BaseDirectory, "DevProxy");
        int port = FreePort(), apiPort = FreePort();
        var start = new ProcessStartInfo(Executable!)
        {
            WorkingDirectory = folder,
            RedirectStandardOutput = true,
            RedirectStandardError = true,
            UseShellExecute = false,
            CreateNoWindow = true,
        };
        foreach (var argument in new[]
                 {
                     "--config-file", Path.Combine(folder, config), "--port", $"{port}", "--api-port", $"{apiPort}",
                     "--as-system-proxy", "false", "--no-first-run", "--no-watch", "--no-color",
                 })
        {
            start.ArgumentList.Add(argument);
        }

        var process = Process.Start(start)!;
        var proxy = new DevProxy(process, port, output);
        process.OutputDataReceived += (_, line) => proxy.Log(line.Data);
        process.ErrorDataReceived += (_, line) => proxy.Log(line.Data);
        process.BeginOutputReadLine();
        process.BeginErrorReadLine();

        var deadline = DateTime.UtcNow.AddSeconds(60);
        while (true)
        {
            if (process.HasExited)
            {
                throw new InvalidOperationException($"Dev Proxy exited with {process.ExitCode} before listening on port {port}.");
            }

            try
            {
                using var client = new TcpClient();
                await client.ConnectAsync(IPAddress.Loopback, port);
                return proxy;
            }
            catch (SocketException) when (DateTime.UtcNow < deadline)
            {
                await Task.Delay(250);
            }
        }
    }

    /// <summary>Kills the proxy: every connection through it drops.</summary>
    public void Kill()
    {
        if (!_process.HasExited)
        {
            _process.Kill(entireProcessTree: true);
        }
    }

    /// <summary>
    /// Sends PnP.Core's SharePoint client through the proxy, and records every <c>$batch</c> it sends in
    /// <paramref name="batches"/>, innermost, so each resend is recorded.
    /// </summary>
    public void Route(IServiceCollection services, BatchLog batches)
    {
        services.AddHttpClient(nameof(SharePointRestClient)).ConfigurePrimaryHttpMessageHandler(() => new HttpClientHandler
        {
            // As PnP.Core configures it, plus the proxy.
            UseCookies = false,
            AutomaticDecompression = DecompressionMethods.All,
            Proxy = new WebProxy(Address),
            UseProxy = true,
        });
        services.PostConfigure<HttpClientFactoryOptions>(
            nameof(SharePointRestClient),
            options => options.HttpMessageHandlerBuilderActions.Add(builder => builder.AdditionalHandlers.Add(new BatchRecorder(batches))));
    }

    public async ValueTask DisposeAsync()
    {
        Kill();
        await _process.WaitForExitAsync();
        _process.Dispose();
    }

    private void Log(string? line)
    {
        if (string.IsNullOrWhiteSpace(line))
        {
            return;
        }

        try
        {
            _output.WriteLine($"[devproxy] {line}");
        }
        catch (InvalidOperationException)
        {
            // The test has finished; its output is closed.
        }
    }

    private static int FreePort()
    {
        using var listener = new TcpListener(IPAddress.Loopback, 0);
        listener.Start();
        return ((IPEndPoint)listener.LocalEndpoint).Port;
    }

    private sealed class BatchRecorder(BatchLog batches) : DelegatingHandler
    {
        protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
        {
            if (request.Method != HttpMethod.Post || request.RequestUri?.AbsolutePath.EndsWith("/_api/$batch", StringComparison.Ordinal) != true)
            {
                return await base.SendAsync(request, cancellationToken);
            }

            var body = request.Content is null ? "" : await request.Content.ReadAsStringAsync(cancellationToken);
            var sent = new SentBatch(body, DateTimeOffset.UtcNow);
            batches.Add(sent);
            try
            {
                var response = await base.SendAsync(request, cancellationToken);
                sent.Answered(DateTimeOffset.UtcNow, $"{(int)response.StatusCode}");
                return response;
            }
            catch (Exception error)
            {
                sent.Answered(DateTimeOffset.UtcNow, $"{error.GetType().Name}: {error.Message}");
                throw;
            }
        }
    }
}

/// <summary>Every <c>$batch</c> PnP.Core sent, each resend included, in order.</summary>
public sealed class BatchLog
{
    private readonly ConcurrentQueue<SentBatch> _batches = new();

    /// <summary>Called with each batch as it is sent, e.g. to drop the connection while it is in flight.</summary>
    public Action<SentBatch>? OnSending { get; set; }

    public IReadOnlyList<SentBatch> All => _batches.ToList();

    /// <summary>The batches whose body contains <paramref name="marker"/>.</summary>
    public IReadOnlyList<SentBatch> Containing(string marker) => _batches.Where(b => b.Body.Contains(marker, StringComparison.Ordinal)).ToList();

    internal void Add(SentBatch batch)
    {
        _batches.Enqueue(batch);
        OnSending?.Invoke(batch);
    }
}

public sealed class SentBatch(string body, DateTimeOffset sentAt)
{
    public string Body { get; } = body;

    public DateTimeOffset SentAt { get; } = sentAt;

    public DateTimeOffset? AnsweredAt { get; private set; }

    /// <summary>The status code, or the error, it was answered with.</summary>
    public string? Answer { get; private set; }

    internal void Answered(DateTimeOffset at, string answer)
    {
        AnsweredAt = at;
        Answer = answer;
    }

    public override string ToString() => $"$batch sent {SentAt:HH:mm:ss.fff}, answered {AnsweredAt:HH:mm:ss.fff}: {Answer}";
}
