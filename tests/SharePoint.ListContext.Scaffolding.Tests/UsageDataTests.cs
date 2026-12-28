#if !ANOTHER_PNP_CORE // From 1.20 on PnP.Core sends none, and does not bring along what this reads it with.
using System.Diagnostics;
using System.Net;
using System.Reflection;
using System.Text;
using System.Text.Json.Nodes;
using System.Text.RegularExpressions;
using Microsoft.ApplicationInsights;
using Microsoft.ApplicationInsights.Channel;
using Microsoft.ApplicationInsights.Extensibility;
using Microsoft.ApplicationInsights.Extensibility.Implementation;
using Microsoft.Extensions.DependencyInjection;
using PnP.Core.Model.SharePoint;
using PnP.Core.Services;
using PnP.Core.Services.Builder.Configuration;
using SharePoint.Lists.Tests;

namespace SharePoint.Lists.Scaffolding.Tests;

/// <summary>
/// What the guide to signing in says of the usage data that PnP.Core sends to its makers, unless an application turns it off. PnP.Core has one client for it, for the
/// whole process, which it lets nobody replace: hence the reflection. Every other test has the usage data turned off.
/// </summary>
public sealed class UsageDataTests
{
    private static readonly Guid Tenant = new("0a1b2c3d-1111-2222-3333-444455556666");

    [Fact]
    public async Task It_has_what_the_guide_to_signing_in_says_and_nothing_from_a_List()
    {
        var kept = new KeptChannel();
        SendTo(kept);
        await using var sharePoint = HttpSharePoint.ForListContexts(services => services.Configure<PnPCoreOptions>(options =>
        {
            options.DisableTelemetry = false;
            options.AADTenantId = Tenant; // Otherwise PnP.Core asks SharePoint for it.
        }));
        sharePoint.Answer = _ => (HttpStatusCode.OK, HttpSharePoint.ListOf(Guid.NewGuid(), new("Title", FieldType.Text), new("Amount", FieldType.Number)));

        // As in an application that traces. Another test that does so at the same moment then makes no difference.
        using var trace = new Activity("a web request").Start();
        await using var context = sharePoint.CreateListContext();
        await context.Notes.Where(note => note.Title == "Nobody else's business").ToListAsync();

        var sent = kept.Sent.Select(json => JsonNode.Parse(json)!).ToList();
        Assert.Contains(sent, item => Data(item)["Operation"]?.GetValue<string>() == "LoadItemsByCamlQueryViaCsom");
        Assert.All(sent, item =>
        {
            Assert.Equal(["data", "name", "tags", "time"], NamesIn(item.AsObject()));
            Assert.Equal(["ai.cloud.roleInstance", "ai.internal.sdkVersion", "ai.operation.id", "ai.operation.parentId"], NamesIn(item["tags"]!.AsObject()));
            Assert.Equal(trace.TraceId.ToHexString(), item["tags"]!["ai.operation.id"]!.GetValue<string>());
            Assert.Matches($@"(?i)^{Regex.Escape(Environment.MachineName)}(\..+)?$", item["tags"]!["ai.cloud.roleInstance"]!.GetValue<string>()); // On macOS the domain is "local".
            Assert.Equal(Tenant.ToString(), Data(item)["AADTenantId"]!.GetValue<string>());
        });
        Assert.Equal(
            [
                "AADTenantId", "ApiMethod", "ApiType", "GraphAlwaysUseBeta", "GraphCanUseBeta", "GraphFirst", // The Graph ones are settings of PnP.Core.
                "Model", "OS", "Operation", "PnPCoreSDKVersion",
            ],
            sent.SelectMany(item => NamesIn(Data(item))).Distinct().Order(StringComparer.Ordinal));
        Assert.All(["contoso", "Notes", "Title", "Nobody"], secret => Assert.All(kept.Sent, json => Assert.DoesNotContain(secret, json)));

        var guide = Assert.Single(Guides.Prose(Guides.SigningIn).Split("\n- "), part => part.StartsWith("`options.DisableTelemetry = true`", StringComparison.Ordinal));
        Assert.All(
            ["the tenant's id", "the computer's name and network domain", "the operating system", "PnP.Core's version", "the kind of each call", "the id of [the trace]", "nothing from a List"],
            words => Assert.Contains(words, Regex.Replace(guide, @"\s+", " ")));

        static JsonObject Data(JsonNode item) => item["data"]!["baseData"]!["properties"]!.AsObject();
        static IEnumerable<string> NamesIn(JsonObject json) => json.Select(property => property.Key).Order(StringComparer.Ordinal);
    }

    private static void SendTo(ITelemetryChannel channel)
    {
        var factory = typeof(PnPContext).Assembly.GetType("PnP.Core.Services.TelemetryClientFactory", throwOnError: true)!;
        var configuration = TelemetryConfiguration.CreateDefault();
        configuration.TelemetryChannel = channel;
        Field("telemetryConfiguration").SetValue(null, configuration);
        Field("telemetryClient").SetValue(null, new TelemetryClient(configuration));

        FieldInfo Field(string name) =>
            factory.GetField(name, BindingFlags.NonPublic | BindingFlags.Static) ?? throw new InvalidOperationException($"PnP.Core has no {name} any more.");
    }

    /// <summary>Keeps what is sent, as it would have been sent.</summary>
    private sealed class KeptChannel : ITelemetryChannel
    {
        private readonly List<string> _sent = [];

        public IReadOnlyList<string> Sent
        {
            get
            {
                lock (_sent)
                {
                    return [.. _sent];
                }
            }
        }

        public bool? DeveloperMode { get; set; }

        public string EndpointAddress { get; set; } = "";

        public void Send(ITelemetry item)
        {
            lock (_sent)
            {
                _sent.Add(Encoding.UTF8.GetString(JsonSerializer.Serialize([item], compress: false)));
            }
        }

        public void Flush()
        {
        }

        public void Dispose()
        {
        }
    }
}
#endif
