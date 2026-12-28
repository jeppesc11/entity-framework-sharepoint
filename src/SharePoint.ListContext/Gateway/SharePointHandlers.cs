using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Http;
using Microsoft.Extensions.Logging;
using Microsoft.Extensions.Options;
using PnP.Core.Services;

namespace SharePoint.Lists.Gateway;

/// <summary>
/// Adds the library's handlers to PnP.Core's SharePoint HTTP client, the one the List Context sends through
/// (named by <c>AddHttpClient&lt;SharePointRestClient&gt;()</c>). Options post-configuration runs after
/// every configuration, so they land around PnP.Core's retry handler and inside it whether <c>AddPnPCore</c> was called before
/// <c>AddListContext</c> or after it. Registered once, however many List Contexts are added. The
/// <see cref="GivingUpHandler"/> goes around all others, since a refused request waits in PnP.Core's retry handler, and that wait can only be ended from
/// outside. The rest go innermost. The <see cref="WholeAnswerHandler"/> comes first, around the others, so that they know of a refusal as soon as its status has come:
/// inside them, a write batch refused with a 429 whose text never comes would have an Unknown Outcome. Then comes the
/// <see cref="ThrottleGateHandler"/>, and then the <see cref="WriteGuardHandler"/>, inside the gate, so it sees each
/// attempt that actually leaves: outside it, a write batch given up while it waits at the gate would count as sent, and its
/// changes would have an Unknown Outcome. Last comes the <see cref="QueryAnswerHandler"/>, which changes what PnP.Core
/// would read wrong in the answer to a query. Around PnP.Core's retry handler, and around the application's own, a <see cref="ComesToHandler"/> notes how far a request has come.
/// </summary>
/// <remarks>
/// Before that, it takes off every resilience handler that the application has put on this client, or on all its clients, as the service defaults of .NET Aspire do.
/// Such a handler sits around PnP.Core's own retry handler, and gives up what PnP.Core and the Throttle Gate would still wait for. A save that is cut off so has an
/// Unknown Outcome (ADR 0001).
/// </remarks>
internal sealed class SharePointHandlers(ThrottleGate gate) : IPostConfigureOptions<HttpClientFactoryOptions>
{
    public void PostConfigure(string? name, HttpClientFactoryOptions options)
    {
        if (name == nameof(SharePointRestClient))
        {
            options.HttpMessageHandlerBuilderActions.Add(builder =>
            {
                foreach (var unwanted in builder.AdditionalHandlers.Where(handler => IsResilienceHandler(handler.GetType())).ToList())
                {
                    builder.AdditionalHandlers.Remove(unwanted);
                }

                // In a version of PnP.Core that has no handler of this name, one that never leaves is said to be held back by PnP.Core.
                if (builder.AdditionalHandlers.FirstOrDefault(handler => handler.GetType().Name == "SharePointRestRetryHandler") is { } retries)
                {
                    var at = builder.AdditionalHandlers.IndexOf(retries);
                    builder.AdditionalHandlers.Insert(at + 1, new ComesToHandler(theApplication: true));
                    builder.AdditionalHandlers.Insert(at, new ComesToHandler(theApplication: false));
                    builder.AdditionalHandlers.Insert(0, new ComesToHandler(theApplication: true));
                }

                var limit = new TimeLimit(builder.Services.GetRequiredService<IOptions<PnPGlobalSettingsOptions>>().Value.HttpTimeout);
                builder.AdditionalHandlers.Insert(0, new GivingUpHandler(gate, limit));

                // Asked for only now: a logger that sends its log over HTTP may itself need the HTTP clients to be made.
                var logger = builder.Services.GetRequiredService<ILoggerFactory>().CreateLogger(ListContext.ThrottlingLogCategory);
                builder.AdditionalHandlers.Add(new WholeAnswerHandler());
                builder.AdditionalHandlers.Add(new ThrottleGateHandler(gate, logger));
                builder.AdditionalHandlers.Add(new WriteGuardHandler(limit));
                builder.AdditionalHandlers.Add(new QueryAnswerHandler());
            });
        }
    }

    /// <summary>
    /// Whether this is the type that all handlers of <c>Microsoft.Extensions.Http.Resilience</c> have, or one that derives from it. The library does not refer to that
    /// package, so it goes by the name. Before version 8.2 of the package, the type was in another namespace.
    /// </summary>
    private static bool IsResilienceHandler(Type? type) =>
        type is not null &&
        (type.FullName is "Microsoft.Extensions.Http.Resilience.ResilienceHandler" or "Microsoft.Extensions.Http.Resilience.Internal.ResilienceHandler" ||
         IsResilienceHandler(type.BaseType));
}
