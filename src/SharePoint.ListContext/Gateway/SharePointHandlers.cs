using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Http;
using Microsoft.Extensions.Logging;
using Microsoft.Extensions.Options;
using PnP.Core.Services;

namespace SharePoint.Lists.Gateway;

/// <summary>
/// Adds the library's handlers to PnP.Core's SharePoint HTTP client, the one the List Context sends through
/// (named by <c>AddHttpClient&lt;SharePointRestClient&gt;()</c>), innermost: options post-configuration runs after
/// every configuration, so they land inside PnP.Core's retry handler whether <c>AddPnPCore</c> was called before
/// <c>AddListContext</c> or after it. Registered once, however many List Contexts are added. The
/// <see cref="WholeAnswerHandler"/> comes first, around the others, so that they know of a refusal as soon as its status has come:
/// inside them, a write batch refused with a 429 whose text never comes would have an Unknown Outcome. Then comes the
/// <see cref="ThrottleGateHandler"/>, and then the <see cref="WriteGuardHandler"/>, inside the gate, so it sees each
/// attempt that actually leaves: outside it, a write batch given up while it waits at the gate would count as sent, and its
/// changes would have an Unknown Outcome. Last comes the <see cref="TermCollectionHandler"/>, which makes a multi-value managed
/// metadata column readable to PnP.Core.
/// </summary>
internal sealed class SharePointHandlers(ThrottleGate gate) : IPostConfigureOptions<HttpClientFactoryOptions>
{
    public void PostConfigure(string? name, HttpClientFactoryOptions options)
    {
        if (name == nameof(SharePointRestClient))
        {
            options.HttpMessageHandlerBuilderActions.Add(builder =>
            {
                // Asked for only now: a logger that sends its log over HTTP may itself need the HTTP clients to be made.
                var logger = builder.Services.GetRequiredService<ILoggerFactory>().CreateLogger(ListContext.ThrottlingLogCategory);
                builder.AdditionalHandlers.Add(new WholeAnswerHandler());
                builder.AdditionalHandlers.Add(new ThrottleGateHandler(gate, logger));
                builder.AdditionalHandlers.Add(new WriteGuardHandler());
                builder.AdditionalHandlers.Add(new TermCollectionHandler());
            });
        }
    }
}
