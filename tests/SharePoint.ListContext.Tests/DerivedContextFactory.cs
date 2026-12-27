using Microsoft.Extensions.Logging;
using Microsoft.Extensions.Options;
using PnP.Core.Services;

namespace SharePoint.Lists.Tests;

/// <summary>A factory of the application's own, which could open each context in a way of its own, such as for one user.</summary>
internal sealed class DerivedContextFactory(
    ILogger<PnPContext> logger,
    SharePointRestClient sharePointRestClient,
    MicrosoftGraphClient microsoftGraphClient,
    IOptions<PnPContextFactoryOptions> contextOptions,
    IOptions<PnPGlobalSettingsOptions> globalOptions,
    EventHub eventHub)
    : PnPContextFactory(logger, sharePointRestClient, microsoftGraphClient, contextOptions, globalOptions, eventHub);
