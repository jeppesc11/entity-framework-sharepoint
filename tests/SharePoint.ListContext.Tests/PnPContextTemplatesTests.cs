using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Logging;
using Microsoft.Extensions.Options;
using PnP.Core.Services;
using SharePoint.Lists.Gateway;

namespace SharePoint.Lists.Tests;

/// <summary>
/// Which PnP.Core factories open their contexts from a shared template: only PnP.Core's own, whose
/// <c>CreateAsync(site)</c> authenticates every context of a service provider with the same default provider, so a clone
/// authenticates exactly as a new context would.
/// </summary>
public sealed class PnPContextTemplatesTests
{
    [Fact]
    public async Task PnP_Cores_own_factory_is_cloned_from_templates()
    {
        await using var services = PnPCore();

        var factory = services.GetRequiredService<IPnPContextFactory>();

        Assert.IsType<PnPContextFactory>(factory);
        Assert.True(PnPContextTemplates.ClonesFromTemplates(factory));
    }

    [Fact]
    public async Task A_factory_of_its_own_opens_every_context_itself_even_one_derived_from_PnP_Cores()
    {
        await using var services = PnPCore();
        var derived = ActivatorUtilities.CreateInstance<DerivedFactory>(services);

        Assert.False(PnPContextTemplates.ClonesFromTemplates(derived));
    }

    private static ServiceProvider PnPCore()
    {
        var services = new ServiceCollection();
        services.AddLogging();
        services.AddPnPCore(options => options.DisableTelemetry = true);
        return services.BuildServiceProvider();
    }

    private sealed class DerivedFactory(
        ILogger<PnPContext> logger,
        SharePointRestClient sharePointRestClient,
        MicrosoftGraphClient microsoftGraphClient,
        IOptions<PnPContextFactoryOptions> contextOptions,
        IOptions<PnPGlobalSettingsOptions> globalOptions,
        EventHub eventHub)
        : PnPContextFactory(logger, sharePointRestClient, microsoftGraphClient, contextOptions, globalOptions, eventHub);
}
