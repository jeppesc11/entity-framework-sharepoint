using Microsoft.Extensions.DependencyInjection;
using PnP.Core.Services;
using SharePoint.Lists.Gateway;

namespace SharePoint.Lists.Tests;

/// <summary>
/// Of which PnP.Core factories it is known who signs in, so that a context may be cloned from a template, or handed on: only of PnP.Core's own, whose
/// <c>CreateAsync(site)</c> opens every context with its default provider.
/// </summary>
public sealed class PnPContextTemplatesTests
{
    private static readonly IAuthenticationProvider App = new SignedInAs("app");

    [Fact]
    public async Task PnP_Cores_own_factory_signs_in_with_its_default_provider()
    {
        await using var services = PnPCore();

        var factory = services.GetRequiredService<IPnPContextFactory>();

        Assert.IsType<PnPContextFactory>(factory);
        Assert.Same(App, PnPContextTemplates.ProviderOf(factory));
    }

    [Fact]
    public async Task Who_signs_in_for_a_factory_of_its_own_is_not_known_even_for_one_derived_from_PnP_Cores()
    {
        await using var services = PnPCore();
        var derived = ActivatorUtilities.CreateInstance<DerivedContextFactory>(services);

        Assert.Null(PnPContextTemplates.ProviderOf(derived));
    }

    private static ServiceProvider PnPCore()
    {
        var services = new ServiceCollection();
        services.AddLogging();
        services.AddPnPCore(options =>
        {
            options.DisableTelemetry = true;
            options.DefaultAuthenticationProvider = App;
        });
        return services.BuildServiceProvider();
    }
}
