using Contoso.Sales;
using Microsoft.Extensions.Configuration;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Hosting;
using SharePoint.Lists;
using SharePoint.Lists.Playground;

var builder = Host.CreateApplicationBuilder(new HostApplicationBuilderSettings { Args = args, ContentRootPath = AppContext.BaseDirectory });
builder.Configuration.AddJsonFile("appsettings.local.json", optional: true); // Setup.ps1 writes it: your Sites, and how to sign in.
if (builder.Configuration["Sweden"] is not { } sweden)
{
    Console.WriteLine("Run Setup.ps1 first. It makes the Sites that the examples use: see README.md.");
    return;
}

// What every application does: it says how it signs in, and registers its List Context.
builder.Services.AddPnPCore(options =>
{
    options.DefaultAuthenticationProvider = SignIn.From(builder.Configuration.GetSection("SignIn"));
    options.HttpRequests.UserAgent = "NONISV|SharePoint.ListContext|Playground/1.0"; // Tells SharePoint which application this is.
    options.DisableTelemetry = true; // Otherwise PnP.Core sends usage data to its makers.
});
builder.Services.AddListContext<SalesContext>(builder.Configuration.GetSection("SalesContext"));

using var host = builder.Build();
await Menu.RunAsync(new Examples(host.Services.GetRequiredService<IListContextFactory<SalesContext>>(), new Uri(sweden)));
