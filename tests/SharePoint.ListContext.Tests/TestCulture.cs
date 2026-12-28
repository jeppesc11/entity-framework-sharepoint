using System.Globalization;
using System.Runtime.CompilerServices;

namespace SharePoint.Lists.Tests;

/// <summary>
/// Has all tests run under the culture that <c>LISTCONTEXT_TEST_CULTURE</c> names, e.g. <c>sv-SE</c>, as on a machine that is set to it. One that .NET does not know fails them all.
/// </summary>
internal static class TestCulture
{
    [ModuleInitializer]
    internal static void Use()
    {
        if (Environment.GetEnvironmentVariable("LISTCONTEXT_TEST_CULTURE") is { Length: > 0 } name)
        {
            CultureInfo.DefaultThreadCurrentCulture = CultureInfo.GetCultureInfo(name, predefinedOnly: true);
        }
    }
}
