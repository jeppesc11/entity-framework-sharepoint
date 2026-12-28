#if NET10_0
using System.Diagnostics;
using System.IO.Compression;
using System.Reflection;
#endif
using System.Runtime.CompilerServices;

namespace SharePoint.Lists.Analyzers.Tests;

/// <summary>That who installs the library has the analyzer too. It is once for both frameworks: two could not pack at the same time.</summary>
public sealed class PackageTests
{
    public static readonly string Repository = Path.GetFullPath(Path.Combine(ThisFolder(), "..", ".."));

    private static string ThisFolder([CallerFilePath] string path = "") => Path.GetDirectoryName(path)!;

#if NET10_0
    [Fact]
    public async Task The_package_of_the_library_has_the_analyzer_where_the_compiler_looks_and_depends_on_no_other_for_it()
    {
        var output = Directory.CreateTempSubdirectory("listcontext-");
        try
        {
            // As it was built for this test. What is public has a check of its own. The version is a prerelease, since the tests may have one of PnP.Core, which a release cannot ask for.
            var configuration = typeof(PackageTests).Assembly.GetCustomAttribute<AssemblyConfigurationAttribute>()!.Configuration;
            using var pack = Process.Start(new ProcessStartInfo(
                "dotnet",
                [
                    "pack", Path.Combine(Repository, "src", "SharePoint.ListContext"), "--no-build", "--configuration", configuration, "--output", output.FullName,
                    "-p:EnablePackageValidation=false", "-p:Version=99.0.0-test",
                ])
            {
                RedirectStandardOutput = true,
            })!;
            var said = await pack.StandardOutput.ReadToEndAsync();
            await pack.WaitForExitAsync();
            Assert.True(pack.ExitCode == 0, said);

            using var package = ZipFile.OpenRead(Assert.Single(output.GetFiles("*.nupkg")).FullName);
            Assert.Equal(["analyzers/dotnet/cs/SharePoint.ListContext.Analyzers.dll"], package.Entries.Select(entry => entry.FullName).Where(name => name.Contains("Analyzers")));

            using var contents = new StreamReader(package.GetEntry("SharePoint.ListContext.nuspec")!.Open());
            Assert.DoesNotContain("SharePoint.ListContext.Analyzers", await contents.ReadToEndAsync());
        }
        finally
        {
            output.Delete(recursive: true);
        }
    }
#endif
}
