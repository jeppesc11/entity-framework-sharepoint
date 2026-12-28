using System.Diagnostics;
using System.Text;

namespace SharePoint.Lists.Scaffolding.Tests;

/// <summary>What the tool prints on a console, where the operating system has a say in the letters. The other tests take what it writes before that.</summary>
public sealed class ConsoleTests : IDisposable
{
    private readonly string _folder = Directory.CreateTempSubdirectory("listcontext-").FullName;

    public void Dispose() => Directory.Delete(_folder, recursive: true);

    /// <summary>
    /// A console in Windows has a code page, in the US 437 and in Western Europe 850, and .NET prints <c>o</c> or <c>?</c> for a letter that it lacks. An option that names a List
    /// can then not be pasted. The code page stays with the console when the tool has ended, so it gets its own back.
    /// </summary>
    [Theory]
    [InlineData(437)]
    [InlineData(850)]
    public async Task Names_are_printed_as_they_are_whatever_the_console_s_code_page_is(int codePage)
    {
        const string site = "https://contoso.sharepoint.com/sites/sales";
        const string options = $"scaffold --site Sales={site} --namespace X --client-id x --list {site}/Lists/L%C3%B8n/AllItems.aspx --list {site}/Lists/%D0%9F%D1%80/AllItems.aspx";
        var tool = Path.Combine(AppContext.BaseDirectory, "SharePoint.ListContext.Tool.dll");

        if (OperatingSystem.IsWindows())
        {
            await RunAsync("cmd.exe", $"/d /v:off /c \"chcp {codePage} > nul & dotnet \"{tool}\" {options} 2> error.txt & chcp > after.txt\"");
            Assert.Contains($"{codePage}", await File.ReadAllTextAsync(Path.Combine(_folder, "after.txt")));
        }
        else
        {
            await RunAsync("/bin/sh", $"-c \"dotnet '{tool}' {options} 2> error.txt\"");
        }

        var error = await File.ReadAllTextAsync(Path.Combine(_folder, "error.txt"), Encoding.UTF8);
        Assert.Contains(" Write --list Lists/Løn instead.", error);
        Assert.Contains(" Write --list Lists/Пр instead.", error);
    }

    /// <summary>In a console of its own, which no other test shares.</summary>
    private async Task RunAsync(string program, string arguments)
    {
        using var process = Process.Start(new ProcessStartInfo(program, arguments) { WorkingDirectory = _folder, CreateNoWindow = true, UseShellExecute = false })!;
        await process.WaitForExitAsync();
    }
}
