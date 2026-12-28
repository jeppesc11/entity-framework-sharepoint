using System.Text.Json;

namespace SharePoint.Lists.Scaffolding.Tests;

/// <summary>Which .NET the tool starts on. The tests run on every .NET that the tool is built for, each with the tool's build for it.</summary>
public sealed class ToolRuntimeTests
{
    /// <summary><c>Major</c> takes a newer major version only if the tool's own is not there. <c>LatestMajor</c> would take the newest there is, also one that nothing was tested on.</summary>
    [Fact]
    public void The_tool_goes_on_to_a_newer_major_version_of_NET_where_its_own_is_missing()
    {
        var settings = File.ReadAllText(Path.Combine(AppContext.BaseDirectory, "SharePoint.ListContext.Tool.runtimeconfig.json"));

        using var json = JsonDocument.Parse(settings);
        var options = json.RootElement.GetProperty("runtimeOptions");
        Assert.True(options.TryGetProperty("rollForward", out var rollForward), $"The tool does not start on a newer .NET: {settings}");
        Assert.Equal("Major", rollForward.GetString());
    }
}
