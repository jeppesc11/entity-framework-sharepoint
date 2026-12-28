namespace SharePoint.Lists.Scaffolding.Tests;

/// <summary>What the machine that runs the tests is like.</summary>
internal static class Machine
{
    /// <summary>Whether nothing keeps the tests from writing a file: on Linux nothing keeps root from it, and a job in a container runs as root.</summary>
    public static bool MayWriteAnything => !OperatingSystem.IsWindows() && Environment.IsPrivilegedProcess;
}
