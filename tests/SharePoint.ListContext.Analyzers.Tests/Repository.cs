using System.Runtime.CompilerServices;

namespace SharePoint.Lists.Analyzers.Tests;

internal static class Repository
{
    public static readonly string Folder = Path.GetFullPath(Path.Combine(ThisFolder(), "..", ".."));

    private static string ThisFolder([CallerFilePath] string path = "") => Path.GetDirectoryName(path)!;
}
