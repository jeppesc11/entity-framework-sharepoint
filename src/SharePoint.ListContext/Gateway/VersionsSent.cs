using System.Reflection;
using System.Text.RegularExpressions;
using PnP.Core.Services;

namespace SharePoint.Lists.Gateway;

/// <summary>
/// Tells from a batch as it is about to leave whether PnP.Core sends the versions it was given (ADR 0005). Which header it looks for is a detail of its own
/// (<see cref="PnPCoreRestBatch"/>), and an application may bring a version of PnP.Core that nobody has tried with this library.
/// </summary>
internal static partial class VersionsSent
{
    /// <summary>Whether an <c>If-Match</c> header names a version. With <c>*</c>, SharePoint carries out the request whatever the item holds.</summary>
    public static bool IsVersion(string? ifMatch) => ifMatch is not (null or "*");

    /// <summary>
    /// Whether each request that was given a version is sent with that one, and with no other. The requests are found by their place in the batch, as SharePoint's answers are. What cannot
    /// be read as such a batch does not have them.
    /// </summary>
    /// <param name="batch">The body of the batch.</param>
    /// <param name="given">The <c>If-Match</c> header that PnP.Core was given for each request, in their order; <c>null</c> for one without.</param>
    public static bool AreIn(string batch, IReadOnlyList<string?> given)
    {
        var sent = RequestHead().Matches(batch);
        return sent.Count == given.Count && given.Zip(sent).All(pair => !IsVersion(pair.First) || IsTheOnlyOneIn(pair.Second.Groups["headers"].Value, pair.First!));
    }

    /// <summary>Why a batch is held back.</summary>
    public static InvalidOperationException Missing(Uri? batch) =>
        new($"The write batch to {batch} was not sent, since PnP.Core did not put the Item Version into each Update and each permanent delete, as the library had told it to. SharePoint " +
            $"could then overwrite what others have saved in the meantime. This version of SharePoint.ListContext does not work with PnP.Core {PnPCoreVersion}: take a version of PnP.Core " +
            "that it works with, or a newer version of SharePoint.ListContext.");

    /// <summary>The version of the package, without the commit that it was built from.</summary>
    private static string PnPCoreVersion =>
        typeof(PnPContext).Assembly.GetCustomAttribute<AssemblyInformationalVersionAttribute>() is { } package
            ? package.InformationalVersion.Split('+')[0]
            : $"{typeof(PnPContext).Assembly.GetName().Version}";

    private static bool IsTheOnlyOneIn(string headers, string version)
    {
        var sent = IfMatch().Matches(headers);
        return sent.Count == 1 && sent[0].Groups["value"].Value.Trim() == version;
    }

    /// <summary>
    /// The first line of a request in a batch, with the headers after it, up to the empty line before its body. No body has a line like the first, since a line break in a value is escaped
    /// in JSON.
    /// </summary>
    [GeneratedRegex(@"^[A-Za-z]+ \S+ HTTP/[0-9.]+\r?\n(?<headers>(?:[^\r\n]+\r?\n)*)", RegexOptions.Multiline | RegexOptions.CultureInvariant)]
    private static partial Regex RequestHead();

    /// <summary>The header in any spelling: SharePoint reads them all.</summary>
    [GeneratedRegex(@"^If-Match[ \t]*:(?<value>[^\r\n]*)", RegexOptions.Multiline | RegexOptions.IgnoreCase | RegexOptions.CultureInvariant)]
    private static partial Regex IfMatch();
}
