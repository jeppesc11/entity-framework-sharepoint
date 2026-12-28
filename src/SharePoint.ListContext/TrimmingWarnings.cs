namespace SharePoint.Lists;

/// <summary>
/// What .NET warns an application of that is trimmed, or compiled with native AOT: at the constructor of its List Context and where it calls <c>AddListContext</c>, as
/// Entity Framework Core has it at the constructor of a <c>DbContext</c>.
/// </summary>
internal static class TrimmingWarnings
{
    public const string Trimmed =
        "SharePoint.ListContext finds the List Context, the Entities and their properties while the application runs. Trimming can take them out, and a save then leaves out columns " +
        "without an error. If the application is trimmed, set " + Settings + ".";

    public const string NativeAot = "SharePoint.ListContext does not support native AOT. The application can be trimmed instead: set " + Settings + ".";

    /// <summary>The part of the guide to production that says how to publish a trimmed application.</summary>
    public const string Guide = "https://github.com/jeppesc11/entity-framework-sharepoint/blob/main/docs/production.md#in-a-trimmed-application";

    private const string Settings = "TrimMode to partial and JsonSerializerIsReflectionEnabledByDefault to true in its project";
}
