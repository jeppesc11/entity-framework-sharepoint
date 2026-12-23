namespace SharePoint.Lists.Tests;

internal static class KnownVersions
{
    /// <summary>The Item Version a List Context knows for an instance of one of its Entities.</summary>
    public static bool TryGetVersion(this ListContext context, object instance, out int version)
    {
        var known = context.ItemVersions.Find(context.Model.GetEntity(instance.GetType()), instance);
        version = known?.Value ?? 0;
        return known is not null;
    }
}
