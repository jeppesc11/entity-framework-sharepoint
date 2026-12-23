namespace SharePoint.Lists.Scaffolding.Tests;

/// <summary>The Lists the tests generate code for, without a reader.</summary>
internal static class Selected
{
    /// <summary>The Site a List is on, where a test does not say another.</summary>
    public static readonly Uri Site = new("https://contoso.sharepoint.com/sites/customer-1");

    /// <summary>A List chosen in a Site Role, with the columns it would have been read with.</summary>
    public static SelectedList List(string siteRole, string url, IReadOnlyList<ColumnSchema> columns, Guid id = default) =>
        new(siteRole, Site, new ListSchema(id, url, columns));
}
