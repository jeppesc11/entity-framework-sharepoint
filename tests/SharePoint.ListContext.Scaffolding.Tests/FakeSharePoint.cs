using PnP.Core.Model.SharePoint;
using SharePoint.Lists.Gateway;
using SharePoint.Lists.Tests;

namespace SharePoint.Lists.Scaffolding.Tests;

/// <summary>The fake SharePoint of the library's own tests, holding the Lists a model was scaffolded from.</summary>
internal static class FakeSharePoint
{
    /// <summary>Adds a List to a Site with the columns it was read with, so a model generated from it can be validated and queried.</summary>
    public static FakeSharePointGateway.FakeList AddList(this FakeSharePointGateway gateway, string siteUrl, ListSchema list)
    {
        var fake = gateway.AddList(siteUrl, list.Url);
        fake.Columns.AddRange(list.Columns.Select(SchemaOf));
        return fake;
    }

    /// <summary>
    /// A column's schema as the library reads it: its <c>FieldTypeKind</c> is <c>Invalid</c> for managed metadata, and the same
    /// for one value and several (verified on a tenant).
    /// </summary>
    private static Gateway.ColumnSchema SchemaOf(ColumnSchema column)
    {
        var (type, several) = column.Type switch
        {
            "LookupMulti" => (FieldType.Lookup, true),
            "UserMulti" => (FieldType.User, true),
            "TaxonomyFieldTypeMulti" => (FieldType.Invalid, true),
            _ => (Enum.TryParse<FieldType>(column.Type, out var named) ? named : FieldType.Invalid, false),
        };
        return new Gateway.ColumnSchema(column.InternalName, type, several, column.Type)
        {
            Required = column.Required,
            Choices = type is FieldType.Choice or FieldType.MultiChoice ? column.Choices : null,
            ReadOnlyField = column.ReadOnly,
            Hidden = column.Hidden,
            ResultType = column.ResultType is null ? null : Enum.Parse<FieldType>(column.ResultType),
        };
    }
}

/// <summary>A projected column as PnP.Core returns it from a Server Join: an <see cref="IFieldLookupValue"/> holding its text.</summary>
internal sealed record Projected(int LookupId, string LookupValue) : IFieldLookupValue
{
    int IFieldLookupValue.LookupId { get => LookupId; set => throw new NotSupportedException(); }

    public bool IsSecretFieldValue => false;

    public IField Field => null!;
}
