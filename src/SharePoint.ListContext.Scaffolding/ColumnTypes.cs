namespace SharePoint.Lists.Scaffolding;

/// <summary>Which property type each SharePoint column type is read and written as.</summary>
internal static class ColumnTypes
{
    private const string Collections = "System.Collections.Generic";
    private const string FieldValues = "PnP.Core.Model.SharePoint";

    /// <summary>
    /// The property type of a column: always nullable, since an item from before a column became required can be empty.
    /// <c>null</c> for a column type the scaffolding does not support.
    /// </summary>
    /// <remarks>
    /// A Choice is text, not an enum: the library matches an enum's member by the choice's exact text, which often is no C#
    /// name. A person is a user id, since the library writes a person by id only. A date-only column is a <c>DateOnly</c>: as a
    /// <c>DateTime</c> it would hold midnight in the Site's time zone, in UTC, which east of Greenwich is the day before.
    /// </remarks>
    public static PropertyType? PropertyType(ColumnSchema column) =>
        column.Type switch
        {
            "Text" or "Note" or "Choice" => new("string?"),
            "MultiChoice" => new("IReadOnlyList<string>?", Collections),
            "Number" => new("double?"),
            "Currency" => new("decimal?"),
            "Integer" => new("int?"),
            "Boolean" => new("bool?"),
            "DateTime" => new(column.IsDateOnly ? "DateOnly?" : "DateTime?", "System"),
            "User" => new("int?"),
            "UserMulti" => new("IReadOnlyList<int>?", Collections),
            "URL" => new("IFieldUrlValue?", FieldValues),
            "TaxonomyFieldType" => new("IFieldTaxonomyValue?", FieldValues),
            "Lookup" => new("IFieldLookupValue?", FieldValues),
            "TaxonomyFieldTypeMulti" or "LookupMulti" => new("IFieldValueCollection?", FieldValues),
            "Calculated" when column.ResultType is "Text" or "Number" => PropertyType(column with { Type = column.ResultType }),
            _ => null,
        };

    /// <summary>The type of the navigation that follows a lookup column to the items of <paramref name="entity"/>: one, or a collection.</summary>
    public static PropertyType Navigation(ColumnSchema lookup, string entity) =>
        IsMultiValueLookup(lookup) ? new($"IReadOnlyList<{entity}>?", Collections) : new($"{entity}?");

    /// <summary>The property holding what a lookup column points at by id, next to the navigation called <paramref name="navigation"/>.</summary>
    public static LookupIds LookupIds(ColumnSchema lookup, string navigation) =>
        IsMultiValueLookup(lookup) ? new($"{navigation}Ids", new("IReadOnlyList<int>?", Collections)) : new($"{navigation}Id", new("int?"));

    /// <summary>Whether a lookup column points at several items.</summary>
    public static bool IsMultiValueLookup(ColumnSchema lookup) => lookup.Type is "LookupMulti";

    /// <summary>
    /// Whether SharePoint's join brings a column of the item that a lookup points at. The library fetches every other column of it in a request of its own.
    /// </summary>
    public static bool ComesWithJoin(ColumnSchema column) =>
        column is { Type: "Text" or "Number" or "Currency" or "DateTime" } or { Type: "Calculated", ResultType: "Text" };

    /// <summary>
    /// What a column is that the library reads but refuses to write as its <see cref="PropertyType"/>, so that an Add, and
    /// an Update naming no properties, fail for its Entity; <c>null</c> for any other. Both leave out a read-only column.
    /// </summary>
    public static string? NotWritten(ColumnSchema column) =>
        column switch
        {
            { ReadOnly: true } => null,
            { IsLookup: true } => "a lookup read as a field value",
            { Type: "TaxonomyFieldTypeMulti" } => "managed metadata holding several terms",
            _ => null,
        };
}

/// <summary>A property's type as it is written in C#.</summary>
/// <param name="Name">The type, e.g. <c>DateTime?</c>.</param>
/// <param name="Namespace">The namespace the file has to use for it; <c>null</c> for none.</param>
internal sealed record PropertyType(string Name, string? Namespace = null);
