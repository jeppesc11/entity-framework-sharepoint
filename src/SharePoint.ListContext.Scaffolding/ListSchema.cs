namespace SharePoint.Lists.Scaffolding;

/// <summary>A List as it was read from its Site.</summary>
/// <param name="Id">
/// The List's id, by which a lookup column names its Referenced List. It is unique within its Site only: Sites made from the
/// same template share the ids of its Lists.
/// </param>
/// <param name="Url">The List's web-relative URL as SharePoint spells it, e.g. <c>Lists/Orders</c>.</param>
/// <param name="Columns">The List's columns, hidden ones included.</param>
internal sealed record ListSchema(Guid Id, string Url, IReadOnlyList<ColumnSchema> Columns)
{
    /// <summary>
    /// Whether the List requires that somebody approves its items. The status of each is in <see cref="ColumnSchema.ApprovalStatus"/>, a column that a List has
    /// also if it does not.
    /// </summary>
    public bool RequiresApproval { get; init; }
}

/// <summary>A column of a <see cref="ListSchema"/>.</summary>
/// <param name="InternalName">The column's internal name.</param>
/// <param name="DisplayName">The column's display name.</param>
/// <param name="Type">The column's type by name, SharePoint's <c>TypeAsString</c>, e.g. <c>Text</c>, <c>LookupMulti</c> or <c>TaxonomyFieldType</c>.</param>
internal sealed record ColumnSchema(string InternalName, string DisplayName, string Type)
{
    /// <summary>Whether the column is hidden from the List's forms.</summary>
    public bool Hidden { get; init; }

    /// <summary>Whether SharePoint marks the column read-only.</summary>
    public bool ReadOnly { get; init; }

    /// <summary>
    /// Whether the column comes with the type of List, like <c>Title</c> and <c>Created</c>, rather than being added to it.
    /// </summary>
    public bool FromBaseType { get; init; }

    /// <summary>Whether SharePoint's forms require a value.</summary>
    public bool Required { get; init; }

    /// <summary>Whether a DateTime column holds days: SharePoint's forms take and show no time.</summary>
    public bool IsDateOnly { get; init; }

    /// <summary>What a Calculated column gives, by the type of a column that holds the same, such as <c>Text</c>; <c>null</c> for any other column.</summary>
    public string? ResultType { get; init; }

    /// <summary>A Choice or MultiChoice column's choices, in SharePoint's order; empty for any other column.</summary>
    public IReadOnlyList<string> Choices { get; init; } = [];

    /// <summary>The internal name of the column that says whether an item is approved.</summary>
    public const string ApprovalStatus = "_ModerationStatus";

    /// <summary>Whether it is that column, which every List has.</summary>
    public bool IsApprovalStatus => InternalName == ApprovalStatus;

    /// <summary>Whether it is a lookup column, for one item or several.</summary>
    public bool IsLookup => Type is "Lookup" or "LookupMulti";

    /// <summary>
    /// The id of the List a lookup column points at, on the column's own Site; <c>null</c> for any other column, or a lookup
    /// that points at none. SharePoint does not check that the List exists, or is on that Site: it can be deleted, or another
    /// Site's (verified on a tenant). A List's id is only unique within its Site.
    /// </summary>
    public Guid? LookupList { get; init; }

    /// <summary>
    /// Whether the column only shows another column of the List a lookup column of the same List points at, such as
    /// <c>Customer:Code</c>. It holds no value of its own.
    /// </summary>
    public bool IsDependentLookup { get; init; }
}
