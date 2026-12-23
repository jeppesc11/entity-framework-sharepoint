using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.Tests;

/// <summary>
/// A hyperlink as PnP.Core returns it from a CAML query, an empty one included (<see cref="Url"/> <c>null</c>), which
/// PnP.Core's own <see cref="FieldUrlValue"/> constructors refuse.
/// </summary>
internal sealed class StubUrlValue(string? url, string? description) : IFieldUrlValue
{
    public IField Field => null!;
    public string Url { get; set; } = url!;
    public string Description { get; set; } = description!;
}

/// <summary>
/// A term as PnP.Core returns it from a CAML query, an empty one included (<see cref="TermId"/> <see cref="Guid.Empty"/>,
/// <see cref="Label"/> <c>null</c>), which PnP.Core's own <see cref="FieldTaxonomyValue"/> constructors refuse.
/// </summary>
internal sealed class StubTermValue(Guid termId, string? label) : IFieldTaxonomyValue
{
    public IField Field => null!;
    public string Label { get; set; } = label!;
    public Guid TermId { get; set; } = termId;
}

/// <summary>A person as PnP.Core returns one from a CAML query, whose name PnP.Core's own <see cref="FieldUserValue"/> only takes from SharePoint.</summary>
internal sealed class StubPersonValue(int userId, string name) : IFieldUserValue
{
    public IField Field => null!;
    public bool IsSecretFieldValue => false;
    public int LookupId { get; set; } = userId;
    public string LookupValue { get; } = name;
    public PnP.Core.Model.Security.ISharePointPrincipal Principal { get => null!; set => throw new NotSupportedException(); }
    public string Title => LookupValue;
    public string Email => string.Empty;
    public string Sip => string.Empty;
    public string Picture => string.Empty;
}

/// <summary>
/// A projected column as PnP.Core returns it from a Server Join: an <see cref="IFieldLookupValue"/> whose
/// <c>LookupId</c> is the joined item's id and whose <c>LookupValue</c> is the joined column's value as text.
/// </summary>
internal sealed record Projected(int LookupId, string? LookupValue) : IFieldLookupValue
{
    int IFieldLookupValue.LookupId { get => LookupId; set => throw new NotSupportedException(); }

    public bool IsSecretFieldValue => false;

    public IField Field => null!;
}
