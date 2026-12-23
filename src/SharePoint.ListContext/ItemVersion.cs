using System.Globalization;

namespace SharePoint.Lists;

/// <summary>
/// An item's Item Version: <c>owshiddenversion</c>, also its REST ETag, at least 1. A type of its own, so that it is never taken
/// for an item's id, which stands next to it in most of what is sent.
/// </summary>
internal readonly record struct ItemVersion
{
    /// <exception cref="ArgumentOutOfRangeException">No item has a version below 1.</exception>
    public ItemVersion(int value)
    {
        ArgumentOutOfRangeException.ThrowIfLessThan(value, 1);
        Value = value;
    }

    public int Value { get; }

    /// <summary>The item's version once it has been changed: SharePoint raises it by exactly one per change (verified on a tenant).</summary>
    public ItemVersion Next => new(Value + 1);

    /// <summary>The version a text holds, e.g. <c>3</c>; <c>null</c> if it holds anything else.</summary>
    public static ItemVersion? Parse(string? text) =>
        int.TryParse(text, NumberStyles.None, CultureInfo.InvariantCulture, out var value) && value >= 1 ? new ItemVersion(value) : null;

    /// <summary>The version as <see cref="Parse"/> reads it, e.g. <c>3</c>.</summary>
    public override string ToString() => Value.ToString(CultureInfo.InvariantCulture);
}
