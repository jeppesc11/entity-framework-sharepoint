using System.Globalization;

namespace SharePoint.Lists.Gateway;

/// <summary>
/// Instants as SharePoint takes them in CAML and REST, and gives them through a Server Join: in UTC and to the whole second, e.g.
/// <c>2026-12-31T23:30:00Z</c>.
/// </summary>
internal static class Instants
{
    private const string Format = "yyyy-MM-dd'T'HH:mm:ss'Z'";

    /// <summary>
    /// The instant a value names, in UTC; <c>null</c> for one that names none: no <see cref="DateTime"/> or
    /// <see cref="DateTimeOffset"/>, or one of <see cref="DateTimeKind.Unspecified"/> kind, which could be any of several.
    /// </summary>
    public static DateTime? Of(object? value) =>
        value switch
        {
            DateTimeOffset offset => offset.UtcDateTime,
            DateTime { Kind: not DateTimeKind.Unspecified } instant => instant.ToUniversalTime(),
            _ => null,
        };

    /// <summary>An instant's text. SharePoint keeps whole seconds: it drops a fraction, as this does (verified on a tenant).</summary>
    /// <param name="utc">The instant, in UTC.</param>
    public static string TextOf(DateTime utc) => utc.ToString(Format, CultureInfo.InvariantCulture);

    /// <summary>The instant a text of SharePoint's names, in UTC; <c>null</c> for any other text.</summary>
    public static DateTime? Parse(string text) =>
        DateTime.TryParseExact(text, Format, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal, out var utc)
            ? utc
            : null;
}
