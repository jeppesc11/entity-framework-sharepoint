namespace SharePoint.Lists.Tests;

/// <summary>
/// Compares text as SharePoint does: without regard to case or to spaces at the end, and without telling <c>æ</c> from <c>ae</c>, or <c>ß</c> from
/// <c>ss</c>. <c>StatementTests</c> hold that on a tenant.
/// </summary>
internal sealed class SharePointText : StringComparer
{
    public static readonly SharePointText Comparer = new();

    public override int Compare(string? x, string? y) => OrdinalIgnoreCase.Compare(AsCompared(x), AsCompared(y));

    public override bool Equals(string? x, string? y) => Compare(x, y) == 0;

    public override int GetHashCode(string obj) => OrdinalIgnoreCase.GetHashCode(AsCompared(obj)!);

    private static string? AsCompared(string? text) => text?.TrimEnd(' ').Replace("æ", "ae").Replace("Æ", "AE").Replace("ß", "ss");
}
