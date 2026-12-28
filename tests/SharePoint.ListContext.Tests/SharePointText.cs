using System.Text;
using SharePoint.Lists.Modeling;
using SharePoint.Lists.Querying;

namespace SharePoint.Lists.Tests;

/// <summary>
/// Compares text as SharePoint does, which depends on the language of the Site: without regard to case, to spaces at the end or to <see cref="IgnoredCharacters"/>, and without telling some
/// characters from others. It holds what was tried on a tenant, where <c>TextKeyTests</c> hold it.
/// </summary>
internal sealed class SharePointText : StringComparer
{
    /// <summary>What each of them takes for one.</summary>
    private static readonly IReadOnlyList<(string One, string Other)> Everywhere = [("ß", "ss"), ("Þ", "Th"), ("œ", "oe"), ("ﬁ", "fi"), ("ĳ", "ij")];

    /// <summary>On an English Site.</summary>
    public static readonly SharePointText English = new([.. Everywhere, ("æ", "ae")]);

    /// <summary>On a Danish one, which has <c>æ</c> as a letter of its own.</summary>
    public static readonly SharePointText Danish = new([.. Everywhere, ("２", "2"), ("²", "2")]);

    private readonly IReadOnlyList<(string One, string Other)> _alike;

    private SharePointText(IReadOnlyList<(string One, string Other)> alike) => _alike = alike;

    /// <summary>
    /// The one of a Site in a language, by its name in English. Eight more languages were tried on a tenant. Those Sites take for one what the English one does, but that a Norwegian one tells
    /// <c>æ</c> from <c>ae</c>, as the Danish one does, that a Turkish one takes <c>İ</c> for <c>i</c>, and that all but the German one take <c>²</c> for <c>2</c>.
    /// </summary>
    public static SharePointText In(string language) =>
        language switch
        {
            nameof(English) => English,
            nameof(Danish) => Danish,
            _ => throw new ArgumentException($"No test has needed a Site in {language} yet.", nameof(language)),
        };

    public override int Compare(string? x, string? y) => OrdinalIgnoreCase.Compare(AsCompared(x), AsCompared(y));

    public override bool Equals(string? x, string? y) => Compare(x, y) == 0;

    public override int GetHashCode(string obj) => OrdinalIgnoreCase.GetHashCode(AsCompared(obj)!);

    private string? AsCompared(string? text)
    {
        if (text is null)
        {
            return null;
        }

        // An accent is one text whether it is a character of its own or not. .NET throws for a text that is no Unicode, such as half an emoji.
        var composed = UnsendableText.In(text) is null ? text.Normalize(NormalizationForm.FormC) : text;
        return _alike.Aggregate(IgnoredCharacters.LeaveOut(composed).TrimEnd(' '), (compared, alike) => compared.Replace(alike.One, alike.Other, StringComparison.OrdinalIgnoreCase));
    }
}
