using System.Xml;
using SharePoint.Lists.Modeling;

namespace SharePoint.Lists.Querying;

/// <summary>
/// Tells which texts have a character that XML cannot hold, and so no CAML either: most control characters, U+FFFE, U+FFFF and half a surrogate pair. A filter on one is refused: to find
/// nothing instead would be a guess, since it is not known whether a column can hold one. A key that an item holds is left out (<see cref="Execution.UnsendableKeys"/>). A save is JSON,
/// which holds all of them but half a surrogate pair, as no UTF-8 can. A <c>\r</c> is told too where there is nothing but white space beside it: that is sent as CDATA
/// (<see cref="Planning.CamlWhere"/>), which has no way to write one, and XML reads it as <c>\n</c>.
/// </summary>
internal static class UnsendableText
{
    /// <summary>
    /// Refuses a translated filter, which has only the conditions that count: one that a guard decides against is not in it. The error leaves out the text and the
    /// filter, which may quote it, since what somebody searches for may be personal.
    /// </summary>
    public static void ThrowIfIn(EntityModel entity, Filter filter)
    {
        foreach (var condition in filter.Leaves)
        {
            if (condition.ComparedWith().OfType<string>().Select(In).FirstOrDefault(found => found is not null) is { } character)
            {
                throw new NotSupportedException(
                    $"The filter on Entity '{entity.Name}' compares property '{PropertyOf(entity, condition.Column)}' with a text that has the character " +
                    $"{NameOf(character)} in it{Beside(character)}. " +
                    "No query can carry that character. Take it out of the text before you filter on it.");
            }
        }
    }

    /// <summary>The first character of a text that no query can carry; <c>null</c> if one can carry them all.</summary>
    public static char? In(string text) => FirstIn(text, XmlConvert.IsXmlChar) ?? (text.Contains('\r', StringComparison.Ordinal) && IsWhiteSpace(text) ? '\r' : null);

    /// <summary>Whether a text has nothing but what XML takes for white space: spaces, tabs and line breaks.</summary>
    public static bool IsWhiteSpace(string text) => text.Length > 0 && text.All(XmlConvert.IsWhitespaceChar);

    /// <summary>The first half of a surrogate pair in a text that lacks its other half, as when the text was cut in the middle of an emoji; <c>null</c> if there is none.</summary>
    public static char? HalfIn(string text) => FirstIn(text, character => !char.IsSurrogate(character));

    /// <summary>The first character that is not held, and is not one of a surrogate pair that is whole.</summary>
    private static char? FirstIn(string text, Func<char, bool> isHeld)
    {
        for (var at = 0; at < text.Length; at++)
        {
            if (isHeld(text[at]))
            {
                continue;
            }

            if (at + 1 == text.Length || !char.IsSurrogatePair(text[at], text[at + 1]))
            {
                return text[at];
            }

            at++;
        }

        return null;
    }

    /// <summary>How a message names a character that cannot be printed, such as <c>U+000B</c>.</summary>
    public static string NameOf(char character) => $"U+{(int)character:X4}";

    /// <summary>What there is to say of a character that cannot be sent, to go after its name.</summary>
    private static string Beside(char character) =>
        character switch
        {
            '\r' => ", and nothing but white space",
            _ when char.IsSurrogate(character) => ", which is half of a character such as an emoji",
            _ => "",
        };

    private static string PropertyOf(EntityModel entity, FilterColumn column)
    {
        var (owner, mapping) = column.Via is { } relationship
            ? (relationship.Referenced, column.RelatedColumn!)
            : (entity, entity.Columns.First(mapped => mapped.ColumnName == column.ColumnName));
        return $"{owner.Name}.{mapping.Property.Name}";
    }
}
