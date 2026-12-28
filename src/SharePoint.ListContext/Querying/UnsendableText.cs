using System.Xml;
using SharePoint.Lists.Modeling;

namespace SharePoint.Lists.Querying;

/// <summary>
/// Tells which texts have a character that XML cannot hold, and so no CAML either: most control characters, U+FFFE, U+FFFF and half a surrogate pair. A filter on one is refused: to find
/// nothing instead would be a guess, since it is not known whether a column can hold one. A key that an item holds is left out (<see cref="Execution.UnsendableKeys"/>). A save is JSON,
/// which holds all of them but half a surrogate pair, as no UTF-8 can.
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
                    $"{NameOf(character)} in it{(char.IsSurrogate(character) ? ", which is half of a character such as an emoji" : "")}. " +
                    "No query can carry that character. Take it out of the text before you filter on it.");
            }
        }
    }

    /// <summary>The first character of a text that XML cannot hold; <c>null</c> if it can hold them all.</summary>
    public static char? In(string text) => FirstIn(text, XmlConvert.IsXmlChar);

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

    private static string PropertyOf(EntityModel entity, FilterColumn column)
    {
        var (owner, mapping) = column.Via is { } relationship
            ? (relationship.Referenced, column.RelatedColumn!)
            : (entity, entity.Columns.First(mapped => mapped.ColumnName == column.ColumnName));
        return $"{owner.Name}.{mapping.Property.Name}";
    }
}
