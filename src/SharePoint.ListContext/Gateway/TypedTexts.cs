using System.Buffers;
using System.Text.Json;
using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.Gateway;

/// <summary>
/// Has PnP.Core read a text as it is that looks like a date or a GUID of CSOM's, <c>/Date(…)/</c> and <c>/Guid(…)/</c>. PnP.Core (1.18.0 and 1.19.0) goes by the text alone, whatever the type
/// of the column, so one item with the title <c>/Date(tbd)/</c> would end every query that finds it. It leaves the texts of an array alone, as SharePoint sends the values of a column with
/// several choices, so such a text is handed to it as an array of one (<see cref="AsLists"/>), and taken out again (<see cref="In"/>).
/// </summary>
internal static class TypedTexts
{
    /// <summary>
    /// How deep the values of an item lie in the answer to a query: <c>[…,{"_Child_Items_":[{"Title":…}]}]</c>. What lies deeper is part of a value, such as the <c>Description</c> of a
    /// hyperlink, whatever the List calls its own columns.
    /// </summary>
    private const int DepthOfValues = 4;

    /// <summary>
    /// Whether a column holds one text, so that no date or GUID in it is SharePoint's own.
    /// </summary>
    public static bool IsIn(IField column) =>
        column.FieldTypeKind is FieldType.Text or FieldType.Note or FieldType.Choice ||
        (column.FieldTypeKind is FieldType.Calculated && column.OutputType is FieldType.Text);

    /// <summary>
    /// The answer to a query with every such text in one of the columns replaced by an array of it, or <c>null</c> if it holds none or is no JSON.
    /// </summary>
    /// <param name="json">The answer.</param>
    /// <param name="columns">The columns that hold one text, by internal name.</param>
    public static ReadOnlyMemory<byte>? AsLists(ReadOnlySpan<byte> json, IReadOnlySet<string> columns)
    {
        ArrayBufferWriter<byte>? output = null;
        var copied = 0;
        try
        {
            var reader = new Utf8JsonReader(json);
            while (reader.Read())
            {
                if (reader.TokenType != JsonTokenType.PropertyName || reader.CurrentDepth != DepthOfValues)
                {
                    continue;
                }

                var column = reader;
                reader.Read();
                if (reader.TokenType == JsonTokenType.String && IsTyped(reader) && columns.Contains(column.GetString()!))
                {
                    output ??= new ArrayBufferWriter<byte>(json.Length + 2);
                    output.Write(json[copied..(int)reader.TokenStartIndex]);
                    copied = (int)reader.BytesConsumed;
                    output.Write("["u8);
                    output.Write(json[(int)reader.TokenStartIndex..copied]);
                    output.Write("]"u8);
                }
            }
        }
        catch (JsonException)
        {
            return null;
        }

        output?.Write(json[copied..]);
        return output?.WrittenMemory;
    }

    /// <summary>The text that a value of one of the columns holds, if it was handed to PnP.Core as an array of one; otherwise <c>null</c>.</summary>
    public static string? In(object? value) => value is IReadOnlyList<string> and [var text] ? text : null;

    /// <summary>Whether PnP.Core would take a text for a date or a GUID. The answer may have the slash as it is or escaped, in more than one way.</summary>
    private static bool IsTyped(in Utf8JsonReader reader) =>
        reader.ValueSpan is [(byte)'/' or (byte)'\\', ..] && reader.GetString()! is var text && text.EndsWith(")/", StringComparison.Ordinal) &&
        (text.StartsWith("/Date(", StringComparison.Ordinal) || text.StartsWith("/Guid(", StringComparison.Ordinal));
}
