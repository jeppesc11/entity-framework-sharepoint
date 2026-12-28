using System.Text.Json;
using PnP.Core.Model.SharePoint;
using SharePoint.Lists.Gateway;
using SharePoint.Lists.Modeling;

namespace SharePoint.Lists.Writing;

/// <summary>Writes the value of a property of a type to one type of column, as JSON. Returns <c>false</c> if a property like that does not fit the column.</summary>
internal delegate bool ColumnWriter(Utf8JsonWriter json, object? value, Type propertyType);

/// <summary>
/// The JSON SharePoint takes for a value, by the type of its column, in invariant culture: each verified on a tenant. To write another
/// column type takes a writer of it here, and nothing else.
/// </summary>
internal static class ColumnWriters
{
    private static readonly Dictionary<FieldType, ColumnWriter> ByType = new()
    {
        [FieldType.Text] = WriteText,
        [FieldType.Note] = WriteText,
        [FieldType.Choice] = WriteText,
        [FieldType.MultiChoice] = WriteChoices,
        [FieldType.Number] = WriteNumber,
        [FieldType.Currency] = WriteNumber,
        [FieldType.Integer] = WriteNumber,
        [FieldType.Boolean] = WriteBoolean,
        [FieldType.DateTime] = WriteInstant,
        [FieldType.URL] = WriteHyperlink,
        [FieldType.ContentTypeId] = WriteContentType,
    };

    /// <summary>
    /// The writer of a column type; <c>null</c> for one the library does not write. People, lookups and managed metadata are not
    /// told by their type alone, and are written with <see cref="WriteId"/>, <see cref="WriteIds"/> and <see cref="WriteTerm"/>.
    /// </summary>
    public static ColumnWriter? Of(FieldType type) => ByType.GetValueOrDefault(type);

    /// <summary>One item or user id, or <c>null</c> for none.</summary>
    public static void WriteId(Utf8JsonWriter json, int? id)
    {
        if (id is { } value)
        {
            json.WriteNumberValue(value);
        }
        else
        {
            json.WriteNullValue();
        }
    }

    /// <summary>Several item or user ids, as an array. None is <c>[]</c>, since SharePoint refuses <c>null</c> for them.</summary>
    public static void WriteIds(Utf8JsonWriter json, IEnumerable<int> ids)
    {
        json.WriteStartArray();
        foreach (var id in ids)
        {
            json.WriteNumberValue(id);
        }

        json.WriteEndArray();
    }

    /// <summary>
    /// A term, by its id, or <c>null</c> for none: an empty term, as PnP.Core reads it, has the id
    /// <see cref="Guid.Empty"/>. <c>WssId</c> -1 has SharePoint find the term on the item's Site; the id a value read
    /// elsewhere carries is another Site's. SharePoint stores the term's own label, whatever label is sent. Nobody has tried to send none, so a
    /// <see cref="TermValue"/> without one goes with its id for a label.
    /// </summary>
    /// <param name="json">Where it is written.</param>
    /// <param name="term">What a property holds for which <see cref="PropertyTypes.IsTerm"/> is true.</param>
    public static void WriteTerm(Utf8JsonWriter json, object? term)
    {
        var (id, label) = term switch
        {
            TermValue own => (own.TermId, own.Label ?? own.TermId.ToString()),
            IFieldTaxonomyValue read => (read.TermId, read.Label),
            _ => (Guid.Empty, null),
        };
        if (id == Guid.Empty)
        {
            json.WriteNullValue();
            return;
        }

        json.WriteStartObject();
        if (label is not null)
        {
            json.WriteString("Label", label);
        }

        json.WriteString("TermGuid", id);
        json.WriteNumber("WssId", -1);
        json.WriteEndObject();
    }

    /// <summary>Text, or an enum as the choice its member's name is, which is how the library reads it back.</summary>
    private static bool WriteText(Utf8JsonWriter json, object? value, Type propertyType)
    {
        if (value is not (null or string or Enum))
        {
            return false;
        }

        json.WriteStringValue(value?.ToString());
        return true;
    }

    /// <summary>Several choices. None is <c>[]</c>, since SharePoint refuses <c>null</c> for them.</summary>
    private static bool WriteChoices(Utf8JsonWriter json, object? value, Type propertyType)
    {
        if (!PropertyTypes.IsTextList(propertyType))
        {
            return false;
        }

        json.WriteStartArray();
        foreach (var choice in (IEnumerable<string>?)value ?? [])
        {
            json.WriteStringValue(choice);
        }

        json.WriteEndArray();
        return true;
    }

    /// <summary>
    /// A number as the CLR value is: an <c>int</c> as 3, a <c>double</c> as 2.5. A fraction in an Integer column is
    /// SharePoint's to refuse.
    /// </summary>
    private static bool WriteNumber(Utf8JsonWriter json, object? value, Type propertyType)
    {
        if (value is null)
        {
            json.WriteNullValue();
            return true;
        }

        if (!PropertyTypes.IsNumber(value.GetType()))
        {
            return false;
        }

        JsonSerializer.Serialize(json, value, value.GetType());
        return true;
    }

    private static bool WriteBoolean(Utf8JsonWriter json, object? value, Type propertyType)
    {
        switch (value)
        {
            case null:
                json.WriteNullValue();
                return true;
            case bool flag:
                json.WriteBooleanValue(flag);
                return true;
            default:
                return false;
        }
    }

    private static bool WriteInstant(Utf8JsonWriter json, object? value, Type propertyType)
    {
        if (value is null)
        {
            json.WriteNullValue();
            return true;
        }

        if (Instants.Of(value) is not { } instant)
        {
            return false;
        }

        json.WriteStringValue(Instants.TextOf(instant));
        return true;
    }

    /// <summary>
    /// An address and its description, or <c>null</c> for no address, as PnP.Core reads an empty column. Nobody has tried to send no description, so a
    /// <see cref="HyperlinkValue"/> without one goes with its address for that, as a new value of PnP.Core's does.
    /// </summary>
    private static bool WriteHyperlink(Utf8JsonWriter json, object? value, Type propertyType)
    {
        if (!PropertyTypes.IsHyperlink(propertyType))
        {
            return false;
        }

        var (url, description) = value switch
        {
            HyperlinkValue own => (own.Url, own.Description ?? own.Url),
            IFieldUrlValue read => (read.Url, read.Description),
            _ => (null, null),
        };
        if (url is null)
        {
            json.WriteNullValue();
            return true;
        }

        json.WriteStartObject();
        json.WriteString("Url", url);
        json.WriteString("Description", description);
        json.WriteEndObject();
        return true;
    }

    /// <summary>A content type, by its id. An item always has one, so <see cref="WrittenValues"/> refuses none before it comes here.</summary>
    private static bool WriteContentType(Utf8JsonWriter json, object? value, Type propertyType)
    {
        if (propertyType != typeof(string))
        {
            return false;
        }

        json.WriteStringValue((string?)value);
        return true;
    }
}
