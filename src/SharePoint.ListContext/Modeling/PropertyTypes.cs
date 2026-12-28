using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.Modeling;

/// <summary>What a property can hold, by its type: which columns it can map to follows from that.</summary>
internal static class PropertyTypes
{
    /// <summary>
    /// Whether a property of this type maps to the column with its own name without configuration:
    /// strings, booleans, numbers, dates and enums (for Choice columns), nullable or not, and PnP.Core's field value types
    /// (<see cref="IFieldUserValue"/>, <see cref="IFieldTaxonomyValue"/>, <see cref="IFieldUrlValue"/>, <see cref="IFieldValueCollection"/> and the like),
    /// which pass through unchanged, lists of ids (<see cref="IsIdList"/>) for multi-person columns, and lists of text
    /// (<see cref="IsTextList"/>) for MultiChoice columns. Any other property
    /// must be mapped explicitly or ignored. A <see cref="DateOnly"/> maps to a date-only column (<see cref="IsDay"/>), and a
    /// <see cref="DateTimeOffset"/> to any DateTime column (<see cref="IsOffset"/>).
    /// </summary>
    public static bool CanMapByConvention(Type type)
    {
        if (IsFieldValue(type) || IsIdList(type) || IsTextList(type) || IsDay(type) || IsOffset(type))
        {
            return true;
        }

        var held = WithoutNull(type);
        return held.IsEnum || Type.GetTypeCode(held) is not (TypeCode.Object or TypeCode.Empty or TypeCode.DBNull);
    }

    /// <summary>Whether it can hold <c>null</c>, as it must where a column can be empty.</summary>
    public static bool CanBeNull(Type type) => !type.IsValueType || Nullable.GetUnderlyingType(type) is not null;

    /// <summary>The type without its nullability, e.g. <c>int</c> for <c>int?</c>.</summary>
    public static Type WithoutNull(Type type) => Nullable.GetUnderlyingType(type) ?? type;

    /// <summary>
    /// Whether it holds a number. An enum does not, though its type code says so: it holds a choice, by the name of its member.
    /// </summary>
    public static bool IsNumber(Type type) =>
        IsWholeNumber(type) || Type.GetTypeCode(WithoutNull(type)) is TypeCode.Single or TypeCode.Double or TypeCode.Decimal;

    /// <summary>Whether it holds a number (<see cref="IsNumber"/>) that has no fraction.</summary>
    public static bool IsWholeNumber(Type type)
    {
        var held = WithoutNull(type);
        return !held.IsEnum && Type.GetTypeCode(held) is TypeCode.SByte or TypeCode.Byte or TypeCode.Int16 or TypeCode.UInt16
            or TypeCode.Int32 or TypeCode.UInt32 or TypeCode.Int64 or TypeCode.UInt64;
    }

    /// <summary>Whether it holds one item or user id.</summary>
    public static bool IsId(Type type) => WithoutNull(type) == typeof(int);

    /// <summary>
    /// Whether it holds a list of item or user ids: whether it can hold a <see cref="List{T}"/> of <c>int</c>, e.g.
    /// <see cref="IReadOnlyList{T}"/>. It holds a multi-value lookup's ids, or a multi-person column's user ids.
    /// </summary>
    public static bool IsIdList(Type type) => type != typeof(object) && type.IsAssignableFrom(typeof(List<int>));

    /// <summary>
    /// Whether it holds a list of text: whether it can hold a <see cref="List{T}"/> of <c>string</c>, e.g.
    /// <see cref="IReadOnlyList{T}"/>, as PnP.Core reads a MultiChoice column's choices.
    /// </summary>
    public static bool IsTextList(Type type) => type != typeof(object) && type.IsAssignableFrom(typeof(List<string>));

    /// <summary>Whether it holds a day, as a date-only column does.</summary>
    public static bool IsDay(Type type) => WithoutNull(type) == typeof(DateOnly);

    /// <summary>
    /// Whether it holds the instant of a DateTime column with an offset. SharePoint keeps no offset, so it is read with offset
    /// zero, whatever it was saved with.
    /// </summary>
    public static bool IsOffset(Type type) => WithoutNull(type) == typeof(DateTimeOffset);

    /// <summary>
    /// Whether it holds a value that takes a type of its own, such as a hyperlink, or several: in the library's own type (<see cref="OwnValueType"/>), or as PnP.Core reads it, e.g. an
    /// <see cref="IFieldUserValue"/> or an <see cref="IFieldValueCollection"/>.
    /// </summary>
    public static bool IsFieldValue(Type type) =>
        OwnValueType.Of(type) is not null || typeof(IFieldValue).IsAssignableFrom(type) || typeof(IFieldValueCollection).IsAssignableFrom(type);

    /// <summary>Whether it holds a hyperlink, in the library's own type or as PnP.Core reads it.</summary>
    public static bool IsHyperlink(Type type) => type == typeof(HyperlinkValue) || typeof(IFieldUrlValue).IsAssignableFrom(type);

    /// <summary>Whether it holds a term, in the library's own type or as PnP.Core reads it.</summary>
    public static bool IsTerm(Type type) => type == typeof(TermValue) || typeof(IFieldTaxonomyValue).IsAssignableFrom(type);

    /// <summary>
    /// Whether it can hold the value of a lookup, in the library's own type or as PnP.Core reads it, as an <see cref="IFieldLookupValue"/> or <see cref="IFieldValue"/> does.
    /// </summary>
    public static bool CanHoldLookupValue(Type type) =>
        type == typeof(LookupItemValue) || (IsFieldValue(type) && type.IsAssignableFrom(typeof(FieldLookupValue)));

    /// <summary>The type's name in a message, e.g. <c>Int32?</c> or <c>List&lt;String&gt;</c>.</summary>
    public static string NameOf(Type type)
    {
        if (Nullable.GetUnderlyingType(type) is { } held)
        {
            return $"{held.Name}?";
        }

        return type.IsGenericType
            ? $"{type.Name[..type.Name.IndexOf('`', StringComparison.Ordinal)]}<{string.Join(", ", type.GetGenericArguments().Select(NameOf))}>"
            : type.Name;
    }

    /// <summary>The type's name as code that is to be copied from a message has it, e.g. <c>int</c>.</summary>
    public static string CodeOf(Type type) =>
        type.IsEnum
            ? type.Name
            : Type.GetTypeCode(type) switch
            {
                TypeCode.Boolean => "bool",
                TypeCode.Char => "char",
                TypeCode.SByte => "sbyte",
                TypeCode.Byte => "byte",
                TypeCode.Int16 => "short",
                TypeCode.UInt16 => "ushort",
                TypeCode.Int32 => "int",
                TypeCode.UInt32 => "uint",
                TypeCode.Int64 => "long",
                TypeCode.UInt64 => "ulong",
                TypeCode.Single => "float",
                TypeCode.Double => "double",
                TypeCode.Decimal => "decimal",
                TypeCode.String => "string",
                _ => NameOf(type),
            };
}
