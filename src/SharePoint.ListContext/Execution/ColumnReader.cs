using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using PnP.Core.Model.SharePoint;
using SharePoint.Lists.Gateway;
using SharePoint.Lists.Modeling;
using SharePoint.Lists.Planning;

namespace SharePoint.Lists.Execution;

/// <summary>
/// Reads the values PnP.Core gives for an Entity's columns as the values its properties hold. One that does not fit its property
/// throws, naming both, the item, the List and the Site, but not the value, which may be personal: the library never guesses at a value, nor loses part of one.
/// </summary>
/// <param name="entity">The Entity.</param>
/// <param name="site">The Site its List is on.</param>
/// <param name="zone">The Site's time zone, needed if the Entity has a property holding a day.</param>
/// <param name="failed">Leaves out what a formula that fails gives.</param>
internal sealed class ColumnReader(EntityModel entity, Uri site, SiteTimeZone? zone, FailedFormulas failed)
{
    private readonly Dictionary<Type, Dictionary<string, object>> _enumMembers = [];

    /// <summary>A value read from the Entity's own List.</summary>
    /// <param name="value">The value, as PnP.Core gives it.</param>
    /// <param name="column">The column, and the property it maps to.</param>
    /// <param name="itemId">The item, for a message.</param>
    public object? Read(object? value, ColumnMapping column, int itemId)
    {
        var propertyType = column.Property.PropertyType;
        var targetType = PropertyTypes.WithoutNull(propertyType);
        if (value is FailedFormula && !PropertyTypes.CanBeNull(propertyType))
        {
            throw new InvalidOperationException(
                $"The formula of column '{column.ColumnName}' fails for item {itemId} in List {entity.List} on Site {site}, so it has no value there, " +
                $"but property '{entity.Name}.{column.Property.Name}' of type {propertyType.Name} cannot hold null. Make the property nullable.");
        }

        value = failed.LeaveOut(value, entity, itemId, column.ColumnName);

        // Only a calculated column gives a text of no characters. SharePoint finds it as an empty one, as it does what a text column was emptied with, which is null
        // (verified on a tenant).
        if (value is "")
        {
            value = null;
        }

        // A Person column mapped to user ids: the ids of its person values, as a lookup id property holds a lookup's.
        if (IsPersonValue(value) && (targetType == typeof(int) || PropertyTypes.IsIdList(propertyType)))
        {
            value = UserIdsOf(value, column, itemId);
        }

        if (value is null)
        {
            return PropertyTypes.CanBeNull(propertyType)
                ? null
                : throw new InvalidOperationException(
                    $"{Source(column, itemId)} is empty, but property '{entity.Name}.{column.Property.Name}' of type {propertyType.Name} cannot hold null. " +
                    "Make the property nullable.");
        }

        if (targetType.IsInstanceOfType(value))
        {
            return value;
        }

        if (OwnValueType.Of(targetType) is { } own && own.TryMake(value, out var made))
        {
            return made;
        }

        // PnP.Core gives an empty multi-person column as one person value with id -1, not as a collection (see UserIdsOf).
        if (value is IFieldUserValue { LookupId: <= 0 } && targetType.IsAssignableFrom(typeof(FieldValueCollection)))
        {
            return new FieldValueCollection();
        }

        if (targetType == typeof(DateOnly) && value is DateTime instant)
        {
            return (zone ?? throw new InvalidOperationException($"The time zone of Site {site} was not read.")).DayOf(instant);
        }

        if (targetType == typeof(DateTimeOffset) && value is DateTime utc)
        {
            // The gateway asks for dates in UTC, so that is what one is that does not say.
            return new DateTimeOffset(DateTime.SpecifyKind(utc, DateTimeKind.Utc));
        }

        return value switch
        {
            string choice when targetType.IsEnum => MemberOf(targetType, choice, column, itemId),
            double number when targetType == typeof(string) => NumberColumns.TextOf(number),
            _ => Converted(value, targetType, column, itemId),
        };
    }

    /// <summary>
    /// A value a Server Join projects. It arrives as a lookup value holding the joined column's value as text, read back into the
    /// value a direct read of the column gives, so it converts the same way: a Number or Currency column's text, an invariant
    /// number such as <c>1234.50000000000</c>, into a double; a DateTime column's (<see cref="Instants"/>; the gateway asks for
    /// dates in UTC) into a UTC DateTime; an empty value into <c>null</c>. Any other text throws rather than guessing.
    /// </summary>
    /// <param name="value">The value, as PnP.Core gives it.</param>
    /// <param name="projected">The projected column.</param>
    /// <param name="itemId">The joined item, for a message.</param>
    public object? ReadProjected(object? value, ProjectedColumn projected, int itemId) =>
        Read(ValueBehind(value, projected, itemId), projected.Column, itemId);

    private object? ValueBehind(object? value, ProjectedColumn projected, int itemId)
    {
        var text = value is IFieldLookupValue lookup ? lookup.LookupValue : value as string;
        if (projected.Type == FieldType.Text || value is not (IFieldLookupValue or string))
        {
            return value is IFieldLookupValue ? text : value;
        }

        if (string.IsNullOrEmpty(text))
        {
            return null;
        }

        if (projected.Type is FieldType.Number or FieldType.Currency &&
            double.TryParse(text, NumberStyles.AllowLeadingSign | NumberStyles.AllowDecimalPoint | NumberStyles.AllowExponent, CultureInfo.InvariantCulture, out var number))
        {
            return number;
        }

        if (projected.Type == FieldType.DateTime && Instants.Parse(text) is { } instant)
        {
            return instant;
        }

        throw new InvalidOperationException(
            $"{Source(projected.Column, itemId)}, projected through a Server Join " +
            $"as '{projected.FieldName}', holds a text that is not a {projected.Type} value in the format SharePoint projects it as. " +
            "The library will not guess at it; please report this with the column's settings.");
    }

    /// <summary>A value as another CLR type, in invariant culture.</summary>
    private object Converted(object value, Type targetType, ColumnMapping column, int itemId)
    {
        try
        {
            var isWhole = PropertyTypes.IsWholeNumber(targetType);
            if (value is not (double or float or decimal) || !(isWhole || targetType == typeof(decimal)))
            {
                return Convert.ChangeType(value, targetType, CultureInfo.InvariantCulture);
            }

            // The number that a double holds itself is another one than SharePoint shows, which a filter would not find: 1234.5599999999999454303178936 for 1234.56. Past 2^53 that is
            // so of whole numbers too, 370734000012345984 for 370734000012346000, and no save would take that back.
            var number = value as decimal? ?? NumberColumns.DecimalOf(Convert.ToDouble(value, CultureInfo.InvariantCulture));

            // Convert rounds a fractional number into an integral type; losing the fraction silently is never right.
            return isWhole && number % 1 != 0
                ? throw Unfit(" It has a fraction, which would be lost.")
                : Convert.ChangeType(number, targetType, CultureInfo.InvariantCulture);
        }
        catch (OverflowException)
        {
            throw Unfit(" It is too large or too small for that type.");
        }
        catch (Exception e) when (e is InvalidCastException or FormatException)
        {
            throw Unfit("");
        }

        // The error of .NET is not the inner exception, since it quotes the value.
        InvalidOperationException Unfit(string why) => new(
            $"{Source(column, itemId)} holds a value of type {value.GetType().Name}, " +
            $"which cannot be converted to property '{entity.Name}.{column.Property.Name}' of type {PropertyTypes.NameOf(column.Property.PropertyType)}.{why}");
    }

    /// <summary>
    /// The enum member with exactly a choice's name. <see cref="Enum.Parse(Type, string)"/> alone would also accept
    /// numbers, comma-separated names and surrounding spaces, so a changed choice could be silently mis-mapped.
    /// </summary>
    private object MemberOf(Type enumType, string choice, ColumnMapping column, int itemId)
    {
        if (!_enumMembers.TryGetValue(enumType, out var members))
        {
            members = Enum.GetNames(enumType).ToDictionary(n => n, n => Enum.Parse(enumType, n), StringComparer.Ordinal);
            _enumMembers.Add(enumType, members);
        }

        return members.TryGetValue(choice, out var member)
            ? member
            : throw new InvalidOperationException(
                $"{Source(column, itemId)} holds a choice " +
                $"that matches no member of enum {enumType.Name} of property '{entity.Name}.{column.Property.Name}'. " +
                $"Choices match enum members by exact name; if the choices of the column changed in SharePoint, update the enum. " +
                $"Known members: {string.Join(", ", members.Keys)}.");
    }

    /// <summary>
    /// The user id a Person column holds for an <c>int</c> property, or <c>null</c> if it is empty; the user ids, in the
    /// column's order, it holds for a list property, none if it is empty. PnP.Core returns an empty Person column, single
    /// or multi-person, as one person value with id -1, whose other members must not be read.
    /// </summary>
    private object? UserIdsOf(object value, ColumnMapping column, int itemId)
    {
        IEnumerable<IFieldValue> people = value is IFieldValueCollection collection ? collection.Values : [(IFieldUserValue)value];
        var ids = people.Cast<IFieldUserValue>().Select(user => user.LookupId).Where(id => id > 0).ToList();
        if (PropertyTypes.IsIdList(column.Property.PropertyType))
        {
            return ids;
        }

        return ids.Count switch
        {
            0 => null,
            1 => ids[0],
            _ => throw new InvalidOperationException(
                $"{Source(column, itemId)} holds {ids.Count} people, but " +
                $"property '{entity.Name}.{column.Property.Name}' of type {column.Property.PropertyType.Name} holds one user id. " +
                "Map a multi-person column to an IReadOnlyList<int>."),
        };
    }

    /// <summary>What a Person column holds: a person value, or a collection of them.</summary>
    private static bool IsPersonValue([NotNullWhen(true)] object? value) =>
        value is IFieldUserValue || (value is IFieldValueCollection collection && collection.Values.All(v => v is IFieldUserValue));

    private string Source(ColumnMapping column, int itemId) => $"Column '{column.ColumnName}' of item {itemId} in List {entity.List} on Site {site}";
}
