using System.Reflection;
using System.Text;
using System.Text.Json;
using PnP.Core.Model.SharePoint;
using SharePoint.Lists.Gateway;
using SharePoint.Lists.Modeling;

namespace SharePoint.Lists.Writing;

/// <summary>What an Add or Update writes, checked against its List's schema: its body, or why it is refused.</summary>
internal abstract record Payload
{
    private Payload()
    {
    }

    /// <param name="Json">The column values as a JSON object, keyed by internal name.</param>
    /// <param name="Columns">The columns.</param>
    public sealed record Written(string Json, IReadOnlyList<WrittenColumn> Columns) : Payload;

    /// <param name="Why">The message for the developer, which says what cannot be written to which column, and why.</param>
    public sealed record Refused(Refusal Why) : Payload;
}

/// <summary>
/// The JSON body of a write request: an Entity's column values, keyed by the names SharePoint has for the columns in a request, as
/// <see cref="ColumnWriters"/> write them. Which columns are written is <see cref="WrittenColumns"/>' to say, and whether their
/// values may be <see cref="WrittenValues"/>'. A column of any type not verified on a tenant is refused.
/// </summary>
internal static class ItemPayload
{
    /// <summary>The column types the library writes, for a message.</summary>
    private const string WrittenTypes =
        "Text, Note, Number, Currency, Integer, Boolean, DateTime, Choice, MultiChoice, Hyperlink, Lookup and multi-value Lookup " +
        "(by id), Person (by user id), single-value managed metadata (by term id) and content type (by id)";

    /// <summary>The columns an Add or Update writes, as its body, or why it cannot be written.</summary>
    /// <param name="change">The Add or Update.</param>
    /// <param name="versions">What the List Context remembers of the instances it read.</param>
    /// <param name="schema">Its List's schema.</param>
    /// <param name="site">The Site its List is written on.</param>
    /// <param name="zone">The Site's time zone, needed if the Entity has a property holding a day.</param>
    public static Payload Of(PendingChange change, ItemVersions versions, ListSchema schema, Uri site, SiteTimeZone? zone)
    {
        if (WrittenTwice(change, schema, site, zone) is { } twice)
        {
            return new Payload.Refused(twice);
        }

        var columns = WrittenValues.ColumnsOf(change, versions, schema);
        if (WrittenValues.WhyRefused(change, columns, schema, site) is { } refusal)
        {
            return new Payload.Refused(refusal);
        }

        using var body = new MemoryStream();
        using (var json = new Utf8JsonWriter(body))
        {
            var writer = new Writer(json, change, property => property.GetValue(change.Entity), schema, site, zone);
            json.WriteStartObject();
            foreach (var column in columns)
            {
                if (writer.Write(column) is { } reason)
                {
                    return new Payload.Refused(reason);
                }
            }

            json.WriteEndObject();
        }

        return new Payload.Written(Encoding.UTF8.GetString(body.ToArray()), columns);
    }

    /// <summary>
    /// Why a change is refused that would write one column from several properties; <c>null</c> if it would not. It is, whether or not they agree, and whatever
    /// else a change leaves out for what it holds, so that no item is saved by a change that is refused for the next one.
    /// </summary>
    private static Refusal.OfChange? WrittenTwice(PendingChange change, ListSchema schema, Uri site, SiteTimeZone? zone)
    {
        // A column that the List lacks is not written, or refused for that.
        var twice = change.Columns.Of(change.Model, schema)
            .Where(c => schema.FindColumn(c.ColumnName) is not null)
            .GroupBy(c => c.ColumnName, StringComparer.Ordinal)
            .FirstOrDefault(properties => properties.Count() > 1);
        if (twice is null)
        {
            return null;
        }

        var (writable, others) = (twice.Where(IsWritten).ToList(), twice.Where(c => !IsWritten(c)).ToList());
        var whatToDo = writable switch
        {
            [] => "without this one, which the library writes from none of these",
            [var only] => $"with '{only.Property.Name}' for this one, or leave {Ignored(others)}",
            _ => $"with only one of these, or leave {(writable.Count == 2 ? "one" : "all but one")} of them out of the model, e.g. with Ignore(e => e.{writable[0].Property.Name})",
        };
        return new(change.MessageOf(site,
            $"properties {string.Join(" and ", twice.Select(c => $"'{change.Model.Name}.{c.Property.Name}'"))} are {(twice.Count() == 2 ? "both" : "all")} " +
            $"mapped to column '{twice.Key}', and it would be written from each of them. Name the columns to save, {whatToDo}."), PropertyName: null);

        // By the type of the property, and so with no value of it: what one item holds says nothing of the next.
        bool IsWritten(WrittenColumn column)
        {
            using var json = new Utf8JsonWriter(Stream.Null);
            json.WriteStartObject();
            return column.ColumnWithItsName(schema) is null && new Writer(json, change, _ => null, schema, site, zone).Write(column) is null;
        }

        static string Ignored(IReadOnlyList<WrittenColumn> properties) =>
            $"{string.Join(" and ", properties.Select(c => $"'{c.Property.Name}'"))} out of the model with {string.Join(" and ", properties.Select(c => $"Ignore(e => e.{c.Property.Name})"))}";
    }

    /// <summary>
    /// Writes the columns of one change, with what <paramref name="valueOf"/> gives for a property. Each method returns why its column cannot be written, or
    /// <c>null</c> once it is.
    /// </summary>
    private sealed class Writer(Utf8JsonWriter json, PendingChange change, Func<PropertyInfo, object?> valueOf, ListSchema schema, Uri site, SiteTimeZone? zone)
    {
        private readonly EntityModel _model = change.Model;

        public Refusal? Write(WrittenColumn column) =>
            column.As switch
            {
                WrittenAs.LookupId => WriteLookup(column, several: false),
                WrittenAs.LookupIds => WriteLookup(column, several: true),
                _ => WriteColumn(column),
            };

        /// <summary>What a lookup column points at, from the id property of its Relationship: one id, or several.</summary>
        private Refusal.OfModel? WriteLookup(WrittenColumn column, bool several)
        {
            var found = schema.FindColumn(column.ColumnName);
            if (found is not { Type: FieldType.Lookup } || found.AllowsMultipleValues != several)
            {
                return new($"Property '{NameOf(column)}' holds the {(several ? "ids of a multi-value" : "id of a")} lookup column '{column.ColumnName}', " +
                    $"but List {_model.List} on Site {site} " +
                    (found is null
                        ? $"has no such column. {EntityModel.OptionalColumnHint(column.Property.Name)}"
                        : $"has it as a {(found.AllowsMultipleValues ? "multi-value " : "")}{found.Type} column.") +
                    " Nothing was sent.");
            }

            json.WritePropertyName(NameById(column));
            if (several)
            {
                ColumnWriters.WriteIds(json, (IEnumerable<int>?)ValueOf(column) ?? []);
            }
            else
            {
                ColumnWriters.WriteId(json, (int?)ValueOf(column));
            }

            return null;
        }

        /// <summary>A mapped column, by the type it has in the List's schema.</summary>
        private Refusal? WriteColumn(WrittenColumn column)
        {
            if (schema.FindColumn(column.ColumnName) is not { } found)
            {
                return new Refusal.OfModel(_model.NoSuchColumn(new ColumnMapping(column.Property, column.ColumnName), site).Message);
            }

            if (found.Type is FieldType.User)
            {
                return WritePeople(column, found);
            }

            if (found.Type is FieldType.Lookup)
            {
                return WhyNotAsValue(column, found);
            }

            if (found.IsTaxonomy)
            {
                return WriteTerm(column, found);
            }

            if (ColumnWriters.Of(found.Type) is not { } write)
            {
                return new Refusal.OfModel($"Property '{NameOf(column)}' maps to {found.TypeName} {ColumnOf(column)}, " +
                    $"which the library does not write: only {WrittenTypes} columns are verified for writing. Nothing was sent.");
            }

            var value = ValueOf(column);
            if (value is DateOnly day && found.IsDateOnly && zone is not null)
            {
                value = zone.StartOf(day);
            }

            if (value is Enum member && found.Type == FieldType.Choice)
            {
                value = EnumChoices.NameToSave(member, found.Choices);
            }

            json.WritePropertyName(NameInRequest(column));
            return write(json, value, column.Property.PropertyType) ? null : new Refusal.OfModel($"{CannotBeWrittenTo(column, $"{found.Type}")}. Nothing was sent.");
        }

        /// <summary>A lookup that is mapped as a column, which only holds what is read of it.</summary>
        private Refusal WhyNotAsValue(WrittenColumn column, ColumnSchema found)
        {
            var reason = $"Property '{NameOf(column)}' maps to {(found.AllowsMultipleValues ? "multi-value " : "")}Lookup {ColumnOf(column)} as a column, " +
                "which the library does not write: a lookup is written by id, through the id property of its Relationship";
            var others = WrittenColumns.OthersOn(_model, column);
            if (others.FirstOrDefault(c => c.As is not WrittenAs.Value) is { } byId)
            {
                return new Refusal.OfChange($"{reason}. Name '{byId.Property.Name}' instead. Nothing was sent.", column.Property.Name);
            }

            return new Refusal.OfModel($"{reason}, e.g. HasOne(e => e.Navigation).ViaLookup(\"{column.ColumnName}\", e => e.NavigationId). Map it that way, or " +
                (others.Count == 0 ? $"mark it with HasReadOnlyColumn(e => e.{column.Property.Name})." : "name the other columns to save those.") +
                " Nothing was sent.");
        }

        /// <summary>
        /// A Person column's user id, or <c>null</c> for nobody; a multi-person column's user ids, <c>[]</c> for nobody. SharePoint
        /// stores any id it is given, without checking that it is a user of the Site.
        /// </summary>
        private Refusal? WritePeople(WrittenColumn column, ColumnSchema found)
        {
            var (value, type) = (ValueOf(column), column.Property.PropertyType);
            if (found.AllowsMultipleValues && UserIdsOf(value, type) is { } ids)
            {
                json.WritePropertyName(NameById(column));
                ColumnWriters.WriteIds(json, ids);
                return null;
            }

            if (!found.AllowsMultipleValues && (PropertyTypes.IsId(type) || typeof(IFieldUserValue).IsAssignableFrom(type)))
            {
                json.WritePropertyName(NameById(column));
                ColumnWriters.WriteId(json, UserIdOf(value));
                return null;
            }

            var reason = $"{CannotBeWrittenTo(column, found.AllowsMultipleValues ? "multi-person" : "Person")}: " +
                $"map a Person column to an int? holding a user id, or an {nameof(IFieldUserValue)}, and a multi-person column to an IReadOnlyList<int>, or " +
                $"an {nameof(IFieldValueCollection)} of them. Nothing was sent.";

            // A collection fits several people by its type, so this one holds something else.
            return found.AllowsMultipleValues && typeof(IFieldValueCollection).IsAssignableFrom(type)
                ? new Refusal.OfChange(reason, column.Property.Name)
                : new Refusal.OfModel(reason);
        }

        /// <summary>The user a property holds, by id or as a person value, which has the id -1 for nobody.</summary>
        private static int? UserIdOf(object? value) =>
            value switch
            {
                int id => id,
                IFieldUserValue { LookupId: > 0 and var id } => id,
                _ => null,
            };

        /// <summary>The users a property of this type holds, by id or as person values; <c>null</c> if it holds something else.</summary>
        private static IEnumerable<int>? UserIdsOf(object? value, Type type)
        {
            if (PropertyTypes.IsIdList(type))
            {
                return (IEnumerable<int>?)value ?? [];
            }

            if (!typeof(IFieldValueCollection).IsAssignableFrom(type))
            {
                return null;
            }

            var held = ((IFieldValueCollection?)value)?.Values ?? [];
            return held.All(v => v is IFieldUserValue) ? held.Select(UserIdOf).OfType<int>() : null;
        }

        /// <summary>A managed metadata column's term, by its id. Only a column holding one term is written.</summary>
        private Refusal.OfModel? WriteTerm(WrittenColumn column, ColumnSchema found)
        {
            if (found.AllowsMultipleValues)
            {
                // Verified on a tenant: SharePoint refuses every array of terms for the column (500, "Cannot deserialize
                // data for type TaxonomyFieldValueCollection"), [] included, and null (400); it takes terms only through the
                // column's hidden note column, which the library does not write.
                return new($"Property '{NameOf(column)}' maps to multi-value managed metadata {ColumnOf(column)}, which the library does not write: " +
                    "SharePoint's REST API refuses its terms as a collection. To save the other columns, name them" +
                    (WrittenColumns.OthersOn(_model, column).Count == 0 ? $", or mark this one with HasReadOnlyColumn(e => e.{column.Property.Name})." : ".") +
                    " Nothing was sent.");
            }

            // By the property's type, not its value: a null of any other type is refused too.
            if (!PropertyTypes.IsTerm(column.Property.PropertyType))
            {
                return new($"{CannotBeWrittenTo(column, "managed metadata")}: map it to a {nameof(TermValue)}, or an {nameof(IFieldTaxonomyValue)}, whose term id is written. Nothing was sent.");
            }

            json.WritePropertyName(NameInRequest(column));
            ColumnWriters.WriteTerm(json, ValueOf(column));
            return null;
        }

        private object? ValueOf(WrittenColumn column) => valueOf(column.Property);

        /// <summary>
        /// What SharePoint calls a column in a request. OData takes no name that starts with an underscore, as the internal name of a
        /// column called <c>Økonomi</c> or <c>1. kvartal</c> does, so SharePoint puts <c>OData_</c> before it (verified on a tenant).
        /// </summary>
        private static string NameInRequest(WrittenColumn column) =>
            column.ColumnName.StartsWith('_') ? $"OData_{column.ColumnName}" : column.ColumnName;

        /// <summary>What SharePoint calls a lookup or Person column written by id: <c>&lt;Column&gt;Id</c>.</summary>
        private static string NameById(WrittenColumn column) => $"{NameInRequest(column)}Id";

        private string NameOf(WrittenColumn column) => $"{_model.Name}.{column.Property.Name}";

        private string ColumnOf(WrittenColumn column) => $"column '{column.ColumnName}' of List {_model.List} on Site {site}";

        private string CannotBeWrittenTo(WrittenColumn column, string kind) =>
            $"Property '{NameOf(column)}' of type {PropertyTypes.NameOf(column.Property.PropertyType)} cannot be written to {kind} {ColumnOf(column)}";
    }
}
