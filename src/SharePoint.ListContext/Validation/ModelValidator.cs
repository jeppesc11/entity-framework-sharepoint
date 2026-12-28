using PnP.Core.Model.SharePoint;
using SharePoint.Lists.Gateway;
using SharePoint.Lists.Modeling;
using SharePoint.Lists.Writing;

namespace SharePoint.Lists.Validation;

/// <summary>Checks the model against the concrete Sites a <see cref="ListContext"/> binds.</summary>
/// <remarks>
/// Lists and schemas are read from each Site again, whatever the metadata cache holds, which may be as they were before the
/// Site was changed. From then on it holds what was read here.
/// </remarks>
internal static class ModelValidator
{
    /// <summary>Throws for all deviations that stop more than an Add.</summary>
    public static async Task ValidateAsync(
        ListContext context,
        ListModel model,
        CancellationToken cancellationToken)
    {
        var deviations = (await DeviationsAsync(context, model, cancellationToken).ConfigureAwait(false)).Where(d => !d.StopsOnlyAdds).ToList();
        if (deviations.Count > 0)
        {
            var count = deviations.Count == 1 ? "1 deviation" : $"{deviations.Count} deviations";
            throw new InvalidOperationException(
                $"The Sites bound to List Context '{context.GetType().Name}' deviate from its model ({count}):" +
                string.Concat(deviations.Select(d => $"{Environment.NewLine}- {d}")));
        }
    }

    /// <summary>Every deviation of the Sites, by Site Role, List and Entity in the order the model has them.</summary>
    public static async Task<IReadOnlyList<ModelDeviation>> DeviationsAsync(
        ListContext context,
        ListModel model,
        CancellationToken cancellationToken)
    {
        // Every Site Role the model uses must be bound before anything is requested.
        var siteRoles = model.Entities
            .GroupBy(e => e.SiteRole, StringComparer.Ordinal)
            .Select(g => (Site: context.SiteFor(g.Key), Entities: g.ToList()))
            .ToList();

        var deviations = new List<ModelDeviation>();
        foreach (var (site, entities) in siteRoles)
        {
            var lists = entities.Select(e => e.List).Distinct().ToList();
            var found = await context.Metadata.LookAgainAsync(site, lists, cancellationToken).ConfigureAwait(false);

            foreach (var group in entities.GroupBy(e => e.List))
            {
                var schema = found.FirstOrDefault(l => l.Identity == group.Key) is { } list
                    ? await context.Metadata.ReloadSchemaAsync(site, list, cancellationToken).ConfigureAwait(false)
                    : null;
                deviations.AddRange(group.SelectMany(entity => schema is null ? [new(site, $"{entity.List}", column: null, entity.NoList(site))] : DeviationsOf(entity, schema, site)));
            }
        }

        return deviations;
    }

    /// <summary>What an Entity's List on a Site has that its model does not say, or lacks.</summary>
    private static IEnumerable<ModelDeviation> DeviationsOf(EntityModel entity, ListSchema schema, Uri site)
    {
        return entity.Columns.Select(column => Of(column.ColumnName, DeviationOf(column, entity, schema, site)))
            .Concat(WrittenColumns.Writable(entity).Select(written => Of(written.ColumnName, DeviationOf(written, entity, schema, site))))
            .Concat(entity.Lookups.Select(lookup => Of(lookup.LookupColumn, DeviationOf(lookup, entity, schema, site))))
            .OfType<ModelDeviation>()
            .Concat(WrittenValues.LeftEmptyByEveryAdd(entity, schema).Where(IsOfThisSite).Select(OnlyForAdds));

        ModelDeviation? Of(string column, string? why) => why is null ? null : new(site, $"{entity.List}", column, why);

        ModelDeviation OnlyForAdds(ColumnSchema required) =>
            new(site, $"{entity.List}", required.InternalName, $"Column '{required.InternalName}' of List {entity.List} on Site {site} is required and has no default value, but " +
                $"{WrittenValues.WhyNeverWritten(entity, required)}, so every Add of '{entity.Name}' is refused. Map a property to it that can be written, and give it a value, or give " +
                "the column a default value in SharePoint.", stopsOnlyAdds: true);

        // A library requires a name of each file. No Add to one is saved on any Site, since a file needs content, so that is not how this Site differs.
        static bool IsOfThisSite(ColumnSchema required) => required.Type is not FieldType.File;
    }

    /// <summary>What is wrong with the column a property maps to; <c>null</c> for nothing.</summary>
    private static string? DeviationOf(ColumnMapping column, EntityModel entity, ListSchema schema, Uri site)
    {
        if (entity.Lacks(column.ColumnName, schema))
        {
            return null;
        }

        var property = column.Property;
        if (schema.FindColumn(column.ColumnName) is not { } found)
        {
            return $"List {entity.List} on Site {site} has no column '{column.ColumnName}' for property '{entity.Name}.{property.Name}'.";
        }

        if (PropertyTypes.IsDay(property.PropertyType) && !found.IsDateOnly)
        {
            return entity.NoDays(column, found, site);
        }

        return IsCompatible(property.PropertyType, found)
            ? null
            : $"Column '{column.ColumnName}' of List {entity.List} on Site {site} is of type {found.TypeName}" +
              (found.AllowsMultipleValues ? " (multi-value)" : string.Empty) +
              $", which is not compatible with property '{entity.Name}.{property.Name}' of type {PropertyTypes.NameOf(property.PropertyType)}.";
    }

    /// <summary>A lookup or person that would be written to another column. A field value can be meant for reading only.</summary>
    private static string? DeviationOf(WrittenColumn written, EntityModel entity, ListSchema schema, Uri site)
    {
        if (WrittenColumns.IsSystemColumn(written.ColumnName) || PropertyTypes.IsFieldValue(written.Property.PropertyType))
        {
            return null;
        }

        return written.ColumnWithItsName(schema) is not { } other
            ? null
            : $"Column '{written.ColumnName}' of List {entity.List} on Site {site} cannot be written from property " +
              $"'{entity.Name}.{written.Property.Name}': SharePoint's REST API calls it '{other}', as another column of the List is " +
              $"called, and would write that one. To only read it, {HowToOnlyRead(written, entity)}.";
    }

    /// <summary>What to do for a column that cannot be written, as the end of a sentence.</summary>
    private static string HowToOnlyRead(WrittenColumn written, EntityModel entity)
    {
        var name = written.Property.Name;
        var others = WrittenColumns.OthersOn(entity, written);
        if (others.Count == 0)
        {
            return $"mark it with HasReadOnlyColumn(e => e.{name})";
        }

        return others.FirstOrDefault(c => PropertyTypes.IsFieldValue(c.Property.PropertyType)) is { } value
            ? $"leave this property out of the model with Ignore(e => e.{name}): '{entity.Name}.{value.Property.Name}' reads it still"
            : "leave all but one of the properties that are mapped to it out of the model with Ignore, and validate again";
    }

    /// <summary>
    /// What is wrong with the column a lookup follows, to which neither its navigation nor its id property maps: it must exist,
    /// allow multiple values exactly when the navigation is a collection, and hold the id for a single one. <c>null</c> for nothing.
    /// </summary>
    private static string? DeviationOf(LookupRelationship lookup, EntityModel entity, ListSchema schema, Uri site)
    {
        if (entity.Lacks(lookup.LookupColumn, schema))
        {
            return null;
        }

        if (schema.FindColumn(lookup.LookupColumn) is not { } found)
        {
            return $"List {entity.List} on Site {site} has no lookup column '{lookup.LookupColumn}' for Lookup Relationship '{lookup}'.";
        }

        if (found.Type is not FieldType.Lookup)
        {
            return $"Column '{lookup.LookupColumn}' of List {entity.List} on Site {site} is of type {found.Type}, " +
                $"which is not a lookup column for Lookup Relationship '{lookup}'.";
        }

        if (found.AllowsMultipleValues != lookup.HoldsSeveral)
        {
            return $"Column '{lookup.LookupColumn}' of List {entity.List} on Site {site} is a " +
                (found.AllowsMultipleValues ? "multi-value" : "single-value") +
                $" lookup column, which cannot back the {(lookup.HoldsSeveral ? "collection" : "single")} navigation of " +
                $"Lookup Relationship '{lookup}'.";
        }

        return found.IsDependentLookup && lookup is SingleLookupRelationship single ? single.DependentLookup(site) : null;
    }

    /// <summary>
    /// Whether a column of this type can fill a property of this type, judged by kind: text columns fill strings and enums,
    /// number columns fill numbers, person columns fill person values, and so on. The table is stricter than the
    /// materializer, which would for example turn a number into a string, because such a mismatch is drift, not intent.
    /// It judges only what it knows: a property type outside the table, or a string, boolean, number, date or enum
    /// property on a column whose type does not tell what its values are (e.g. Calculated or Computed), never fails
    /// validation on type alone.
    /// </summary>
    /// <remarks>
    /// A single field value (lookup, person, managed metadata) needs a column holding one value, and an
    /// <see cref="IFieldValueCollection"/> one allowing multiple values, as <see cref="ColumnSchema.AllowsMultipleValues"/>
    /// tells. Every managed metadata column is <see cref="FieldType.Invalid"/>, so that pairing is judged by kind only.
    /// </remarks>
    private static bool IsCompatible(Type propertyType, ColumnSchema column)
    {
        if (OwnValueType.Of(propertyType) is { } own)
        {
            return own.IsFor(column);
        }

        if (HeldBy(column) is { } held)
        {
            return propertyType.IsAssignableFrom(held);
        }

        // User ids: a list of them only on a multi-person column, one on a Person column (or as a number).
        if (PropertyTypes.IsIdList(propertyType))
        {
            return column.Type is FieldType.User && column.AllowsMultipleValues;
        }

        // A MultiChoice column's choices, as PnP.Core reads them: a list of text.
        if (PropertyTypes.IsTextList(propertyType))
        {
            return column.Type is FieldType.MultiChoice;
        }

        if (column.Type is FieldType.User && PropertyTypes.IsId(propertyType))
        {
            return !column.AllowsMultipleValues;
        }

        if (PropertyTypes.IsFieldValue(propertyType))
        {
            return FitsFieldValue(propertyType, column);
        }

        return !IsKnown(column.Type) || FitsValue(propertyType, column.Type);
    }

    /// <summary>
    /// What PnP.Core reads of a column whose kind is Invalid though its values are known: a field value, for an empty one too.
    /// <c>null</c> for any other column.
    /// </summary>
    private static Type? HeldBy(ColumnSchema column) =>
        column.TypeAsString switch
        {
            "TaxonomyFieldType" => typeof(FieldTaxonomyValue),
            ColumnSchema.MultiTaxonomyType => typeof(FieldValueCollection),
            "Location" => typeof(FieldLocationValue),
            "Thumbnail" => typeof(FieldThumbnailValue),
            _ => null,
        };

    /// <summary>Whether a column holds what a property of a field value type, or a collection of them, is for.</summary>
    private static bool FitsFieldValue(Type propertyType, ColumnSchema column)
    {
        if (typeof(IFieldValueCollection).IsAssignableFrom(propertyType))
        {
            return column.AllowsMultipleValues && column.Type is FieldType.Lookup or FieldType.User or FieldType.Invalid;
        }

        if (column.AllowsMultipleValues)
        {
            return false;
        }

        // A person value is a lookup value, so the narrower type is matched first.
        if (typeof(IFieldUserValue).IsAssignableFrom(propertyType))
        {
            return column.Type is FieldType.User;
        }

        if (typeof(IFieldLookupValue).IsAssignableFrom(propertyType))
        {
            return column.Type is FieldType.Lookup or FieldType.User;
        }

        if (typeof(IFieldUrlValue).IsAssignableFrom(propertyType))
        {
            return column.Type is FieldType.URL;
        }

        return !typeof(IFieldTaxonomyValue).IsAssignableFrom(propertyType) || column.Type is FieldType.Invalid;
    }

    /// <summary>Whether a column of a known kind holds what a property of any other type is for.</summary>
    private static bool FitsValue(Type propertyType, FieldType columnType)
    {
        if (PropertyTypes.IsOffset(propertyType))
        {
            return columnType is FieldType.DateTime;
        }

        var type = PropertyTypes.WithoutNull(propertyType);
        if (type.IsEnum)
        {
            // The materializer matches a choice, or any other text, to an enum member by name.
            return columnType is FieldType.Text or FieldType.Note or FieldType.Choice;
        }

        if (PropertyTypes.IsNumber(type))
        {
            return columnType is FieldType.Number or FieldType.Currency or FieldType.Integer or FieldType.Counter;
        }

        return Type.GetTypeCode(type) switch
        {
            TypeCode.String => columnType is FieldType.Text or FieldType.Note or FieldType.Choice or FieldType.ContentTypeId,
            TypeCode.Boolean => columnType is FieldType.Boolean,
            TypeCode.DateTime => columnType is FieldType.DateTime,
            _ => true,
        };
    }

    /// <summary>Column types whose values have a known kind.</summary>
    private static bool IsKnown(FieldType columnType) =>
        columnType is FieldType.Text or FieldType.Note or FieldType.Choice or FieldType.MultiChoice or FieldType.Boolean
            or FieldType.DateTime or FieldType.Number or FieldType.Currency or FieldType.Integer or FieldType.Counter
            or FieldType.Lookup or FieldType.User or FieldType.URL or FieldType.ContentTypeId;
}
