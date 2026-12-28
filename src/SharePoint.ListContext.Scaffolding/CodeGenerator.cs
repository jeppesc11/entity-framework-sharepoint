namespace SharePoint.Lists.Scaffolding;

/// <summary>Generates the Entities and the List Context of a set of Lists: the same Lists, and the same names before, give the same files.</summary>
internal static class CodeGenerator
{
    /// <summary>Generates one file per List and one for the List Context.</summary>
    /// <param name="lists">The Lists.</param>
    /// <param name="options">What the generated code is called.</param>
    /// <param name="files">The C# files in the folder that the new ones are for; <c>null</c> for an empty folder.</param>
    /// <exception cref="ScaffoldingException">A name asked for cannot be used in C#, or git left a conflict in a generated file.</exception>
    public static ScaffoldedCode Generate(IReadOnlyList<SelectedList> lists, ScaffoldOptions options, IReadOnlyList<ScaffoldedFile>? files = null)
    {
        var earlier = EarlierNames.In(files ?? [], options.ContextName, lists);
        Names.Check(options, [.. lists.Where(l => l.EntityName is not null).Select(l => new AskedName(l.EntityName!, l.SiteRole, l.Schema.Url))]);

        var warnings = new List<string>();
        var entityNames = Names.Entities(lists, options, earlier, warnings);
        var setNames = Names.Sets(lists, entityNames, options, earlier, warnings);
        var entities = lists
            .Select((list, i) => EntityOf(list, entityNames[i], setNames[i], lookup => EntityReferencedBy(list, lookup), options, earlier, warnings))
            .ToList();
        return new ScaffoldedCode(
            [
                .. entities.Select(e => new ScaffoldedFile(ScaffoldedFile.NameOf(e.Name), EntityFile.Write(e, entities, options))),
                new ScaffoldedFile(ScaffoldedFile.NameOf(options.ContextName), ListContextFile.Write(entities, options)),
            ],
            warnings);

        string? EntityReferencedBy(SelectedList list, ColumnSchema lookup) =>
            lists.Zip(entityNames).Where(l => list.PointsAt(l.First, lookup)).Select(l => l.Second).FirstOrDefault();
    }

    /// <summary>Decides every property's name and type of a List's Entity, and warns about the columns left out of it.</summary>
    /// <param name="list">The List.</param>
    /// <param name="name">The Entity's name.</param>
    /// <param name="setName">The name of its <c>ListSet</c>.</param>
    /// <param name="referencedBy">The name of the Entity of the List a lookup column points at; <c>null</c> for any other column, or if that List is not scaffolded.</param>
    /// <param name="options">What is part of the generated code.</param>
    /// <param name="earlier">What the names stand for in the files that were generated earlier.</param>
    /// <param name="warnings">Where the warnings are added.</param>
    private static ScaffoldedEntity EntityOf(
        SelectedList list,
        string name,
        string setName,
        Func<ColumnSchema, string?> referencedBy,
        ScaffoldOptions options,
        EarlierNames earlier,
        List<string> warnings)
    {
        var properties = new List<ScaffoldedProperty>();
        var columns = list.Schema.Columns
            .Where(c => c.IsApprovalStatus ? list.Schema.RequiresApproval : IsPartOfModel(c) || (options.SystemColumns && IsSystemColumn(c)))
            .ToList();
        foreach (var column in columns)
        {
            if (column.IsDependentLookup)
            {
                var isRead = columns.Exists(c => !c.IsDependentLookup && c.LookupList == column.LookupList && referencedBy(c) is not null);
                warnings.Add(LeftOut(
                    list,
                    column,
                    "it shows a column of the List another lookup column points at, which " +
                    (isRead ? "is read through that lookup." : "the model cannot read, since that lookup is no navigation.")));
                continue;
            }

            if (ColumnTypes.PropertyType(column) is not { } type)
            {
                warnings.Add(LeftOut(list, column, "columns of that type are not supported."));
                continue;
            }

            var property = Names.Property(column);
            properties.Add(referencedBy(column) is { } referenced
                ? new ScaffoldedProperty(column, property, ColumnTypes.Navigation(column, referenced)) { Ids = ColumnTypes.LookupIds(column, property) }
                : new ScaffoldedProperty(column, property, type));
        }

        var entity = new ScaffoldedEntity(list, name, setName, WithUniqueNames(list, name, properties, earlier, warnings));
        if (NotSavedWhole(entity) is { } warning)
        {
            warnings.Add(warning);
        }

        warnings.AddRange(entity.Properties.Where(p => p.Column.IsApprovalStatus).Select(p => NotApproved(entity, p)));
        warnings.AddRange(entity.Properties.Where(p => p.Ids is null && p.Column.LookupList is not null).Select(p => NoNavigation(entity, p)));
        warnings.AddRange(entity.Properties
            .Where(p => p.Ids is not null || p.Column.Type is "User" or "UserMulti")
            .Where(p => list.Schema.Columns.Any(c => c.InternalName == $"{p.Column.InternalName}Id"))
            .Select(p => NotWrittenById(entity, p)));
        return entity;
    }

    /// <summary>Gives every property a name of its own, a navigation's id property included.</summary>
    private static List<ScaffoldedProperty> WithUniqueNames(
        SelectedList list, string entityName, List<ScaffoldedProperty> properties, EarlierNames earlier, List<string> warnings)
    {
        var before = earlier.PropertiesOf(list, entityName);
        var names = new Queue<string>(Names.Properties(list, entityName, properties.SelectMany(WantedBy).ToList(), before, earlier.Developers[entityName], warnings));
        return properties
            .Select(p => p with { Name = names.Dequeue(), Ids = p.Ids is null ? null : p.Ids with { Name = names.Dequeue() } })
            .ToList();

        IEnumerable<WantedName> WantedBy(ScaffoldedProperty property)
        {
            var column = $"column '{property.Column.InternalName}' ('{property.Column.DisplayName}')";
            yield return new WantedName(
                property.Name, property.Column.InternalName, property.Ids is null ? column : $"the navigation of lookup {column}", EarlierNamesOf(property.Column, holdsIds: false));
            if (property.Ids is { } ids)
            {
                yield return new WantedName(
                    ids.Name,
                    property.Column.InternalName,
                    $"the {(ColumnTypes.IsMultiValueLookup(property.Column) ? "ids" : "id")} of lookup {column}",
                    EarlierNamesOf(property.Column, holdsIds: true));
            }
        }

        IReadOnlyList<string> EarlierNamesOf(ColumnSchema column, bool holdsIds) =>
            before.Where(p => p.Column == column.InternalName && p.HoldsIds == holdsIds).Select(p => p.Name).ToList();
    }

    /// <summary>The warning about an Entity holding a property the library does not write; <c>null</c> for any other.</summary>
    private static string? NotSavedWhole(ScaffoldedEntity entity)
    {
        var notWritten = entity.Properties.Where(p => p.Ids is null && ColumnTypes.NotWritten(p.Column) is not null).ToList();
        if (notWritten.Count == 0)
        {
            return null;
        }

        var lookups = notWritten.Where(p => ListOf(entity.List, p.Column) is { IsDocumentLibrary: false }).Select(p => p.Name).ToList();
        var required = notWritten.Where(p => p.Column.Required).Select(p => p.Name).ToList();
        return $"Entity {entity.Name} (List {entity.List.Schema.Url} in Site Role {entity.List.SiteRole}) cannot be added, nor updated without naming the properties to write, " +
            $"since the library does not write {Joined(notWritten.Select(p => $"{p.Name} ({ColumnTypes.NotWritten(p.Column)})"))}. " +
            $"To {(required.Count == 0 ? "do either" : "update one whole")}, mark each as only read with {Joined(notWritten.Select(p => $"HasReadOnlyColumn(e => e.{p.Name})"))}" +
            (lookups.Count == 0 ? "." : $", or scaffold the {(lookups.Count == 1 ? "List" : "Lists")} {Joined(lookups)} {(lookups.Count == 1 ? "points" : "point")} at too.") +
            (required.Count == 0 ? "" : $" {StillNotAdded(required, areLookups: required.All(lookups.Contains))}");
    }

    /// <summary>
    /// What the warning about an Entity says of its required columns: the library adds no item that leaves one empty, as it does with one that is only read, unless SharePoint fills
    /// in a default value. Whether the column has one is not read.
    /// </summary>
    private static string StillNotAdded(List<string> required, bool areLookups)
    {
        var isOne = required.Count == 1;
        return $"{Joined(required)} {(isOne ? "is" : "are")} required, so none can be added then either, unless {(isOne ? "it has a default value" : "they have default values")}: " +
            (areLookups ? $"scaffold the {(isOne ? "List it points" : "Lists they point")} at instead." : "make new items with PnP.Core.");
    }

    /// <summary>
    /// The warning about a List that requires approval. Microsoft writes that those who may manage it see the items that are not approved too, and an application that signs in
    /// as itself often may. What SharePoint gives one is not verified on a tenant yet, so the warning says that it may.
    /// </summary>
    private static string NotApproved(ScaffoldedEntity entity, ScaffoldedProperty status) =>
        $"List {entity.List.Schema.Url} in Site Role {entity.List.SiteRole} requires approval, and queries may return items that are not approved. " +
        $"To leave those out, filter with Where(e => e.{status.Name} == 0).";

    /// <summary>The warning about a lookup that is read as a field value: which List it points at, and whether to scaffold that too.</summary>
    private static string NoNavigation(ScaffoldedEntity entity, ScaffoldedProperty lookup)
    {
        var siteRole = entity.List.SiteRole;
        return $"{entity.Name}.{lookup.Name} is a field value and no navigation, since its List" +
            ListOf(entity.List, lookup.Column) switch
            {
                null => $" was not found on the Site in Site Role {siteRole}: it is on another Site, was deleted, or you have no access to it. " +
                    $"All that is known of it is its id, {lookup.Column.LookupList}.",
                { IsDocumentLibrary: true } library => $", {library.Url} in Site Role {siteRole}, is a document library, which cannot be scaffolded.",
                var other => $", {other.Url} in Site Role {siteRole}, is not scaffolded: scaffold it too, with {ListSelection.OptionToAdd(siteRole, other, entity.List.EveryVisibleList)}.",
            };
    }

    /// <summary>
    /// The warning about a lookup or Person column <c>X</c> of a List that also has a column <c>XId</c>, which SharePoint's REST
    /// API would write instead: the library refuses to write it, and its validation reports it.
    /// </summary>
    private static string NotWrittenById(ScaffoldedEntity entity, ScaffoldedProperty property)
    {
        var (written, column) = (property.Ids?.Name ?? property.Name, property.Column.InternalName);
        return $"{entity.Name}.{written} cannot be written: SharePoint calls the id of column '{column}' '{column}Id', and the List has another column of that " +
            $"name, which it would write instead. Mark it as only read with HasReadOnlyColumn(e => e.{written}), or ValidateModelAsync fails." +
            (property.Column.Required ? " The column is required, so items can then only be added through the model if it has a default value." : "");
    }

    /// <summary>The List a lookup column points at, if it is on the column's own Site: SharePoint also takes one that is not.</summary>
    private static SiteList? ListOf(SelectedList list, ColumnSchema lookup) => list.SiteLists.FirstOrDefault(l => l.Id == lookup.LookupList);

    /// <summary>The items as a sentence lists them.</summary>
    public static string Joined(IEnumerable<string> items)
    {
        var all = items.ToList();
        return all.Count == 1 ? all[0] : $"{string.Join(", ", all[..^1])} and {all[^1]}";
    }

    /// <summary>
    /// Whether a column is one users see and fill in: not hidden, and not one of the system columns a List comes with. Those
    /// are read-only, or Computed, or Attachments, which <c>Title</c> and a calendar's <c>EventDate</c> are not (verified on a tenant).
    /// </summary>
    private static bool IsPartOfModel(ColumnSchema column) =>
        !column.Hidden && (!column.FromBaseType || (!column.ReadOnly && column.Type is not ("Computed" or "Attachments")));

    /// <summary>Whether a column is one SharePoint fills in on every item, which can be asked for.</summary>
    private static bool IsSystemColumn(ColumnSchema column) =>
        column is { FromBaseType: true, InternalName: "Created" or "Modified" or "Author" or "Editor" };

    private static string LeftOut(SelectedList list, ColumnSchema column, string why) =>
        $"Column '{column.InternalName}' ('{column.DisplayName}') of List {list.Schema.Url} in Site Role {list.SiteRole}, of type {column.Type}" +
        $"{(column.ResultType is null ? "" : $" ({column.ResultType})")}, is left out: {why}" +
        (column is { Required: true, ReadOnly: false } ? " It is required, so items can only be added through the model if it has a default value." : "");
}
