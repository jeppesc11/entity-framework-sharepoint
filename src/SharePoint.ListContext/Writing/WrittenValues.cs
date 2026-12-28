using PnP.Core.Model.SharePoint;
using SharePoint.Lists.Gateway;
using SharePoint.Lists.Modeling;
using SharePoint.Lists.Querying;

namespace SharePoint.Lists.Writing;

/// <summary>
/// Tells, once the List's schema is read and before anything is sent, why an Add or Update is refused: it writes what its columns
/// cannot hold, or what cannot be written as meant. Each reason names the Entity, the item, the property, the column, the List
/// and the Site.
/// </summary>
internal static class WrittenValues
{
    /// <summary>The columns an Add or Update writes to a List with this schema.</summary>
    /// <param name="change">The Add or Update.</param>
    /// <param name="versions">What the List Context remembers of the instances it read.</param>
    /// <param name="schema">The List's schema.</param>
    public static IReadOnlyList<WrittenColumn> ColumnsOf(PendingChange change, ItemVersions versions, ListSchema schema) =>
        change.Columns.Of(change.Model, schema).Where(c => !IsLeftOut(change, c, versions, schema) && !IsAsRead(change, c, versions)).ToList();

    /// <summary>Why the change is refused, as a whole message; <c>null</c> if it is not.</summary>
    /// <param name="change">The Add or Update.</param>
    /// <param name="columns">The columns it writes.</param>
    /// <param name="schema">Its List's schema.</param>
    /// <param name="site">The Site its List is written on.</param>
    public static Refusal? WhyRefused(PendingChange change, IReadOnlyList<WrittenColumn> columns, ListSchema schema, Uri site)
    {
        var refusal = columns.Select(column => WhyRefused(change, column, schema, site)).FirstOrDefault(r => r is not null)
            ?? RequiredColumnLeftEmpty(change, columns, schema);
        return refusal is null ? null : refusal with { Reason = change.MessageOf(site, refusal.Reason) };
    }

    /// <summary>What is wrong with one column, by the first rule that finds anything; <c>null</c> if none does.</summary>
    private static Refusal? WhyRefused(PendingChange change, WrittenColumn column, ListSchema schema, Uri site)
    {
        var found = schema.FindColumn(column.ColumnName);
        return OfChange(LackingColumn(change, column, schema) ?? ReadOnlyColumn(change, column, found))
            ?? OfModel(NamedLikeAnother(change, column, schema))
            ?? OfChange(NoContentTypeOfTheList(change, column, schema, found))
            ?? OfModel(NoDay(change, column, found, site))
            ?? OfChange(
                NoId(change, column, found)
                ?? NobodyKnown(change, column)
                ?? Unsendable(change, column)
                ?? TooLongANumber(change, column, found)
                ?? NoChoiceOfTheColumn(change, column, found));

        Refusal? OfChange(string? reason) => reason is null ? null : new Refusal.OfChange(reason, column.Property.Name);
        static Refusal? OfModel(string? reason) => reason is null ? null : new Refusal.OfModel(reason);
    }

    /// <summary>
    /// Whether a change leaves out a column that it does not name, because the Entity holds nothing for it: an
    /// Optional Column the Site lacks, or lacked as far as was known when the Entity was read, or a content type, without which SharePoint gives a new item the List's default and
    /// leaves an existing item's as it is.
    /// </summary>
    private static bool IsLeftOut(PendingChange change, WrittenColumn column, ItemVersions versions, ListSchema schema) =>
        !change.Columns.Names(column.Property) &&
        (change.Model.Lacks(column.ColumnName, schema) || versions.WasReadWithout(change.Entity, column.ColumnName) || schema.FindColumn(column.ColumnName) is { IsContentType: true }) &&
        IsEmpty(column.Property.GetValue(change.Entity));

    /// <summary>
    /// Whether an Update leaves out a multi-value lookup that it does not name, because the Entity holds the ids as they were read: they
    /// lack any Hidden Reference the item has, and writing them back would remove it from the item, without an error. An Add writes
    /// them, as there is no item yet that they were read of.
    /// </summary>
    private static bool IsAsRead(PendingChange change, WrittenColumn column, ItemVersions versions) =>
        !change.Columns.Names(column.Property) && versions.HoldsIdsAsRead(change.Model, change.Entity, column.Property);

    /// <summary>A value for an Optional Column the Site lacks: leaving it out would lose it without a word.</summary>
    private static string? LackingColumn(PendingChange change, WrittenColumn column, ListSchema schema)
    {
        if (!change.Model.Lacks(column.ColumnName, schema))
        {
            return null;
        }

        return $"property '{change.Model.Name}.{column.Property.Name}' maps Optional Column '{column.ColumnName}', which the List lacks on this Site, " +
            (change.Columns.Names(column.Property)
                ? $"so it cannot be written. Leave it out of the columns the {change.Kind} names"
                : "but holds a value, which would be lost. Set it to null") +
            " where HasColumnAsync says the Site has no such column.";
    }

    /// <summary>An Update naming a column SharePoint marks read-only or computes: a whole one leaves it out.</summary>
    private static string? ReadOnlyColumn(PendingChange change, WrittenColumn column, ColumnSchema? found) =>
        found is not { IsWritable: false }
            ? null
            : $"property '{change.Model.Name}.{column.Property.Name}' maps {found.TypeName} column '{column.ColumnName}', which is read-only: " +
              $"SharePoint sets or computes its value. Leave it out of the columns the {change.Kind} names; an {change.Kind} naming no columns leaves it out.";

    /// <summary>
    /// A lookup or Person column <c>X</c> of a List that also has a column <c>XId</c>. SharePoint's REST API takes the id of
    /// the first under the second's name, writes the second, and leaves the first empty without an error; it has no other
    /// name for it (verified on a tenant).
    /// </summary>
    private static string? NamedLikeAnother(PendingChange change, WrittenColumn column, ListSchema schema)
    {
        if (column.ColumnWithItsName(schema) is not { } other)
        {
            return null;
        }

        return $"property '{change.Model.Name}.{column.Property.Name}' writes column '{column.ColumnName}' by id, which SharePoint's REST API calls " +
            $"'{other}'. The List also has a column '{other}', and SharePoint would write that one instead. The library cannot write " +
            $"'{column.ColumnName}' on this List: write it with PnP.Core, and " +
            (change.Kind == ChangeKind.Update || !change.Columns.IsWhole
                ? $"leave it out of the columns the {change.Kind} names."
                : $"mark it here with HasReadOnlyColumn(e => e.{column.Property.Name}).");
    }

    /// <summary>
    /// A content type the List does not have: SharePoint gives the item the List's default one without an error (verified on a
    /// tenant). Nor can an Update that names it leave it empty, since an item always has one.
    /// </summary>
    private static string? NoContentTypeOfTheList(PendingChange change, WrittenColumn column, ListSchema schema, ColumnSchema? found)
    {
        if (found is not { IsContentType: true })
        {
            return null;
        }

        var id = column.Property.GetValue(change.Entity) as string;
        if (!string.IsNullOrEmpty(id) && schema.TakesContentType(id))
        {
            return null;
        }

        return $"property '{change.Model.Name}.{column.Property.Name}' " +
            (string.IsNullOrEmpty(id)
                ? "holds no content type, and an item always has one. "
                : $"holds '{id}', which is no content type of the List: SharePoint would give the item the List's default one. ") +
            $"Its content types are {string.Join(", ", schema.ContentTypes.Select(c => $"{c.Name} ({c.Id})"))}.";
    }

    /// <summary>A day written to a column that holds a time as well, or no date at all.</summary>
    private static string? NoDay(PendingChange change, WrittenColumn column, ColumnSchema? found, Uri site) =>
        PropertyTypes.IsDay(column.Property.PropertyType) && found is { IsDateOnly: false }
            ? change.Model.NoDays(new ColumnMapping(column.Property, column.ColumnName), found, site)
            : null;

    /// <summary>
    /// An id of 0 or less for a lookup or a person, alone or among others. No item and no person has one: it is that of an item not
    /// saved yet, or of a property that was never set. SharePoint gives no error for an id that nothing has (verified on a tenant),
    /// unless the lookup is set to enforce its relationship. Person values are for <see cref="NobodyKnown"/>, as one of an empty
    /// column has the id -1.
    /// </summary>
    private static string? NoId(PendingChange change, WrittenColumn column, ColumnSchema? found)
    {
        if (!column.IsWrittenById(found))
        {
            return null;
        }

        IEnumerable<int> ids = column.Property.GetValue(change.Entity) switch
        {
            int id => [id],
            IEnumerable<int> several => several,
            _ => [],
        };
        if (ids.Cast<int?>().FirstOrDefault(id => id <= 0) is not { } wrong)
        {
            return null;
        }

        var (kind, holder, whatToDo) = change.Model.Lookups.FirstOrDefault(l => l.LookupColumn == column.ColumnName) is { Referenced: var referenced }
            ? ("lookup", "item", $"A new {referenced.Name} has no id until it is saved, so save it first and use its id then")
            : ("Person", "person", "Get the id with EnsureUsersAsync");
        var forNone = found switch
        {
            { Required: true } => "",
            { AllowsMultipleValues: true } => ", or leave it out",
            _ => ", or set null for none",
        };
        return $"property '{change.Model.Name}.{column.Property.Name}', written to {kind} column '{column.ColumnName}', holds the id {wrong}, " +
            $"which no {holder} has. {whatToDo}{forNone}." +
            (PropertyTypes.CanBeNull(column.Property.PropertyType) ? "" : " Make the property an int?: an int cannot be null, and is 0 until it is set.");
    }

    /// <summary>
    /// A person value (<see cref="IFieldUserValue"/>) without a user's id. One of an empty column has the id -1, a multi-person column's too, so
    /// that stands for nobody, but only alone: beside others it would be left out without a word. And 0 is that of
    /// a principal PnP.Core has not loaded, and SharePoint stores whatever it is given.
    /// </summary>
    private static string? NobodyKnown(PendingChange change, WrittenColumn column)
    {
        IReadOnlyList<IFieldValue> values = column.Property.GetValue(change.Entity) switch
        {
            IFieldUserValue person => [person],
            IFieldValueCollection collection => [.. collection.Values],
            _ => [],
        };
        return values.OfType<IFieldUserValue>().All(person => person.LookupId > 0 || (person.LookupId == -1 && values.Count == 1))
            ? null
            : $"property '{change.Model.Name}.{column.Property.Name}', written to column '{column.ColumnName}', holds a person without a user id. " +
              "Get the id with EnsureUsersAsync, and create the value as new FieldUserValue(id).";
    }

    /// <summary>
    /// A value that cannot be written as the value it is meant to be: a <see cref="DateTime"/> of
    /// <see cref="DateTimeKind.Unspecified"/> kind, which could be any of several instants; a number that is not finite;
    /// an enum value that names no member; a text with half of a surrogate pair, for which .NET would send another character; a hyperlink without its address, or a term without its id, as one from JSON that says too little.
    /// </summary>
    private static string? Unsendable(PendingChange change, WrittenColumn column)
    {
        const string setToNull = "Set it to null to leave the column empty";
        var reason = column.Property.GetValue(change.Entity) switch
        {
            DateTime { Kind: DateTimeKind.Unspecified } =>
                "its Kind is DateTimeKind.Unspecified, so it could be any of several instants and is never guessed at. " +
                "Give it Kind Utc or Local, e.g. with DateTime.SpecifyKind, or read it from a ListContext, which gives Utc",
            { } number when NumberColumns.IsNotFinite(number) => "it is not a finite number, which no column holds",
            Enum choice when !Enum.IsDefined(choice.GetType(), choice) => $"it is a number that names no member of {choice.GetType().Name}, so it is no choice",
            { } value when TextsOf(value).Select(UnsendableText.HalfIn).FirstOrDefault(half => half is not null) is { } half =>
                $"it has half of a character such as an emoji ({UnsendableText.NameOf(half)}), as a text has that was cut in the middle of one. Take it out" +
                (change.Kind == ChangeKind.Update ? ", or name the columns that the Update writes, without this one" : ""),
            HyperlinkValue link when string.IsNullOrWhiteSpace(link.Url) => $"it is a hyperlink without an address. {setToNull}",
            TermValue term when term.TermId == Guid.Empty => $"it is a term without an id, by which a term is saved. {setToNull}",
            _ => null,
        };
        return reason is null ? null : $"property '{change.Model.Name}.{column.Property.Name}', written to column '{column.ColumnName}', {reason}.";
    }

    /// <summary>The texts that SharePoint is to keep of a value. It looks the label of a term up by its id.</summary>
    private static IEnumerable<string> TextsOf(object value)
    {
        IEnumerable<string?> texts = value switch
        {
            string text => [text],
            IEnumerable<string?> several => several,
            HyperlinkValue link => [link.Url, link.Description],
            IFieldUrlValue link => [link.Url, link.Description],
            _ => [],
        };
        return texts.OfType<string>();
    }

    /// <summary>
    /// A whole number with more digits than its column keeps, such as a pallet number: another would be saved, and <see cref="long.MaxValue"/> as one so large that no
    /// query could read it as a <c>long</c> again.
    /// </summary>
    private static string? TooLongANumber(PendingChange change, WrittenColumn column, ColumnSchema? found)
    {
        if (found is not { Type: FieldType.Number or FieldType.Currency or FieldType.Integer } || !NumberColumns.IsTooLong(column.Property.GetValue(change.Entity)))
        {
            return null;
        }

        return $"property '{change.Model.Name}.{column.Property.Name}', written to column '{column.ColumnName}', holds a whole number of more than " +
            $"{NumberColumns.Digits} digits, not counting the zeros at its end. SharePoint keeps about {NumberColumns.Digits} digits of a number, so another one would " +
            "be saved. Keep a long code in a text column and a string property" +
            (change.Kind == ChangeKind.Update ? ", or name the columns that the Update writes, without this one." : ".");
    }

    /// <summary>
    /// A Choice or MultiChoice value that is not among the column's choices, unless the column takes fill-in choices:
    /// SharePoint's REST API stores it as it is (verified on a tenant). An enum is written by its member's name (<see cref="EnumChoices"/>).
    /// </summary>
    private static string? NoChoiceOfTheColumn(PendingChange change, WrittenColumn column, ColumnSchema? found)
    {
        if (found is not { Type: FieldType.Choice or FieldType.MultiChoice, Choices: { } choices, FillInChoice: false })
        {
            return null;
        }

        IEnumerable<string?> values = column.Property.GetValue(change.Entity) switch
        {
            string text => [text],
            Enum member => [EnumChoices.NameToSave(member, choices)],
            IEnumerable<string> texts => texts,
            _ => [],
        };
        return values.All(v => string.IsNullOrEmpty(v) || choices.Contains(v, StringComparer.Ordinal))
            ? null
            : $"property '{change.Model.Name}.{column.Property.Name}' holds a value that is not among the choices of {found.Type} " +
              $"column '{column.ColumnName}': {string.Join(", ", choices)}. SharePoint's REST API would store it as it is. Write one of the choices, " +
              (change.Kind == ChangeKind.Update
                  ? "let the column take fill-in choices, or name the columns that the Update writes, without this one."
                  : "or let the column take fill-in choices.");
    }

    /// <summary>
    /// A required column an Add or Update leaves empty: SharePoint's REST API stores the item without a value (verified on
    /// a tenant); only its forms enforce it. An Add leaves every required column it does not write empty, unless
    /// SharePoint fills it with the column's default value; an Update only those it writes. A hidden column, or one SharePoint
    /// sets itself, is left to SharePoint.
    /// </summary>
    private static Refusal? RequiredColumnLeftEmpty(PendingChange change, IReadOnlyList<WrittenColumn> columns, ListSchema schema)
    {
        foreach (var required in RequiredColumns(schema))
        {
            var column = columns.FirstOrDefault(c => string.Equals(c.ColumnName, required.InternalName, StringComparison.Ordinal));
            if (column is null && change.Kind == ChangeKind.Add && required.DefaultValue is null)
            {
                return NotWritten(change, required);
            }

            if (column is not null && IsEmpty(column.Property.GetValue(change.Entity)))
            {
                return new Refusal.OfChange(
                    $"property '{change.Model.Name}.{column.Property.Name}' leaves required column '{required.InternalName}' empty. SharePoint's " +
                    "REST API would store the item without a value. Give it a value" +
                    (change.Kind == ChangeKind.Update ? ", or leave it out of the columns the Update names." : "."),
                    column.Property.Name);
            }
        }

        return null;
    }

    /// <summary>The columns for which <see cref="RequiredColumnLeftEmpty"/> refuses every Add of an Entity, whatever it holds and names.</summary>
    public static IEnumerable<ColumnSchema> LeftEmptyByEveryAdd(EntityModel model, ListSchema schema) =>
        RequiredColumns(schema).Where(required => required.DefaultValue is null && WrittenColumns.Writable(model).All(c => c.ColumnName != required.InternalName));

    /// <summary>Why no Add of an Entity writes a column, as a part of a sentence. The Entity has no property that is written to it.</summary>
    public static string WhyNeverWritten(EntityModel model, ColumnSchema column) =>
        model.ReadOnlyColumns.Contains(column.InternalName) ? "the model marks it read-only with HasReadOnlyColumn" : $"{model.Name} maps no property to it";

    /// <summary>The columns that the application, and not SharePoint, has to fill in.</summary>
    private static IEnumerable<ColumnSchema> RequiredColumns(ListSchema schema) =>
        schema.Columns.Where(c => c is { Required: true, Hidden: false, IsWritable: true });

    /// <summary>The refusal of an Add that does not write a required column: it can name the column, but only if the model has a property that is written to it.</summary>
    private static Refusal NotWritten(PendingChange change, ColumnSchema required)
    {
        var model = change.Model;
        if (WrittenColumns.Writable(model).FirstOrDefault(c => c.ColumnName == required.InternalName) is { Property.Name: var property })
        {
            return new Refusal.OfChange(Because("it is not among the columns the Add names") + "Name it, and give it a value.", property);
        }

        return new Refusal.OfModel(
            Because(WhyNeverWritten(model, required)) +
            "Map a property to the column that can be written, and give it a value.");

        string Because(string reason) =>
            $"required column '{required.InternalName}' is left empty, since {reason}. SharePoint's REST API would add the item without it, as the column has no default value. ";
    }

    /// <summary>
    /// Whether a value leaves its column empty: <c>null</c>, empty text, no choices or ids, a Hyperlink without a URL, or a
    /// managed metadata value without a term.
    /// </summary>
    private static bool IsEmpty(object? value) =>
        value switch
        {
            null => true,
            string text => text.Length == 0,
            IFieldUrlValue link => string.IsNullOrEmpty(link.Url),
            IFieldTaxonomyValue term => term.TermId == Guid.Empty,
            IFieldUserValue person => person.LookupId <= 0,
            IFieldValueCollection collection => collection.Values.All(v => v is IFieldLookupValue { LookupId: <= 0 }),
            System.Collections.IEnumerable values => !values.GetEnumerator().MoveNext(),
            _ => false,
        };
}
