using SharePoint.Lists.Modeling;

namespace SharePoint.Lists.Writing;

/// <summary>
/// An Add, Update or Remove registered on a List Context and not yet sent. It holds the Entity, not its values: they are
/// read when the change is sent, so a change fixed after a failed save sends the fixed values.
/// </summary>
internal sealed class PendingChange(ChangeKind kind, object entity, EntityModel model, WrittenColumns? columns = null)
{
    public ChangeKind Kind { get; } = kind;
    public object Entity { get; } = entity;
    public EntityModel Model { get; } = model;

    /// <summary>Whether it is registered for this Entity instance, rather than for another, which may be of the same item.</summary>
    public bool IsFor(object entity) => ReferenceEquals(Entity, entity);

    /// <summary>Whether it writes columns, as an Add and an Update do. A recycle or permanent delete writes none.</summary>
    public bool WritesColumns => Kind is ChangeKind.Add or ChangeKind.Update;

    /// <summary>The columns an Add or Update writes: every writable mapped column, or those it names.</summary>
    public WrittenColumns Columns { get; } = columns ?? WrittenColumns.Whole;

    /// <summary>
    /// Whether an Update writes its columns whatever the item holds by now, without a version check: the developer asked for it.
    /// </summary>
    public bool Overwrites { get; init; }

    /// <summary>Whether a permanent delete of a folder may delete all that is in it too: the developer asked for it. Otherwise it is refused.</summary>
    public bool IsRecursive { get; init; }

    /// <summary>
    /// It was sent, but no answer tells whether it was carried out: an Unknown Outcome. It is never sent again; only discarding it
    /// resolves it.
    /// </summary>
    public bool OutcomeUnknown { get; set; }

    /// <summary>SharePoint refused it as a Version Conflict: what it writes was made of what the item held before somebody else changed it.</summary>
    public bool IsOutdated { get; set; }

    /// <summary>What the Entity's version property held when a save first tried the change; <c>null</c> if none has, or the Entity holds no version.</summary>
    private int? TriedWith { get; set; }

    private int? HeldVersion => Model.VersionProperty?.GetValue(Entity) is int held and > 0 ? held : null;

    /// <summary>The id that the Entity had when the change was registered, or the later of two that are one; <c>null</c> if it had none.</summary>
    private int? RegisteredId { get; init; } = model.IdOf(entity) is > 0 and var id ? id : null;

    /// <summary>
    /// This Update and a later one of the same Entity instance as one change, which writes the columns of both; <c>null</c> if they are two. They are if only one
    /// overwrites, if they are for two Lists, since the instance is registered as two Entities, if it named another item then, or if SharePoint may have carried out this one.
    /// They also are if a save did not save this one, and the instance is outdated since: with the new version that it got for the later one, SharePoint would take the columns of
    /// this one too, over what somebody else saved.
    /// </summary>
    public PendingChange? And(PendingChange later) =>
        Kind == ChangeKind.Update && later.Kind == ChangeKind.Update && !OutcomeUnknown && Model == later.Model && Overwrites == later.Overwrites
            && (RegisteredId is null || RegisteredId == later.RegisteredId) && WhyOutdated is null
            ? new PendingChange(Kind, Entity, Model, Columns.And(later.Columns)) { Overwrites = Overwrites, RegisteredId = later.RegisteredId, TriedWith = TriedWith }
            : null;

    /// <summary>A save begins that is to send the change.</summary>
    public void Try() => TriedWith ??= HeldVersion;

    /// <summary>Why the change may write what is outdated, over what somebody else saved; <c>null</c> if it does not, or is meant to, as an overwrite is.</summary>
    private string? WhyOutdated
    {
        get
        {
            if (Overwrites)
            {
                return null;
            }

            if (IsOutdated)
            {
                return "The first was refused as a Version Conflict, so what the first writes may be outdated";
            }

            return TriedWith is { } version && version != HeldVersion
                ? "A save has tried the first, and the object has got another Item Version since, so what the first writes may be outdated"
                : null;
        }
    }

    /// <summary>
    /// Whether this is a Remove that takes back an earlier Add of the same Entity instance: not if that is for another List, nor if SharePoint may have carried it out, nor if the
    /// instance has got an id since, as the Remove is of the item with that.
    /// </summary>
    public bool TakesBack(PendingChange earlier) =>
        Kind is ChangeKind.Recycle or ChangeKind.Delete && earlier.Kind == ChangeKind.Add && !earlier.OutcomeUnknown && Model == earlier.Model && RegisteredId == earlier.RegisteredId;

    /// <summary>Why this change and a later one of the same Entity instance are two, though they are of kinds that are one otherwise, and what to do; <c>null</c> for no such reason.</summary>
    public string? WhyApart(PendingChange later)
    {
        return RegisteredId == later.RegisteredId
            ? WhyOutdated
            : $"It had {IdOf(this)} at the first and {IdOf(later)} at the second, and one object is one item, so make a new object for each item";

        static string IdOf(PendingChange change) => change.RegisteredId is { } id ? $"the id {id}" : "no id";
    }

    /// <summary>The id of the item the change is for; <c>null</c> for an Add, whose item has none before it is made.</summary>
    public int? ItemId => Kind != ChangeKind.Add && Model.IdOf(Entity) is > 0 and var id ? id : null;

    /// <summary>The item the change is for, in a message: e.g. <c>Note item 3</c>, <c>a new Note</c> for an Add, or <c>Note</c> if it should have an id and has none.</summary>
    public string Item =>
        (Kind, ItemId) switch
        {
            (_, { } id) => $"{Model.Name} item {id}",
            (ChangeKind.Add, _) => $"a new {Model.Name}",
            _ => Model.Name,
        };

    /// <summary>What the change is, in a message about two of them: e.g. <c>Recycle of Note</c>, or <c>Update of Note with overwrite: true</c>.</summary>
    public string Noun => $"{Kind.Noun()} of {Model.Name}{(Overwrites ? " with overwrite: true" : "")}{(IsRecursive ? " with recursive: true" : "")}";

    /// <summary>The change in a list of several: e.g. <c>Update of Note item 3 to List Lists/Notes</c>.</summary>
    public string Line => Kind.Line(Model.Name, ItemId, Model.List.ToString());

    /// <summary>What happened to the change, as the developer is told.</summary>
    /// <param name="site">The Site its List is on.</param>
    /// <param name="outcome">What happened.</param>
    /// <param name="error">SharePoint's error, if it failed.</param>
    /// <param name="itemId">The id of the item, if SharePoint gave it one: an Add has none before.</param>
    public ChangeResult Result(Uri site, ChangeOutcome outcome, SharePointError? error = null, int? itemId = null) =>
        new(Entity, Kind, Model.List.ToString(), site, outcome, error) { ItemId = itemId ?? ItemId };

    /// <summary>The error refusing the change before anything is sent, for what the application can correct.</summary>
    /// <param name="site">The Site its List is written on.</param>
    /// <param name="propertyName">The property that is wrong; <c>null</c> if it is none.</param>
    /// <param name="reason">What is wrong, and what to do about it.</param>
    public InvalidOperationException Refused(Uri site, string? propertyName, string reason) =>
        Refused(new Refusal.OfChange(MessageOf(site, reason), propertyName));

    /// <summary>
    /// The error refusing the change before anything is sent, given why, as its whole message. That may advise to register another change of the object, or an Update with fewer
    /// columns. The one refused is still registered, though: another Update would be one with it, and any other change would be refused beside it. So the error says how to register
    /// one in its place.
    /// </summary>
    public InvalidOperationException Refused(Refusal refusal)
    {
        var message = $"{refusal.Reason} The {Kind.Noun()} stays registered{(Kind == ChangeKind.Update ? ", and another Update of the object adds to it" : "")}. " +
            "To register another change in its place, call DiscardPendingChange(entity) first.";
        return refusal is Refusal.OfChange { PropertyName: var property } ? new InvalidChangeException(Entity, property, message) : new InvalidOperationException(message);
    }

    /// <summary>
    /// The message refusing the change before anything is sent, naming the change, its item, List and Site, e.g.
    /// <c>Cannot update Note item 3 in List Lists/Notes on Site …: {reason} Nothing was sent.</c>
    /// </summary>
    public string MessageOf(Uri site, string reason) =>
        $"Cannot {Kind.Verb()} {Item} in List {Model.List} on Site {site}: {reason} Nothing was sent.";
}
