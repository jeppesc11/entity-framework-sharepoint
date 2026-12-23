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

    /// <summary>Whether it writes columns, as an Add and an Update do. A recycle or permanent delete writes none.</summary>
    public bool WritesColumns => Kind is ChangeKind.Add or ChangeKind.Update;

    /// <summary>The columns an Add or Update writes: every writable mapped column, or those it names.</summary>
    public WrittenColumns Columns { get; } = columns ?? WrittenColumns.Whole;

    /// <summary>
    /// Whether an Update writes its columns whatever the item holds by now, without a version check: the developer asked for it.
    /// </summary>
    public bool Overwrites { get; init; }

    /// <summary>
    /// It was sent, but its response never arrived: an Unknown Outcome. It is never sent again; only discarding it
    /// resolves it.
    /// </summary>
    public bool OutcomeUnknown { get; set; }

    /// <summary>The item the change is for, in a message: e.g. <c>Note item 3</c>, or <c>a new Note</c> for an Add.</summary>
    public string Item =>
        Kind != ChangeKind.Add && Model.IdOf(Entity) is > 0 and var id ? $"{Model.Name} item {id}" : $"a new {Model.Name}";

    /// <summary>The error refusing the change before anything is sent.</summary>
    public InvalidOperationException Refused(Uri site, string reason) => new(Refusal(site, reason));

    /// <summary>
    /// The message refusing the change before anything is sent, naming the change, its item, List and Site, e.g.
    /// <c>Cannot update Note item 3 in List Lists/Notes on Site …: {reason} Nothing was sent.</c>
    /// </summary>
    public string Refusal(Uri site, string reason) =>
        $"Cannot {Kind.Verb()} {Item} in List {Model.List} on Site {site}: {reason} Nothing was sent.";
}
