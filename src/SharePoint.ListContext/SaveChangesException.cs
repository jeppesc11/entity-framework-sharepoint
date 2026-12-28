using System.Text;
using SharePoint.Lists.Gateway;
using SharePoint.Lists.Writing;

namespace SharePoint.Lists;

/// <summary>
/// Not every Pending Change of a <see cref="ListContext.SaveChangesAsync"/> succeeded. SharePoint has no transactions, so
/// nothing was rolled back: <see cref="Changes"/> says for every change of the save what happened to it. Those that
/// succeeded left the queue; the others are still pending, so fixing the cause and saving again sends only them, except
/// those with an <see cref="ChangeOutcome.Unknown"/> outcome, which must be resolved first. When a Site could not be opened, a batch never left, no answer
/// tells whether SharePoint carried out a change, or a response could not be applied to its Entity, <see cref="Exception.InnerException"/> is the
/// reason. If there are several, it is that of a change with an <see cref="ChangeOutcome.Unknown"/> outcome, also if the caller cancelled the save. The message quotes neither the values
/// sent nor SharePoint's words, which may quote them: those are the <see cref="SharePointError.Message"/> of a change's
/// <see cref="ChangeResult.Error"/>. If SharePoint throttled the application for too long, that is a <see cref="ThrottledException"/>.
/// </summary>
public sealed class SaveChangesException : Exception
{
    /// <summary>Makes what a save throws, for an application's own tests. The message is made of the changes.</summary>
    /// <param name="changes">Every change of the save, in the order they were registered.</param>
    /// <param name="innerException">Why some of them have no answer of SharePoint's, if there is a reason.</param>
    public SaveChangesException(IReadOnlyList<ChangeResult> changes, Exception? innerException = null)
        : base(MessageFor(changes), innerException)
    {
        Changes = changes;
    }

    /// <summary>Every change of the save, in the order they were registered, with its outcome.</summary>
    public IReadOnlyList<ChangeResult> Changes { get; }

    private static string MessageFor(IReadOnlyList<ChangeResult> changes)
    {
        ArgumentNullException.ThrowIfNull(changes);
        var message = new StringBuilder(
            $"{changes.Count(c => c.Outcome != ChangeOutcome.Succeeded)} of {changes.Count} changes were not saved. " +
            "Those that succeeded left the queue; the others are still pending.");
        if (changes.Count(c => c.Outcome == ChangeOutcome.Unknown) is var unknown and > 0)
        {
            message.Append(
                $" {unknown} have an Unknown Outcome: SharePoint's answer never arrived, or does not tell whether it carried them " +
                "out. They are not sent again until resolved: read their items again, then call " +
                "ListContext.DiscardPendingChange(entity) and register the change again if it should still be made.");
        }

        if (changes.Any(c => c.Error is not null))
        {
            message.Append(" What SharePoint said is in the Error.Message of each that failed, and not here, since it may quote values.");
        }

        message.Append(" The changes:");
        foreach (var change in changes)
        {
            message.AppendLine().Append("- ").Append(change);
        }

        return message.ToString();
    }
}

/// <summary>What happened to one change of a save.</summary>
public sealed class ChangeResult
{
    // The constructors here are for tests of applications, which are to compile with a later release too. So what is known of a change or an error one day, and is not a
    // parameter now, becomes a property to set.

    /// <summary>
    /// Makes the result of a change, for an application's own tests. It is a Version Conflict if it <see cref="ChangeOutcome.Failed"/> with the status <c>412</c>, and is no Add:
    /// <c>new ChangeResult(order, ChangeKind.Update, "Lists/Orders", site, ChangeOutcome.Failed, new SharePointError(412, null, "Changed."))</c>.
    /// </summary>
    /// <param name="entity">The Entity the change was registered for.</param>
    /// <param name="kind">What the change does.</param>
    /// <param name="list">The List it writes to, e.g. <c>Lists/Orders</c>.</param>
    /// <param name="site">The Site of the List.</param>
    /// <param name="outcome">What happened to the change.</param>
    /// <param name="error">SharePoint's error, if the change <see cref="ChangeOutcome.Failed"/>; otherwise <c>null</c>.</param>
    /// <exception cref="ArgumentException">The change failed and has no error, or has one and did not fail.</exception>
    public ChangeResult(object entity, ChangeKind kind, string list, Uri site, ChangeOutcome outcome, SharePointError? error = null)
    {
        ArgumentNullException.ThrowIfNull(entity);
        ArgumentNullException.ThrowIfNull(list);
        ArgumentNullException.ThrowIfNull(site);
        if (outcome == ChangeOutcome.Failed && error is null)
        {
            throw new ArgumentException("A change that Failed has an error: give SharePoint's, e.g. new SharePointError(412, null, \"Changed.\") for a Version Conflict.", nameof(error));
        }

        if (outcome != ChangeOutcome.Failed && error is not null)
        {
            throw new ArgumentException($"Only a change that Failed has an error, and the outcome of this one is {outcome}: leave the error out.", nameof(error));
        }

        Entity = entity;
        Kind = kind;
        List = list;
        Site = site;
        Outcome = outcome;
        Error = error;
    }

    /// <summary>The Entity the change was registered for.</summary>
    public object Entity { get; }

    /// <summary>What the change does.</summary>
    public ChangeKind Kind { get; }

    /// <summary>
    /// The List the change writes to, as the model identifies it: its web-relative URL, e.g. <c>Lists/ProjectRequests</c>,
    /// or its title, e.g. <c>title 'Employee Tasks'</c>.
    /// </summary>
    public string List { get; }

    /// <summary>The Site the change was sent, or was to be sent, to.</summary>
    public Uri Site { get; }

    /// <summary>What happened to the change.</summary>
    public ChangeOutcome Outcome { get; }

    /// <summary>SharePoint's error, when the change <see cref="ChangeOutcome.Failed"/>; otherwise <c>null</c>.</summary>
    public SharePointError? Error { get; }

    /// <summary>
    /// Whether the change <see cref="ChangeOutcome.Failed"/> as a Version Conflict: SharePoint refused it because the item changed
    /// after it was read, or because somebody else saved it at the very same moment. Nothing was overwritten; read the item again to update it. An
    /// <see cref="ChangeKind.Add"/> never is, whatever its <see cref="Error"/>: no item was read for it, and there is none to read again.
    /// </summary>
    /// <remarks>
    /// The status of its <see cref="Error"/> is <c>412</c> then. Of two saves at the very same moment, it may also be <c>409</c> with a <see cref="SharePointError.Code"/> that starts
    /// with <c>-2130575305</c> or <c>-2130246326</c>, SharePoint's "Save Conflict".
    /// </remarks>
    public bool IsVersionConflict => Outcome == ChangeOutcome.Failed && Kind != ChangeKind.Add && Error is { IsConflict: true };

    /// <summary>
    /// The id of the item that the change is of, by which to look up what became of it; <c>null</c> for an Add, unless it <see cref="ChangeOutcome.Succeeded"/>, and for an <see cref="Entity"/>
    /// without an id. An application's own test may set it.
    /// </summary>
    public int? ItemId { get; init; }

    /// <summary>
    /// The change, the id of its item, if it has one, and what happened, with the status and code of its <see cref="Error"/>. It leaves out <see cref="SharePointError.Message"/>, which may
    /// quote the values sent.
    /// </summary>
    public override string ToString() =>
        $"{Kind.Line(Entity.GetType().Name, ItemId, List)} on Site {Site}: {Outcome}" +
        (IsVersionConflict ? ", Version Conflict: the item changed since it was read" : "") +
        (Error is null ? "" : $" ({Error})");
}

/// <summary>What a Pending Change does.</summary>
public enum ChangeKind
{
    /// <summary>Creates an item from an Entity, registered with <see cref="ListSet{TEntity}.Add(TEntity)"/>.</summary>
    Add,

    /// <summary>
    /// Writes an Entity's columns to its item, if the item has not changed since it was read, registered with
    /// <see cref="ListSet{TEntity}.Update(TEntity)"/>.
    /// </summary>
    Update,

    /// <summary>
    /// Moves an Entity's item to the Site's recycle bin, from where it can be restored, registered with
    /// <see cref="ListSet{TEntity}.Remove(TEntity, bool)"/>. SharePoint cannot version-check a recycle: it is not refused if the item
    /// changed since it was read.
    /// </summary>
    Recycle,

    /// <summary>
    /// Deletes an Entity's item for good, not to the recycle bin, if the item has not changed since it was read,
    /// registered with <see cref="ListSet{TEntity}.Remove(TEntity, bool)"/> with <c>permanently: true</c>.
    /// </summary>
    Delete,
}

/// <summary>What happened to a change when it was saved.</summary>
public enum ChangeOutcome
{
    /// <summary>SharePoint carried it out. It left the queue.</summary>
    Succeeded,

    /// <summary>
    /// SharePoint did not carry it out, and said why in <see cref="ChangeResult.Error"/>. It is still pending. An Update or a permanent
    /// delete with the status <c>408</c> or <c>504</c> may have been carried out all the same, since those say only that something took too
    /// long. It does no harm to save it again: SharePoint refuses it then, or an overwrite writes the same once more.
    /// </summary>
    Failed,

    /// <summary>It was not sent to SharePoint. It is still pending.</summary>
    NotSent,

    /// <summary>
    /// It was sent, but whether SharePoint carried it out is unknown: the response never arrived (a timeout, a lost connection), or it does
    /// not tell (a <c>504</c>, for one; <see cref="ListContext.SaveChangesAsync"/> says which do not). The <see cref="Exception.InnerException"/> of the
    /// <see cref="SaveChangesException"/> says why: it has the status that came, or after how many seconds a timeout did. The library never
    /// sends it again by itself: a resent Add could create a duplicate. It stays pending, marked, and no later
    /// <see cref="ListContext.SaveChangesAsync"/> of that List Context sends anything until it is resolved: read the item again, then drop the change with
    /// <see cref="ListContext.DiscardPendingChange"/> and, if it should still be made, register it again.
    /// </summary>
    Unknown,
}

/// <summary>An error SharePoint answered a change with.</summary>
public sealed class SharePointError
{
    /// <summary>
    /// The numbers of SharePoint's two errors called "Save Conflict", whose messages are in the Site's language. Saves made at the very same
    /// moment all pass its check of the version. It tells them apart when it carries them out: all but one get a <c>409</c> with one of these
    /// (verified on a tenant). The status alone does not tell, since a value that has to be unique may get a <c>409</c> too.
    /// </summary>
    private static readonly string[] SaveConflicts = ["-2130575305", "-2130246326"];

    /// <summary>
    /// The number SharePoint gives an error that has none of its own. It refuses some of the changes made to an item at the very same moment with it, and
    /// says to try again (verified on a tenant).
    /// </summary>
    private const string NoNumberOfItsOwn = "-2147467259";

    /// <summary>The number SharePoint gives any change of a List that is gone, with a <c>404</c>. An item that is gone on a List that is there has others (verified on a tenant).</summary>
    private const string NoSuchList = "-2130575322";

    /// <summary>Makes an error of SharePoint's, for an application's own tests.</summary>
    /// <param name="statusCode">The HTTP status code, e.g. 412 for a Version Conflict.</param>
    /// <param name="code">SharePoint's own code, or <c>null</c> if it gave none.</param>
    /// <param name="message">SharePoint's message.</param>
    public SharePointError(int statusCode, string? code, string message)
    {
        ArgumentNullException.ThrowIfNull(message);
        StatusCode = statusCode;
        Code = code;
        Message = message;
    }

    /// <summary>The HTTP status code of SharePoint's answer, e.g. 400.</summary>
    public int StatusCode { get; }

    /// <summary>SharePoint's error code, e.g. <c>-2130575169, Microsoft.SharePoint.SPDuplicateValuesFoundException</c>, when it gave one.</summary>
    public string? Code { get; }

    /// <summary>
    /// SharePoint's error message, in the language of the Site. It may quote the values sent, so neither <see cref="ToString"/> nor the message of the <see cref="SaveChangesException"/> has it:
    /// print it on its own where such values may go.
    /// </summary>
    public string Message { get; }

    /// <summary>
    /// The id that SharePoint gave the request, its <c>SPRequestGuid</c>, by which Microsoft's support can find it; <c>null</c> if the answer had none. The changes of one batch are sent in one
    /// request, so they have the same.
    /// </summary>
    public string? RequestId { get; init; }

    /// <summary>All that SharePoint answered but its message, which may quote the values sent.</summary>
    internal SharePointAnswer Answer => new(StatusCode, Code, RequestId);

    /// <summary>
    /// Whether SharePoint gives it when the item is not at the version it was read at, or no longer was when it came to saving. <see cref="ChangeResult.IsVersionConflict"/> knows whether the
    /// change had such an item.
    /// </summary>
    internal bool IsConflict => StatusCode == 412 || (StatusCode == 409 && SaveConflicts.Contains(Number));

    /// <summary>Whether SharePoint has no List with the id that the change was sent to.</summary>
    internal bool IsOfAListThatIsGone => StatusCode == 404 && Number == NoSuchList;

    /// <summary>Whether SharePoint may take the change if it is sent again, or say then what is wrong with it.</summary>
    internal bool IsWorthAnotherTry => StatusCode == 500 && Number == NoNumberOfItsOwn;

    /// <summary>What <see cref="Code"/> starts with, before the name of an exception.</summary>
    private string? Number => Code?.Split(',')[0];

    /// <summary>The status, the code and the id of the request. It leaves out <see cref="Message"/>, which may quote the values sent.</summary>
    public override string ToString() => $"{Answer}";
}
