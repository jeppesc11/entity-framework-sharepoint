namespace SharePoint.Lists.Writing;

/// <summary>
/// A List Context's queue of Pending Changes, in registration order. A save sends the changes queued when it begins; a
/// second save while one runs is refused, so no change is sent twice, and a change registered or discarded meanwhile
/// counts from the next save. The Sites a save writes to are saved in parallel, so changes leave the queue concurrently.
/// </summary>
internal sealed class PendingChanges
{
    private readonly object _sync = new();
    private readonly List<PendingChange> _changes = [];
    private bool _saving;

    /// <summary>Queues a change for the next save.</summary>
    public void Add(PendingChange change)
    {
        lock (_sync)
        {
            _changes.Add(change);
        }
    }

    /// <summary>Drops every change registered for an Entity instance; returns whether there was one.</summary>
    public bool Discard(object entity)
    {
        lock (_sync)
        {
            return _changes.RemoveAll(c => ReferenceEquals(c.Entity, entity)) > 0;
        }
    }

    /// <summary>Drops a change SharePoint carried out.</summary>
    public void Remove(PendingChange change)
    {
        lock (_sync)
        {
            _changes.Remove(change);
        }
    }

    /// <summary>Begins a save, returning the changes it sends. Call <see cref="EndSave"/> once it is done, however it ends.</summary>
    /// <exception cref="InvalidOperationException">A save is already running.</exception>
    public IReadOnlyList<PendingChange> BeginSave(string contextName)
    {
        lock (_sync)
        {
            if (_saving)
            {
                throw new InvalidOperationException(
                    $"A SaveChangesAsync of List Context '{contextName}' is already running. A List Context is not thread-safe: await each " +
                    "save before starting the next, so no change is sent twice. Nothing was sent.");
            }

            _saving = true;
            return [.. _changes];
        }
    }

    /// <summary>Ends the running save.</summary>
    public void EndSave()
    {
        lock (_sync)
        {
            _saving = false;
        }
    }
}
