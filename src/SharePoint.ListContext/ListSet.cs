using System.Collections;
using System.Linq.Expressions;
using SharePoint.Lists.Modeling;

namespace SharePoint.Lists;

/// <summary>
/// The items of one List, queryable with LINQ. A query that SharePoint cannot carry out exactly throws. End a query with an async terminal operator such as
/// <see cref="ListQueryableExtensions.ToListAsync{TEntity}"/>, or inspect it with <see cref="ListQueryableExtensions.ToQueryPlanAsync{TEntity}"/>.
/// </summary>
/// <typeparam name="TEntity">The Entity the List's items are read as.</typeparam>
public sealed class ListSet<TEntity> : IListQueryable<TEntity>
    where TEntity : class
{
    private readonly ListContext _context;

    internal ListSet(ListContext context)
    {
        _context = context;
        Expression = Expression.Constant(this);
    }

    /// <inheritdoc />
    public Type ElementType => typeof(TEntity);

    /// <inheritdoc />
    public Expression Expression { get; }

    /// <inheritdoc />
    public IQueryProvider Provider => _context.Provider;

    /// <summary>
    /// Reads the item with this id, or returns <c>null</c> if the List has none. Unlike Entity Framework's, it always asks
    /// SharePoint, also for an item this List Context has read before: Entities are not tracked. To read its related items too,
    /// use <c>Include</c> with <c>SingleOrDefaultAsync(e => e.Id == id)</c>. To read many items by id, do not call this for each:
    /// <c>Where(e => ids.Contains(e.Id))</c> reads them in one query.
    /// </summary>
    /// <param name="id">The item's id.</param>
    /// <param name="cancellationToken">Cancels the query.</param>
    public Task<TEntity?> FindAsync(int id, CancellationToken cancellationToken = default)
    {
        var entity = Expression.Parameter(typeof(TEntity), "e");
        var hasId = Expression.Equal(Expression.Property(entity, _context.Model.GetEntity(typeof(TEntity)).IdProperty), Expression.Constant(id));
        return this.FirstOrDefaultAsync(Expression.Lambda<Func<TEntity, bool>>(hasId, entity), cancellationToken);
    }

    /// <summary>
    /// Whether the List has the Optional Column a property maps to, on the Site bound to its Site Role: it tells a column that
    /// is not there from one that is empty, both of which a query reads as <c>null</c>. The List's schema is kept for a while
    /// (<see cref="ListContextOptions.KeepListSchemasFor"/>), but the Site is always asked again before the answer is <c>false</c>.
    /// </summary>
    /// <param name="property">A property whose column is marked with <see cref="EntityTypeBuilder{TEntity}.HasOptionalColumn"/>, e.g. <c>l => l.Contact</c>.</param>
    /// <param name="cancellationToken">Cancels the request, if one is needed.</param>
    /// <exception cref="ArgumentException">The property's column is not an Optional Column: every other must exist on every Site.</exception>
    public Task<bool> HasColumnAsync<TProperty>(Expression<Func<TEntity, TProperty>> property, CancellationToken cancellationToken = default)
    {
        var name = PropertySelector.PropertyOf(property).Name;
        var entity = _context.Model.GetEntity(typeof(TEntity));
        var column = entity.ColumnNameOf(name);
        return column is not null && entity.OptionalColumns.Contains(column)
            ? _context.HasColumnAsync(entity, column, cancellationToken)
            : throw new ArgumentException(
                $"'{typeof(TEntity).Name}.{name}' does not map to an Optional Column. Mark it with HasOptionalColumn(e => e.{name}); any other " +
                "mapped column must exist on every Site.",
                nameof(property));
    }

    /// <summary>
    /// Registers a Pending Change that adds <paramref name="entity"/> as a new item of the List. Nothing is sent until
    /// <see cref="ListContext.SaveChangesAsync"/>, which sends every writable mapped column's value as it is then (leaving out
    /// the columns SharePoint sets itself, such as <c>Created</c>, or computes), and gives the Entity its new <c>Id</c>.
    /// Until then, <see cref="Remove(TEntity, bool)"/> takes it back.
    /// </summary>
    /// <param name="entity">The Entity to add.</param>
    public void Add(TEntity entity)
    {
        ArgumentNullException.ThrowIfNull(entity);
        _context.Register(ChangeKind.Add, typeof(TEntity), entity);
    }

    /// <summary>
    /// Registers a Pending Change that adds <paramref name="entity"/> as a new item, and sends only the named columns, e.g.
    /// <c>Add(task, t => new { t.Title, t.Amount })</c>. SharePoint gives a column that is not sent its default value, where
    /// <see cref="Add(TEntity)"/> sends an empty property as empty. A required column without a default must be named.
    /// </summary>
    /// <remarks>
    /// The Entity is not filled with the defaults, so an <see cref="Update(TEntity)"/> of the same instance is refused, as it would
    /// empty those columns: name the columns to update, or read the item first.
    /// </remarks>
    /// <param name="entity">The Entity to add.</param>
    /// <param name="columns">The mapped properties to send, e.g. <c>t => new { t.Title, t.Amount }</c>.</param>
    /// <exception cref="ArgumentException"><paramref name="columns"/> names anything but mapped columns.</exception>
    public void Add(TEntity entity, Expression<Func<TEntity, object?>> columns)
    {
        ArgumentNullException.ThrowIfNull(entity);
        ArgumentNullException.ThrowIfNull(columns);
        _context.Register(ChangeKind.Add, typeof(TEntity), entity, columns);
    }

    /// <summary>Registers an <see cref="Add(TEntity)"/> for each Entity, in order. If one is <c>null</c>, none is registered.</summary>
    /// <param name="entities">The Entities to add.</param>
    public void AddRange(IEnumerable<TEntity> entities)
    {
        foreach (var entity in All(entities))
        {
            Add(entity);
        }
    }

    /// <summary>
    /// Registers an <see cref="Add(TEntity, Expression{Func{TEntity, object}})"/> of the named columns for each Entity, in order.
    /// If one is <c>null</c>, none is registered.
    /// </summary>
    /// <param name="entities">The Entities to add.</param>
    /// <param name="columns">The mapped properties to send, e.g. <c>t => new { t.Title, t.Amount }</c>.</param>
    /// <exception cref="ArgumentException"><paramref name="columns"/> names anything but mapped columns.</exception>
    public void AddRange(IEnumerable<TEntity> entities, Expression<Func<TEntity, object?>> columns)
    {
        ArgumentNullException.ThrowIfNull(columns);
        foreach (var entity in All(entities))
        {
            Add(entity, columns);
        }
    }

    /// <summary>
    /// Registers a Pending Change that writes every writable mapped column of <paramref name="entity"/> to its item (leaving
    /// out the columns SharePoint sets itself, such as <c>Modified</c>, or computes). Nothing is sent until
    /// <see cref="ListContext.SaveChangesAsync"/>, which sends the values as they are then, with the item's Item Version:
    /// SharePoint refuses the Update as a Version Conflict if the item changed since it was read, and nothing is
    /// overwritten. The save fails before sending anything if the Item Version is unknown (the Entity's version property, mapped
    /// with <c>HasVersion</c>, holds none, or, for an Entity without one, this List Context neither read nor added it), if the
    /// Entity's <c>Id</c> was changed after this List Context read, added or updated it (make a new object for another item), or if
    /// this List Context knows the Entity only partly, as a <c>Select</c> made it with some of its columns (name the columns to send, with
    /// <see cref="Update(TEntity, Expression{Func{TEntity, object}}, bool)"/>).
    /// <para>
    /// A <c>Select</c> makes an Entity with a constructor, an initializer or both, as in <c>o => new Order(o.Id, o.Version) { Title = o.Title }</c>. One that a
    /// method of yours makes there, as in <c>o => Order.Make(o.Id, o.Version, o.Title)</c>, is not known to be partly read, since the method may have had it
    /// already, e.g. from a cache. If it has its version, this writes it whole, and empties the columns that the method was not given. So name the columns to send.
    /// </para>
    /// <para>
    /// A multi-value lookup whose ids are as this List Context read them is left out too. SharePoint may have left items out of them
    /// (<see cref="CollectionNavigationBuilder{TEntity, TRelated}.ViaLookup(string)"/> says which), and writing them back would remove
    /// those from the lookup. Name the ids property to write them all the same.
    /// </para>
    /// <para>
    /// Another Update of the same object before the save, which may name columns, is one change with this, and writes every column.
    /// </para>
    /// </summary>
    /// <param name="entity">The Entity to update. Its <c>Id</c> says which item.</param>
    public void Update(TEntity entity)
    {
        ArgumentNullException.ThrowIfNull(entity);
        _context.Register(ChangeKind.Update, typeof(TEntity), entity);
    }

    /// <summary>
    /// Registers a Pending Change that writes only the named columns of <paramref name="entity"/> to its item, e.g. from a
    /// web form that edits some of them: <c>Update(task, t => new { t.Title, t.Amount })</c>, or <c>Update(task, t => t.Title)</c>.
    /// The item's other columns are left as they are. Like <see cref="Update(TEntity)"/>, it sends the values as they are at
    /// <see cref="ListContext.SaveChangesAsync"/>, with the item's Item Version, and is refused as a Version Conflict if the
    /// item changed since it was read, whichever columns changed.
    /// <para>
    /// With <paramref name="overwrite"/> it needs no Item Version, so the item need not be read first:
    /// <c>Update(new Order { Id = 5, Stage = "Closed" }, o => o.Stage, overwrite: true)</c>. The last writer wins: what somebody
    /// else wrote to the same columns in the meantime is lost, without an error. The new Item Version is not known afterwards, so
    /// another Update of the instance must overwrite too, or read the item first.
    /// </para>
    /// <para>
    /// Several Updates of the same object before the save are one change, which writes the columns that any of them names, or every
    /// column if one names none. Either all of them overwrite, or none: otherwise the save is refused.
    /// </para>
    /// </summary>
    /// <param name="entity">The Entity to update. Its <c>Id</c> says which item.</param>
    /// <param name="columns">The mapped properties to send, e.g. <c>t => new { t.Title, t.Amount }</c>.</param>
    /// <param name="overwrite">
    /// <c>true</c> to write the columns whatever the item holds by now; <c>false</c> (the default) to have the Update refused if
    /// the item changed since it was read.
    /// </param>
    /// <exception cref="ArgumentException">
    /// <paramref name="columns"/> names anything but mapped columns, such as the <c>Id</c>, the version property, a
    /// navigation (name its id property instead) or a computed value.
    /// </exception>
    public void Update(TEntity entity, Expression<Func<TEntity, object?>> columns, bool overwrite = false)
    {
        ArgumentNullException.ThrowIfNull(entity);
        ArgumentNullException.ThrowIfNull(columns);
        _context.Register(ChangeKind.Update, typeof(TEntity), entity, columns, overwrite);
    }

    /// <summary>
    /// Registers an <see cref="Update(TEntity)"/> for each Entity, in order. If one is <c>null</c>, none is registered.
    /// </summary>
    /// <param name="entities">The Entities to update.</param>
    public void UpdateRange(IEnumerable<TEntity> entities)
    {
        foreach (var entity in All(entities))
        {
            Update(entity);
        }
    }

    /// <summary>
    /// Registers an <see cref="Update(TEntity, Expression{Func{TEntity, object}}, bool)"/> of the named columns for each Entity, in
    /// order. If one is <c>null</c>, none is registered.
    /// </summary>
    /// <param name="entities">The Entities to update.</param>
    /// <param name="columns">The mapped properties to send, e.g. <c>t => new { t.Title, t.Amount }</c>.</param>
    /// <param name="overwrite"><c>true</c> to write the columns whatever the items hold by now, without a version check.</param>
    /// <exception cref="ArgumentException"><paramref name="columns"/> names anything but mapped columns.</exception>
    public void UpdateRange(IEnumerable<TEntity> entities, Expression<Func<TEntity, object?>> columns, bool overwrite = false)
    {
        ArgumentNullException.ThrowIfNull(columns);
        foreach (var entity in All(entities))
        {
            Update(entity, columns, overwrite);
        }
    }

    /// <summary>
    /// Registers a Pending Change that removes the item of <paramref name="entity"/>. Nothing is sent until
    /// <see cref="ListContext.SaveChangesAsync"/>. No column value is sent: only the Entity's <c>Id</c> says which item.
    /// <para>
    /// By default the item is recycled: moved to the Site's recycle bin, from where it can be restored. <b>Recycling is
    /// not version-checked</b>: SharePoint cannot check the Item Version of a recycle, so the item is recycled even if
    /// someone changed it since it was read, their change included (it is in the recycle bin with the item). Recycling
    /// needs only the <c>Id</c>, not an Item Version.
    /// </para>
    /// <para>
    /// With <paramref name="permanently"/> the item is deleted for good, not to the recycle bin. <b>Permanent deletion is
    /// version-checked</b>, like an Update: it is sent with the item's Item Version, and SharePoint refuses it as a
    /// Version Conflict (<see cref="ChangeResult.IsVersionConflict"/>) if the item changed since it was read, deleting
    /// nothing. The save fails before sending anything if the Item Version is unknown, or the Entity's <c>Id</c> was changed,
    /// as for an <see cref="Update(TEntity)"/>.
    /// </para>
    /// <para>
    /// <b>A folder or a document set goes with all that is in it</b>, to the recycle bin or for good (by Microsoft's documentation). A query on a document library returns
    /// document sets like files. So to delete one permanently fails the save before anything is sent, unless <see cref="Remove(TEntity, bool, bool)"/> says that it is meant:
    /// all its files would be lost, and the Item Version says nothing of them. The List Context knows what an item is if a query returned it. Of one that came along with an
    /// <c>Include</c> it may not, and of one from a form it does not. There, a mapped <c>ContentTypeId</c> tells: it starts with <c>0x0120</c> for both. Without that, the item
    /// is deleted with all that is in it.
    /// </para>
    /// <para>
    /// The items that point at it through a lookup stay (verified on a tenant), unless the lookup column is set to enforce the relationship,
    /// a setting that the library neither reads nor changes. By Microsoft's documentation, SharePoint then refuses to remove the item while
    /// others point at it (Restrict delete), or <b>removes those too</b> (Cascade delete), of which
    /// <see cref="ListContext.SaveChangesAsync"/> does not tell.
    /// </para>
    /// <para>
    /// Once removed, the Entity keeps its <c>Id</c>, which names the removed item (a recycled one keeps it in the recycle
    /// bin), but no longer has an Item Version: the List Context forgets it and a version property mapped with
    /// <c>HasVersion</c> is cleared. An Update or a permanent delete of the Entity then fails before anything is sent,
    /// rather than reach SharePoint for an item that is gone; read the item again if it was restored.
    /// </para>
    /// <para>
    /// If the Entity was added, and that is not saved yet, this takes the Add back, and nothing is sent for the Entity. An Add with
    /// an <see cref="ChangeOutcome.Unknown"/> outcome is not taken back, since the item may be there:
    /// <see cref="ListContext.DiscardPendingChange"/> resolves that.
    /// </para>
    /// </summary>
    /// <param name="entity">The Entity to remove. Its <c>Id</c> says which item.</param>
    /// <param name="permanently">
    /// <c>true</c> to delete the item for good, version-checked; <c>false</c> (the default) to recycle it, which can be
    /// undone but is not version-checked.
    /// </param>
    public void Remove(TEntity entity, bool permanently = false) => Remove(entity, permanently, recursive: false);

    /// <summary>
    /// Registers a <see cref="Remove(TEntity, bool)"/> that also says whether a folder or a document set may be deleted permanently, with all that is in it.
    /// </summary>
    /// <param name="entity">The Entity to remove. Its <c>Id</c> says which item.</param>
    /// <param name="permanently"><c>true</c> to delete the item for good, version-checked; <c>false</c> to recycle it.</param>
    /// <param name="recursive">
    /// <c>true</c> to delete a folder or a document set for good with all that is in it; <c>false</c> to have that refused, as <see cref="Remove(TEntity, bool)"/> does. It makes
    /// no difference to any other item, nor to one that is recycled.
    /// </param>
    public void Remove(TEntity entity, bool permanently, bool recursive)
    {
        ArgumentNullException.ThrowIfNull(entity);
        _context.Register(permanently ? ChangeKind.Delete : ChangeKind.Recycle, typeof(TEntity), entity, recursive: recursive);
    }

    /// <summary>Registers a <see cref="Remove(TEntity, bool)"/> for each Entity, in order. If one is <c>null</c>, none is registered.</summary>
    /// <param name="entities">The Entities to remove.</param>
    /// <param name="permanently">
    /// <c>true</c> to delete the items for good, version-checked; <c>false</c> (the default) to recycle them, which can be undone
    /// but is not version-checked.
    /// </param>
    public void RemoveRange(IEnumerable<TEntity> entities, bool permanently = false) => RemoveRange(entities, permanently, recursive: false);

    /// <summary>Registers a <see cref="Remove(TEntity, bool, bool)"/> for each Entity, in order. If one is <c>null</c>, none is registered.</summary>
    /// <param name="entities">The Entities to remove.</param>
    /// <param name="permanently"><c>true</c> to delete the items for good, version-checked; <c>false</c> to recycle them.</param>
    /// <param name="recursive">
    /// <c>true</c> to delete the folders and document sets among them for good with all that is in them; <c>false</c> to have that refused.
    /// </param>
    public void RemoveRange(IEnumerable<TEntity> entities, bool permanently, bool recursive)
    {
        foreach (var entity in All(entities))
        {
            Remove(entity, permanently, recursive);
        }
    }

    /// <summary>The Entities, enumerated once and checked before any of them is registered.</summary>
    private static List<TEntity> All(IEnumerable<TEntity> entities)
    {
        ArgumentNullException.ThrowIfNull(entities);
        var all = entities.ToList();
        return all.Exists(entity => entity is null) ? throw new ArgumentException("One of the Entities is null. None was registered.", nameof(entities)) : all;
    }

    /// <summary>Not supported: SharePoint is only queried asynchronously. Use <c>ToListAsync</c>.</summary>
    public IEnumerator<TEntity> GetEnumerator() =>
        throw Querying.ListQueryProvider.SynchronousExecutionNotSupported();

    IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();
}
