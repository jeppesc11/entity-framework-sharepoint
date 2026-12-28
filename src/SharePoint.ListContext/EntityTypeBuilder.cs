using System.Linq.Expressions;
using SharePoint.Lists.Gateway;
using SharePoint.Lists.Modeling;

namespace SharePoint.Lists;

/// <summary>Configures how one Entity maps to its List.</summary>
/// <typeparam name="TEntity">The Entity.</typeparam>
public sealed class EntityTypeBuilder<TEntity>
    where TEntity : class
{
    private readonly EntityDeclaration _declaration;

    internal EntityTypeBuilder(EntityDeclaration declaration) => _declaration = declaration;

    /// <summary>
    /// Maps the Entity to the List with this web-relative URL, e.g. <c>Lists/ProjectRequests</c>. Several Entities can map to one List, and each may name it in its own way: in upper or lower case,
    /// as the browser encodes it, or by its title (<see cref="ToListWithTitle"/>).
    /// </summary>
    /// <param name="webRelativeUrl">
    /// The URL, whatever characters it has, as SharePoint shows it or percent-encoded as the browser gives it: <c>Lists/Support cases</c> and <c>Lists/Support%20cases</c> are one List. Only
    /// a <c>%</c> that is part of the URL itself, with the code of a character after it, has to be written <c>%25</c>.
    /// </param>
    public EntityTypeBuilder<TEntity> ToList(string webRelativeUrl)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(webRelativeUrl);
        _declaration.List = ListIdentity.Url(webRelativeUrl.Trim('/'));
        return this;
    }

    /// <summary>
    /// Maps the Entity to the List with this title, for Lists whose URL is not known in advance.
    /// Prefer <see cref="ToList(string)"/> where possible: users can rename a List, but not change its URL.
    /// </summary>
    /// <param name="title">The title as SharePoint shows it, whatever characters it has. Nothing in it is encoded or doubled: <c>Children's orders</c>, <c>100% done</c>.</param>
    public EntityTypeBuilder<TEntity> ToListWithTitle(string title)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(title);
        _declaration.List = ListIdentity.Title(title);
        return this;
    }

    /// <summary>Places the Entity's List in a named Site Role, e.g. <c>Hub</c> or <c>CustomerSite</c>.</summary>
    public EntityTypeBuilder<TEntity> InSiteRole(string siteRole)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(siteRole);
        _declaration.SiteRole = siteRole;
        return this;
    }

    /// <summary>
    /// Sets what queries on the List return: its items (<see cref="ListScope.Items"/>, unless set), or its folders as well
    /// (<see cref="ListScope.ItemsAndFolders"/>). Items in folders are returned either way. A lookup is followed to whatever it
    /// points at, so <c>Include</c> fills a navigation with a folder in either scope.
    /// </summary>
    /// <param name="scope">What queries return.</param>
    public EntityTypeBuilder<TEntity> Scope(ListScope scope)
    {
        if (!Enum.IsDefined(scope))
        {
            throw new ArgumentOutOfRangeException(nameof(scope), scope, "Unknown scope.");
        }

        _declaration.Scope = scope;
        return this;
    }

    /// <summary>
    /// Maps a property to the column with this internal name, e.g. <c>EmployeeTask_Done</c>, instead of the column named like the property.
    /// </summary>
    /// <remarks>
    /// Two properties can map to one column, such as a person's id and a value with their name. A query fills both. An Add or Update that would write the
    /// column from both is refused before anything is sent: name the columns to save, with one of the two, or leave one out with <see cref="Ignore"/>.
    /// </remarks>
    public EntityTypeBuilder<TEntity> HasColumnName<TProperty>(Expression<Func<TEntity, TProperty>> property, string internalName)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(internalName);
        _declaration.MapToColumn(PropertySelector.PropertyOf(property).Name, internalName);
        return this;
    }

    /// <summary>
    /// Marks the column a property maps to as an Optional Column: one that some of the Sites filling the Site Role lack, e.g.
    /// because it was added after they were made. Any other mapped column must exist on every Site: on one that lacks it, a query
    /// that reads it is refused, and so is a change that writes it. The column of a Lookup Relationship is named by its navigation
    /// or its id property.
    /// </summary>
    /// <remarks>
    /// Where a Site lacks the column, a query gives <c>null</c> for the property, also for the navigation and the id property
    /// of a lookup, and an Add, or an Update naming no columns, leaves it out if it is empty. What would need the column fails
    /// before anything is sent: filtering or ordering by it, an Update naming it, and saving a value in it. Ask
    /// <see cref="ListSet{TEntity}.HasColumnAsync"/> whether the Site has it.
    /// </remarks>
    /// <param name="property">The property, which must be able to hold <c>null</c>, e.g. <c>l => l.Contact</c>.</param>
    public EntityTypeBuilder<TEntity> HasOptionalColumn<TProperty>(Expression<Func<TEntity, TProperty>> property)
    {
        _declaration.MarkOptional(PropertySelector.PropertyOf(property).Name);
        return this;
    }

    /// <summary>
    /// Marks the column a property maps to as one this application never writes, though SharePoint would let it, e.g. because
    /// another system fills it. Queries read it and filter on it like any other. An Add, and an Update naming no columns, leave it
    /// out, whatever the property holds, and an Update naming it is refused. The column of a Lookup Relationship is named by its
    /// navigation or its id property.
    /// </summary>
    /// <remarks>
    /// Use it too for a column the library cannot write, such as managed metadata with several terms: the Entity can then be
    /// saved whole. It is the column that is marked: if two properties map to it, neither is written.
    /// </remarks>
    /// <param name="property">The property, e.g. <c>c => c.SiteUrl</c>.</param>
    public EntityTypeBuilder<TEntity> HasReadOnlyColumn<TProperty>(Expression<Func<TEntity, TProperty>> property)
    {
        _declaration.MarkReadOnly(PropertySelector.PropertyOf(property).Name);
        return this;
    }

    /// <summary>
    /// Leaves a property out of the mapping: it is neither requested from SharePoint nor filled. It takes back what was said of
    /// the property before, a navigation's Relationship too. The id property of a lookup is left out on its own: without its
    /// navigation it would map to a column with its own name.
    /// </summary>
    public EntityTypeBuilder<TEntity> Ignore<TProperty>(Expression<Func<TEntity, TProperty>> property)
    {
        _declaration.Ignore(PropertySelector.PropertyOf(property).Name);
        return this;
    }

    /// <summary>
    /// Maps an <c>int</c> or <c>int?</c> property to the item's Item Version (<c>owshiddenversion</c>, also its REST
    /// ETag), which SharePoint raises with every change. Every query fills it, and an Update or permanent delete sends it
    /// back, so SharePoint refuses the change if the item changed since it was read. Map it to read an item with one
    /// List Context and save it with another, e.g. across web requests; within one List Context the version of every
    /// item it read is known without it. It holds <c>null</c>, or <c>0</c> for an <c>int</c>, while the version is unknown,
    /// e.g. for an Entity that was never saved.
    /// </summary>
    /// <remarks>
    /// What the property holds is what counts, also on an Entity that the List Context has read itself: set it to the version that a
    /// form brings back, and the change is checked by that one. If the form brings back none (<c>null</c>, 0 or less), the change is
    /// refused before anything is sent: the version read a moment ago would let it overwrite what was saved while the form was open.
    /// <para>
    /// An Entity that the List Context has not read itself is taken at its word, id and version. If its List has been deleted and made again in the meantime, or another List has got its
    /// title, the change goes to the item with that id and version in the new List, if there is one.
    /// </para>
    /// </remarks>
    /// <param name="property">The version property, e.g. <c>t => t.Version</c>.</param>
    public EntityTypeBuilder<TEntity> HasVersion<TProperty>(Expression<Func<TEntity, TProperty>> property)
    {
        _declaration.MapToVersion(PropertySelector.PropertyOf(property).Name);
        return this;
    }

    /// <summary>
    /// Declares a navigation property to one item of another List: this Entity's List is the Referencing List and
    /// <typeparamref name="TRelated"/>'s List the Referenced List. Say how they are related: by a lookup column with
    /// <see cref="ReferenceNavigationBuilder{TEntity, TRelated}.ViaLookup(string)"/>, or by matching key values, also
    /// across Sites, with <see cref="ReferenceNavigationBuilder{TEntity, TRelated}.ViaKey{TReferencingKey, TReferencedKey}"/>.
    /// </summary>
    /// <remarks>
    /// The class may keep the navigation and its id in step itself, with a <c>Customer</c> whose setter writes <c>CustomerId</c>, or a <c>CustomerId</c> whose setter empties <c>Customer</c>. A
    /// query gives both all the same: it leaves a navigation alone that already holds what it found, so it does not empty the id where the item is gone. It sets every id and column that it
    /// reads, also where the class gives a default for one that is empty. A navigation whose getter throws while it is empty can be queried and saved too, and is <c>null</c> in a <c>Select</c>.
    /// </remarks>
    /// <typeparam name="TRelated">The Entity of the Referenced List.</typeparam>
    /// <param name="navigation">The navigation property, e.g. <c>r => r.Customer</c>.</param>
    public ReferenceNavigationBuilder<TEntity, TRelated> HasOne<TRelated>(Expression<Func<TEntity, TRelated?>> navigation)
        where TRelated : class =>
        new(this, _declaration.Navigate(PropertySelector.PropertyOf(navigation), typeof(TRelated), isCollection: false));

    /// <summary>
    /// Declares a collection navigation property to the items of another List a multi-value lookup column points at:
    /// this Entity's List is the Referencing List and <typeparamref name="TRelated"/>'s List the Referenced List. Name the
    /// lookup column with <see cref="CollectionNavigationBuilder{TEntity, TRelated}.ViaLookup(string)"/>. The property's
    /// type must accept a <see cref="List{T}"/> of <typeparamref name="TRelated"/>, e.g. <c>List&lt;Category&gt;</c> or
    /// <c>IReadOnlyList&lt;Category&gt;</c>.
    /// </summary>
    /// <typeparam name="TRelated">The Entity of the Referenced List.</typeparam>
    /// <param name="navigation">The collection navigation property, e.g. <c>p => p.Categories</c>.</param>
    public CollectionNavigationBuilder<TEntity, TRelated> HasMany<TRelated>(Expression<Func<TEntity, IEnumerable<TRelated>?>> navigation)
        where TRelated : class =>
        new(this, _declaration.Navigate(PropertySelector.PropertyOf(navigation), typeof(TRelated), isCollection: true));
}
