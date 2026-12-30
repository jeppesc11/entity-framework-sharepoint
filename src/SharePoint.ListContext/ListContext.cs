using System.Collections.Concurrent;
using System.Diagnostics.CodeAnalysis;
using System.Reflection;
using Microsoft.Extensions.Logging;
using Microsoft.Extensions.Logging.Abstractions;
using SharePoint.Lists.Gateway;
using SharePoint.Lists.Metadata;
using SharePoint.Lists.Modeling;
using SharePoint.Lists.Querying;
using SharePoint.Lists.Validation;
using SharePoint.Lists.Writing;

namespace SharePoint.Lists;

/// <summary>
/// One unit of work against SharePoint, like an Entity Framework <c>DbContext</c>, but changes are not tracked: an Entity that was changed is
/// saved only if <see cref="ListSet{TEntity}.Update(TEntity)"/> is called for it, and no error tells of one that was forgotten.
/// Subclass it, add a <see cref="ListSet{TEntity}"/> property per List, and configure the model in <see cref="OnModelCreating"/>.
/// A List Context is short-lived and not thread-safe: do not register changes from several threads. Queries may be started
/// at the same time, e.g. with <c>Task.WhenAll</c>. Those to one Site then run one after another, so give each a List Context
/// of its own to run them in parallel. It never sends a change twice: a second <see cref="SaveChangesAsync"/> while one runs is
/// refused.
/// </summary>
public abstract class ListContext : IDisposable, IAsyncDisposable
{
    /// <summary>The logging category that says what queries send.</summary>
    internal const string QueryLogCategory = "SharePoint.Lists.Query";

    /// <summary>The logging category saves are logged under.</summary>
    internal const string SaveLogCategory = "SharePoint.Lists.Save";

    /// <summary>The logging category that says when requests wait, since SharePoint throttles the application.</summary>
    internal const string ThrottlingLogCategory = "SharePoint.Lists.Throttling";

    private static readonly ConcurrentDictionary<Type, Lazy<ListModel>> Models = new();

    private readonly ListContextOptions _options;
    private readonly Dictionary<string, Uri> _sites;
    private readonly Dictionary<Type, object> _sets = [];
    private readonly PendingChanges _pendingChanges = new();

    private SiteConnections? _gateway;
    private ListMetadataSource? _metadata;
    private bool _disposed;

    /// <summary>Creates a List Context with its Site bindings.</summary>
    [RequiresUnreferencedCode(TrimmingWarnings.Trimmed, Url = TrimmingWarnings.Guide)]
    [RequiresDynamicCode(TrimmingWarnings.NativeAot, Url = TrimmingWarnings.Guide)]
    protected ListContext(ListContextOptions options)
    {
        ArgumentNullException.ThrowIfNull(options);
        var own = new ListContextOptions();
        OnConfiguring(own);
        options.FillInFrom(own);
        _options = options;
        _sites = new Dictionary<string, Uri>(options.SiteBindings, StringComparer.Ordinal);
        ValidateSiteBindings();
        QueryLogger = options.LoggerFactory?.CreateLogger(QueryLogCategory) ?? NullLogger.Instance;
        SaveLogger = options.LoggerFactory is { } loggers ? new SaveLogger(loggers.CreateLogger(SaveLogCategory)) : NullLogger.Instance;
        Provider = new ListQueryProvider(this);

        foreach (var property in SetProperties(GetType()).Where(p => p.CanWrite))
        {
            property.SetValue(this, GetOrCreateSet(property.PropertyType.GetGenericArguments()[0]));
        }
    }

    internal ListQueryProvider Provider { get; }

    /// <summary>The Item Version of every instance this List Context read or saved, for the changes that send it back.</summary>
    internal ItemVersions ItemVersions { get; } = new();

    internal ListModel Model =>
        Models.GetOrAdd(GetType(), _ => new Lazy<ListModel>(BuildModel)).Value;

    /// <summary>
    /// The List Context's gateway, created on first use, so building and planning queries need no SharePoint. It connects
    /// to each Site the List Context queries once, and the List Context disposes those connections with itself.
    /// </summary>
    internal ISharePointGateway Gateway
    {
        get
        {
            ThrowIfDisposed();
            return _gateway ??= new SiteConnections(_options.CreateGateway ?? throw new NotSetUpException(
                $"No SharePoint gateway is configured for List Context '{GetType().Name}'. Register it with services.AddListContext<{GetType().Name}>()."));
        }
    }

    /// <summary>The List ids and schemas the List Context reads, from the process-wide cache; created on first use, like <see cref="Gateway"/>.</summary>
    internal ListMetadataSource Metadata =>
        _metadata ??= new ListMetadataSource(Gateway, Model, SiteFor, _options.SchemaLifetime, Clock);

    /// <summary>Tells how old a List's schema is, and how long a query takes.</summary>
    internal TimeProvider Clock => _options.Clock;

    /// <summary>The logger that says what came of each query, once it has ended (<see cref="Execution.QueryLog"/>).</summary>
    internal ILogger QueryLogger { get; }

    /// <summary>The logger that says what each save sent, and what came of it, or that it had nothing to save (<see cref="SaveLog"/>).</summary>
    internal ILogger SaveLogger { get; }

    /// <summary>The most requests that a query may take before the log warns of it.</summary>
    internal int MostRequests => _options.MostRequests;

    /// <summary>Whether queries that don't say otherwise allow incremental results.</summary>
    internal bool AllowIncrementalResultsByDefault => _options.AllowIncrementalResults;

    internal void ThrowIfDisposed() => ObjectDisposedException.ThrowIf(_disposed, this);

    /// <summary>Returns the <see cref="ListSet{TEntity}"/> for an Entity.</summary>
    public ListSet<TEntity> Set<TEntity>()
        where TEntity : class =>
        (ListSet<TEntity>)GetOrCreateSet(typeof(TEntity));

    /// <summary>
    /// Sets what the List Context uses where the application says nothing else, above all which Site each Site Role is bound to. A
    /// scaffolded List Context binds the Sites it was scaffolded from here, as Entity Framework's scaffolding puts the connection
    /// string in its <c>OnConfiguring</c>. It sets nothing unless overridden.
    /// </summary>
    /// <remarks>
    /// The application always wins: a Site Role it binds in configuration, in code or when it creates the List Context stays bound to
    /// that Site. It is called while the List Context is being created, before the body of your own constructor, if it has one, runs.
    /// </remarks>
    /// <param name="options">What to set it on.</param>
    protected virtual void OnConfiguring(ListContextOptions options)
    {
    }

    /// <summary>Configures the model: the Entities, the List each maps to and the Site Role it lives in.</summary>
    /// <remarks>
    /// It runs once for each class, when the first List Context of that class is created, and all later ones share the model. So do not
    /// let the model depend on what your constructor is given, such as a customer: every customer would get the model of the first, without
    /// an error. Where the Lists of some Sites are called something else, derive a class for those Sites: it has a model of its own.
    /// </remarks>
    /// <param name="model">What to configure it on.</param>
    protected abstract void OnModelCreating(ListModelBuilder model);

    /// <summary>
    /// Validates the model against the Sites bound to this List Context, e.g. in CI or right after provisioning a Site:
    /// every mapped List must exist on the Site bound to its Site Role, and every mapped column must exist in it with a
    /// type compatible with its property. Each List's schema is read from SharePoint, never the one that is kept, so a change
    /// just made to the List is seen. The Lists and schemas it finds are the kept ones from then on. A List that whoever is signed in may not see is reported as one that does not exist, with the others.
    /// </summary>
    /// <remarks>
    /// It says nothing of what only a save goes by, though that may differ between the Sites of a Site Role too: a column's
    /// choices, whether it is required or read-only, and the List's content types. See <see cref="SaveChangesAsync"/>. A required column that every Add leaves empty is among what
    /// <see cref="GetModelDeviationsAsync"/> returns.
    /// </remarks>
    /// <param name="cancellationToken">Cancels the validation.</param>
    /// <exception cref="InvalidOperationException">
    /// The Sites deviate from the model. The message lists every deviation found, each naming the Site, List and column.
    /// </exception>
    public Task ValidateModelAsync(CancellationToken cancellationToken = default) =>
        ModelValidator.ValidateAsync(this, Model, cancellationToken);

    /// <summary>
    /// Finds how the Sites bound to this List Context differ from the model, e.g. to show an overview of many Sites, or to correct them. It checks and reads what
    /// <see cref="ValidateModelAsync"/> does, and returns what that throws for, with the same sentences in the same order.
    /// </summary>
    /// <remarks>
    /// There is one more: a required column without a default value that the Entity has no property to write to, so that every Add to the List is refused. It has
    /// <see cref="ModelDeviation.StopsOnlyAdds"/> set. A hidden column, one that SharePoint fills in itself and the name of a file are none.
    /// </remarks>
    /// <param name="cancellationToken">Cancels the search.</param>
    /// <returns>Every deviation; none if the Sites fit the model. Two Entities on one List each have their own.</returns>
    public Task<IReadOnlyList<ModelDeviation>> GetModelDeviationsAsync(CancellationToken cancellationToken = default) =>
        ModelValidator.DeviationsAsync(this, Model, cancellationToken);

    /// <summary>
    /// Sends the Pending Changes registered with <see cref="ListSet{TEntity}.Add(TEntity)"/>,
    /// <see cref="ListSet{TEntity}.Update(TEntity)"/> and <see cref="ListSet{TEntity}.Remove(TEntity, bool)"/>. Changes are not tracked, unlike in Entity
    /// Framework: an Entity that was changed is saved only if an Update is registered for it, and no error tells if that was forgotten.
    /// <para>
    /// They are sent as REST requests: per Site, in batches of at most 100, in the order they were registered, the Sites in parallel. An added Entity gets
    /// its new <c>Id</c>, and an added or updated Entity its new Item Version; a removed Entity keeps its <c>Id</c> and loses
    /// its Item Version. An Update or permanent delete SharePoint refuses because the item changed since it was read is a
    /// Version Conflict (<see cref="ChangeResult.IsVersionConflict"/>), and overwrites or deletes nothing; a recycle, and an
    /// Update told to overwrite, are not version-checked. SharePoint has no transactions, so one change failing does not stop or undo the others, on its Site
    /// or another: the changes that succeeded leave the queue, the others stay, so fixing the cause and saving again sends
    /// only them. Under <c>SharePoint.Lists.Save</c>, and without any column value, each save logs a line at Information level that counts the outcomes, or says that nothing was
    /// registered. One that the library refuses logs nothing. The changes that got no answer are logged at Error level, those refused or not sent at Warning level, and what is sent and every change's outcome at Debug level. A save sends the changes registered when it starts; one
    /// registered while it runs is sent by the next save, and a second save while one runs is refused.
    /// </para>
    /// <para>
    /// An override can do something of its own before and after a save, or stand in for one in a test. It cannot read which changes are registered, and so cannot fill in who made them:
    /// SharePoint writes <c>Created</c>, <c>Author</c>, <c>Modified</c> and <c>Editor</c> itself.
    /// </para>
    /// <para>
    /// A change is sent again only if SharePoint refused it, since an Add that is sent twice may make two items. Whether it did goes by how the batch is answered:
    /// </para>
    /// <list type="bullet">
    /// <item><description>With a <c>429</c>, or a <c>503</c> that has a <c>Retry-After</c>: SharePoint throttles the application, and has done nothing. The batch is sent again, after
    /// waiting at the Throttle Gate. If that takes too long, its changes are <see cref="ChangeOutcome.Failed"/>, or <see cref="ChangeOutcome.NotSent"/> if it never left, and the
    /// reason is a <see cref="ThrottledException"/>. Once the time of one batch is up, the later ones to that Site are not sent, since each would take as long.</description></item>
    /// <item><description>With a <c>401</c>, <c>403</c> or <c>404</c>, or a <c>400</c> or <c>413</c> if it has only one change: SharePoint has done nothing, and its changes are
    /// <see cref="ChangeOutcome.Failed"/>.</description></item>
    /// <item><description>With any other error, such as a <c>500</c>, a <c>504</c> or a <c>503</c> without <c>Retry-After</c>, or not at all (a timeout, a lost connection): SharePoint
    /// may have carried it out, since a gateway on the way may have lost the response. The batch is not sent again, and its changes have an
    /// <see cref="ChangeOutcome.Unknown"/> outcome.</description></item>
    /// <item><description>Change by change, as SharePoint does otherwise: one that is answered with an error is <see cref="ChangeOutcome.Failed"/>. But a <c>408</c> and a <c>504</c> say
    /// only that something took too long, so an Add or a recycle with one of these has an <see cref="ChangeOutcome.Unknown"/> outcome. Any other change does no harm if it is
    /// saved again.</description></item>
    /// </list>
    /// <para>
    /// After an <see cref="ChangeOutcome.Unknown"/> outcome, that Site's later batches are not sent, and no later save of this List Context sends anything until those changes are resolved with
    /// <see cref="DiscardPendingChange"/>. Any other List Context saves as before.
    /// </para>
    /// <para>
    /// A save makes one change for each item. Two Updates of one object are one, made where the first was registered, which
    /// writes the columns of both, unless it has got another <c>Id</c> in between: one object is one item. A
    /// <see cref="ListSet{TEntity}.Remove(TEntity, bool)"/> takes back an Add of the object that is not saved yet.
    /// A change that a save did not save is still registered, so an Update after one that failed is one change with it too. But not after a
    /// Version Conflict, nor if the object has got another version since: the Update that was not saved would overwrite what somebody else did. Discard it with
    /// <see cref="DiscardPendingChange"/> first. Any other two changes for one item are refused.
    /// </para>
    /// <para>
    /// An Add or Update naming no columns writes every writable mapped column, an empty one as empty: the system columns (<c>ID</c>,
    /// <c>Created</c>, <c>Modified</c>, <c>Author</c>, <c>Editor</c>) and the columns SharePoint marks read-only or computes
    /// (Calculated, Computed) are left out, so an Entity may map them to read them; an Update naming one fails before
    /// anything is sent. An Update naming no columns also leaves out a multi-value lookup whose ids are as this List Context
    /// read them, since SharePoint may have left items out of those, and an empty Optional Column that the item was read without, since the List got it only just before.
    /// </para>
    /// <para>
    /// Column values are written as SharePoint takes them, each column type verified on a tenant: Text, Note, Number,
    /// Currency and Integer (in invariant culture, whatever the Site's locale), Boolean, DateTime (a <c>Utc</c> value as is,
    /// a <c>Local</c> one converted to UTC, one of <c>Unspecified</c> kind refused before anything is sent; SharePoint keeps
    /// whole seconds, and no offset, so a <c>DateTimeOffset</c> is saved as its instant), a date-only DateTime from a <c>DateOnly</c> (as midnight in the Site's time zone), Choice (an enum by its member's name, or text), MultiChoice (a list of text), Hyperlink (a
    /// <see cref="HyperlinkValue"/>, or PnP.Core's <c>IFieldUrlValue</c>: its URL and description), managed metadata with one term (a <see cref="TermValue"/>, or an
    /// <c>IFieldTaxonomyValue</c>, by its term id), Lookup and multi-value Lookup by the id properties of their Relationships, Person and multi-person
    /// by user id or a person value (<c>IFieldUserValue</c>), and the item's content type (<c>ContentTypeId</c>) by its id on the List or the Site, one the List does not
    /// have being refused, since SharePoint would give the item the default one. A lookup or Person column <c>X</c> is refused
    /// if the List also has a column <c>XId</c>, which SharePoint would write instead. A written column of any other type, a multi-value managed metadata column among them, fails the save
    /// before anything is sent.
    /// </para>
    /// <para>
    /// SharePoint's REST API enforces neither a Choice column's choices nor a required column (verified on a tenant), so the
    /// library does, from the List's schema, before anything is sent: a Choice or MultiChoice value that is not among the
    /// column's choices is refused unless the column takes fill-in choices, and so is an Add leaving a required column
    /// empty (an unmapped one only if it has no default value, which SharePoint would fill in), or an Update emptying a
    /// required column it writes. Whether a column is required is read from the List itself, <c>Title</c> included: a new
    /// generic List requires <c>Title</c>, so an Entity added to it maps and sets it, unless the List's owner made
    /// <c>Title</c> optional. SharePoint does not check lookup or person ids either, and the library does not look them up: an
    /// unknown lookup or user id is stored as it is, and a multi-value lookup silently drops an unknown id. Only a lookup column set to
    /// enforce its relationship has SharePoint refuse an unknown id (verified on a tenant). Passing valid ids is the
    /// developer's responsibility (a user id is the user's on the item's Site, e.g. from <see cref="EnsureUsersAsync"/>). The library
    /// itself refuses an id of 0 or less, which no item and no person has: that of an Entity not saved yet, or of an <c>int</c> that
    /// was never set.
    /// </para>
    /// <para>
    /// What is left out and what is refused goes by the List on the Site the change is saved to, whatever the same List is like on
    /// other Sites of the Site Role. Its schema is kept for 10 minutes, or as long as
    /// <see cref="ListContextOptions.KeepListSchemasFor"/> says. Before a change is refused because of it, it is read again, so a
    /// choice just added, or a column just made optional, is never refused; a choice just removed, or a column just made required,
    /// is enforced once the kept schema is read again.
    /// </para>
    /// <para>
    /// If a List was deleted and made again since the library found it, its changes are <see cref="ChangeOutcome.Failed"/>, or <see cref="ChangeOutcome.NotSent"/> if the save had to ask SharePoint for something first, and the next save goes to the new List, as it does if another List
    /// has the title by now that the model names. There the id of an item that was read before may be another item's. So an Update or a Remove of an object that this List Context read or
    /// saved as an item of the List before is refused, also with <c>overwrite: true</c>: discard it with <see cref="DiscardPendingChange"/>, and read the item again. An Add goes to the new List.
    /// </para>
    /// </summary>
    /// <param name="cancellationToken">
    /// Cancels the save between batches. One that is under way is waited for, since nobody would know otherwise what came of it. One that SharePoint has refused, since it throttles the
    /// application, or that waits for that reason, is not sent any more. If some changes were already sent, a
    /// <see cref="SaveChangesException"/> says what happened to each, the rest being <see cref="ChangeOutcome.NotSent"/>.
    /// </param>
    /// <returns>
    /// The number of changes saved, one for each item: 0 if nothing was registered. An Entity that was changed without an Update is not saved, and so not counted. Items that
    /// SharePoint removes along with a removed one, since that is a folder or a lookup column has Cascade delete, are not counted either.
    /// </returns>
    /// <exception cref="SaveChangesException">
    /// Not every change succeeded. <see cref="SaveChangesException.Changes"/> gives every change of the save with its outcome. If something kept the save from reaching one of its
    /// Sites before it had sent anything, such as a refusal or a sign-in that failed, they are all <see cref="ChangeOutcome.NotSent"/>.
    /// </exception>
    /// <exception cref="InvalidChangeException">
    /// A change is wrong, and the application can correct it, with another value or by registering it in another way; nothing was sent. The model alone tells of some: an Add of an Entity
    /// whose <c>Id</c> is set, or an Update or a Remove of one without; an object registered as the Entity that its class is derived from, though that class is an Entity with another List;
    /// two changes for one item that are not one; an Update's or permanent delete's Item Version that is unknown; an
    /// <c>Id</c> that was changed after its Entity was read or saved; an Update or a Remove of an object that was read or saved as an item of a List that another has replaced since, or by any List Context of the process as an item on another Site; an Update of every column of an Entity that was read only partly; a folder or a document set to be deleted permanently without
    /// <c>recursive: true</c>; a navigation that points at another item than the id or key property the change writes (navigations are never saved; one that agrees, or is null, is
    /// ignored); an Add whose lookup navigation has no id property to be written from; or an Update naming a system column. The List's schema tells of the others: a required column left
    /// empty, a value not among a Choice column's choices, a content type that the List does not have, an id of 0 or less for a lookup or a person, a value that no column holds or
    /// that could be meant in several ways, a text with half of a character such as an emoji, a value for an Optional Column that the Site lacks, or an Update naming a read-only column. The exception has the Entity and the property. Rules SharePoint owns,
    /// such as unique columns, lengths and column validation, are left to it: a change it refuses is reported on its own in a <see cref="SaveChangesException"/>.
    /// </exception>
    /// <exception cref="InvalidOperationException">
    /// Something is wrong that no value corrects; nothing was sent. The List Context is not set up: it was not made by what <c>AddListContext</c> registers, or PnP.Core or its sign-in is
    /// missing. A save of this List Context is already running, a queued change has an Unknown Outcome not yet resolved, the Site lacks the List, or the model does not fit it: it lacks a column, or has it as a type that the library does not write or the property does not hold, or it requires one that the Entity has no property for.
    /// </exception>
    public virtual async Task<int> SaveChangesAsync(CancellationToken cancellationToken = default)
    {
        ThrowIfDisposed();
        var changes = _pendingChanges.BeginSave(GetType().Name);
        try
        {
            return await ChangeSaver.SaveAsync(this, changes, cancellationToken).ConfigureAwait(false);
        }
        finally
        {
            _pendingChanges.EndSave();
        }
    }

    /// <summary>
    /// Drops all that is registered for <paramref name="entity"/> from the queue, whatever its outcome so far, so
    /// the next <see cref="SaveChangesAsync"/> does not send it. To keep one of two changes, register that one again afterwards. This
    /// is how a change with an <see cref="ChangeOutcome.Unknown"/> outcome is resolved, and the only way: read its item again to
    /// see whether SharePoint carried it out, discard the change, and register it again if it should still be made. It also
    /// drops a change that failed and should not be retried, e.g. an Update refused as a Version Conflict.
    /// </summary>
    /// <remarks>
    /// It does not stop a save that is running. That still sends every change that was registered when it began, also one whose batch has not left yet: discarded meanwhile, a change that is
    /// not saved is not kept for the next save. To stop a save, cancel the token that was given to <see cref="SaveChangesAsync"/>: what has not left by then is not sent.
    /// </remarks>
    /// <param name="entity">The Entity instance the change was registered for.</param>
    /// <returns>
    /// <c>true</c> if a change was registered for the Entity and is now dropped; otherwise <c>false</c>. While a save runs, <c>true</c> does not say that the change is not made.
    /// </returns>
    public bool DiscardPendingChange(object entity)
    {
        ArgumentNullException.ThrowIfNull(entity);
        ThrowIfDisposed();
        return _pendingChanges.Discard(entity);
    }

    /// <summary>Drops a change SharePoint carried out from the queue.</summary>
    internal void Saved(PendingChange change) => _pendingChanges.Remove(change);

    /// <summary>Registers a Pending Change: it is sent by the next <see cref="SaveChangesAsync"/>.</summary>
    /// <param name="kind">What the change does.</param>
    /// <param name="entityType">The Entity's mapped type.</param>
    /// <param name="entity">The Entity.</param>
    /// <param name="columns">The columns an Add or Update names, e.g. <c>t => new { t.Title }</c>; <c>null</c> for every writable mapped column.</param>
    /// <param name="overwrite">Whether an Update is sent without a version check.</param>
    /// <param name="recursive">Whether a permanent delete of a folder may delete all that is in it.</param>
    /// <exception cref="ArgumentException"><paramref name="columns"/> names anything but mapped columns.</exception>
    internal void Register(
        ChangeKind kind, Type entityType, object entity, System.Linq.Expressions.LambdaExpression? columns = null, bool overwrite = false, bool recursive = false)
    {
        ThrowIfDisposed();
        var model = Model.GetEntity(entityType);
        _pendingChanges.Add(new PendingChange(kind, entity, model, columns is null ? null : UpdatedColumns.Of(kind, model, columns))
        {
            Overwrites = overwrite,
            IsRecursive = recursive,
        });
    }

    /// <summary>Releases what the List Context created. It cannot be used afterwards.</summary>
    public void Dispose()
    {
        _disposed = true;
        _gateway?.Dispose();
        GC.SuppressFinalize(this);
    }

    /// <inheritdoc />
    public ValueTask DisposeAsync()
    {
        Dispose();
        GC.SuppressFinalize(this);
        return ValueTask.CompletedTask;
    }

    /// <summary>
    /// Finds the ids of users on the Site bound to a Site Role, by which a Person column is written and filtered on. A user the
    /// Site does not know yet is added to it, as SharePoint does when one is picked in a form; that gives no access to anything.
    /// </summary>
    /// <param name="siteRole">The Site Role. A user's id is the Site's own: the same person has another on another Site.</param>
    /// <param name="emailsOrLoginNames">
    /// E-mail addresses, user principal names or login names (<c>i:0#.f|membership|…</c>). Not display names, which SharePoint would
    /// take too, though two people can have the same.
    /// </param>
    /// <param name="cancellationToken">Cancels at once, also while SharePoint works on it. A user that it was asked for by then may be added to the Site all the same.</param>
    /// <returns>
    /// The id of each user found, by what it was asked for as, whatever its case. One SharePoint does not find, e.g. someone who has
    /// left, is not in it.
    /// </returns>
    /// <remarks>
    /// Costs a request per 100 users, each time: keep the ids if the same users are needed again and again.
    /// </remarks>
    /// <exception cref="ArgumentException">One of the names is neither an e-mail address nor a login name.</exception>
    /// <exception cref="InvalidOperationException">The Site Role is not bound, SharePoint refused for another reason than not finding a user, or its answer is missing.</exception>
    /// <exception cref="ThrottledException">SharePoint throttles the application for longer than a request may take.</exception>
    /// <exception cref="TimeoutException">SharePoint was too slow to answer.</exception>
    public async Task<IReadOnlyDictionary<string, int>> EnsureUsersAsync(
        string siteRole, IEnumerable<string> emailsOrLoginNames, CancellationToken cancellationToken = default)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(siteRole);
        ArgumentNullException.ThrowIfNull(emailsOrLoginNames);
        ThrowIfDisposed();
        var site = SiteFor(siteRole);
        var names = emailsOrLoginNames.Distinct(StringComparer.OrdinalIgnoreCase).ToList();
        if (names.Exists(name => name is null || !(name.Contains('@') || name.Contains('|'))))
        {
            throw new ArgumentException(
                "One of the users is named by neither an e-mail address nor a login name. SharePoint would look for a display name, " +
                "which more than one person can have.",
                nameof(emailsOrLoginNames));
        }

        var ids = names.Count == 0 ? [] : await Gateway.EnsureUsersAsync(site, names, cancellationToken).ConfigureAwait(false);
        var found = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        for (var i = 0; i < names.Count; i++)
        {
            if (ids[i] is { } id)
            {
                found.Add(names[i], id);
            }
        }

        return found;
    }

    /// <summary>
    /// Whether an Entity's List has a column on the Site bound to its Site Role. A kept schema may be from before the column was
    /// added, so the Site is asked again before the answer is no.
    /// </summary>
    internal async Task<bool> HasColumnAsync(EntityModel entity, string columnName, CancellationToken cancellationToken)
    {
        ThrowIfDisposed();
        var (_, _, schema) = await Metadata.GetAsync(entity, cancellationToken).ConfigureAwait(false);
        return schema.FindColumn(columnName) is not null ||
               (await Metadata.ReloadSchemaAsync(entity, cancellationToken).ConfigureAwait(false)).FindColumn(columnName) is not null;
    }

    internal Uri SiteFor(string siteRole) =>
        _sites.TryGetValue(siteRole, out var site)
            ? site
            : throw new InvalidOperationException(
                $"Site Role '{siteRole}' is not bound to a Site in List Context '{GetType().Name}'. Bind it with BindSiteRole(\"{siteRole}\", siteUrl).");

    /// <summary>
    /// Every Site Role of the model must be bound to a Site, and only those (ADR 0004). Builds the model, so an invalid
    /// model also fails here, when the List Context is created.
    /// </summary>
    private void ValidateSiteBindings()
    {
        var siteRoles = Model.SiteRoles;
        foreach (var siteRole in siteRoles.Order(StringComparer.Ordinal).Where(r => !_sites.ContainsKey(r)))
        {
            throw new InvalidOperationException(
                $"Site Role '{siteRole}' is not bound to a Site in List Context '{GetType().Name}'. " +
                $"Bind it in configuration, or when creating the List Context with BindSiteRole(\"{siteRole}\", siteUrl).");
        }

        foreach (var siteRole in _sites.Keys.Order(StringComparer.Ordinal).Where(r => !siteRoles.Contains(r)))
        {
            throw new InvalidOperationException(
                $"Site Role '{siteRole}' is bound to Site {_sites[siteRole]}, but List Context '{GetType().Name}' " +
                $"has no List in that Site Role. Its Site Roles are: {string.Join(", ", siteRoles.Order(StringComparer.Ordinal))}.");
        }
    }

    private object GetOrCreateSet(Type entityType)
    {
        if (!_sets.TryGetValue(entityType, out var set))
        {
            set = Activator.CreateInstance(
                typeof(ListSet<>).MakeGenericType(entityType),
                BindingFlags.Instance | BindingFlags.NonPublic,
                binder: null,
                args: [this],
                culture: null)!;
            _sets.Add(entityType, set);
        }

        return set;
    }

    private ListModel BuildModel()
    {
        var builder = new ListModelBuilder();
        OnModelCreating(builder);
        return builder.Build(SetProperties(GetType()).Select(p => p.PropertyType.GetGenericArguments()[0]));
    }

    private static IEnumerable<PropertyInfo> SetProperties(Type contextType) =>
        contextType.GetProperties(BindingFlags.Public | BindingFlags.Instance)
            .Where(p => p.PropertyType.IsGenericType && p.PropertyType.GetGenericTypeDefinition() == typeof(ListSet<>) && p.GetIndexParameters().Length == 0)
            .Select(p => p.WithItsAccessors());
}
