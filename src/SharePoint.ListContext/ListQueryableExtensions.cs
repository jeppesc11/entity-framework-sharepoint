using System.Linq.Expressions;
using System.Reflection;
using System.Runtime.CompilerServices;
using SharePoint.Lists.Querying;

namespace SharePoint.Lists;

/// <summary>
/// The operators of queries over a <see cref="ListSet{TEntity}"/>: those of LINQ that SharePoint can carry out, <c>Include</c>, the
/// terminal operators that run a query, and plan inspection. A terminal operator's predicate is translated exactly like <c>Where</c>, and its row limit is sent to SharePoint.
/// </summary>
/// <remarks>
/// <para>
/// A terminal operator throws a <see cref="ThrottledException"/> if SharePoint throttles the application for longer than a request may take, and a <see cref="TimeoutException"/> if
/// SharePoint is only slow to answer. An <see cref="OperationCanceledException"/> always means that the application has cancelled.
/// </para>
/// <para>
/// A query that is cancelled throws that at once, also while SharePoint works on it, or has it wait. A request that has been sent by then goes on, and the next one of the List
/// Context to that Site waits for its answer. One that still waits, since SharePoint throttles the application, is not sent any more.
/// </para>
/// </remarks>
public static class ListQueryableExtensions
{
    /// <summary>
    /// Filters the query in SharePoint. A condition it cannot carry out throws a <see cref="NotSupportedException"/> when the query
    /// runs; none is evaluated in memory.
    /// </summary>
    /// <remarks>
    /// A condition on a lookup's id, <c>r.CustomerId</c> or <c>r.Customer.Id</c>, goes by the id the lookup holds, which it keeps when the
    /// item is deleted or in the recycle bin. <c>r => r.Customer == null</c> goes by the item: it finds what <c>Include</c> gives no
    /// customer for.
    /// <para>
    /// A condition follows one lookup after another, as in <c>r => r.Customer.Country.Title == "Denmark"</c>, to a line of text. That is one request, and the
    /// column counts as empty where one of the lookups leads to no item. More than one Relationship away, any other column is refused.
    /// </para>
    /// <para>
    /// A condition that says what a value is not, such as <c>r => r.Budget != 1000</c>, also finds the items where the column is empty, as <c>null</c> is
    /// not 1000 in C#. It does so too where the property cannot be <c>null</c>, as a <c>bool</c> in <c>r => !r.Approved</c>, since SharePoint may have
    /// nothing there all the same. To read such an item throws, and says to make the property nullable.
    /// </para>
    /// <para>
    /// A column that holds several values is asked whether it holds any, with <c>p => p.TopicIds.Any()</c>, one, with
    /// <c>p.TopicIds.Contains(id)</c>, or one of some, with <c>p.TopicIds.Any(id => ids.Contains(id))</c>. Through the navigation of a
    /// multi-value lookup, <c>p => p.Topics.Any(t => t.Title == "AI")</c> asks for an item that meets a condition.
    /// Of a list known before the query runs, <c>p => words.Any(w => p.Title.Contains(w))</c> asks the condition of each value, joined by "or", and <c>All</c> joined by "and".
    /// </para>
    /// <para>
    /// A part that does not depend on the item, such as <c>form != null</c>, is decided before the query is sent. The condition is read from left to right,
    /// as in C#, and what comes after a part that decides is never evaluated. So in <c>r => form != null &amp;&amp; r.Title == form.Title &amp;&amp; r.Budget > form.Budget</c>,
    /// the first part protects both of the others.
    /// </para>
    /// </remarks>
    /// <param name="source">The query.</param>
    /// <param name="predicate">The condition, e.g. <c>r => r.Budget > 1000</c>.</param>
    public static IListQueryable<TEntity> Where<TEntity>(this IListQueryable<TEntity> source, Expression<Func<TEntity, bool>> predicate) =>
        ListQuery(Queryable.Where(source, predicate));

    /// <summary>
    /// Orders the query by a column of the List itself, lowest first, and the items where it is empty before those. It replaces any earlier
    /// ordering. SharePoint does not sort by a related column, a lookup's id, a person's id, multiple lines of text or several values as meant, so
    /// ordering by one is refused. A person or a lookup that the class holds as a value is ordered by what it shows.
    /// </summary>
    /// <param name="source">The query.</param>
    /// <param name="keySelector">The column, e.g. <c>r => r.Deadline</c>.</param>
    public static IOrderedListQueryable<TEntity> OrderBy<TEntity, TKey>(this IListQueryable<TEntity> source, Expression<Func<TEntity, TKey>> keySelector) =>
        Ordered(Queryable.OrderBy(source, keySelector));

    /// <summary>Orders the query by a column, highest first. It replaces any earlier ordering.</summary>
    /// <param name="source">The query.</param>
    /// <param name="keySelector">The column, e.g. <c>r => r.Deadline</c>.</param>
    public static IOrderedListQueryable<TEntity> OrderByDescending<TEntity, TKey>(this IListQueryable<TEntity> source, Expression<Func<TEntity, TKey>> keySelector) =>
        Ordered(Queryable.OrderByDescending(source, keySelector));

    /// <summary>Orders items that are equal so far by a further column, lowest first.</summary>
    /// <param name="source">The query, ending in an ordering.</param>
    /// <param name="keySelector">The column, e.g. <c>r => r.Title</c>.</param>
    public static IOrderedListQueryable<TEntity> ThenBy<TEntity, TKey>(this IOrderedListQueryable<TEntity> source, Expression<Func<TEntity, TKey>> keySelector) =>
        Ordered(Queryable.ThenBy(source, keySelector));

    /// <summary>Orders items that are equal so far by a further column, highest first.</summary>
    /// <param name="source">The query, ending in an ordering.</param>
    /// <param name="keySelector">The column, e.g. <c>r => r.Title</c>.</param>
    public static IOrderedListQueryable<TEntity> ThenByDescending<TEntity, TKey>(this IOrderedListQueryable<TEntity> source, Expression<Func<TEntity, TKey>> keySelector) =>
        Ordered(Queryable.ThenByDescending(source, keySelector));

    /// <summary>Returns at most the first <paramref name="count"/> items; SharePoint is asked for no more.</summary>
    /// <param name="source">The query.</param>
    /// <param name="count">The most items to return.</param>
    public static IListQueryable<TEntity> Take<TEntity>(this IListQueryable<TEntity> source, int count) =>
        ListQuery(Queryable.Take(source, count));

    /// <summary>
    /// Makes something of each item, and reads only the columns that takes, also through navigations. An Entity that it returns has a navigation filled if that is
    /// included, or if the selector returns the related item as well, and then with the whole item. What the selector only reads of a related item is not on the Entity.
    /// What is made of an empty column, or of an item that is not there, is <c>null</c> if it can be, and <c>false</c> if it is a condition. Any other value throws an
    /// <see cref="InvalidOperationException"/> when the query runs: write <c>(int?)r.Title!.Length</c> for a <c>null</c>.
    /// </summary>
    /// <param name="source">The query.</param>
    /// <param name="selector">What to make of an item, e.g. <c>r => new { r.Title, r.Customer!.City }</c>.</param>
    public static IListQueryable<TResult> Select<TEntity, TResult>(this IListQueryable<TEntity> source, Expression<Func<TEntity, TResult>> selector) =>
        ListQuery(Queryable.Select(source, selector));

    /// <summary>
    /// A query over a <see cref="ListSet{TEntity}"/> that is held as a plain <see cref="IQueryable{T}"/>, e.g. by code that composes
    /// queries of any library, as the <see cref="IListQueryable{TEntity}"/> it is, so it can be run.
    /// </summary>
    /// <param name="source">The query.</param>
    /// <exception cref="InvalidOperationException">
    /// The query does not start from a <see cref="ListSet{TEntity}"/>, or another library has wrapped it, as <c>Include</c> of Entity Framework Core with a lambda does.
    /// </exception>
    public static IListQueryable<TEntity> AsListQueryable<TEntity>(this IQueryable<TEntity> source)
    {
        ArgumentNullException.ThrowIfNull(source);
        return source as IListQueryable<TEntity>
            ?? throw new InvalidOperationException(source.Provider is ListQueryProvider
                ? $"The query of {typeof(TEntity).Name} starts from a ListSet<{typeof(TEntity).Name}>, but another library has wrapped it, as Include of Entity Framework Core does " +
                  "with a lambda, and this library cannot tell what that asks for. Go over to this library's operators first: query.AsListQueryable().Include(o => o.Customer)."
                : $"The query of {typeof(TEntity).Name} does not start from a ListSet<{typeof(TEntity).Name}>, so this library cannot run it. " +
                  "Use the operators of the library it comes from; PnP.Core's are in the namespace PnP.Core.QueryModel.");
    }

    /// <summary>Runs the query and returns its Entities.</summary>
    public static Task<List<TEntity>> ToListAsync<TEntity>(
        this IListQueryable<TEntity> source,
        CancellationToken cancellationToken = default) =>
        ProviderOf(source).ToListAsync<TEntity>(source.Expression, cancellationToken);

    /// <summary>Runs the query and returns its Entities as an array.</summary>
    public static async Task<TEntity[]> ToArrayAsync<TEntity>(
        this IListQueryableBase<TEntity> source,
        CancellationToken cancellationToken = default) =>
        [.. await ProviderOf(source).ToListAsync<TEntity>(source.Expression, cancellationToken).ConfigureAwait(false)];

    /// <summary>Runs the query and returns its Entities by a key of each. Two with the same key throw an <see cref="ArgumentException"/>, which names the two and not the key.</summary>
    /// <param name="source">The query.</param>
    /// <param name="keySelector">The key, e.g. <c>r => r.Id</c>. It is worked out in memory, so any method can be used.</param>
    /// <param name="cancellationToken">Cancels the query.</param>
    public static Task<Dictionary<TKey, TEntity>> ToDictionaryAsync<TEntity, TKey>(
        this IListQueryableBase<TEntity> source,
        Func<TEntity, TKey> keySelector,
        CancellationToken cancellationToken = default)
        where TKey : notnull =>
        ToDictionaryAsync(source, keySelector, comparer: null, cancellationToken);

    /// <summary>Runs the query and returns its Entities by a key of each. Two with the same key throw an <see cref="ArgumentException"/>, which names the two and not the key.</summary>
    /// <param name="source">The query.</param>
    /// <param name="keySelector">The key, e.g. <c>r => r.Title!</c>. It is worked out in memory, so any method can be used.</param>
    /// <param name="comparer">Tells which keys are the same, e.g. <see cref="StringComparer.OrdinalIgnoreCase"/>.</param>
    /// <param name="cancellationToken">Cancels the query.</param>
    public static Task<Dictionary<TKey, TEntity>> ToDictionaryAsync<TEntity, TKey>(
        this IListQueryableBase<TEntity> source,
        Func<TEntity, TKey> keySelector,
        IEqualityComparer<TKey>? comparer,
        CancellationToken cancellationToken = default)
        where TKey : notnull =>
        ToDictionaryAsync(source, keySelector, entity => entity, comparer, cancellationToken);

    /// <summary>
    /// Runs the query and returns what is made of each Entity by a key of it. Two with the same key throw an <see cref="ArgumentException"/>, which names the two and not the key. The query reads
    /// every column: with a <c>Select</c> before it, only those that it takes.
    /// </summary>
    /// <param name="source">The query.</param>
    /// <param name="keySelector">The key, e.g. <c>r => r.Id</c>. It is worked out in memory, so any method can be used.</param>
    /// <param name="elementSelector">What to have by the key, e.g. <c>r => r.Title</c>. It is worked out in memory too.</param>
    /// <param name="cancellationToken">Cancels the query.</param>
    public static Task<Dictionary<TKey, TElement>> ToDictionaryAsync<TEntity, TKey, TElement>(
        this IListQueryableBase<TEntity> source,
        Func<TEntity, TKey> keySelector,
        Func<TEntity, TElement> elementSelector,
        CancellationToken cancellationToken = default)
        where TKey : notnull =>
        ToDictionaryAsync(source, keySelector, elementSelector, comparer: null, cancellationToken);

    /// <summary>
    /// Runs the query and returns what is made of each Entity by a key of it. Two with the same key throw an <see cref="ArgumentException"/>, which names the two and not the key. The query reads
    /// every column: with a <c>Select</c> before it, only those that it takes.
    /// </summary>
    /// <param name="source">The query.</param>
    /// <param name="keySelector">The key, e.g. <c>r => r.Title!</c>. It is worked out in memory, so any method can be used.</param>
    /// <param name="elementSelector">What to have by the key, e.g. <c>r => r.Id</c>. It is worked out in memory too.</param>
    /// <param name="comparer">Tells which keys are the same, e.g. <see cref="StringComparer.OrdinalIgnoreCase"/>.</param>
    /// <param name="cancellationToken">Cancels the query.</param>
    public static async Task<Dictionary<TKey, TElement>> ToDictionaryAsync<TEntity, TKey, TElement>(
        this IListQueryableBase<TEntity> source,
        Func<TEntity, TKey> keySelector,
        Func<TEntity, TElement> elementSelector,
        IEqualityComparer<TKey>? comparer,
        CancellationToken cancellationToken = default)
        where TKey : notnull
    {
        ArgumentNullException.ThrowIfNull(keySelector);
        ArgumentNullException.ThrowIfNull(elementSelector);
        var (entities, plan) = await ProviderOf(source).RunAsync<TEntity>(source.Expression, cancellationToken).ConfigureAwait(false);
        var byKey = new Dictionary<TKey, TElement>(entities.Count, comparer);
        for (var i = 0; i < entities.Count; i++)
        {
            if (keySelector(entities[i]) is not { } key)
            {
                throw new ArgumentNullException(nameof(keySelector), $"{Named(plan, "Item", "The result", entities, i)} has no key: it is null. Leave it out with a Where, or choose another key.");
            }

            // .NET's own error quotes the key, which may be personal.
            if (!byKey.TryAdd(key, elementSelector(entities[i])))
            {
                var first = entities.FindIndex(entity => byKey.Comparer.Equals(keySelector(entity), key));
                throw new ArgumentException(
                    $"{Named(plan, "Items", "The results", entities, first, i)} have the same key. Choose a key that each has for itself, or use ToListAsync and then ToLookup.", nameof(keySelector));
            }
        }

        return byKey;
    }

    /// <summary>Items by their ids, or what a <c>Select</c> made of them, which need not tell of which it is, by their places in the result.</summary>
    private static string Named<TEntity>(QueryPlan plan, string items, string results, List<TEntity> entities, params int[] places) =>
        plan.Projection is null
            ? $"{items} {string.Join(" and ", places.Select(place => plan.Root.IdProperty.GetValue(entities[place])))} of {Describe(plan)}"
            : $"{results} {string.Join(" and ", places.Select(place => place + 1))} of the query on {Describe(plan)}";

    /// <summary>Runs the query with a row limit of 1 and returns the first Entity, or <c>default</c> if there is none.</summary>
    public static Task<TEntity?> FirstOrDefaultAsync<TEntity>(
        this IListQueryable<TEntity> source,
        CancellationToken cancellationToken = default) =>
        FirstOrDefaultAsync(source, predicate: null, cancellationToken);

    /// <summary>Runs the query, filtered by <paramref name="predicate"/>, with a row limit of 1 and returns the first Entity, or <c>default</c> if there is none.</summary>
    public static async Task<TEntity?> FirstOrDefaultAsync<TEntity>(
        this IListQueryable<TEntity> source,
        Expression<Func<TEntity, bool>>? predicate,
        CancellationToken cancellationToken = default)
    {
        var result = await RunAsync(source, predicate, rowLimit: 1, cancellationToken).ConfigureAwait(false);
        return result.Entities.FirstOrDefault();
    }

    /// <summary>Runs the query with a row limit of 1 and returns the first Entity; throws if there is none.</summary>
    public static Task<TEntity> FirstAsync<TEntity>(
        this IListQueryable<TEntity> source,
        CancellationToken cancellationToken = default) =>
        FirstAsync(source, predicate: null, cancellationToken);

    /// <summary>Runs the query, filtered by <paramref name="predicate"/>, with a row limit of 1 and returns the first Entity; throws if there is none.</summary>
    public static async Task<TEntity> FirstAsync<TEntity>(
        this IListQueryable<TEntity> source,
        Expression<Func<TEntity, bool>>? predicate,
        CancellationToken cancellationToken = default)
    {
        var result = await RunAsync(source, predicate, rowLimit: 1, cancellationToken).ConfigureAwait(false);
        return result.Entities.Count > 0 ? result.Entities[0] : throw NoItems(result.Plan);
    }

    /// <summary>
    /// Runs the query with a row limit of 2 and returns the only Entity, or <c>default</c> if there is none; throws if there is more than one.
    /// </summary>
    public static Task<TEntity?> SingleOrDefaultAsync<TEntity>(
        this IListQueryable<TEntity> source,
        CancellationToken cancellationToken = default) =>
        SingleOrDefaultAsync(source, predicate: null, cancellationToken);

    /// <summary>
    /// Runs the query, filtered by <paramref name="predicate"/>, with a row limit of 2 and returns the only Entity,
    /// or <c>default</c> if there is none; throws if there is more than one.
    /// </summary>
    public static async Task<TEntity?> SingleOrDefaultAsync<TEntity>(
        this IListQueryable<TEntity> source,
        Expression<Func<TEntity, bool>>? predicate,
        CancellationToken cancellationToken = default)
    {
        var result = await RunAsync(source, predicate, rowLimit: 2, cancellationToken).ConfigureAwait(false);
        return result.Entities.Count switch
        {
            0 => default,
            1 => result.Entities[0],
            _ => throw MoreThanOneItem(result.Plan),
        };
    }

    /// <summary>Runs the query with a row limit of 2 and returns the only Entity; throws if there is none or more than one.</summary>
    public static Task<TEntity> SingleAsync<TEntity>(
        this IListQueryable<TEntity> source,
        CancellationToken cancellationToken = default) =>
        SingleAsync(source, predicate: null, cancellationToken);

    /// <summary>
    /// Runs the query, filtered by <paramref name="predicate"/>, with a row limit of 2 and returns the only Entity;
    /// throws if there is none or more than one.
    /// </summary>
    public static async Task<TEntity> SingleAsync<TEntity>(
        this IListQueryable<TEntity> source,
        Expression<Func<TEntity, bool>>? predicate,
        CancellationToken cancellationToken = default)
    {
        var result = await RunAsync(source, predicate, rowLimit: 2, cancellationToken).ConfigureAwait(false);
        return result.Entities.Count switch
        {
            0 => throw NoItems(result.Plan),
            1 => result.Entities[0],
            _ => throw MoreThanOneItem(result.Plan),
        };
    }

    /// <summary>
    /// Runs the query with a row limit of 1 and tells whether it finds any item. It reads nothing of that but the id, and asks for no order, whatever the
    /// query includes, selects or orders by.
    /// </summary>
    public static Task<bool> AnyAsync<TEntity>(
        this IListQueryable<TEntity> source,
        CancellationToken cancellationToken = default) =>
        AnyAsync(source, predicate: null, cancellationToken);

    /// <summary>
    /// Runs the query, filtered by <paramref name="predicate"/>, with a row limit of 1 and tells whether it finds any item. It reads nothing of that but
    /// the id, and asks for no order, whatever the query includes, selects or orders by.
    /// </summary>
    public static async Task<bool> AnyAsync<TEntity>(
        this IListQueryable<TEntity> source,
        Expression<Func<TEntity, bool>>? predicate,
        CancellationToken cancellationToken = default) =>
        await ProviderOf(source).AnyAsync(Narrowed(source, predicate, rowLimit: 1, nameof(AnyAsync)), cancellationToken).ConfigureAwait(false);

    /// <summary>
    /// Runs the query and streams its Entities page by page. The next page is requested only after the previous page's
    /// Entities have been consumed. Pass a cancellation token with <c>WithCancellation</c>.
    /// <para>
    /// A page of up to 5,000 items is held in memory at a time, so memory does not grow with the size of the List, unless the query reads related
    /// items. Those are kept until it ends, since each is one instance however often it is reached. With an <c>Include</c> that leads to the same
    /// List, all items that the query returns are kept too.
    /// </para>
    /// <para>
    /// Entities may be changed and saved while the query streams. An item that a later page reaches again, through a navigation, is
    /// the same instance, and keeps what it holds.
    /// </para>
    /// </summary>
    public static IAsyncEnumerable<TEntity> AsAsyncEnumerable<TEntity>(this IListQueryable<TEntity> source) =>
        ProviderOf(source).AsAsyncEnumerable<TEntity>(source.Expression);

    /// <summary>
    /// Lets SharePoint answer the query in parts, as every query does unless the List Context says otherwise
    /// (<see cref="ListContextOptions.AllowIncrementalResultsByDefault"/>). SharePoint looks through at most 5,000 items for one request, its list view
    /// threshold. A query for which it has to look through more takes a request for every 5,000, where it would else be refused with a
    /// <see cref="ListViewThresholdException"/>. The last of <c>AllowIncrementalResults</c> and <see cref="WithoutIncrementalResults{TEntity}"/> in
    /// a query wins.
    /// </summary>
    /// <remarks>
    /// It costs nothing where SharePoint need not look through so many: a query that ran without it took the same requests with it, and gave the same
    /// items in the same order (verified on a tenant).
    /// </remarks>
    public static IListQueryable<TEntity> AllowIncrementalResults<TEntity>(this IListQueryable<TEntity> source) =>
        WithQueryOption(source, QueryMarkers.AllowIncrementalResultsMethod.MakeGenericMethod(typeof(TEntity)));

    /// <summary>
    /// Has SharePoint refuse the query, with a <see cref="ListViewThresholdException"/>, if it would have to look through more than 5,000 items for it,
    /// rather than answer it in a request for every 5,000 (<see cref="AllowIncrementalResults{TEntity}"/>). A query that is only fast with an index
    /// then fails without one.
    /// </summary>
    public static IListQueryable<TEntity> WithoutIncrementalResults<TEntity>(this IListQueryable<TEntity> source) =>
        WithQueryOption(source, QueryMarkers.WithoutIncrementalResultsMethod.MakeGenericMethod(typeof(TEntity)));

    /// <summary>
    /// Loads the item that a navigation property points at along with each item, as Entity Framework's <c>Include</c> does. SharePoint joins the item that a lookup
    /// points at, in the query's own request. What it cannot join the library fetches in further requests, 500 items in each: the items of a lookup with several
    /// values, those of a relationship by key (<c>ViaKey</c>), which may be on another Site, and the columns of a joined item other than a line of text, a number, an
    /// amount, a date, or a calculation that gives text. The navigation is <c>null</c> if there is no item, or if it is deleted or in the recycle bin.
    /// <para>
    /// An item that many items point at is one object within the result. The items of a lookup with several values come in the order of the lookup, and there are none
    /// where it is empty. If more than one item holds the key that a relationship by key looks for, the query fails.
    /// </para>
    /// <para>
    /// A <c>Select</c> needs no <c>Include</c>: it follows the navigations it reads the same way, and fetches by each only the
    /// columns it reads by that one, e.g. <c>Select(r => new { r.User.Email, r.Customer.Title })</c>. A member read through a
    /// navigation that is <c>null</c> projects as <c>null</c> if it can be, except <c>r.Customer.Id</c>, which is the id the lookup holds,
    /// also that of a deleted item. <c>Include</c> before a <c>Select</c> only loads navigations of an Entity the projection
    /// returns whole, as in Entity Framework.
    /// </para>
    /// <para>
    /// What a query came to is told in the log once it has run, in the category <c>SharePoint.Lists.Query</c>: how many requests it took, what SharePoint
    /// joined, and what was fetched separately, and why. That is at Information level, or a warning if it took more requests than
    /// <see cref="ListContextOptions.WarnOfMoreRequestsThan"/> says.
    /// </para>
    /// </summary>
    /// <param name="source">The query.</param>
    /// <param name="navigationPropertyPath">The navigation property, e.g. <c>r => r.Customer</c>.</param>
    public static IIncludableQueryable<TEntity, TProperty> Include<TEntity, TProperty>(
        this IListQueryable<TEntity> source,
        Expression<Func<TEntity, TProperty>> navigationPropertyPath)
        where TEntity : class
    {
        var provider = ProviderOf(source);
        ArgumentNullException.ThrowIfNull(navigationPropertyPath);
        var include = Expression.Call(
            QueryMarkers.IncludeMethod.MakeGenericMethod(typeof(TEntity), typeof(TProperty)),
            source.Expression,
            Expression.Quote(navigationPropertyPath));
        return new IncludableQueryable<TEntity, TProperty>(provider.CreateQuery<TEntity>(include));
    }

    /// <summary>
    /// Continues an <c>Include</c> across a further Relationship of the Entity included last, like Entity Framework's
    /// <c>ThenInclude</c>, e.g. <c>Include(e => e.Employee).ThenInclude(s => s!.Office).ThenInclude(o => o!.Country)</c>.
    /// A chain of Lookup Relationships on one Site runs as one Server Join: every join and projected field is in the
    /// same CAML query. A navigation is <c>null</c> at any level whose item is missing, and an item reached on many rows
    /// or at many levels is one instance within the query result.
    /// <para>
    /// Where a level has no item, the item before it is fetched by id as well, if its Entity has an id property for the lookup. Only
    /// the item itself tells whether its lookup is empty, or keeps the id of an item that is deleted.
    /// </para>
    /// </summary>
    /// <param name="source">The query, ending in <c>Include</c> or <c>ThenInclude</c>.</param>
    /// <param name="navigationPropertyPath">The navigation property of the Entity included last, e.g. <c>s => s!.Office</c>.</param>
    public static IIncludableQueryable<TEntity, TProperty> ThenInclude<TEntity, TPreviousProperty, TProperty>(
        this IIncludableQueryable<TEntity, TPreviousProperty> source,
        Expression<Func<TPreviousProperty, TProperty>> navigationPropertyPath)
        where TEntity : class =>
        Continued<TEntity, TPreviousProperty, TProperty>(source, navigationPropertyPath);

    /// <summary>
    /// Continues an <c>Include</c> of a collection across a further Relationship of its items, like Entity Framework's <c>ThenInclude</c>,
    /// e.g. <c>Include(p => p.Topics).ThenInclude(t => t.Area)</c>. The items of the collection are fetched by id, and SharePoint joins
    /// what a lookup of theirs references in the same request.
    /// </summary>
    /// <param name="source">The query, ending in an <c>Include</c> or <c>ThenInclude</c> of a collection.</param>
    /// <param name="navigationPropertyPath">The navigation property of the collection's items, e.g. <c>t => t.Area</c>.</param>
    public static IIncludableQueryable<TEntity, TProperty> ThenInclude<TEntity, TPreviousProperty, TProperty>(
        this IIncludableQueryable<TEntity, IEnumerable<TPreviousProperty>?> source,
        Expression<Func<TPreviousProperty, TProperty>> navigationPropertyPath)
        where TEntity : class =>
        Continued<TEntity, TPreviousProperty, TProperty>(source, navigationPropertyPath);

    /// <summary>A query whose last <c>Include</c> or <c>ThenInclude</c> is continued across a Relationship of the Entity it leads to, or of each of several.</summary>
    private static IncludableQueryable<TEntity, TProperty> Continued<TEntity, TPreviousProperty, TProperty>(
        IListQueryable<TEntity> source, Expression<Func<TPreviousProperty, TProperty>> navigationPropertyPath)
        where TEntity : class
    {
        var provider = ProviderOf(source);
        ArgumentNullException.ThrowIfNull(navigationPropertyPath);
        var thenInclude = Expression.Call(
            QueryMarkers.ThenIncludeMethod.MakeGenericMethod(typeof(TEntity), typeof(TPreviousProperty), typeof(TProperty)),
            source.Expression,
            Expression.Quote(navigationPropertyPath));
        return new IncludableQueryable<TEntity, TProperty>(provider.CreateQuery<TEntity>(thenInclude));
    }

    /// <summary>
    /// Returns the Query Plan for the query without running it. Planning reads what it needs to choose the strategy from
    /// SharePoint: it may connect to the query's Sites and load List ids and schemas, through the same process-wide cache
    /// queries use, but it never fetches items. Steps whose size depends on the data, such as a follow-up fetch, report
    /// their chunk count, and the plan its expected request count, as determined at run time. Its text says whether SharePoint
    /// will refuse the query's order once the List has more than 5,000 items, and whether a filter asks for a choice that its column
    /// does not have. If the Site cannot be reached, or in a test without a connection, it says nothing of either, an order that only the List's columns tell is refused gives a plan, and a text is taken for that of an ordinary
    /// column, though a calculated one may be asked for numbers too.
    /// </summary>
    /// <param name="source">The query.</param>
    /// <param name="cancellationToken">Cancels the metadata requests planning may send.</param>
    public static Task<QueryPlan> ToQueryPlanAsync<TEntity>(this IListQueryable<TEntity> source, CancellationToken cancellationToken = default) =>
        ProviderOf(source).PlanAsync(source.Expression, cancellationToken);

    /// <summary>Runs the query as <see cref="Narrowed"/>, and tells how it was planned too.</summary>
    private static Task<(List<TEntity> Entities, QueryPlan Plan)> RunAsync<TEntity>(
        IListQueryable<TEntity> source,
        Expression<Func<TEntity, bool>>? predicate,
        int rowLimit,
        CancellationToken cancellationToken,
        [CallerMemberName] string method = "") =>
        ProviderOf(source).RunAsync<TEntity>(Narrowed(source, predicate, rowLimit, method), cancellationToken);

    /// <summary>
    /// The query narrowed by an optional predicate, composed as <c>Where</c> so it is translated exactly like one,
    /// and by a row limit, composed as <c>Take</c> so a smaller earlier <c>Take</c> still wins.
    /// </summary>
    /// <param name="source">The query.</param>
    /// <param name="predicate">The predicate; <c>null</c> for none.</param>
    /// <param name="rowLimit">The row limit.</param>
    /// <param name="method">The method that the developer has written, for a message: there is no <c>Where</c> to be found.</param>
    private static Expression Narrowed<TEntity>(IListQueryable<TEntity> source, Expression<Func<TEntity, bool>>? predicate, int rowLimit, string method)
    {
        if (predicate is not null && QueryTranslator.ConditionAfterSelect(source.Expression, method) is { } refusal)
        {
            throw refusal;
        }

        return (predicate is null ? source : source.Where(predicate)).Take(rowLimit).Expression;
    }

    private static InvalidOperationException NoItems(QueryPlan plan) =>
        new($"The query on {Describe(plan)} returned no items.");

    private static InvalidOperationException MoreThanOneItem(QueryPlan plan) =>
        new($"The query on {Describe(plan)} returned more than one item, but at most one was expected.");

    /// <summary>The Entity the query starts from, not the type a <c>Select</c> projects it to, and its List and Site.</summary>
    private static string Describe(QueryPlan plan) =>
        plan.Query is { } query
            ? $"Entity '{plan.Root.Name}' (List {query.List} on Site {query.Site})"
            : $"Entity '{plan.Root.Name}' (List {plan.Root.List})";

    /// <summary>Records a query option as a call in the expression tree, where the translator reads it.</summary>
    private static IListQueryable<TEntity> WithQueryOption<TEntity>(IListQueryable<TEntity> source, MethodInfo option) =>
        ListQuery(ProviderOf(source).CreateQuery<TEntity>(Expression.Call(null, option, source.Expression)));

    /// <summary>What <see cref="Queryable"/> composed: the source's provider makes every query, and makes them all this type.</summary>
    private static IListQueryable<TEntity> ListQuery<TEntity>(IQueryable<TEntity> query) => query.AsListQueryable();

    private static IOrderedListQueryable<TEntity> Ordered<TEntity>(IOrderedQueryable<TEntity> query) => (IOrderedListQueryable<TEntity>)query.AsListQueryable();

    private static ListQueryProvider ProviderOf<TEntity>(IQueryable<TEntity> source)
    {
        ArgumentNullException.ThrowIfNull(source);
        return source.Provider as ListQueryProvider
            ?? throw new InvalidOperationException(
                $"This operator only works on queries that start from a ListSet<{typeof(TEntity).Name}>.");
    }
}
