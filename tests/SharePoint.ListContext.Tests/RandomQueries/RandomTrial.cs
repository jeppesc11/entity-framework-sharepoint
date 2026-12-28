using System.Globalization;
using System.Linq.Expressions;
using System.Reflection;
using System.Xml.Linq;
using SharePoint.Lists.Modeling;

namespace SharePoint.Lists.Tests.RandomQueries;

/// <summary>
/// A random query, asked of a List Context whose Lists hold random items, and held against the same query run on the Entities the items
/// were made of. The query follows from its seed, so one that fails does so every time.
/// </summary>
internal sealed class RandomTrial : IAsyncDisposable
{
    private readonly int _seed;
    private readonly AgencyContext _context;
    private readonly RandomItems _items;
    private readonly Random _random;
    private readonly bool _isWide;
    private readonly RandomQuery _query;
    private readonly InMemory _inMemory;
    private readonly ReturnedEntities _returned;

    /// <summary>The Entity it queries.</summary>
    private readonly EntityModel _root;
    private Expression? _asked;

    /// <summary>What it filters by; <c>null</c> for nothing.</summary>
    private LambdaExpression? _condition;

    /// <param name="seed">What the query is made from.</param>
    /// <param name="context">The List Context, which the trial disposes.</param>
    /// <param name="items">The items its Lists hold.</param>
    public RandomTrial(int seed, AgencyContext context, RandomItems items)
    {
        _seed = seed;
        _context = context;
        _items = items;
        _random = new Random(seed);
        _isWide = _random.Next(4) == 0;
        _returned = new ReturnedEntities(context, items);
        _query = new RandomQuery(context.Model, items, _random, _isWide, _returned.Describe);
        _inMemory = new InMemory(context.Model, items);
        _root = _random.Pick([.. context.Model.Entities.Where(entity => entity.Relationships.Count > 0)]);
    }

    /// <summary>Whether the library has refused the query.</summary>
    public bool IsRefused { get; private set; }

    /// <summary>Checks what the queries have logged; <c>null</c> for a SharePoint that does not tell what it was asked.</summary>
    public LogCheck? CheckLog { get; init; }

    /// <summary>What <c>LoggedRequests.Check</c> does.</summary>
    public delegate void LogCheck(EntityModel root, int items, IReadOnlyList<object> found, IReadOnlyList<IReadOnlyList<Relationship>> included);

    /// <summary>
    /// Makes many trials, with the seeds from 0. Fails if any does, with how many of them and how the first did, or if the library
    /// refuses so many that they tell little.
    /// </summary>
    /// <param name="usually">How many to make, unless <c>LISTCONTEXT_RANDOM_QUERIES</c> says another number.</param>
    /// <param name="create">Makes the trial with a seed.</param>
    /// <param name="askAsync">What to ask in each.</param>
    public static async Task ForManyAsync(int usually, Func<int, RandomTrial> create, Func<RandomTrial, Task> askAsync)
    {
        var count = int.TryParse(Environment.GetEnvironmentVariable("LISTCONTEXT_RANDOM_QUERIES"), CultureInfo.InvariantCulture, out var asked) ? asked : usually;
        var refused = 0;
        var failures = new List<string>();
        for (var seed = 0; seed < count; seed++)
        {
            await using var trial = create(seed);
            try
            {
                await askAsync(trial);
            }
            catch (Exception failed)
            {
                failures.Add($"{trial}{Environment.NewLine}{failed}");
            }

            refused += trial.IsRefused ? 1 : 0;
        }

        Assert.True(failures.Count == 0, $"{failures.Count} of {count} queries fail. The first is {failures.FirstOrDefault()}");
        Assert.InRange(refused, 0, count / 4);
    }

    /// <summary>Asks for Entities with a condition, an order, a limit and what they lead to.</summary>
    public Task QueryAsync() => OfRootAsync(nameof(QueryAsync));

    /// <summary>Asks for what a <c>Select</c> reads.</summary>
    public Task SelectAsync() => OfRootAsync(nameof(SelectAsync));

    /// <summary>Streams Entities, and changes some of them, as the caller may, before the next one comes.</summary>
    public Task StreamAsync() => OfRootAsync(nameof(StreamAsync));

    /// <summary>Asks which items meet a condition, by their ids: nothing else is read, so there may be some that cannot be.</summary>
    public Task FindAsync() => OfRootAsync(nameof(FindAsync));

    /// <summary>Asks the same of a condition with many parts on one lookup.</summary>
    public Task FindOnOneLookupAsync() => OfRootAsync(nameof(FindOnOneLookupAsync));

    /// <summary>Asks whether there is an item, of a query that says more than the answer depends on. There may be some items that cannot be read.</summary>
    public Task AnyAsync() => OfRootAsync(nameof(AnyAsync));

    public ValueTask DisposeAsync() => _context.DisposeAsync();

    public override string ToString() => $"number {_seed}: {_asked}";

    /// <summary>Runs one of the methods below for the class of the Entity it queries, which only the seed tells.</summary>
    private Task OfRootAsync(string trial) =>
        (Task)GetType().GetMethods(BindingFlags.NonPublic | BindingFlags.Instance).Single(method => method.Name == trial && method.GetParameters().Length == 0).MakeGenericMethod(_root.ClrType).Invoke(this, null)!;

    private async Task QueryAsync<T>() where T : class
    {
        var orderings = _query.Orderings(_root);
        _query.MayHaveLongLists = orderings.Count > 0;
        var (asked, meant) = Filtered<T>();
        var included = Paths();
        (asked, meant) = (asked.By(orderings), meant.By(orderings, IdOf, _items.Language));
        if (_random.Next(3) == 0)
        {
            var most = _random.Next(6);
            (asked, meant) = (asked.Take(most), meant.Take(most));
        }

        asked = included.Aggregate(asked, (query, path) => query.Include(path));
        if (await RefusesAsync(asked) || await FoundAsync(asked) is not { } found)
        {
            return;
        }

        Assert.Equal(meant.Select(IdOf), found.Select(IdOf));
        foreach (var entity in found)
        {
            _returned.Take(entity, included);
        }

        _returned.Check();
        CheckLog?.Invoke(_root, found.Count, found, included);
    }

    private async Task SelectAsync<T>() where T : class
    {
        var (asked, meant) = Filtered<T>();
        var (selector, included) = (_query.Selector<T>(), Paths());
        var query = included.Aggregate(asked, (query, path) => query.Include(path)).Select(selector);
        if (await RefusesAsync(query))
        {
            return;
        }

        NamedReads.Check(await query.ToQueryPlanAsync(), selector, _condition);
        if (await FoundAsync(query) is not { } found)
        {
            return;
        }

        Assert.Equal(meant.Select(_inMemory.Run(selector)).Select(_returned.Describe), found.Select(_returned.Describe));
        _returned.TakeSelected(found, meant.ToList(), NamedReads.Filled(_root, selector, included));
        _returned.Check();
        CheckLog?.Invoke(_root, found.Count, [], []);
    }

    private async Task StreamAsync<T>() where T : class
    {
        var included = Paths();
        var query = included.Aggregate((IListQueryable<T>)_context.Set<T>(), (query, path) => query.Include(path));
        if (await RefusesAsync(query) || await FoundAsync(query.Take(1)) is null)
        {
            return;
        }

        var items = 0;
        await foreach (var entity in query.AsAsyncEnumerable())
        {
            items++;
            foreach (var reached in _returned.Take(entity, included).Where(_ => _random.Next(4) == 0))
            {
                Change(reached);
            }
        }

        _returned.Check();
        CheckLog?.Invoke(_root, items, [], []);
    }

    private Task FindAsync<T>() where T : class
    {
        _query.MayHaveLongLists = true;
        return FindAsync(Filtered<T>());
    }

    private Task FindOnOneLookupAsync<T>() where T : class
    {
        _query.MayHaveLongLists = true;
        return FindAsync(Filtered(_query.ConditionOnOneLookup<T>()));
    }

    private async Task FindAsync<T>((IListQueryable<T> Asked, IEnumerable<T> Meant) filtered) where T : class
    {
        var (asked, meant) = filtered;
        var item = Expression.Parameter(typeof(T), "x");
        var ids = asked.Select(Expression.Lambda<Func<T, int>>(Expression.Property(item, _root.IdProperty), item));
        if (await RefusesAsync(ids) || await FoundAsync(ids) is not { } found)
        {
            return;
        }

        // Of several requests, the items come in the order of those. Each comes once.
        Assert.Equal(meant.Select(IdOf), found.Order());
        CheckLog?.Invoke(_root, found.Count, [], []);
    }

    private async Task AnyAsync<T>() where T : class
    {
        _query.MayHaveLongLists = true;
        var (asked, meant) = Filtered<T>();
        var query = Paths().Aggregate(asked.By(_query.Orderings(_root)), (query, path) => query.Include(path));
        if (await RefusesAsync(query))
        {
            return;
        }

        var isThereOne = meant.Any();
        try
        {
            Assert.Equal(isThereOne, await query.AnyAsync());
        }
        catch (NotSupportedException refused) when (NamesTooManyValues(refused))
        {
            IsRefused = true;
            return;
        }

        CheckLog?.Invoke(_root, isThereOne ? 1 : 0, [], []);
    }

    private int IdOf<T>(T entity) where T : class => _root.IdOf(entity);

    /// <summary>A query on the Entity, mostly with a condition, and what it means in memory.</summary>
    private (IListQueryable<T> Asked, IEnumerable<T> Meant) Filtered<T>() where T : class
    {
        return _random.Next(3) == 0 ? (_context.Set<T>(), _items.Of(_root).Cast<T>()) : Filtered(_query.Condition<T>());
    }

    private (IListQueryable<T> Asked, IEnumerable<T> Meant) Filtered<T>(Expression<Func<T, bool>> condition) where T : class
    {
        _condition = condition;
        return (_context.Set<T>().Where(condition), _items.Of(_root).Cast<T>().Where(_inMemory.Run(condition)));
    }

    /// <summary>Some paths to include.</summary>
    private IReadOnlyList<IReadOnlyList<Relationship>> Paths() =>
        Enumerable.Range(0, _isWide ? _random.Next(4, 10) : _random.Next(4)).Select(_ => _query.Path(_root)).ToList();

    /// <summary>
    /// Whether the library refuses the query, as it does what it cannot do exactly, before anything is sent (ADR 0002). One it does
    /// not refuse has to come out right.
    /// </summary>
    private async Task<bool> RefusesAsync<T>(IListQueryable<T> query)
    {
        _asked = query.Expression;
        try
        {
            await query.ToQueryPlanAsync();
        }
        catch (NotSupportedException)
        {
            IsRefused = true;
        }

        return IsRefused;
    }

    /// <summary>
    /// What a query finds, or <c>null</c> if SharePoint refuses it. How many columns it looks up for joins that go on from a joined List the
    /// library cannot tell, so it may ask for too many. It must have left out all that it could by then.
    /// </summary>
    private async Task<List<T>?> FoundAsync<T>(IListQueryable<T> query)
    {
        try
        {
            return await query.ToListAsync();
        }
        catch (NotSupportedException refused) when (NamesTooManyValues(refused))
        {
            IsRefused = true;
            return null;
        }
        catch (NotSupportedException refused) when (refused.InnerException is not null)
        {
            var goingOn = (await query.ToQueryPlanAsync()).Steps
                .Where(step => step.Joins.Any(join => join.Parent is not null) && refused.Message.Contains($"List {step.List} on Site {step.Site} ", StringComparison.Ordinal))
                .ToList();
            if (goingOn.Count == 0)
            {
                throw;
            }

            // Of several steps on one List, the refusal does not say which it is of.
            var (_, _, schema) = await _context.Metadata.GetAsync(goingOn[0].Entity, CancellationToken.None);
            Assert.Contains(goingOn, step => !XElement.Parse(step.Caml).Elements("ViewFields").Elements("FieldRef")
                .Where(field => field.Attribute("LookupId") is null)
                .Select(field => field.Attribute("Name")!.Value)
                .Except(step.Joins.Select(join => join.Relationship.LookupColumn))
                .Any(name => schema.FindColumn(name)?.IsLookedUp == true));
            IsRefused = true;
            return null;
        }
    }

    /// <summary>Whether SharePoint refused two long lists of values, or one beside the keys of related items, which the library does not split. No list alone is too long.</summary>
    private static bool NamesTooManyValues(NotSupportedException refused) =>
        refused.Message.Contains(" values, which may be more than SharePoint takes", StringComparison.Ordinal);

    /// <summary>Changes a value of an Entity, where a lookup of it points, or what a navigation of it holds.</summary>
    private void Change(object entity)
    {
        var model = _context.Model.GetEntity(entity.GetType());
        var (lookups, singles) = (model.LookupsWithIdProperty.ToList(), model.Relationships.Where(relationship => relationship is not MultiLookupRelationship).ToList());
        switch (_random.Next(3))
        {
            case 0 when lookups.Count > 0:
                _returned.Point(entity, _random.Pick(lookups), _random.Next(4) == 0 ? null : _random.Next(1, _items.Of(_context.Model.GetEntity(lookups[0].Referencing.ClrType)).Count + 1));
                break;
            case 1 when singles.Count > 0:
                var navigation = _random.Pick(singles);
                _returned.Put(entity, navigation, navigation.Referenced.NewInstance(_random.Next(RandomItems.Each + 1)));
                break;
            default:
                // Not a key: a navigation that is filled later goes by the key as it is then, and rightly leads elsewhere.
                var keys = singles.OfType<LogicalRelationship>().Select(logical => logical.ReferencingKey.Property).ToHashSet();
                var column = _random.Pick([.. RandomItems.OwnColumnsOf(model).Where(column => !keys.Contains(column.Property))]);
                _returned.Set(entity, column.Property, _items.ValueFor(column));
                break;
        }
    }
}
