using System.Globalization;
using System.Linq.Expressions;
using System.Reflection;
using PnP.Core.Model.SharePoint;
using SharePoint.Lists.Gateway;
using SharePoint.Lists.Modeling;

namespace SharePoint.Lists.Tests.RandomQueries;

/// <summary>
/// Random queries on items that others change while they run, between one request and the next. The library reads many items in more than one request: what a join does not bring comes
/// after it, and so do the lookups past SharePoint's threshold. Nobody can say beforehand which version of an item a query gives, but it is one that the item has had, and not a part of
/// one and a part of another.
/// </summary>
public sealed class RandomChangesTests
{
    private const int Queries = 1000;

    private static readonly MethodInfo Try = typeof(RandomChangesTests).GetMethod(nameof(TryAsync), BindingFlags.NonPublic | BindingFlags.Static)!;

    [Fact]
    public async Task Each_item_is_as_one_of_its_versions_was_and_leads_where_that_did()
    {
        var count = int.TryParse(Environment.GetEnvironmentVariable("LISTCONTEXT_RANDOM_QUERIES"), CultureInfo.InvariantCulture, out var asked) ? asked : Queries;
        var (told, mixed) = (0, 0);
        for (var seed = 0; seed < count; seed++)
        {
            var random = new Random(seed + 3_000_000);
            var history = new History(random);
            var entity = random.Pick([.. history.Model.Entities.Where(entity => entity.Relationships.Count > 0)]);
            try
            {
                mixed += await (Task<int>)Try.MakeGenericMethod(entity.ClrType).Invoke(null, [history, entity, random])!;
            }
            catch (InvalidOperationException changed) when (changed.Message.EndsWith("Run the query again.", StringComparison.Ordinal))
            {
                told++;
            }
            catch (Exception failed)
            {
                Assert.Fail($"Query number {seed} of {count}, on Entity {entity.Name}, fails: {failed}");
            }
        }

        // Only what the query has gone on by from an item makes it fail, and not that the item was changed. Many are.
        Assert.InRange(told, 1, count / 10);
        Assert.InRange(mixed, count / 10, int.MaxValue);
    }

    /// <summary>Runs a query, checks what it returns, and tells how many items have been changed since the query first met them.</summary>
    private static async Task<int> TryAsync<T>(History history, EntityModel entity, Random random)
        where T : class
    {
        await using var context = history.CreateContext();
        var paths = new RandomQuery(context.Model, history.Items, random, isWide: false, value => $"{value}");
        var included = Enumerable.Range(0, random.Next(8)).Select(_ => paths.Path(entity)).ToList();
        var query = included.Aggregate((IListQueryable<T>)context.Set<T>(), (asked, path) => asked.Include(path));

        // An item that an earlier page has led to stays as it was then, and may not have met the filter yet.
        var flag = entity.Columns.FirstOrDefault(column => column.Property.Name is "Active" or "IsPaying" or "IsCore");
        var isFiltered = flag is not null && random.Next(2) == 0 && !included.Any(path => path.Any(relationship => relationship.Referenced == entity));
        if (isFiltered)
        {
            var item = Expression.Parameter(typeof(T), "x");
            query = query.Where(Expression.Lambda<Func<T, bool>>(Expression.Equal(Expression.Property(item, flag!.Property), Expression.Constant(true, flag.Property.PropertyType)), item));
        }

        history.IsRunning = true;
        var changed = 0;
        foreach (var found in await query.ToListAsync())
        {
            Assert.True(!isFiltered || true.Equals(flag!.Property.GetValue(found)), $"{entity.Name} {entity.IdOf(found)} does not meet the filter.");
            changed += history.Check(context, found, included);
        }

        return changed;
    }

    /// <summary>A SharePoint in which somebody changes items while a query runs, and which knows what each of them has been.</summary>
    private sealed class History
    {
        private static readonly Uri Agency = new("https://contoso.sharepoint.com/sites/agency");
        private static readonly Uri Hub = new("https://contoso.sharepoint.com/sites/hub");

        private readonly SimulatedSharePoint _sharePoint;
        private readonly Random _random;
        private readonly Dictionary<(EntityModel Entity, int Id), List<SimulatedItem>> _versions = [];

        public History(Random random)
        {
            _random = random;
            _sharePoint = new SimulatedSharePoint { PageSize = random.Next(2) == 0 ? null : random.Next(1, 6), BeforeRequest = MaybeChange };
            using var context = CreateContext();
            Model = context.Model;
            Items = new RandomItems(Model, random, versionOf: (_, _, _) => 1);
            _sharePoint.Hold(Items, Model, SiteOf);
            foreach (var entity in Model.Entities)
            {
                foreach (var item in ListOf(entity).Items)
                {
                    _versions.Add((entity, item.Id), [item]);
                }
            }
        }

        public ListModel Model { get; }

        public RandomItems Items { get; }

        /// <summary>Whether the query that is tried has begun.</summary>
        public bool IsRunning { get; set; }

        public AgencyContext CreateContext() => new(new ListContextOptions().BindSiteRole("Agency", Agency).BindSiteRole("Hub", Hub).UseGateway(_sharePoint));

        /// <summary>
        /// Checks an Entity, and those that the paths lead to from it: it holds what one version of its item does, and leads where that does by the first navigation of each path. That
        /// version is no older than the one that the List Context has for it. It gives how many of them are of a later one.
        /// </summary>
        public int Check(ListContext context, object found, IReadOnlyList<IReadOnlyList<Relationship>> paths)
        {
            var entity = Model.GetEntity(found.GetType());
            var known = context.ItemVersions.Find(entity, found)!.Value.Value;
            var followed = paths.Where(path => path.Count > 0).ToLookup(path => path[0], path => (IReadOnlyList<Relationship>)[.. path.Skip(1)]);
            var versions = _versions[(entity, entity.IdOf(found))];
            var reasons = versions.Where(version => version.Version >= known).Select(version => (version.Version, Reason: Differs(entity, found, version, followed.Select(path => path.Key)))).ToList();
            Assert.True(
                reasons.Exists(version => version.Reason is null),
                $"{entity.Name} {entity.IdOf(found)}, known at version {known}, is as none of its versions was: {string.Join("; ", reasons.Select(version => $"not {version.Version}, for {version.Reason}"))}");

            var changed = reasons[0].Reason is null ? 0 : 1;
            foreach (var path in followed)
            {
                changed += ReturnedEntities.In(path.Key.Navigation.GetValue(found)).Sum(next => Check(context, next, [.. path]));
            }

            return changed;
        }

        /// <summary>What an Entity holds that a version of its item does not; <c>null</c> for nothing.</summary>
        private string? Differs(EntityModel entity, object found, SimulatedItem version, IEnumerable<Relationship> followed)
        {
            var zone = new SiteTimeZone(SiteOf(entity.SiteRole), _sharePoint.TimeZone);
            foreach (var column in RandomItems.OwnColumnsOf(entity).Where(column => RandomItems.TypeOf(column) is not FieldType.Calculated))
            {
                var held = SimulatedSharePoint.Stored(column.Property.GetValue(found), RandomItems.TypeOf(column), zone);
                if (Text(held) != Text(version.Values[column.ColumnName]))
                {
                    return $"{column.Property.Name}, {Text(held)} and not {Text(version.Values[column.ColumnName])}";
                }
            }

            foreach (var lookup in entity.Lookups)
            {
                var ids = lookup is SingleLookupRelationship single && single.IdProperty is not null ? Text(single.IdOf(found))
                    : lookup is MultiLookupRelationship { IdProperty: not null } several ? Text(several.IdsOf(found).ToArray())
                    : null;
                if (ids is not null && ids != Text(version.Values[lookup.LookupColumn]))
                {
                    return $"{lookup} by its id, {ids} and not {Text(version.Values[lookup.LookupColumn])}";
                }
            }

            foreach (var relationship in followed)
            {
                var led = ReturnedEntities.In(relationship.Navigation.GetValue(found)).Select(relationship.Referenced.IdOf).ToArray();
                var due = relationship switch
                {
                    LookupRelationship lookup => version.Values[lookup.LookupColumn] is int id ? [id] : version.Values[lookup.LookupColumn] as int[] ?? [],
                    LogicalRelationship logical => HoldersOf(logical, version.Values[logical.ReferencingKey.ColumnName]),
                    _ => throw new InvalidOperationException($"Unknown Relationship {relationship}."),
                };
                if (Text(led) != Text(due))
                {
                    return $"{relationship}, which leads to {Text(led)} and not {Text(due)}";
                }
            }

            return null;
        }

        /// <summary>The items that hold a key, which none of them loses.</summary>
        private int[] HoldersOf(LogicalRelationship relationship, object? key) =>
            key is null
                ? []
                : [.. ListOf(relationship.Referenced).Items.Where(item => Text(item.Values[relationship.ReferencedKey.ColumnName]).Equals(Text(key), StringComparison.OrdinalIgnoreCase)).Select(item => item.Id)];

        /// <summary>
        /// Changes an item before some of the requests: some of its columns get what another item of its List holds in them. A key that others lead to it by stays.
        /// </summary>
        private void MaybeChange()
        {
            while (IsRunning && _random.Next(3) > 0)
            {
                var entity = _random.Pick([.. Model.Entities]);
                var keys = Model.Entities.SelectMany(other => other.Relationships).OfType<LogicalRelationship>().Where(logical => logical.Referenced == entity).Select(logical => logical.ReferencedKey.ColumnName);
                var (item, other) = (_random.Pick(ListOf(entity).Items), _random.Pick(ListOf(entity).Items));
                var values = item.Values.ToDictionary(value => value.Key, value => keys.Contains(value.Key) || _random.Next(2) == 0 ? value.Value : other.Values[value.Key]);
                var changed = new SimulatedItem(item.Id, item.Version + 1, values);
                ListOf(entity).Change(changed);
                _versions[(entity, item.Id)].Add(changed);
            }
        }

        private SimulatedList ListOf(EntityModel entity) => _sharePoint.ListOf(entity, SiteOf(entity.SiteRole));

        private static Uri SiteOf(string siteRole) => siteRole == "Hub" ? Hub : Agency;

        private static string Text(object? value) =>
            value switch
            {
                null => "nothing",
                Array { Length: 0 } => "nothing",
                Array several => string.Join(", ", several.Cast<object>().Select(Text)),
                _ => Convert.ToString(value, CultureInfo.InvariantCulture)!,
            };
    }
}
