using System.Reflection;
using Microsoft.CodeAnalysis;
using Microsoft.CodeAnalysis.CSharp;
using Microsoft.EntityFrameworkCore;

namespace SharePoint.Lists.Tests;

/// <summary>
/// The common LINQ and Entity Framework methods that SharePoint has nothing for: the compiler says what to do instead, in any file, and so does a query that the
/// compiler has not stopped.
/// </summary>
public sealed class UnsupportedOperatorTests
{
    private const string EntityFramework = "using Microsoft.EntityFrameworkCore;";

    /// <summary>What an application's file may have beside the library's own using. PnP.Core has operators on any IQueryable too.</summary>
    private static readonly string[] Usings = ["", EntityFramework, "using PnP.Core.QueryModel;", EntityFramework + " using PnP.Core.QueryModel;"];

    private static readonly IReadOnlyList<MetadataReference> References = ((string)AppContext.GetData("TRUSTED_PLATFORM_ASSEMBLIES")!)
        .Split(Path.PathSeparator)
        .Select(path => MetadataReference.CreateFromFile(path))
        .ToList();

    /// <summary>Every overload of .NET and of Entity Framework Core, and words of what the compiler is to say of it.</summary>
    public static TheoryData<string, string> Calls
    {
        get
        {
            var calls = new TheoryData<string, string>();
            foreach (var (words, codes) in new (string, string[])[]
            {
                ("AnyAsync", ["orders.LongCount()", "orders.LongCount(o => o.Total > 1)", "await orders.LongCountAsync()", "await orders.LongCountAsync(token)",
                    "await orders.LongCountAsync(o => o.Total > 1)", "await orders.LongCountAsync(o => o.Total > 1, token)"]),
                ("AnyAsync(o => !", ["orders.All(o => o.Total > 1)", "await orders.AllAsync(o => o.Total > 1)", "await orders.AllAsync(o => o.Total > 1, token)"]),
                ("AnyAsync(o => o.Id == id)", ["orders.Contains(new Order())", "orders.Select(o => o.Id).Contains(5)", "orders.Contains(new Order(), EqualityComparer<Order>.Default)",
                    "await orders.ContainsAsync(new Order())", "await orders.Select(o => o.Id).ContainsAsync(5, token)",
                    "await orders.Where(o => context.Customers.Select(c => (int?)c.Id).Contains(o.CustomerId)).ToListAsync()"]),
                ("Take(index + 1)", ["orders.ElementAt(5)", "orders.ElementAt(^1)", "orders.ElementAtOrDefault(5)", "orders.ElementAtOrDefault(^1)", "await orders.ElementAtAsync(5)",
                    "await orders.ElementAtAsync(5, token)", "await orders.ElementAtOrDefaultAsync(5)", "await orders.ElementAtOrDefaultAsync(5, token)"]),
                ("ToHashSet()", ["await orders.Select(o => o.Stage).ToHashSetAsync()", "await orders.ToHashSetAsync(token)", "await orders.Select(o => o.Stage).ToHashSetAsync(StringComparer.Ordinal)",
                    "await orders.Select(o => o.Stage).ToHashSetAsync(StringComparer.Ordinal, token)"]),
                ("await foreach", ["await orders.ForEachAsync(o => Console.WriteLine(o.Id))", "await orders.ForEachAsync(o => Console.WriteLine(o.Id), token)"]),
                ("ToListAsync", ["orders.Load()", "await orders.LoadAsync()", "await orders.LoadAsync(token)"]),
                ("AnyAsync", ["orders.Count()", "orders.Count(o => o.Total > 1)", "await orders.CountAsync()", "await orders.CountAsync(token)",
                    "await orders.CountAsync(o => o.Total > 1)", "await orders.CountAsync(o => o.Total > 1, token)"]),
                ("Sum(", ["orders.Sum(o => o.Total)", "orders.Sum(o => o.Id)", "orders.Sum(o => (decimal?)o.Id)", "orders.Select(o => o.Id).Sum()", "orders.Select(o => o.Total).Sum()",
                    "await orders.SumAsync(o => o.Total)", "await orders.SumAsync(o => o.Id, token)", "await orders.Select(o => o.Total).SumAsync()", "await orders.Select(o => o.Id).SumAsync(token)"]),
                ("Average(", ["orders.Average(o => o.Total)", "orders.Average(o => o.Id)", "orders.Select(o => o.Id).Average()", "orders.Select(o => o.Total).Average()",
                    "await orders.AverageAsync(o => o.Total)", "await orders.AverageAsync(o => o.Id, token)", "await orders.Select(o => o.Total).AverageAsync()", "await orders.Select(o => o.Id).AverageAsync(token)"]),
                ("Max(", ["orders.Max()", "orders.Max(o => o.Total)", "orders.Max(Comparer<Order>.Default)", "await orders.Select(o => o.Id).MaxAsync()", "await orders.MaxAsync(token)",
                    "await orders.MaxAsync(o => o.Total)", "await orders.MaxAsync(o => o.Total, token)"]),
                ("Min(", ["orders.Min()", "orders.Min(o => o.Total)", "orders.Min(Comparer<Order>.Default)", "await orders.Select(o => o.Id).MinAsync()", "await orders.MinAsync(token)",
                    "await orders.MinAsync(o => o.Total)", "await orders.MinAsync(o => o.Total, token)"]),
                ("OrderByDescending(o => o.Id).FirstOrDefaultAsync()", ["orders.Last()", "orders.Last(o => o.Total > 1)", "orders.OrderBy(o => o.Id).Last()",
                    "await orders.LastAsync()", "await orders.LastAsync(token)", "await orders.LastAsync(o => o.Total > 1)", "await orders.LastAsync(o => o.Total > 1, token)",
                    "orders.LastOrDefault()", "orders.LastOrDefault(o => o.Total > 1)", "orders.LastOrDefault(new Order())", "orders.LastOrDefault(o => o.Total > 1, new Order())",
                    "await orders.LastOrDefaultAsync()", "await orders.LastOrDefaultAsync(token)", "await orders.LastOrDefaultAsync(o => o.Total > 1)", "await orders.LastOrDefaultAsync(o => o.Total > 1, token)"]),
                ("Where(o => o.Id > lastId)", ["orders.Skip(50)", "await orders.OrderBy(o => o.Id).Skip(50).Take(50).ToListAsync()", "await context.Orders.Where(o => o.Total > 1).Skip(50).ToListAsync()"]),
                ("GroupBy(", ["orders.GroupBy(o => o.Stage)", "orders.GroupBy(o => o.Stage, StringComparer.Ordinal)", "orders.GroupBy(o => o.Stage, o => o.Id)",
                    "orders.GroupBy(o => o.Stage, o => o.Id, StringComparer.Ordinal)", "orders.GroupBy(o => o.Stage, (stage, all) => new { stage, Count = all.Count() })",
                    "orders.GroupBy(o => o.Stage, (stage, all) => new { stage, Count = all.Count() }, StringComparer.Ordinal)",
                    "orders.GroupBy(o => o.Stage, o => o.Id, (stage, ids) => new { stage, Max = ids.Max() })",
                    "orders.GroupBy(o => o.Stage, o => o.Id, (stage, ids) => new { stage, Max = ids.Max() }, StringComparer.Ordinal)",
                    "await orders.GroupBy(o => o.Stage).Select(g => new { g.Key, Count = g.Count() }).ToListAsync()",
                    "from o in orders group o by o.Stage", "from o in orders group o.Id by o.Stage into g select g.Key"]),
                ("Include(o => o.Customer)", ["orders.Join(context.Customers, o => o.CustomerId, c => c.Id, (o, c) => new { o.Id, c.City })",
                    "orders.Join(context.Customers, o => o.Stage, c => c.City, (o, c) => o, StringComparer.Ordinal)",
                    "await orders.Join(new[] { 1, 2 }, o => o.Id, id => id, (o, id) => o).ToListAsync()",
                    "from o in orders join c in context.Customers on o.CustomerId equals c.Id select new { o.Id, c.City }",
                    "await orders.LeftJoin(context.Customers, o => o.CustomerId, c => (int?)c.Id, (o, c) => new { o.Stage, c!.City }).ToListAsync()",
                    "orders.LeftJoin(context.Customers, o => o.Stage, c => c.City, (o, c) => o, StringComparer.Ordinal)",
                    "await orders.RightJoin(context.Customers, o => o.CustomerId, c => (int?)c.Id, (o, c) => new { o!.Stage, c.City }).ToListAsync()",
                    "orders.RightJoin(context.Customers, o => o.Stage, c => c.City, (o, c) => c, StringComparer.Ordinal)",
                    "await orders.GroupJoin(context.Customers, o => o.CustomerId, c => (int?)c.Id, (o, all) => new { o.Stage, Count = all.Count() }).ToListAsync()",
                    "orders.GroupJoin(context.Customers, o => o.Stage, c => c.City, (o, all) => o, StringComparer.Ordinal)",
                    "from o in orders join c in context.Customers on o.CustomerId equals c.Id into all from c in all.DefaultIfEmpty() select new { o.Id, c.City }"]),
                ("SelectMany(s => s.Orders)", ["await context.Customers.SelectMany(c => c.Orders!).ToListAsync()", "context.Customers.SelectMany((c, i) => c.Orders!)",
                    "context.Customers.SelectMany(c => c.Orders!, (c, o) => new { c.City, o.Stage })", "context.Customers.SelectMany((c, i) => c.Orders!, (c, o) => o.Stage)",
                    "await (from c in context.Customers from o in c.Orders! select new { c.City, o.Stage }).ToListAsync()",
                    "await (from c in context.Customers from o in c.Orders! where o.Total > 1 orderby o.Id select o).ToListAsync()",
                    "from o in orders from c in context.Customers select new { o.Stage, c.City }"]),
                ("Distinct(", ["orders.Distinct()", "orders.Distinct(EqualityComparer<Order>.Default)", "await orders.Select(o => o.Stage).Distinct().ToListAsync()"]),
                ("Nothing is tracked", ["orders.AsNoTracking()", "await context.Orders.AsNoTracking().Where(o => o.Id > 1).ToListAsync()",
                    "orders.AsNoTrackingWithIdentityResolution()"]),
                ("call Update", ["orders.AsTracking()", "await context.Orders.AsTracking().Where(o => o.Id > 1).ToListAsync()"]),
                ("Leave it out", ["orders.AsSplitQuery()", "orders.AsSingleQuery()", "orders.TagWith(\"The dashboard\")", "orders.TagWithCallSite()", "orders.IgnoreQueryFilters()", "orders.IgnoreQueryFilters([\"Deleted\"])", "orders.IgnoreAutoIncludes()",
                    "await context.Orders.TagWith(\"The dashboard\").Where(o => o.Id > 1).ToListAsync()", "await context.Orders.Include(o => o.Customer).AsSplitQuery().ToListAsync()"]),
                ("RemoveRange", ["orders.Where(o => o.Id > 1).ExecuteDelete()", "await orders.ExecuteDeleteAsync()", "await orders.ExecuteDeleteAsync(token)"]),
                ("Update(order, o => o.Stage)", ["orders.Where(o => o.Id > 1).ExecuteUpdate(s => s.SetProperty(o => o.Stage, \"Closed\"))",
                    "await orders.ExecuteUpdateAsync(s => s.SetProperty(o => o.Stage, \"Closed\").SetProperty(o => o.Total, o => o.Total + 1))",
                    "await orders.ExecuteUpdateAsync(s => s.SetProperty(o => o.Stage, o => null), token)"]),
                ("ToQueryPlanAsync", ["orders.ToQueryString()"]),
                ("Include(o => o.Customer)", ["orders.Include(\"Customer\")", "await context.Orders.Include(\"Customer\").Where(o => o.Id > 1).ToListAsync()", "orders.Include(nameof(Order.Customer))"]),
            })
            {
                foreach (var code in codes)
                {
                    calls.Add(code, words);
                }
            }

            return calls;
        }
    }

    [Theory]
    [MemberData(nameof(Calls))]
    public void The_compiler_says_what_to_do_instead_whatever_else_the_file_uses(string call, string words)
    {
        foreach (var usings in Usings)
        {
            var error = Assert.Single(ErrorsOf(usings, $"{Whole(call)};"));

            Assert.Equal("CS0619", error.Id);
            Assert.Contains(words, error.GetMessage());
        }
    }

    /// <summary>What takes a type of Entity Framework's compiles only in a file that uses it.</summary>
    [Theory]
    [InlineData("orders.AsTracking(QueryTrackingBehavior.TrackAll)", "call Update")]
    [InlineData("await context.Orders.AsTracking(QueryTrackingBehavior.NoTracking).ToListAsync()", "call Update")]
    public void So_it_does_for_what_takes_a_type_of_Entity_Frameworks(string call, string words)
    {
        var error = Assert.Single(ErrorsOf(EntityFramework, $"var result = {call};"));

        Assert.Equal("CS0619", error.Id);
        Assert.Contains(words, error.GetMessage());
    }

    /// <summary>So that none of them compiles on a query of the library, and then throws an error about Entity Framework, or does nothing without a word.</summary>
    [Fact]
    public void Every_operator_of_Entity_Framework_is_the_librarys_too()
    {
        // CreateDbCommand gives a command of a database, and says itself that there is none.
        string[] left = [nameof(RelationalQueryableExtensions.CreateDbCommand)];
        var theirs = new[] { typeof(EntityFrameworkQueryableExtensions), typeof(RelationalQueryableExtensions) }
            .SelectMany(type => type.GetMethods(BindingFlags.Public | BindingFlags.Static | BindingFlags.DeclaredOnly))
            .Where(method => typeof(IQueryable).IsAssignableFrom(method.GetParameters()[0].ParameterType) && !method.Name.StartsWith("FromSql", StringComparison.Ordinal)) // Of a DbSet.
            .Select(method => method.Name);
        var own = new[] { typeof(ListQueryableExtensions), typeof(UnsupportedQueryableExtensions) }
            .SelectMany(type => type.GetMethods(BindingFlags.Public | BindingFlags.Static | BindingFlags.DeclaredOnly))
            .Select(method => method.Name);

        Assert.Equal(left, theirs.Except(own));
    }

    /// <summary>What the texts give as code, too. It also tells that the errors above are the library's alone.</summary>
    [Fact]
    public void What_is_supported_compiles_whatever_else_the_file_uses()
    {
        foreach (var usings in Usings)
        {
            Assert.Empty(ErrorsOf(usings, """
                var some = await orders.Include(o => o.Customer).Where(o => o.Total > 1).OrderBy(o => o.Id).Take(5).ToArrayAsync(token);
                var byId = await context.Orders.ToDictionaryAsync(o => o.Id, o => o.Stage, token);
                var inMemory = some.Skip(1).Distinct().GroupBy(o => o.Stage).Select(g => new { g.Key, Count = g.Count(), Sum = g.Sum(o => o.Total) }).Last();

                var query = orders;
                var lastId = 0;
                var count = (await query.Select(o => o.Id).ToListAsync()).Count;
                var sum = (await query.Select(o => o.Total).ToListAsync()).Sum();
                var last = await query.OrderByDescending(o => o.Id).FirstOrDefaultAsync();
                var page = await query.Where(o => o.Id > lastId).OrderBy(o => o.Id).Take(50).ToListAsync();
                var groups = (await query.Select(o => new { o.Stage, o.Total }).ToListAsync()).GroupBy(o => o.Stage);
                var stages = (await query.Select(o => o.Stage).ToListAsync()).Distinct();
                var isAll = !await query.AnyAsync(o => !(o.Total > 1));
                var (id, index) = (5, 3);
                var isThere = await query.AnyAsync(o => o.Id == id);
                var customerIds = await context.Customers.Select(c => c.Id).ToListAsync();
                var theirs = await query.Where(o => customerIds.Contains(o.CustomerId!.Value)).ToListAsync();
                var fourth = (await query.OrderBy(o => o.Id).Take(index + 1).ToListAsync()).ElementAtOrDefault(index);
                var spread = (await context.Customers.Select(s => new { s.City, Orders = s.Orders!.Select(o => o.Stage).ToList() }).ToListAsync()).SelectMany(s => s.Orders);
                var asSet = (await query.Select(o => o.Stage).ToListAsync()).ToHashSet();
                await foreach (var order in query.AsAsyncEnumerable())
                {
                    context.Orders.Update(order, o => o.Stage);
                }

                var plan = await query.ToQueryPlanAsync();
                """));
        }
    }

    /// <summary>The guides give an application what to write instead, which it may well have as a method of its own, under the name that it knows from Entity Framework. It may take a <c>Func</c> too, and count in memory.</summary>
    /// <remarks>0.1.1 had none of the library's, so an application that has these must still build with the next version.</remarks>
    [Theory]
    [InlineData("await orders.CountAsync()")]
    [InlineData("await orders.CountAsync(token)")]
    [InlineData("await context.Orders.CountAsync(cancellationToken: token)")]
    [InlineData("await orders.Where(o => o.Total > 1).CountAsync(o => o.Id > 5, token)")]
    [InlineData("await orders.Select(o => o.Stage).ToHashSetAsync()")]
    [InlineData("await orders.MaxAsync(o => o.Total, token)")]
    [InlineData("await orders.AllAsync(o => o.Id > 1)")]
    [InlineData("await context.Orders.AllAsync(o => o.Id > 1, token)")]
    [InlineData("await orders.OrderBy(o => o.Id).SumAsync(o => o.Total ?? 0, token)")]
    [InlineData("await orders.ToArrayAsync()")]
    [InlineData("await context.Orders.Include(o => o.Customer).ToArrayAsync(token)")]
    [InlineData("await orders.ToDictionaryAsync(o => o.Id)")]
    [InlineData("await context.Orders.ToDictionaryAsync(o => o.Id, token)")]
    [InlineData("orders.TagWith(\"The dashboard\")")]
    public void A_method_of_the_applications_own_wins_over_the_error(string call)
    {
        const string Own = """
            using System;
            using System.Collections.Generic;
            using System.Linq;
            using System.Linq.Expressions;
            using System.Threading;
            using System.Threading.Tasks;
            using SharePoint.Lists;

            namespace Contoso.Helpers;

            public static class Own
            {
                public static async Task<int> CountAsync<T>(this IListQueryable<T> query, CancellationToken cancellationToken = default) =>
                    (await query.ToListAsync(cancellationToken)).Count;

                public static Task<int> CountAsync<T>(this IListQueryable<T> query, Expression<Func<T, bool>> predicate, CancellationToken cancellationToken = default) =>
                    query.Where(predicate).CountAsync(cancellationToken);

                public static async Task<HashSet<T>> ToHashSetAsync<T>(this IListQueryable<T> query, CancellationToken cancellationToken = default) =>
                    (await query.ToListAsync(cancellationToken)).ToHashSet();

                public static async Task<TResult?> MaxAsync<T, TResult>(this IListQueryable<T> query, Expression<Func<T, TResult>> selector, CancellationToken cancellationToken = default) =>
                    (await query.Select(selector).ToListAsync(cancellationToken)).Max();

                public static async Task<bool> AllAsync<T>(this IListQueryable<T> query, Func<T, bool> predicate, CancellationToken cancellationToken = default) =>
                    (await query.ToListAsync(cancellationToken)).All(predicate);

                public static async Task<double> SumAsync<T>(this IListQueryable<T> query, Func<T, double> selector, CancellationToken cancellationToken = default) =>
                    (await query.ToListAsync(cancellationToken)).Sum(selector);

                public static async Task<T[]> ToArrayAsync<T>(this IListQueryable<T> query, CancellationToken cancellationToken = default) =>
                    [.. await query.ToListAsync(cancellationToken)];

                public static async Task<Dictionary<TKey, T>> ToDictionaryAsync<T, TKey>(this IListQueryable<T> query, Func<T, TKey> key, CancellationToken cancellationToken = default)
                    where TKey : notnull => (await query.ToListAsync(cancellationToken)).ToDictionary(key);

                public static IListQueryable<T> TagWith<T>(this IListQueryable<T> query, string tag) => query;
            }
            """;

        foreach (var usings in Usings)
        {
            Assert.Empty(ErrorsOf($"using Contoso.Helpers; {usings}", $"var result = {call};", Own));
        }
    }

    /// <summary>The library's fits a query better than one that takes any <see cref="IQueryable{T}"/>. That is why it is there, and the guide says it.</summary>
    [Fact]
    public void A_method_of_the_applications_own_that_takes_an_IQueryable_does_not()
    {
        const string Own = """
            using System.Linq;
            using System.Threading.Tasks;
            using SharePoint.Lists;

            namespace Contoso.Helpers;

            public static class Own
            {
                public static async Task<int> CountAsync<T>(this IQueryable<T> query) => (await query.AsListQueryable().ToListAsync()).Count;
            }
            """;

        Assert.Equal("CS0619", Assert.Single(ErrorsOf("using Contoso.Helpers;", "var result = await orders.CountAsync();", Own)).Id);
    }

    /// <summary>Which of the errors it is depends on the version of the compiler: that of .NET SDK 10.0.404 gives CS0411. With Entity Framework Core, its ToListAsync is taken, which throws when it runs.</summary>
    [Fact]
    public void After_an_operator_that_is_not_common_ToListAsync_does_not_compile()
    {
        const string Query = "var some = await orders.SkipWhile(o => o.Id < 5).ToListAsync();";

        Assert.Contains(Assert.Single(ErrorsOf("", Query)).Id, new[] { "CS0411", "CS1061" });
        Assert.Empty(ErrorsOf(EntityFramework, Query));
    }

    /// <summary>What the compiler says, whoever gets round it is told when it runs.</summary>
    [Fact]
    public void Each_method_throws_what_the_compiler_says()
    {
        var methods = typeof(UnsupportedQueryableExtensions).GetMethods(BindingFlags.Public | BindingFlags.Static | BindingFlags.DeclaredOnly);

        Assert.All(methods, method =>
        {
            var obsolete = method.GetCustomAttribute<ObsoleteAttribute>();
            var called = method.MakeGenericMethod([.. method.GetGenericArguments().Select(_ => typeof(object))]);
            var error = Assert.Throws<TargetInvocationException>(() => called.Invoke(null, new object?[called.GetParameters().Length]));

            Assert.NotNull(obsolete);
            Assert.True(obsolete.IsError);
            Assert.Null(obsolete.DiagnosticId); // One of its own would take the place of CS0619.
            Assert.Equal(obsolete.Message, Assert.IsType<NotSupportedException>(error.InnerException).Message);
        });
    }

    public static TheoryData<string, Func<IQueryable<ProjectRequest>, IQueryable>> OfAnIQueryable => new()
    {
        { "Where(o => o.Id > lastId)", q => q.Skip(50) },
        { "Where(o => o.Id > lastId)", q => q.OrderBy(r => r.Id).Skip(50).Take(50) },
        { "GroupBy(", q => q.GroupBy(r => r.Budget) },
        { "Include(o => o.Customer)", q => q.Join(q, r => r.Id, r => r.Budget, (r, _) => r) },
        { "Include(o => o.Customer)", q => q.GroupJoin(q, r => r.Id, r => r.Budget, (r, _) => r) },
#if NET10_0_OR_GREATER
        { "Include(o => o.Customer)", q => q.LeftJoin(q, r => r.Id, r => r.Budget, (r, _) => r) },
        { "Include(o => o.Customer)", q => q.RightJoin(q, r => r.Id, r => r.Budget, (_, r) => r) },
#endif
        { "Distinct(", q => q.Select(r => r.Title).Distinct() },
        { "SelectMany(s => s.Orders)", q => q.SelectMany(r => r.Title!) },
        { "SelectMany(s => s.Orders)", q => from r in q from other in q select new { r.Title, Other = other.Title } },
    };

    [Theory]
    [MemberData(nameof(OfAnIQueryable))]
    public async Task What_the_compiler_does_not_stop_on_an_IQueryable_throws_the_same_text_when_it_runs(string words, Func<IQueryable<ProjectRequest>, IQueryable> build)
    {
        var (gateway, _) = Projects.Fake();
        await using var context = Projects.Context(gateway);

        var error = await Assert.ThrowsAsync<NotSupportedException>(() => RunAsync((dynamic)build(context.ProjectRequests)));

        Assert.Contains(words, error.Message);
        Assert.Contains("ProjectRequest", error.Message);
        Assert.Empty(gateway.Requests);
    }

    private static Task RunAsync<T>(IQueryable<T> query) => query.AsListQueryable().ToListAsync();

    public static TheoryData<string, Func<IQueryable<ProjectRequest>, object?>> AtOnceOfAnIQueryable => new()
    {
        { "AnyAsync", q => q.Count() },
        { "AnyAsync", q => q.Where(r => r.Approved).Count(r => r.Budget > 1) },
        { "AnyAsync", q => q.LongCount() },
        { "AnyAsync(o => !", q => q.All(r => r.Budget > 1) },
        { "AnyAsync(o => o.Id == id)", q => q.Contains(new ProjectRequest()) },
        { "Take(index + 1)", q => q.ElementAt(5) },
        { "Take(index + 1)", q => q.ElementAtOrDefault(5) },
        { "Sum(", q => q.Sum(r => r.Budget) },
        { "Average(", q => q.Average(r => r.Budget) },
        { "Max(", q => q.Max(r => r.Budget) },
        { "Min(", q => q.Min(r => r.Budget) },
        { "FirstOrDefaultAsync()", q => q.OrderBy(r => r.Title).Last() },
        { "FirstOrDefaultAsync()", q => q.LastOrDefault() },
    };

    [Theory]
    [MemberData(nameof(AtOnceOfAnIQueryable))]
    public async Task What_gives_one_value_of_an_IQueryable_throws_the_same_text_at_once(string words, Func<IQueryable<ProjectRequest>, object?> run)
    {
        var (gateway, _) = Projects.Fake();
        await using var context = Projects.Context(gateway);

        var error = Assert.Throws<NotSupportedException>(() => run(context.ProjectRequests));

        Assert.Contains(words, error.Message);
        Assert.Contains("ProjectRequest", error.Message);
        Assert.Empty(gateway.Requests);
    }

    [Fact]
    public async Task First_of_an_IQueryable_says_that_queries_are_asynchronous()
    {
        await using var context = Projects.Context(Projects.Fake().Gateway);
        IQueryable<ProjectRequest> query = context.ProjectRequests;

        Assert.Contains("ToListAsync()", Assert.Throws<NotSupportedException>(() => query.First()).Message);
    }

    /// <summary>A call as a statement. A query expression ends in a group or a select, which has to be whole, and what gives no result has none to keep.</summary>
    private static string Whole(string call) =>
        call.StartsWith("from ", StringComparison.Ordinal) ? $"var result = ({call})"
        : call.Contains(".Load", StringComparison.Ordinal) || call.Contains(".ForEach", StringComparison.Ordinal) ? call
        : $"var result = {call}";

    private static IReadOnlyList<Diagnostic> ErrorsOf(string usings, string statements, params string[] otherFiles)
    {
        var code = $$"""
            using System;
            using System.Collections.Generic;
            using System.Linq;
            using System.Threading;
            using System.Threading.Tasks;
            using SharePoint.Lists;
            {{usings}}

            namespace Contoso.Sales;

            public class Order
            {
                public int Id { get; set; }
                public string? Stage { get; set; }
                public double? Total { get; set; }
                public int? CustomerId { get; set; }
                public Customer? Customer { get; set; }
            }

            public class Customer
            {
                public int Id { get; set; }
                public string? City { get; set; }
                public List<Order>? Orders { get; set; }
            }

            public class SalesContext(ListContextOptions options) : ListContext(options)
            {
                public ListSet<Order> Orders { get; set; } = null!;
                public ListSet<Customer> Customers { get; set; } = null!;

                protected override void OnModelCreating(ListModelBuilder model) { }
            }

            public static class Program
            {
                public static async Task RunAsync(SalesContext context, IListQueryable<Order> orders, CancellationToken token)
                {
                    await Task.Yield();
                    {{statements}}
                }
            }
            """;
        var parse = new CSharpParseOptions(Environment.Version.Major == 8 ? LanguageVersion.CSharp12 : LanguageVersion.Latest);
        var options = new CSharpCompilationOptions(OutputKind.DynamicallyLinkedLibrary, nullableContextOptions: NullableContextOptions.Enable);
        return CSharpCompilation.Create("Application", [.. otherFiles.Prepend(code).Select(file => CSharpSyntaxTree.ParseText(file, parse))], References, options)
            .GetDiagnostics()
            .Where(problem => problem.Severity == DiagnosticSeverity.Error)
            .ToList();
    }
}
