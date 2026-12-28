namespace SharePoint.Lists.Analyzers.Tests;

/// <summary>
/// What an application rarely writes, of every version of C# that the compilers know. An analyzer that fails on it does not stop the compiler, but gives a warning of its own (AD0001),
/// which ends a build that takes warnings for errors.
/// </summary>
public sealed class RareCodeTests
{
    /// <summary>Statements after the item is read, and before the save, and whether what they set on the item is lost.</summary>
    [Theory]
    [InlineData("again: order.Total += 1; if (order.Total < 5) goto again; switch (order.Total) { case 5: goto case 6; case 6: goto default; default: order.Stage = null; break; }", true)]
    [InlineData("""
        lock (this) { order.Stage = null; }
        try { order.Total = checked((int)order.Total! * 2); }
        catch (OverflowException wrong) when (wrong.Message is { Length: > 3 } text && text != order.Title) { throw; }
        catch { return; }
        finally { order.Title = "Done"; }
        """, true)]
    [InlineData("order.Stage ??= stage; order.Total++; --order.Total; order.CustomerId <<= 2; order.CustomerId = ~order.CustomerId ^ 5 | 3 & 1; order.CustomerId = order.CustomerId >>> 1; order.Tags ??= [];", true)]
    [InlineData("(order.Stage, (order.Title, var total)) = (null, (\"Chairs\", 7)); (order.Total, _) = (total, order.Total);", true)]
    [InlineData("order.Tags = [.. order.Tags ?? [], stage, .. new[] { \"a\", \"b\" }[..1]]; order.Title = order.Title?[1..^1];", true)]
    [InlineData("order.Stage = id == 0 ? throw new InvalidOperationException() : stage; order.Title = $\"{order.Title,-10:N2}{id}\" + nameof(Order) + typeof(Order) + default(int);", true)]
    [InlineData("""
        order.Stage = $$'''{{order.Stage}}{}'''; ReadOnlySpan<byte> bytes() => "Done"u8; order.Total = bytes().Length;
        """, true)]
    [InlineData("""
        var orders = await context.Orders.ToListAsync();
        if (orders is [var first, .. { Count: > 0 } rest, { Stage: "New" or "Planned" } last]) { first.Stage = null; last.Stage = null; rest[0].Stage = null; }
        order.Title = orders switch { [] => "", [{ Total: >= 5 and < 10 } one] => one.Title, [_, ..] => throw new InvalidOperationException() };
        """, true)]
    [InlineData("""
        order.Stage = null;
        foreach (var group in from o in new List<Order> { order } let twice = o.Total * 2 where twice > 3 join c in new[] { 1, 2 } on o.CustomerId equals c into several from c in several.DefaultIfEmpty()
                              orderby o.Title, twice descending group new { o, twice, c } by o.Stage into stages select stages)
        {
            foreach (var row in group) { row.o.Title = "Chairs"; }
        }
        """, false)]
    [InlineData("dynamic any = order; any.Stage = stage; any.Missing(any, 3); any[any] = any; any.Title += any.Stage; foreach (var one in any) { one.Stage = any; }", false)]
    [InlineData("""
        EventHandler<Order> closed = Handle; closed += (_, o) => o.Stage = null; closed += delegate { order.Title = null; }; closed?.Invoke(this, order);
        void Handle(object? sender, Order o) => o.Stage = null;
        """, false)]
    [InlineData("""
        Func<Func<Order, Task>, Task> run = async f => { order.Stage = null; await f(order); };
        await run(async o => { o.Stage = null; await Task.Run(() => { o.Title = null; lock (o) { } }); });
        """, false)]
    [InlineData("var row = new { order.Title, order.Stage } with { Stage = null }; order.Stage = row.Stage; await using var other = context; using (var s = new System.IO.MemoryStream()) { s.WriteByte(1); }", true)]
    [InlineData("var map = new Dictionary<string, List<Order>> { [\"a\"] = [order], [\"b\"] = new() { order } }; map[\"a\"][0].Stage = null; var (key, one) = new KeyValuePair<int, Order>(1, order); one.Title = null;", false)]
    [InlineData("var grid = new Order[2, 2]; grid[0, 1] = order; grid[0, 1].Stage = null; var rows = new Order[][] { [order], new[] { order } }; rows[0][^1].Title = null;", false)]
    [InlineData("System.Linq.Expressions.Expression<Func<Order, bool>> same = o => o.Id == order.Id; order.Stage = same.ToString(); FormattableString text = $\"{order}\"; order.Title = text.Format;", false)]
    [InlineData("for (int i = 0, j = 1; i < j; i++, j--) { order.Total = i; continue; } do { order.Stage = null; } while (order.Total > 0); while (true) { order.Title = null; break; }", true)]
    public async Task Whatever_statement_is_in_a_method_the_build_goes_on(string statements, bool isLost)
    {
        var warnings = await Application.WarningsInAsync(
            $"var order = await context.Orders.FirstAsync(o => o.Id == id); {statements.Replace("'''", "\"\"\"", StringComparison.Ordinal)} await context.SaveChangesAsync();");

        Assert.Equal(isLost ? ["SPLC001"] : [], warnings.Select(warning => warning.Id).Distinct());
    }

    /// <summary>What is no statement of an asynchronous method, and how many places set what is lost.</summary>
    [Theory]
    [InlineData("""
        internal unsafe struct Buffer { public fixed int Values[4]; }
        internal ref struct Window(Span<int> of) { public Span<int> Of = of; public ref int First => ref Of[0]; }
        internal unsafe class S(SalesContext context)
        {
            private static int Twice(int x) => x * 2;

            public void Run()
            {
                var order = context.Orders.FirstAsync().Result;
                var buffer = new Buffer(); int* p = buffer.Values; order.Total = *p + p[1];
                fixed (char* c = order.Title) { order.Total += *c; }
                int* many = stackalloc int[4]; many[0] = sizeof(int); order.Total = many[0];
                delegate*<int, int> f = &Twice; order.CustomerId = f(3);
                var window = new Window(stackalloc int[2]); window.First = 3; ref var one = ref order.Id > 1 ? ref window.First : ref window.Of[1]; one = 3; order.CustomerId = one;
                context.SaveChangesAsync().Wait();
            }
        }
        """, 1)]
    [InlineData("""
        internal class S(SalesContext context)
        {
            private readonly int? _made = context.Orders.FirstAsync().Result.CustomerId = 5;
            static S() { Order o = new(); o.Stage = null; }
            public S(SalesContext c, int i) : this(c) { var o = c.Orders.FirstAsync().Result; o.Stage = null; c.SaveChangesAsync().Wait(); }
            ~S() { context.SaveChangesAsync().Wait(); }
            public int Property { get { var o = context.Orders.FirstAsync().Result; o.Stage = null; return context.SaveChangesAsync().Result; } init { _ = context.SaveChangesAsync().Result; } }
            public Order this[int i] { get => context.Orders.FirstAsync().Result; set => context.SaveChangesAsync().Wait(); }
            public Task<int> SaveAsync() => context.SaveChangesAsync();
            public static implicit operator int(S s) { var o = s[0]; o.Stage = null; return s.Property; }
            public static S operator +(S a, S b) { a[1].Stage = null; a[2] = b[1]; return a; }
            public event Action Closed { add { context.SaveChangesAsync().Wait(); } remove { } }
        }
        """, 2)]
    [InlineData("""
        internal class S(SalesContext context)
        {
            public async IAsyncEnumerable<Order> RunAsync([System.Runtime.CompilerServices.EnumeratorCancellation] CancellationToken token = default)
            {
                await foreach (var order in context.Orders.AsAsyncEnumerable().WithCancellation(token).ConfigureAwait(false)) { order.Stage = null; yield return order; if (order.Id == 3) yield break; }
                await context.SaveChangesAsync(token);
            }

            public async Task SumAsync<T>(T sum) where T : System.Numerics.INumber<T>, new()
            {
                var o = await context.Set<Order>().FirstAsync();
                o.CustomerId = int.CreateChecked(sum + T.One);
                var made = Make<Order>(); made.Stage = o.Stage;
                await context.SaveChangesAsync();
                static U Make<U>() where U : new() => new();
            }
        }
        """, 1)]
    public async Task Whatever_a_class_has_the_build_goes_on(string file, int lost)
    {
        var warnings = await Application.WarningsOfAsync(file);

        Assert.Equal(Enumerable.Repeat("SPLC001", lost), warnings.Select(warning => warning.Id));
    }

#if NET10_0_OR_GREATER
    /// <summary>What came with C# 13 and 14, which only a newer compiler knows.</summary>
    [Theory]
    [InlineData("internal class S(SalesContext context) { public async Task RunAsync() { var order = await context.Orders.FirstOrDefaultAsync(); order?.Stage = null; order?.Total += 5; await context.SaveChangesAsync(); } }", 1)]
    [InlineData("internal class S(SalesContext context) { private readonly Lock _lock = new(); public async Task RunAsync() { var order = await context.Orders.FirstAsync(); lock (_lock) { order.Stage = null; } await context.SaveChangesAsync(); } }", 1)]
    [InlineData("""
        internal static class Extended { extension(Order order) { public bool IsOpen => order.Stage != null; public void Reopen() => order.Stage = null; public static Order Empty => new(); } }
        internal class S(SalesContext context) { public async Task RunAsync() { var order = await context.Orders.FirstAsync(); if (order.IsOpen) { order.Reopen(); } Order.Empty.Stage = null; await context.SaveChangesAsync(); } }
        """, 0)]
    [InlineData("""
        internal class Money(double amount) { public double Amount { get => field; set => field = Math.Abs(value); } = amount; public void operator +=(double more) => Amount += more; }
        internal class S(SalesContext context)
        {
            private static double Sum(params ReadOnlySpan<double> all) => all[0];
            public async Task RunAsync() { var order = await context.Orders.FirstAsync(); var money = new Money(3); money += 4; order.Total = money.Amount + Sum(1, 2); await context.SaveChangesAsync(); }
        }
        """, 1)]
    public async Task Whatever_is_new_in_the_language_the_build_goes_on(string file, int lost) => await Whatever_a_class_has_the_build_goes_on(file, lost);
#endif
}
