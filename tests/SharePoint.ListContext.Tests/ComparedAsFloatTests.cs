using System.Linq.Expressions;

namespace SharePoint.Lists.Tests;

/// <summary>Whole numbers that C# compares as a <c>float</c>, which has 24 binary digits: past 16,777,216 it rounds them, and SharePoint does not.</summary>
public sealed class ComparedAsFloatTests
{
    private const float FirstRounded = 16_777_216f;
    private static readonly float[] Large = [1f, FirstRounded];

    public static TheoryData<Expression<Func<ProjectRequest, bool>>> ThatRound =>
    [
        p => p.Budget == FirstRounded,
        p => p.Budget > -FirstRounded,
        p => FirstRounded >= p.Budget,
        p => (float)p.Budget < 20_000_000d,
        p => p.Id == FirstRounded,
        p => Large.Contains(p.Budget),
        p => !Large.Contains(p.Budget),
        p => Large.Any(number => number == p.Budget),
        p => Large.All(number => number != p.Budget),
    ];

    [Theory]
    [MemberData(nameof(ThatRound))]
    public async Task A_number_that_may_be_rounded_is_refused_with_what_to_write(Expression<Func<ProjectRequest, bool>> filter)
    {
        var (gateway, _) = Projects.Fake();
        await using var context = Projects.Context(gateway);

        var error = await Assert.ThrowsAsync<NotSupportedException>(() => context.ProjectRequests.Where(filter).ToListAsync());

        Assert.Contains("rounds whole numbers past 16,777,216", error.Message);
        Assert.Contains("compare with a double instead", error.Message);
        Assert.Empty(gateway.Requests);
    }

    public static TheoryData<Expression<Func<ProjectRequest, bool>>, string> ThatDoNot => new()
    {
        { p => p.Budget > 1.5f, """<Gt><FieldRef Name="Budget" /><Value Type="Number">1.5</Value></Gt>""" },
        { p => p.Budget == 16_777_215f, """<Eq><FieldRef Name="Budget" /><Value Type="Number">16777215</Value></Eq>""" },
        { p => p.Budget == (double)FirstRounded, """<Eq><FieldRef Name="Budget" /><Value Type="Number">16777216</Value></Eq>""" },
        { p => p.Budget < float.MaxValue, """<Lt><FieldRef Name="Budget" /><Value Type="Number">3.4028235E+38</Value></Lt>""" },
    };

    [Theory]
    [MemberData(nameof(ThatDoNot))]
    public async Task Any_other_is_compared_as_it_is(Expression<Func<ProjectRequest, bool>> filter, string where)
    {
        var (gateway, _) = Projects.Fake();
        await using var context = Projects.Context(gateway);

        Assert.Contains($"<Where>{where}</Where>", Assert.Single((await context.ProjectRequests.Where(filter).ToQueryPlanAsync()).Steps).Caml);
    }

    /// <summary>What the library goes by: below the first number that is rounded, and past what a whole number can be, a <c>float</c> compares as the number itself.</summary>
    [Fact]
    public void C_sharp_compares_the_same_either_way_with_a_number_that_is_not_refused()
    {
        var random = new Random(1);
        int[] near = [16_777_215, 16_777_216, 16_777_217, 16_777_218, 16_777_219];
        float[] others = [16_777_215f, 16_777_214f, 8_388_608f, 0.5f, 0f, float.MaxValue, 2e19f];
        for (var i = 0; i < 100_000; i++)
        {
            var held = random.Next(2) == 0 ? near[random.Next(near.Length)] : random.Next();
            var asked = random.Next(2) == 0 ? others[random.Next(others.Length)] : random.NextSingle() * 16_777_215f;
            (held, asked) = (random.Next(2) == 0 ? held : -held, random.Next(2) == 0 ? asked : -asked);

            Assert.Equal(((double)held).CompareTo((double)asked), ((float)held).CompareTo(asked));
        }

        Assert.True((float)16_777_217 == FirstRounded);
    }

    /// <summary>Two that a <c>float</c> makes the same would be ordered by the next key in C#, and by themselves in SharePoint.</summary>
    [Fact]
    public async Task An_order_by_a_whole_number_as_a_float_is_refused()
    {
        var (gateway, _) = Projects.Fake();
        await using var context = Projects.Context(gateway);

        Assert.Throws<NotSupportedException>(() => context.ProjectRequests.OrderBy(p => (float)p.Budget).ThenBy(p => p.Title).ToListAsync().GetAwaiter().GetResult());
        await context.ProjectRequests.OrderBy(p => (double)p.Budget).ThenBy(p => p.Title).ToListAsync();
    }
}
