using System.Linq.Expressions;
using System.Numerics;
using Microsoft.Extensions.Primitives;

namespace SharePoint.Lists.Tests;

/// <summary>
/// Comparisons with a value whose type has an <c>==</c> of its own, or that C# converts the column to. What such an operator takes for equal cannot be known, so
/// they are refused before anything is sent.
/// </summary>
public sealed class OwnOperatorFilterTests
{
    /// <summary>A code that an application compares with the text and the number it stands for.</summary>
    public readonly record struct Code(string? Value)
    {
        public static bool operator ==(string? text, Code code) => text == code.Value;
        public static bool operator !=(string? text, Code code) => !(text == code);
        public static bool operator ==(Code code, string? text) => text == code;
        public static bool operator !=(Code code, string? text) => !(text == code);
        public static bool operator ==(int number, Code code) => code.Value == $"{number}";
        public static bool operator !=(int number, Code code) => !(number == code);
        public static bool operator ==(Code code, int number) => number == code;
        public static bool operator !=(Code code, int number) => !(number == code);
    }

    /// <summary>A name that C# makes of a text by itself.</summary>
    public sealed record Name(string? Value)
    {
        public static implicit operator Name(string? text) => new(text);
    }

    /// <summary>A number that C# makes of an <c>int</c> by itself.</summary>
    public readonly record struct Number(int Value)
    {
        public static implicit operator Number(int number) => new(number);
    }

    /// <summary>A type that C# makes a text or a number of by itself.</summary>
    public sealed class Setting(string? text, int number, decimal amount)
    {
        public static implicit operator string?(Setting setting) => setting.Text;
        public static implicit operator int(Setting setting) => setting.Count;
        public static implicit operator decimal(Setting setting) => setting.Amount;

        private string? Text { get; } = text;
        private int Count { get; } = number;
        private decimal Amount { get; } = amount;
    }

    public static TheoryData<Expression<Func<ProjectRequest, bool>>> WithStringValues()
    {
        var filters = new TheoryData<Expression<Func<ProjectRequest, bool>>>();
        foreach (var city in new[] { default, new StringValues("Aarhus"), new StringValues(["Aarhus", "Odense"]) })
        {
            filters.Add(r => r.Title == city);
            filters.Add(r => r.Title != city);
            filters.Add(r => city == r.Title);
            filters.Add(r => city != r.Title);
            filters.Add(r => !(r.Title == city));
            filters.Add(r => !(city != r.Title));
        }

        return filters;
    }

    [Theory]
    [MemberData(nameof(WithStringValues))]
    public Task A_text_is_not_compared_with_StringValues(Expression<Func<ProjectRequest, bool>> filter) => IsRefusedAsync(filter, "StringValues", "String?");

    public static TheoryData<Expression<Func<ProjectRequest, bool>>, string> WithTypesOfOnesOwn()
    {
        var code = new Code("5");
        return new()
        {
            { r => r.Title == code, "String?" },
            { r => code != r.Title, "String?" },
            { r => !(r.Title != code), "String?" },
            { r => r.Budget == code, "Int32?" },
            { r => code != r.Budget, "Int32?" },
            { r => !(r.Budget == code), "Int32?" },
            { r => r.Id == code, "Int32?" },
            { r => code != r.Id, "Int32?" },
            { r => !(code == r.Id), "Int32?" },
        };
    }

    [Theory]
    [MemberData(nameof(WithTypesOfOnesOwn))]
    public Task Nor_is_any_column_with_a_type_that_has_such_an_operator(Expression<Func<ProjectRequest, bool>> filter, string instead) =>
        IsRefusedAsync(filter, "Code", instead);

    /// <summary>A number, which <c>StringValues</c> compares as any <c>object</c>.</summary>
    public static TheoryData<Expression<Func<ProjectRequest, bool>>, string> NumbersWithStringValues()
    {
        var number = new StringValues("5");
        return new()
        {
            { r => r.Budget == number, "Int32?" },
            { r => !(number != r.Id), "Int32?" },
            { r => r.Cost != number, "Decimal?" },
        };
    }

    [Theory]
    [MemberData(nameof(NumbersWithStringValues))]
    public Task Nor_is_a_number_with_StringValues(Expression<Func<ProjectRequest, bool>> filter, string instead) =>
        IsRefusedAsync(filter, "StringValues", instead);

    public static TheoryData<Expression<Func<ProjectRequest, bool>>, string, string> WithTypesTheColumnIsConvertedTo()
    {
        var name = new Name("A");
        Name? noName = null;
        var number = new Number(5);
        Number? noNumber = null;
        BigInteger large = 5;
        var limit = DateTimeOffset.UtcNow;
        return new()
        {
            { r => r.Title == name, "Name", "String?" },
            { r => !(name != r.Title), "Name", "String?" },
            { r => r.Title != noName, "Name", "String?" },
            { r => r.Budget == number, "Number", "Int32?" },
            { r => noNumber != r.Id, "Number", "Int32?" },
            { r => r.Budget == large, "BigInteger", "Int32?" },
            { r => large != r.Id, "BigInteger", "Int32?" },
            { r => r.Budget < large, "BigInteger", "Int32?" },
            { r => r.Deadline < limit, "DateTimeOffset", "DateTime?" },
        };
    }

    [Theory]
    [MemberData(nameof(WithTypesTheColumnIsConvertedTo))]
    public Task Nor_is_a_column_with_a_type_that_CSharp_converts_it_to(Expression<Func<ProjectRequest, bool>> filter, string type, string instead) =>
        IsRefusedAsync(filter, type, instead);

    public static TheoryData<Expression<Func<ProjectRequest, bool>>, string> ThatWorkAsBefore()
    {
        var setting = new Setting("A", 5, 7.5m);
        string? missing = new StringValues();
        var text = "A";
        var amount = 7.5m;
        var deadline = new DateTime(2027, 3, 1, 12, 30, 0, DateTimeKind.Utc);
        StringValues city = default;
        return new()
        {
            { r => r.Title == setting, """<Eq><FieldRef Name="Title" /><Value Type="Text">A</Value></Eq>""" },
            { r => r.Budget == setting, """<Eq><FieldRef Name="Budget" /><Value Type="Number">5</Value></Eq>""" },
            { r => setting == r.Id, """<Eq><FieldRef Name="ID" /><Value Type="Counter">5</Value></Eq>""" },
            { r => r.Cost == (decimal)setting, """<Eq><FieldRef Name="Cost" /><Value Type="Number">7.5</Value></Eq>""" },
            { r => r.Title == missing, """<IsNull><FieldRef Name="Title" /></IsNull>""" },
            { r => r.Title == (string?)city, """<IsNull><FieldRef Name="Title" /></IsNull>""" },
            { r => r.Title == text, """<Eq><FieldRef Name="Title" /><Value Type="Text">A</Value></Eq>""" },
            { r => r.Cost == amount, """<Eq><FieldRef Name="Cost" /><Value Type="Number">7.5</Value></Eq>""" },
            { r => r.Budget == amount, """<Eq><FieldRef Name="Budget" /><Value Type="Number">7.5</Value></Eq>""" },
            {
                r => r.Deadline == deadline,
                """<Eq><FieldRef Name="Deadline" /><Value Type="DateTime" IncludeTimeValue="TRUE" StorageTZ="TRUE">2027-03-01T12:30:00Z</Value></Eq>"""
            },
            { r => city == "Aarhus" || r.Title == text, """<Eq><FieldRef Name="Title" /><Value Type="Text">A</Value></Eq>""" },
        };
    }

    /// <summary>A value that C# makes a text or a number of by itself, one of the column's own type, and what does not depend on the item.</summary>
    [Theory]
    [MemberData(nameof(ThatWorkAsBefore))]
    public async Task What_CSharp_compares_by_its_own_rules_is_sent(Expression<Func<ProjectRequest, bool>> filter, string where)
    {
        var (gateway, _) = Projects.Fake();
        await using var context = Projects.Context(gateway);

        var plan = await context.ProjectRequests.Where(filter).ToQueryPlanAsync();

        Assert.Contains($"<Where>{where}</Where>", Assert.Single(plan.Steps).Caml);
    }

    private static async Task IsRefusedAsync(Expression<Func<ProjectRequest, bool>> filter, string type, string instead)
    {
        var (gateway, _) = Projects.Fake();
        await using var context = Projects.Context(gateway);

        var error = await Assert.ThrowsAsync<NotSupportedException>(() => context.ProjectRequests.Where(filter).ToListAsync());

        Assert.Contains($"C# compares these by the rules of type {type} itself", error.Message);
        Assert.Contains($"putting it in a variable of type {instead} first", error.Message);
        Assert.Empty(gateway.Requests);
    }
}
