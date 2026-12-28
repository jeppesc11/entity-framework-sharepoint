namespace SharePoint.Lists.Benchmarks;

/// <summary>An item of the List with 40 columns besides its title: ten each of text, numbers, dates and choices.</summary>
public sealed class WideItem
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public string? Text1 { get; set; }
    public string? Text2 { get; set; }
    public string? Text3 { get; set; }
    public string? Text4 { get; set; }
    public string? Text5 { get; set; }
    public string? Text6 { get; set; }
    public string? Text7 { get; set; }
    public string? Text8 { get; set; }
    public string? Text9 { get; set; }
    public string? Text10 { get; set; }
    public double? Number1 { get; set; }
    public double? Number2 { get; set; }
    public double? Number3 { get; set; }
    public double? Number4 { get; set; }
    public double? Number5 { get; set; }
    public double? Number6 { get; set; }
    public double? Number7 { get; set; }
    public double? Number8 { get; set; }
    public double? Number9 { get; set; }
    public double? Number10 { get; set; }
    public DateTime? Date1 { get; set; }
    public DateTime? Date2 { get; set; }
    public DateTime? Date3 { get; set; }
    public DateTime? Date4 { get; set; }
    public DateTime? Date5 { get; set; }
    public DateTime? Date6 { get; set; }
    public DateTime? Date7 { get; set; }
    public DateTime? Date8 { get; set; }
    public DateTime? Date9 { get; set; }
    public DateTime? Date10 { get; set; }
    public string? Choice1 { get; set; }
    public string? Choice2 { get; set; }
    public string? Choice3 { get; set; }
    public string? Choice4 { get; set; }
    public string? Choice5 { get; set; }
    public string? Choice6 { get; set; }
    public string? Choice7 { get; set; }
    public string? Choice8 { get; set; }
    public string? Choice9 { get; set; }
    public string? Choice10 { get; set; }

    /// <summary>The columns that both sides read.</summary>
    internal static string[] Columns { get; } =
        ["ID", "Title", .. new[] { "Text", "Number", "Date", "Choice" }.SelectMany(kind => Enumerable.Range(1, 10).Select(n => $"{kind}{n}"))];

    /// <summary>What is written by hand to get one: the library has it from the model.</summary>
    internal static WideItem Of(ByHand.Row row) =>
        new()
        {
            Id = row.Id,
            Title = row.Text("Title"),
            Text1 = row.Text("Text1"),
            Text2 = row.Text("Text2"),
            Text3 = row.Text("Text3"),
            Text4 = row.Text("Text4"),
            Text5 = row.Text("Text5"),
            Text6 = row.Text("Text6"),
            Text7 = row.Text("Text7"),
            Text8 = row.Text("Text8"),
            Text9 = row.Text("Text9"),
            Text10 = row.Text("Text10"),
            Number1 = row.Number("Number1"),
            Number2 = row.Number("Number2"),
            Number3 = row.Number("Number3"),
            Number4 = row.Number("Number4"),
            Number5 = row.Number("Number5"),
            Number6 = row.Number("Number6"),
            Number7 = row.Number("Number7"),
            Number8 = row.Number("Number8"),
            Number9 = row.Number("Number9"),
            Number10 = row.Number("Number10"),
            Date1 = row.Date("Date1"),
            Date2 = row.Date("Date2"),
            Date3 = row.Date("Date3"),
            Date4 = row.Date("Date4"),
            Date5 = row.Date("Date5"),
            Date6 = row.Date("Date6"),
            Date7 = row.Date("Date7"),
            Date8 = row.Date("Date8"),
            Date9 = row.Date("Date9"),
            Date10 = row.Date("Date10"),
            Choice1 = row.Text("Choice1"),
            Choice2 = row.Text("Choice2"),
            Choice3 = row.Text("Choice3"),
            Choice4 = row.Text("Choice4"),
            Choice5 = row.Text("Choice5"),
            Choice6 = row.Text("Choice6"),
            Choice7 = row.Text("Choice7"),
            Choice8 = row.Text("Choice8"),
            Choice9 = row.Text("Choice9"),
            Choice10 = row.Text("Choice10"),
        };

    internal string Line() =>
        Benchmark.Line(
            Id, Title,
            Text1, Text2, Text3, Text4, Text5, Text6, Text7, Text8, Text9, Text10,
            Number1, Number2, Number3, Number4, Number5, Number6, Number7, Number8, Number9, Number10,
            Date1?.ToString("s"), Date2?.ToString("s"), Date3?.ToString("s"), Date4?.ToString("s"), Date5?.ToString("s"), Date6?.ToString("s"), Date7?.ToString("s"), Date8?.ToString("s"), Date9?.ToString("s"), Date10?.ToString("s"),
            Choice1, Choice2, Choice3, Choice4, Choice5, Choice6, Choice7, Choice8, Choice9, Choice10);
}
