using System.Collections.Concurrent;
using System.Globalization;

namespace SharePoint.Lists.Gateway;

/// <summary>
/// The rules SharePoint has for one of its time zones: the offset from UTC, and when that changes. The library brings them along, in <c>TimeZones.txt</c>
/// (ADR 0012): .NET has other ones for some, and others again where the operating system is not Windows.
/// </summary>
internal sealed class TimeZoneRules
{
    private static readonly Lazy<Dictionary<int, string>> Lines = new(ReadLines);
    private static readonly ConcurrentDictionary<int, TimeZoneRules?> Known = new();

    /// <summary>In the order of their years. The first holds for every year before the second, so there is always one.</summary>
    private readonly List<Period> _periods;

    /// <param name="line">What <c>TimeZones.txt</c> says of it, such as <c>88 Caracas | -240 | 2007 Jan 1 00:30 -270 | 2008</c>.</param>
    internal TimeZoneRules(string line)
    {
        var parts = line.Split(" | ");
        var offset = Minutes(parts[1]);
        _periods = [];
        foreach (var period in parts.Skip(2))
        {
            var words = period.Split(' ', 2);
            var hasYear = int.TryParse(words[0], NumberStyles.None, CultureInfo.InvariantCulture, out var year);
            if (hasYear && _periods.Count == 0)
            {
                _periods.Add(new Period(0, offset, []));
            }

            var changes = hasYear ? words.ElementAtOrDefault(1) : period;
            _periods.Add(new Period(year, offset, changes?.Split(", ").Select(Change.Parse).ToList() ?? []));
            offset = _periods[^1].OffsetAfter;
        }

        if (_periods.Count == 0)
        {
            _periods.Add(new Period(0, offset, []));
        }
    }

    /// <summary>The rules of the time zone with this id of SharePoint's; <c>null</c> if SharePoint has got it since.</summary>
    public static TimeZoneRules? Of(int id) =>
        Known.GetOrAdd(id, _ => Lines.Value.TryGetValue(id, out var line) ? new TimeZoneRules(line) : null);

    /// <summary>SharePoint's ids of all the time zones there are rules for.</summary>
    public static IReadOnlyCollection<int> Ids => Lines.Value.Keys;

    /// <summary>The local time at an instant.</summary>
    /// <param name="instant">The instant, in UTC.</param>
    public DateTime LocalTimeOf(DateTime instant) =>
        At(instant.Ticks + StretchesAround(instant.Year).Last(stretch => stretch.From <= instant).Offset.Ticks);

    /// <summary>The first instant that falls on a day, in UTC, or, should the clocks skip the day, the first after it.</summary>
    public DateTime StartOf(DateOnly day)
    {
        // It is in the first stretch in which midnight comes before the stretch ends. That may be before it begins, if the clocks have skipped midnight.
        var midnight = day.ToDateTime(TimeOnly.MinValue).Ticks;
        var stretches = StretchesAround(day.Year);
        return stretches
            .Select(stretch => At(Math.Max(stretch.From.Ticks, midnight - stretch.Offset.Ticks)))
            .Where((start, i) => i == stretches.Count - 1 || start < stretches[i + 1].From)
            .First();
    }

    /// <summary>
    /// The time from one change to the next, from the year before a year until the year after it. The first is only right where the year before has no
    /// changes, and is not needed where it has.
    /// </summary>
    private List<Stretch> StretchesAround(int year)
    {
        var offset = PeriodOf(year - 1).OffsetBefore;
        List<Stretch> stretches = [new(DateTime.MinValue, offset)];
        foreach (var (each, change) in Enumerable.Range(year - 1, 3).Where(y => y is >= 1 and <= 9999).SelectMany(y => PeriodOf(y).Changes.Select(c => (y, c))))
        {
            stretches.Add(new Stretch(At(change.In(each).Ticks - offset.Ticks), change.Offset));
            offset = change.Offset;
        }

        return stretches;
    }

    private Period PeriodOf(int year) => _periods.FindLast(period => period.From <= year) ?? _periods[0];

    /// <summary>An instant in UTC, or the first or last there is.</summary>
    private static DateTime At(long ticks) => new(Math.Clamp(ticks, DateTime.MinValue.Ticks, DateTime.MaxValue.Ticks), DateTimeKind.Utc);

    private static TimeSpan Minutes(string offset) => TimeSpan.FromMinutes(int.Parse(offset, NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture));

    /// <summary>The line of each time zone, by its id.</summary>
    private static Dictionary<int, string> ReadLines()
    {
        using var file = new StreamReader(typeof(TimeZoneRules).Assembly.GetManifestResourceStream("TimeZones.txt")!);
        var lines = new Dictionary<int, string>();
        while (file.ReadLine() is { } line)
        {
            if (!line.StartsWith('#'))
            {
                lines.Add(int.Parse(line[..line.IndexOf(' ')], NumberStyles.None, CultureInfo.InvariantCulture), line);
            }
        }

        return lines;
    }

    /// <summary>The time from one change of the offset to the next.</summary>
    private readonly record struct Stretch(DateTime From, TimeSpan Offset);

    /// <summary>The years, from the first on, in which the offset changes in the same way.</summary>
    /// <param name="From">The first of them.</param>
    /// <param name="OffsetBefore">The offset as the first of them begins.</param>
    /// <param name="Changes">The changes of each year, in order.</param>
    private sealed record Period(int From, TimeSpan OffsetBefore, IReadOnlyList<Change> Changes)
    {
        /// <summary>The offset as each of them ends.</summary>
        public TimeSpan OffsetAfter => Changes.Count > 0 ? Changes[^1].Offset : OffsetBefore;
    }

    /// <summary>A change of the offset, once a year.</summary>
    /// <param name="Month">The month.</param>
    /// <param name="Day">The day in it.</param>
    /// <param name="Weekday">Which weekday it is on, that day or the first after it; <c>null</c> for that day whichever it is.</param>
    /// <param name="Time">The time, by the clock until then.</param>
    /// <param name="Offset">The offset from then on.</param>
    private sealed record Change(int Month, int Day, DayOfWeek? Weekday, TimeSpan Time, TimeSpan Offset)
    {
        /// <summary>The local time of it in a year, by the clock until then.</summary>
        public DateTime In(int year)
        {
            var day = new DateTime(year, Month, Day);
            return (Weekday is { } weekday ? day.AddDays((weekday - day.DayOfWeek + 7) % 7) : day) + Time;
        }

        /// <summary>Reads one such as <c>Mar Sun>=25 02:00 +120</c>, or <c>Jan 1 00:30 -270</c>.</summary>
        public static Change Parse(string text)
        {
            var words = text.Split(' ');
            var names = CultureInfo.InvariantCulture.DateTimeFormat;
            var day = words[1].Split(">=");
            return new Change(
                Array.IndexOf(names.AbbreviatedMonthNames, words[0]) + 1,
                int.Parse(day[^1], NumberStyles.None, CultureInfo.InvariantCulture),
                day.Length > 1 ? (DayOfWeek)Array.IndexOf(names.AbbreviatedDayNames, day[0]) : null,
                TimeSpan.ParseExact(words[2], @"hh\:mm", CultureInfo.InvariantCulture),
                Minutes(words[3]));
        }
    }
}
