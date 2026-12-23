namespace SharePoint.Lists.Gateway;

/// <summary>
/// The time zone of a Site, in which a date-only column holds a day: SharePoint stores the day as an instant,
/// midnight in the Site's time zone when a person enters it, and shows the day that instant falls on there.
/// </summary>
/// <param name="site">The Site.</param>
/// <param name="id">SharePoint's id of its time zone.</param>
/// <param name="byPnPCore">The time zone PnP.Core has for the id.</param>
internal sealed class SiteTimeZone(Uri site, int id, Func<TimeZoneInfo> byPnPCore)
{
    /// <summary>
    /// The time zones PnP.Core has no .NET time zone for, or the wrong one: it takes Mountain Time for Arizona's, which has no
    /// summer time, and Eastern Time for Indiana's, which had none before 2006.
    /// </summary>
    private static readonly Dictionary<int, string> Corrected = new()
    {
        [10] = "Eastern Standard Time",
        [12] = "Mountain Standard Time",
        [116] = "Alberta Standard Time",
        [117] = "British Columbia Standard Time",
        [118] = "Manitoba Standard Time",
    };

    /// <summary>
    /// The time zones SharePoint itself has other rules for than .NET, so a day would come out as another than SharePoint
    /// shows: Minsk (old), Samoa, Tehran, Fiji, Greenland, Baja California, Amman, Windhoek, Casablanca, Caracas, Montevideo,
    /// Asuncion, Damascus and Magadan. Found by comparing all 114 with SharePoint's own conversion on a tenant, at instants
    /// of 2019, 2024 and all of 2026.
    /// </summary>
    private static readonly HashSet<int> Disagreeing = [7, 16, 25, 40, 60, 78, 79, 83, 86, 88, 90, 91, 98, 99];

    private TimeZoneInfo? _zone;

    private TimeZoneInfo Zone => _zone ??= Find();

    /// <summary>The day SharePoint shows for an instant.</summary>
    /// <param name="instant">The instant, in UTC.</param>
    /// <exception cref="NotSupportedException">The Site's time zone is one the library cannot convert days in.</exception>
    public DateOnly DayOf(DateTime instant) =>
        DateOnly.FromDateTime(TimeZoneInfo.ConvertTimeFromUtc(DateTime.SpecifyKind(instant, DateTimeKind.Utc), Zone));

    /// <summary>The first instant of a day, in UTC: midnight, or when the clock is put forward at midnight, the time it is put to.</summary>
    /// <exception cref="NotSupportedException">The Site's time zone is one the library cannot convert days in.</exception>
    public DateTime StartOf(DateOnly day)
    {
        var start = day.ToDateTime(TimeOnly.MinValue);
        while (Zone.IsInvalidTime(start))
        {
            start = start.AddMinutes(15);
        }

        // When the clock is put back to midnight, the day has two: the first is the one with the greater offset.
        var offset = Zone.IsAmbiguousTime(start) ? Zone.GetAmbiguousTimeOffsets(start).Max() : Zone.GetUtcOffset(start);
        return new DateTime(Math.Clamp(start.Ticks - offset.Ticks, DateTime.MinValue.Ticks, DateTime.MaxValue.Ticks), DateTimeKind.Utc);
    }

    /// <summary>The first instant after a day, in UTC.</summary>
    /// <exception cref="NotSupportedException">The Site's time zone is one the library cannot convert days in.</exception>
    public DateTime EndOf(DateOnly day) =>
        day == DateOnly.MaxValue ? DateTime.SpecifyKind(DateTime.MaxValue, DateTimeKind.Utc) : StartOf(day.AddDays(1));

    private TimeZoneInfo Find()
    {
        if (Disagreeing.Contains(id))
        {
            throw Unsupported("SharePoint has other rules for it than .NET, so the library could give another day than SharePoint shows", null);
        }

        try
        {
            return Corrected.TryGetValue(id, out var name) ? TimeZoneInfo.FindSystemTimeZoneById(name) : byPnPCore();
        }
        catch (Exception error) when (error is TimeZoneNotFoundException or InvalidTimeZoneException or ArgumentException)
        {
            throw Unsupported("this computer has no time zone for it", error);
        }
    }

    private NotSupportedException Unsupported(string reason, Exception? inner) =>
        new($"A DateOnly property holds the day a date-only column shows in the time zone of its Site, but the time zone of Site {site} " +
            $"(SharePoint's time zone {id}) cannot be used: {reason}. Map the column to a DateTime, which holds the instant SharePoint stores.", inner);
}
