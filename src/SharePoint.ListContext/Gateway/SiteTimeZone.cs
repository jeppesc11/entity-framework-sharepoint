namespace SharePoint.Lists.Gateway;

/// <summary>
/// The time zone of a Site, in which a date-only column holds a day: SharePoint stores the day as an instant,
/// midnight in the Site's time zone when a person enters it, and shows the day that instant falls on there.
/// </summary>
/// <param name="site">The Site.</param>
/// <param name="id">SharePoint's id of its time zone.</param>
internal sealed class SiteTimeZone(Uri site, int id)
{
    private TimeZoneRules Rules => TimeZoneRules.Of(id) ?? throw new NotSupportedException(
        $"A DateOnly property holds the day a date-only column shows in the time zone of its Site, but this version of the library does not know that of " +
        $"Site {site} (SharePoint's time zone {id}). Map the column to a DateTime, which holds the instant SharePoint stores.");

    /// <summary>The day SharePoint shows for an instant.</summary>
    /// <param name="instant">The instant, in UTC.</param>
    /// <exception cref="NotSupportedException">SharePoint has got the time zone since this version of the library.</exception>
    public DateOnly DayOf(DateTime instant) => DateOnly.FromDateTime(Rules.LocalTimeOf(instant));

    /// <summary>The first instant of a day, in UTC: midnight, or when the clock is put forward at midnight, the time it is put to.</summary>
    /// <exception cref="NotSupportedException">SharePoint has got the time zone since this version of the library.</exception>
    public DateTime StartOf(DateOnly day) => Rules.StartOf(day);

    /// <summary>The first instant after a day, in UTC.</summary>
    /// <exception cref="NotSupportedException">SharePoint has got the time zone since this version of the library.</exception>
    public DateTime EndOf(DateOnly day) =>
        day == DateOnly.MaxValue ? DateTime.SpecifyKind(DateTime.MaxValue, DateTimeKind.Utc) : StartOf(day.AddDays(1));
}
