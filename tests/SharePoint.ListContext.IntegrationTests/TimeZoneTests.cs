using System.Text.Json;
using PnP.Core.Services;
using SharePoint.Lists.Gateway;

namespace SharePoint.Lists.IntegrationTests;

/// <summary>The rules that the library brings along for SharePoint's time zones, held against what SharePoint makes of instants. Only reads.</summary>
public sealed class TimeZoneTests
{
    /// <summary>
    /// At every change of the clocks from 1990 to 2050, to the second, and at instants of any time that SharePoint keeps. If this fails, SharePoint has got a
    /// time zone, or has changed the rules of one, and <c>TimeZones.txt</c> needs a line, or one more year in it.
    /// </summary>
    [TenantFact]
    public async Task The_library_has_SharePoints_rules_for_every_time_zone()
    {
        await using var tenant = new Tenant(output: null);
        using var site = await tenant.PnPContextAsync(new Uri(tenant.Configuration["ProjectCharlie:SiteRoles:Project"]!));
        var headers = new Dictionary<string, string> { ["Accept"] = "application/json;odata=nometadata" };
        var zones = await site.Web.ExecuteRequestAsync(new ApiRequest(HttpMethod.Get, ApiRequestType.SPORest, "_api/web/regionalsettings/timezones?$select=Id", "", headers));
        Assert.Equal(JsonDocument.Parse(zones.Response).RootElement.GetProperty("value").EnumerateArray().Select(z => z.GetProperty("Id").GetInt32()).Order(), TimeZoneRules.Ids.Order());

        var random = new Random(20261227);
        var anyTime = Enumerable.Range(0, 300).Select(i => new DateTime(1900, 1, 2, 0, 0, 0, DateTimeKind.Utc).AddSeconds(random.NextInt64((i < 250 ? 300L : 6900L) * 365 * 86400))).ToList();
        var wrong = new List<string>();
        foreach (var zone in TimeZoneRules.Ids)
        {
            var rules = TimeZoneRules.Of(zone)!;
            foreach (var instants in ChangesOf(rules).SelectMany(change => new[] { change.AddSeconds(-1), change }).Concat(anyTime).Chunk(1000))
            {
                var local = await SiteTermGroup.ToLocalTimeAsync(site, zone, instants);
                wrong.AddRange(instants.Zip(local, (instant, there) => (Instant: instant, There: there, Here: rules.LocalTimeOf(instant)))
                    .Where(time => time.There != time.Here)
                    .Select(time => $"{zone}: {time.Instant:u} is {time.There:s} to SharePoint, and {time.Here:s} to the library"));
            }
        }

        Assert.True(wrong.Count == 0, $"{wrong.Count} are wrong:{Environment.NewLine}{string.Join(Environment.NewLine, wrong.Take(50))}");
    }

    /// <summary>The first second of each offset that the rules have.</summary>
    private static IEnumerable<DateTime> ChangesOf(TimeZoneRules rules)
    {
        for (var day = new DateTime(1990, 1, 1, 0, 0, 0, DateTimeKind.Utc); day.Year <= 2050; day = day.AddDays(1))
        {
            var (before, after) = (day, day.AddDays(1));
            if (OffsetAt(before) == OffsetAt(after))
            {
                continue;
            }

            while (after - before > TimeSpan.FromSeconds(1))
            {
                var middle = before.AddSeconds((int)(after - before).TotalSeconds / 2);
                (before, after) = OffsetAt(middle) == OffsetAt(before) ? (middle, after) : (before, middle);
            }

            yield return after;
        }

        TimeSpan OffsetAt(DateTime instant) => rules.LocalTimeOf(instant) - instant;
    }
}
