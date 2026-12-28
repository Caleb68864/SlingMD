using System;

namespace SlingMD.Outlook.Services.Formatting
{
    /// <summary>
    /// Outlook's <c>ReceivedTime</c> is local wall-clock time with no zone. In the hour that repeats when
    /// daylight saving ends, .NET reads such a time as standard time, so mail from the first pass
    /// through that hour gets a UTC value an hour late. The message's delivery time (an exact UTC
    /// instant) says which pass it was.
    /// </summary>
    internal static class ReceivedTimeResolver
    {
        /// <summary>
        /// Returns <paramref name="receivedLocal"/> unchanged unless it falls in the repeated hour; then, if
        /// <paramref name="readDeliveryTimeUtc"/> gives an instant within a minute of one of its two possible UTC instants, returns that
        /// instant as a local time that remembers which pass it was (so <c>ToUniversalTime()</c> is exact).
        /// A value that matches neither (for example a time Outlook returned in local time) is ignored.
        /// </summary>
        public static DateTime Resolve(DateTime receivedLocal, Func<DateTime?> readDeliveryTimeUtc)
        {
            TimeZoneInfo zone = TimeZoneInfo.Local;
            DateTime wallClock = DateTime.SpecifyKind(receivedLocal, DateTimeKind.Unspecified);
            if (receivedLocal.Kind == DateTimeKind.Utc || !zone.IsAmbiguousTime(wallClock))
            {
                return receivedLocal;
            }

            DateTime? delivered;
            try
            {
                delivered = readDeliveryTimeUtc == null ? null : readDeliveryTimeUtc();
            }
            catch (Exception)
            {
                return receivedLocal;
            }

            if (!delivered.HasValue)
            {
                return receivedLocal;
            }

            // ReceivedTime is often rounded to the minute while the delivery time is exact, so take the
            // candidate instant within a minute of it, never one further away.
            DateTime delivery = DateTime.SpecifyKind(delivered.Value, DateTimeKind.Utc);
            DateTime best = default(DateTime);
            TimeSpan bestGap = TimeSpan.FromMinutes(1);
            bool found = false;
            foreach (TimeSpan offset in zone.GetAmbiguousTimeOffsets(wallClock))
            {
                DateTime candidate = DateTime.SpecifyKind(wallClock, DateTimeKind.Utc) - offset;
                TimeSpan gap = (delivery - candidate).Duration();
                if (gap < bestGap || (!found && gap <= bestGap))
                {
                    best = delivery;
                    bestGap = gap;
                    found = true;
                }
            }

            if (found)
            {
                return best.ToLocalTime();
            }

            return receivedLocal;
        }
    }
}
