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
        /// <paramref name="readDeliveryTimeUtc"/> gives one of its two possible UTC instants, returns that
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

            DateTime utc = DateTime.SpecifyKind(delivered.Value, DateTimeKind.Utc);
            foreach (TimeSpan offset in zone.GetAmbiguousTimeOffsets(wallClock))
            {
                if (DateTime.SpecifyKind(wallClock, DateTimeKind.Utc) - offset == utc)
                {
                    return utc.ToLocalTime();
                }
            }

            return receivedLocal;
        }
    }
}
