using System;
using System.Globalization;
using System.Threading;
using SlingMD.Outlook.Services.Formatting;
using Xunit;

namespace SlingMD.Tests.Services.Formatting
{
    public class DateFormatterTests
    {
        private readonly DateFormatter _formatter = new DateFormatter();
        private static readonly DateTime SampleDate = new DateTime(2026, 4, 21, 14, 5, 9);

        [Fact]
        public void FormatUtc_LocalAndUtcRepresentationsKeepTheSameInstant()
        {
            DateTime utc = new DateTime(2026, 11, 1, 7, 30, 0, DateTimeKind.Utc);
            Assert.Equal("2026-11-01T07:30:00Z", _formatter.FormatUtc(utc));
            Assert.Equal("2026-11-01T07:30:00Z", _formatter.FormatUtc(utc.ToLocalTime()));
        }

        /// <summary>A wall-clock time that happens twice in the local zone this year, or null (UTC machines).</summary>
        private static DateTime? FindRepeatedLocalTime()
        {
            for (DateTime t = new DateTime(2026, 1, 1, 0, 30, 0); t.Year == 2026; t = t.AddHours(1))
            {
                if (TimeZoneInfo.Local.IsAmbiguousTime(t))
                {
                    return t;
                }
            }

            return null;
        }

        [Fact]
        public void ReceivedTimeResolver_RepeatedHour_UsesTheDeliveryTimeToTellTheTwoPassesApart()
        {
            DateTime? wall = FindRepeatedLocalTime();
            if (!wall.HasValue)
            {
                return; // this machine's zone has no daylight saving; run under TZ=America/Chicago
            }

            TimeSpan[] offsets = TimeZoneInfo.Local.GetAmbiguousTimeOffsets(wall.Value);
            DateTime firstPass = DateTime.SpecifyKind(wall.Value - Max(offsets), DateTimeKind.Utc);
            DateTime secondPass = DateTime.SpecifyKind(wall.Value - Min(offsets), DateTimeKind.Utc);

            DateTime resolvedFirst = ReceivedTimeResolver.Resolve(wall.Value, () => firstPass);
            DateTime resolvedSecond = ReceivedTimeResolver.Resolve(wall.Value, () => secondPass);

            Assert.Equal(_formatter.FormatUtc(firstPass), _formatter.FormatUtc(resolvedFirst));
            Assert.Equal(_formatter.FormatUtc(secondPass), _formatter.FormatUtc(resolvedSecond));
            // Without the delivery time the first pass is read an hour late: the bug being fixed.
            Assert.NotEqual(_formatter.FormatUtc(firstPass), _formatter.FormatUtc(wall.Value));
        }

        [Fact]
        public void ReceivedTimeResolver_DeliveryTimeRoundedToTheMinute_StillPicksTheRightPass()
        {
            DateTime? wall = FindRepeatedLocalTime();
            if (!wall.HasValue)
            {
                return;
            }

            TimeSpan[] offsets = TimeZoneInfo.Local.GetAmbiguousTimeOffsets(wall.Value);
            DateTime firstPass = DateTime.SpecifyKind(wall.Value - Max(offsets), DateTimeKind.Utc);
            DateTime resolved = ReceivedTimeResolver.Resolve(wall.Value, () => firstPass.AddSeconds(40));
            Assert.Equal(_formatter.FormatUtc(firstPass.AddSeconds(40)), _formatter.FormatUtc(resolved));
            Assert.True(resolved.ToUniversalTime() < firstPass.AddMinutes(30), "resolved to the later pass");
        }

        [Fact]
        public void ReceivedTimeResolver_UnusableDeliveryTime_LeavesTheTimeAlone()
        {
            DateTime? wall = FindRepeatedLocalTime();
            if (!wall.HasValue)
            {
                return;
            }

            Assert.Equal(wall.Value, ReceivedTimeResolver.Resolve(wall.Value, () => wall.Value));
            Assert.Equal(wall.Value, ReceivedTimeResolver.Resolve(wall.Value, () => null));
            Assert.Equal(wall.Value, ReceivedTimeResolver.Resolve(wall.Value, () => { throw new InvalidOperationException(); }));
        }

        [Fact]
        public void ReceivedTimeResolver_OrdinaryTime_NeverReadsTheDeliveryTime()
        {
            DateTime ordinary = new DateTime(2026, 7, 4, 12, 0, 0);
            Assert.Equal(ordinary, ReceivedTimeResolver.Resolve(ordinary, () => { throw new InvalidOperationException(); }));
        }

        private static TimeSpan Max(TimeSpan[] values) { TimeSpan m = values[0]; foreach (TimeSpan v in values) if (v > m) m = v; return m; }
        private static TimeSpan Min(TimeSpan[] values) { TimeSpan m = values[0]; foreach (TimeSpan v in values) if (v < m) m = v; return m; }

        [Fact]
        public void Format_DateOnly_RendersIsoDate()
        {
            Assert.Equal("2026-04-21", _formatter.Format(SampleDate, "yyyy-MM-dd"));
        }

        [Fact]
        public void Format_DateAndTime_RendersFullTimestamp()
        {
            Assert.Equal("2026-04-21 14:05:09", _formatter.Format(SampleDate, "yyyy-MM-dd HH:mm:ss"));
        }

        [Fact]
        public void Format_UsesInvariantCulture_NotCurrent()
        {
            CultureInfo previous = Thread.CurrentThread.CurrentCulture;
            try
            {
                // de-DE would render the month name differently; invariant culture should win.
                Thread.CurrentThread.CurrentCulture = new CultureInfo("de-DE");
                Assert.Equal("April", _formatter.Format(SampleDate, "MMMM"));
            }
            finally
            {
                Thread.CurrentThread.CurrentCulture = previous;
            }
        }

        [Fact]
        public void Format_InvalidFormatString_ThrowsFormatException()
        {
            // A single backslash with nothing to escape is invalid.
            Assert.Throws<FormatException>(() => _formatter.Format(SampleDate, "\\"));
        }

        [Fact]
        public void FormatOrDefault_ValidFormat_ReturnsFormattedDate()
        {
            Assert.Equal("2026-04-21", _formatter.FormatOrDefault(SampleDate, "yyyy-MM-dd", "fallback"));
        }

        [Fact]
        public void FormatOrDefault_NullFormat_ReturnsFallback()
        {
            Assert.Equal("FB", _formatter.FormatOrDefault(SampleDate, null, "FB"));
        }

        [Fact]
        public void FormatOrDefault_EmptyFormat_ReturnsFallback()
        {
            Assert.Equal("FB", _formatter.FormatOrDefault(SampleDate, string.Empty, "FB"));
        }

        [Fact]
        public void FormatOrDefault_InvalidFormat_ReturnsFallback()
        {
            // Single backslash is invalid as a format specifier.
            Assert.Equal("FB", _formatter.FormatOrDefault(SampleDate, "\\", "FB"));
        }
    }
}
