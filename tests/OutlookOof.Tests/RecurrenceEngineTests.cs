using System;
using System.Collections.Generic;
using OutlookOof.Core.Model;
using OutlookOof.Core.Recurrence;
using OutlookOof.Core.Text;
using Xunit;

namespace OutlookOof.Tests
{
    public class RecurrenceEngineTests
    {
        private static readonly TimeZoneInfo Paris =
            TimeZoneInfo.FindSystemTimeZoneById("Romance Standard Time");

        private static OofRule Once(DateTime start, DateTime end, int priority = 100, bool enabled = true)
        {
            return new OofRule
            {
                Name = "Ponctuel",
                Enabled = enabled,
                Priority = priority,
                InternalMessage = "interne",
                ExternalMessage = "externe",
                Schedule = new ScheduleSpec { Kind = ScheduleKind.Once, Start = start, End = end }
            };
        }

        private static OofRule Weekly(
            DayOfWeek[] days,
            string startTime,
            string endTime,
            int endDayOffset = 0,
            DateTime? validFrom = null,
            DateTime? validTo = null,
            int priority = 100,
            bool enabled = true)
        {
            return new OofRule
            {
                Name = "Hebdo",
                Enabled = enabled,
                Priority = priority,
                InternalMessage = "interne",
                ExternalMessage = "externe",
                Schedule = new ScheduleSpec
                {
                    Kind = ScheduleKind.Weekly,
                    Days = new List<DayOfWeek>(days),
                    StartTime = startTime,
                    EndTime = endTime,
                    EndDayOffset = endDayOffset,
                    ValidFrom = validFrom,
                    ValidTo = validTo
                }
            };
        }

        private static DateTimeOffset Utc(int year, int month, int day, int hour, int minute = 0)
        {
            return new DateTimeOffset(year, month, day, hour, minute, 0, TimeSpan.Zero);
        }

        [Fact]
        public void Once_rule_is_returned_when_it_overlaps_the_window()
        {
            var rule = Once(new DateTime(2026, 12, 24, 12, 0, 0), new DateTime(2026, 12, 24, 18, 0, 0));
            var occs = RecurrenceEngine.Expand(new[] { rule }, Utc(2026, 12, 1, 0, 0), Utc(2027, 1, 1, 0, 0), Paris);

            var occ = Assert.Single(occs);
            // Decembre = heure d'hiver (UTC+1)
            Assert.Equal(Utc(2026, 12, 24, 11, 0), occ.Start);
            Assert.Equal(Utc(2026, 12, 24, 17, 0), occ.End);
        }

        [Fact]
        public void Once_rule_started_before_window_is_kept_if_it_is_still_active()
        {
            var rule = Once(new DateTime(2026, 12, 18, 8, 0, 0), new DateTime(2026, 12, 20, 8, 0, 0));
            var occs = RecurrenceEngine.Expand(new[] { rule }, Utc(2026, 12, 19, 0, 0), Utc(2026, 12, 25, 0, 0), Paris);

            Assert.Single(occs);
        }

        [Fact]
        public void Weekly_thursday_afternoon_uses_winter_offset()
        {
            var rule = Weekly(new[] { DayOfWeek.Thursday }, "13:00", "18:00");
            var occs = RecurrenceEngine.Expand(new[] { rule }, Utc(2026, 12, 17, 0, 0), Utc(2026, 12, 19, 0, 0), Paris);

            var occ = Assert.Single(occs);
            Assert.Equal(new DateTimeOffset(2026, 12, 17, 13, 0, 0, TimeSpan.FromHours(1)), occ.Start);
            Assert.Equal(new DateTimeOffset(2026, 12, 17, 18, 0, 0, TimeSpan.FromHours(1)), occ.End);
            Assert.Equal(Utc(2026, 12, 17, 12, 0), occ.Start);
            Assert.Equal(Utc(2026, 12, 17, 17, 0), occ.End);
        }

        [Fact]
        public void Weekly_rule_uses_summer_offset_in_july()
        {
            var rule = Weekly(new[] { DayOfWeek.Thursday }, "13:00", "18:00");
            var occs = RecurrenceEngine.Expand(new[] { rule }, Utc(2026, 7, 15, 0, 0), Utc(2026, 7, 18, 0, 0), Paris);

            var occ = Assert.Single(occs);
            Assert.Equal(Utc(2026, 7, 16, 11, 0), occ.Start);
            Assert.Equal(Utc(2026, 7, 16, 16, 0), occ.End);
        }

        [Fact]
        public void Weekly_window_ending_before_start_time_spans_midnight()
        {
            var rule = Weekly(new[] { DayOfWeek.Friday }, "22:00", "06:00");
            var occs = RecurrenceEngine.Expand(new[] { rule }, Utc(2026, 12, 17, 0, 0), Utc(2026, 12, 20, 0, 0), Paris);

            var occ = Assert.Single(occs);
            Assert.Equal(Utc(2026, 12, 18, 21, 0), occ.Start); // vendredi 22:00 UTC+1
            Assert.Equal(Utc(2026, 12, 19, 5, 0), occ.End);   // samedi 06:00 UTC+1
        }

        [Fact]
        public void Weekly_window_with_end_day_offset_covers_multiple_days()
        {
            var rule = Weekly(new[] { DayOfWeek.Friday }, "18:00", "09:00", endDayOffset: 3);
            var occs = RecurrenceEngine.Expand(new[] { rule }, Utc(2026, 12, 17, 0, 0), Utc(2026, 12, 25, 0, 0), Paris);

            var occ = Assert.Single(occs);
            Assert.Equal(Utc(2026, 12, 18, 17, 0), occ.Start); // vendredi 18:00
            Assert.Equal(Utc(2026, 12, 21, 8, 0), occ.End);    // lundi 09:00
        }

        [Fact]
        public void Weekly_rule_respects_validity_dates()
        {
            var rule = Weekly(
                new[] { DayOfWeek.Thursday },
                "13:00",
                "18:00",
                validFrom: new DateTime(2026, 12, 10),
                validTo: new DateTime(2026, 12, 17));

            var occs = RecurrenceEngine.Expand(new[] { rule }, Utc(2026, 12, 1, 0, 0), Utc(2026, 12, 31, 0, 0), Paris);

            // Bornes incluses : jeudi 10 et jeudi 17 decembre ; le 24 est exclu.
            Assert.Equal(2, occs.Count);
            Assert.Equal(Utc(2026, 12, 10, 12, 0), occs[0].Start);
            Assert.Equal(Utc(2026, 12, 17, 12, 0), occs[1].Start);
        }

        [Fact]
        public void Disabled_rules_are_ignored()
        {
            var rule = Weekly(new[] { DayOfWeek.Thursday }, "13:00", "18:00", enabled: false);
            var occs = RecurrenceEngine.Expand(new[] { rule }, Utc(2026, 12, 1, 0, 0), Utc(2026, 12, 31, 0, 0), Paris);
            Assert.Empty(occs);
        }

        [Fact]
        public void Invalid_rule_is_skipped_with_a_warning()
        {
            var rule = Weekly(new DayOfWeek[0], "13:00", "18:00");
            var warnings = new List<string>();
            var occs = RecurrenceEngine.Expand(new[] { rule }, Utc(2026, 12, 1, 0, 0), Utc(2026, 12, 31, 0, 0), Paris, warnings: warnings);
            Assert.Empty(occs);
            Assert.Single(warnings);
        }

        [Fact]
        public void Spring_forward_invalid_time_is_shifted_forward()
        {
            // 29/03/2026 : 02:00 -> 03:00 en France ; 02:30 n'existe pas.
            var rule = Once(new DateTime(2026, 3, 29, 2, 30, 0), new DateTime(2026, 3, 29, 5, 0, 0));
            var occs = RecurrenceEngine.Expand(new[] { rule }, Utc(2026, 3, 28, 0, 0), Utc(2026, 3, 30, 0, 0), Paris);

            var occ = Assert.Single(occs);
            Assert.Equal(Utc(2026, 3, 29, 1, 30), occ.Start); // 03:30 CEST = 01:30Z
            Assert.Equal(Utc(2026, 3, 29, 3, 0), occ.End);    // 05:00 CEST = 03:00Z
        }

        [Fact]
        public void Fall_back_ambiguous_time_resolves_to_a_valid_instant()
        {
            // 25/10/2026 : 03:00 -> 02:00 ; 02:30 est ambigu.
            var rule = Once(new DateTime(2026, 10, 25, 2, 30, 0), new DateTime(2026, 10, 25, 5, 0, 0));
            var occs = RecurrenceEngine.Expand(new[] { rule }, Utc(2026, 10, 24, 0, 0), Utc(2026, 10, 26, 0, 0), Paris);

            var occ = Assert.Single(occs);
            // 02:30 local = 02:30 CEST (00:30Z) ou 02:30 CET (01:30Z) selon l'offset retenu.
            Assert.True(occ.Start == Utc(2026, 10, 25, 0, 30) || occ.Start == Utc(2026, 10, 25, 1, 30));
            Assert.Equal(Utc(2026, 10, 25, 4, 0), occ.End);    // 05:00 CET  = 04:00Z
            Assert.True(occ.Duration > TimeSpan.FromHours(2));
        }

        [Fact]
        public void FindActive_picks_the_highest_priority_rule()
        {
            var low = Once(new DateTime(2026, 12, 18, 8, 0, 0), new DateTime(2026, 12, 18, 20, 0, 0), priority: 10);
            var high = Once(new DateTime(2026, 12, 18, 12, 0, 0), new DateTime(2026, 12, 18, 14, 0, 0), priority: 50);
            var occs = RecurrenceEngine.Expand(new[] { low, high }, Utc(2026, 12, 18, 0, 0), Utc(2026, 12, 19, 0, 0), Paris);

            var active = RecurrenceEngine.FindActive(occs, Utc(2026, 12, 18, 11, 30)); // 12:30 local
            Assert.NotNull(active);
            Assert.Equal(50, active.Rule.Priority);

            // Apres la fin de la regle haute priorite, la regle basse reste active.
            var stillActive = RecurrenceEngine.FindActive(occs, Utc(2026, 12, 18, 13, 30));
            Assert.NotNull(stillActive);
            Assert.Equal(10, stillActive.Rule.Priority);
        }

        [Fact]
        public void FindNext_returns_the_earliest_upcoming_occurrence()
        {
            var thursday = Weekly(new[] { DayOfWeek.Thursday }, "13:00", "18:00");
            var occs = RecurrenceEngine.Expand(new[] { thursday }, Utc(2026, 12, 17, 0, 0), Utc(2026, 12, 31, 0, 0), Paris);

            Assert.Equal(2, occs.Count);
            var next = RecurrenceEngine.FindNext(occs, Utc(2026, 12, 17, 18, 0));
            Assert.Equal(Utc(2026, 12, 24, 12, 0), next.Start);
        }

        [Fact]
        public void Expand_sorts_by_start_then_priority_and_honours_max_count()
        {
            var a = Once(new DateTime(2026, 12, 18, 9, 0, 0), new DateTime(2026, 12, 18, 10, 0, 0), priority: 5);
            var b = Once(new DateTime(2026, 12, 18, 9, 0, 0), new DateTime(2026, 12, 18, 10, 0, 0), priority: 9);
            var c = Once(new DateTime(2026, 12, 17, 9, 0, 0), new DateTime(2026, 12, 17, 10, 0, 0), priority: 1);

            var occs = RecurrenceEngine.Expand(new[] { a, b, c }, Utc(2026, 12, 1, 0, 0), Utc(2026, 12, 31, 0, 0), Paris);
            Assert.Equal(3, occs.Count);
            Assert.Equal(1, occs[0].Rule.Priority);
            Assert.Equal(9, occs[1].Rule.Priority);
            Assert.Equal(5, occs[2].Rule.Priority);

            var limited = RecurrenceEngine.Expand(new[] { a, b, c }, Utc(2026, 12, 1, 0, 0), Utc(2026, 12, 31, 0, 0), Paris, maxCount: 2);
            Assert.Equal(2, limited.Count);
        }

        [Fact]
        public void ScheduleText_describes_weekly_and_once_rules()
        {
            var weekly = Weekly(new[] { DayOfWeek.Thursday }, "13:00", "18:00");
            Assert.Equal("Chaque jeudi 13:00 - 18:00", ScheduleText.Describe(weekly));

            var weekdays = Weekly(
                new[] { DayOfWeek.Monday, DayOfWeek.Tuesday, DayOfWeek.Wednesday, DayOfWeek.Thursday, DayOfWeek.Friday },
                "09:00", "18:00");
            Assert.Equal("Chaque du lundi au vendredi 09:00 - 18:00", ScheduleText.Describe(weekdays));

            var overnight = Weekly(new[] { DayOfWeek.Friday }, "22:00", "06:00");
            Assert.Equal("Chaque vendredi 22:00 - 06:00 (lendemain)", ScheduleText.Describe(overnight));

            var once = Once(new DateTime(2026, 12, 24, 12, 0, 0), new DateTime(2026, 12, 26, 9, 0, 0));
            Assert.Contains("24/12/2026 12:00", ScheduleText.Describe(once));
        }
    }
}
