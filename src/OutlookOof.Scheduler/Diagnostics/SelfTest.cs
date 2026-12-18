using System;
using System.Collections.Generic;
using OutlookOof.Core.Model;
using OutlookOof.Core.Recurrence;
using OutlookOof.Scheduler.Reporting;

namespace OutlookOof.Scheduler.Diagnostics
{
    /// <summary>
    /// Verifications rapides embarquees (sans Exchange) pour valider le binaire sur le PC cible.
    /// </summary>
    public static class SelfTest
    {
        public static SelfTestReport Run()
        {
            var report = new SelfTestReport();
            var tz = TimeZoneInfo.FindSystemTimeZoneById("Romance Standard Time");

            var weeklyRule = new OofRule
            {
                Name = "Jeudi apres-midi",
                InternalMessage = "Je suis absent jusqu'au {end}.",
                ExternalMessage = "I am out until {endDate} {endTime}.",
                Schedule = new ScheduleSpec
                {
                    Kind = ScheduleKind.Weekly,
                    Days = new List<DayOfWeek> { DayOfWeek.Thursday },
                    StartTime = "13:00",
                    EndTime = "18:00"
                }
            };

            var winter = RecurrenceEngine.Expand(
                new[] { weeklyRule },
                new DateTimeOffset(2026, 12, 17, 0, 0, 0, TimeSpan.Zero),
                new DateTimeOffset(2026, 12, 19, 0, 0, 0, TimeSpan.Zero),
                tz);

            Check(report, "Hebdomadaire jeudi hiver (13:00-18:00 -> 12:00-17:00Z)",
                winter.Count == 1 &&
                winter[0].Start == new DateTimeOffset(2026, 12, 17, 12, 0, 0, TimeSpan.Zero) &&
                winter[0].End == new DateTimeOffset(2026, 12, 17, 17, 0, 0, TimeSpan.Zero));

            var summer = RecurrenceEngine.Expand(
                new[] { weeklyRule },
                new DateTimeOffset(2026, 7, 15, 0, 0, 0, TimeSpan.Zero),
                new DateTimeOffset(2026, 7, 18, 0, 0, 0, TimeSpan.Zero),
                tz);

            Check(report, "Hebdomadaire jeudi ete (13:00-18:00 -> 11:00-16:00Z)",
                summer.Count == 1 &&
                summer[0].Start == new DateTimeOffset(2026, 7, 16, 11, 0, 0, TimeSpan.Zero) &&
                summer[0].End == new DateTimeOffset(2026, 7, 16, 16, 0, 0, TimeSpan.Zero));

            var nightRule = new OofRule
            {
                Name = "Nuit",
                InternalMessage = "i",
                ExternalMessage = "e",
                Schedule = new ScheduleSpec
                {
                    Kind = ScheduleKind.Weekly,
                    Days = new List<DayOfWeek> { DayOfWeek.Friday },
                    StartTime = "22:00",
                    EndTime = "06:00"
                }
            };
            var night = RecurrenceEngine.Expand(
                new[] { nightRule },
                new DateTimeOffset(2026, 12, 18, 0, 0, 0, TimeSpan.Zero),
                new DateTimeOffset(2026, 12, 20, 0, 0, 0, TimeSpan.Zero),
                tz);

            Check(report, "Plage de nuit (vendredi 22:00 -> samedi 06:00)",
                night.Count == 1 &&
                night[0].Start == new DateTimeOffset(2026, 12, 18, 21, 0, 0, TimeSpan.Zero) &&
                night[0].End == new DateTimeOffset(2026, 12, 19, 5, 0, 0, TimeSpan.Zero));

            var low = new OofRule
            {
                Name = "Basse",
                Priority = 10,
                Enabled = true,
                InternalMessage = "i",
                ExternalMessage = "e",
                Schedule = new ScheduleSpec { Kind = ScheduleKind.Once, Start = new DateTime(2026, 12, 18, 8, 0, 0), End = new DateTime(2026, 12, 18, 20, 0, 0) }
            };
            var high = new OofRule
            {
                Name = "Haute",
                Priority = 50,
                Enabled = true,
                InternalMessage = "i",
                ExternalMessage = "e",
                Schedule = new ScheduleSpec { Kind = ScheduleKind.Once, Start = new DateTime(2026, 12, 18, 12, 0, 0), End = new DateTime(2026, 12, 18, 14, 0, 0) }
            };
            var overlapping = RecurrenceEngine.Expand(
                new[] { low, high },
                new DateTimeOffset(2026, 12, 18, 0, 0, 0, TimeSpan.Zero),
                new DateTimeOffset(2026, 12, 19, 0, 0, 0, TimeSpan.Zero),
                tz);
            var active = RecurrenceEngine.FindActive(overlapping, new DateTimeOffset(2026, 12, 18, 11, 30, 0, TimeSpan.Zero));

            Check(report, "Chevauchement : priorite la plus haute gagne",
                active != null && active.Rule.Priority == 50);

            var formatted = OutlookOof.Core.Text.MessageFormatter.Format(
                weeklyRule.InternalMessage,
                winter[0],
                tz,
                System.Globalization.CultureInfo.GetCultureInfo("fr-FR"));
            Check(report, "Remplacement des jetons {end}",
                formatted.Contains("17 décembre 2026 18:00"));

            report.Ok = true;
            foreach (var check in report.Checks)
            {
                if (!check.Passed) report.Ok = false;
            }

            return report;
        }

        private static void Check(SelfTestReport report, string name, bool passed)
        {
            report.Checks.Add(new SelfTestCheck { Name = name, Passed = passed });
        }
    }
}
