using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;
using OutlookOof.Core.Model;

namespace OutlookOof.Core.Text
{
    public static class ScheduleText
    {
        private static readonly string[] FrenchDays =
        {
            "dimanche", "lundi", "mardi", "mercredi", "jeudi", "vendredi", "samedi"
        };

        public static string Describe(OofRule rule)
        {
            if (rule == null || rule.Schedule == null) return "(planning absent)";
            var s = rule.Schedule;

            if (s.Kind == ScheduleKind.Once)
            {
                if (!s.Start.HasValue || !s.End.HasValue) return "(dates incompletes)";
                return "Du " + s.Start.Value.ToString("ddd dd/MM/yyyy HH:mm", CultureInfo.GetCultureInfo("fr-FR")) +
                       " au " + s.End.Value.ToString("ddd dd/MM/yyyy HH:mm", CultureInfo.GetCultureInfo("fr-FR"));
            }

            var text = new StringBuilder();
            text.Append("Chaque ").Append(DescribeDays(s.Days));
            text.Append(' ').Append(s.StartTime).Append(" - ").Append(s.EndTime);

            if (s.EndDayOffset > 0)
            {
                text.Append(" (+").Append(s.EndDayOffset).Append(" j)");
            }
            else if (RuleValidator.TryParseTime(s.StartTime, out var start) &&
                     RuleValidator.TryParseTime(s.EndTime, out var end) && end <= start)
            {
                text.Append(" (lendemain)");
            }

            if (s.ValidFrom.HasValue || s.ValidTo.HasValue)
            {
                text.Append(" [");
                text.Append(s.ValidFrom.HasValue ? s.ValidFrom.Value.ToString("dd/MM/yyyy") : "...");
                text.Append(" -> ");
                text.Append(s.ValidTo.HasValue ? s.ValidTo.Value.ToString("dd/MM/yyyy") : "...");
                text.Append(']');
            }

            return text.ToString();
        }

        public static string DescribeDays(IList<DayOfWeek> days)
        {
            if (days == null || days.Count == 0) return "(aucun jour)";
            if (days.Count == 7) return "jour";

            var sorted = new List<DayOfWeek>(days);
            sorted.Sort();
            if (sorted.Count == 5 &&
                sorted.Contains(DayOfWeek.Monday) && sorted.Contains(DayOfWeek.Tuesday) &&
                sorted.Contains(DayOfWeek.Wednesday) && sorted.Contains(DayOfWeek.Thursday) &&
                sorted.Contains(DayOfWeek.Friday))
            {
                return "du lundi au vendredi";
            }

            var names = new List<string>();
            foreach (var day in sorted)
            {
                names.Add(FrenchDays[(int)day]);
            }

            return string.Join(", ", names);
        }
    }
}
