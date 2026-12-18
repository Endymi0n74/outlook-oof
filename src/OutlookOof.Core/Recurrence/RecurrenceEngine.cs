using System;
using System.Collections.Generic;
using OutlookOof.Core.Model;

namespace OutlookOof.Core.Recurrence
{
    /// <summary>
    /// Developpe les regles en occurrences concretes sur une fenetre donnee.
    /// Aucune dependance a Exchange : testable hors ligne.
    /// </summary>
    public static class RecurrenceEngine
    {
        private const int MaxWeeklyLookBackDays = 8;

        public static IReadOnlyList<Occurrence> Expand(
            IEnumerable<OofRule> rules,
            DateTimeOffset from,
            DateTimeOffset to,
            TimeZoneInfo timeZone,
            int maxCount = 500,
            IList<string> warnings = null)
        {
            var result = new List<Occurrence>();
            if (rules == null || to <= from) return result;
            if (timeZone == null) throw new ArgumentNullException(nameof(timeZone));
            if (maxCount <= 0) maxCount = 500;

            foreach (var rule in rules)
            {
                if (rule == null || !rule.Enabled) continue;

                var errors = RuleValidator.Validate(rule);
                if (errors.Count > 0)
                {
                    warnings?.Add("Regle « " + (rule.Name ?? "(sans nom)") + " » ignoree : " + string.Join("; ", errors));
                    continue;
                }

                if (rule.Schedule.Kind == ScheduleKind.Once)
                {
                    AddOnce(rule, from, to, timeZone, result);
                }
                else
                {
                    AddWeekly(rule, from, to, timeZone, result);
                }

                if (result.Count >= maxCount * 2) break;
            }

            result.Sort(CompareOccurrences);
            if (result.Count > maxCount) result.RemoveRange(maxCount, result.Count - maxCount);
            return result;
        }

        public static Occurrence FindActive(IReadOnlyList<Occurrence> occurrences, DateTimeOffset now)
        {
            Occurrence best = null;
            if (occurrences == null) return null;

            foreach (var occ in occurrences)
            {
                if (!occ.IsActiveAt(now)) continue;
                if (best == null ||
                    occ.Rule.Priority > best.Rule.Priority ||
                    (occ.Rule.Priority == best.Rule.Priority && occ.Start < best.Start))
                {
                    best = occ;
                }
            }

            return best;
        }

        public static Occurrence FindNext(IReadOnlyList<Occurrence> occurrences, DateTimeOffset now)
        {
            Occurrence best = null;
            if (occurrences == null) return null;

            foreach (var occ in occurrences)
            {
                if (occ.Start <= now) continue;
                if (best == null ||
                    occ.Start < best.Start ||
                    (occ.Start == best.Start && occ.Rule.Priority > best.Rule.Priority))
                {
                    best = occ;
                }
            }

            return best;
        }

        /// <summary>
        /// Convertit une heure murale locale en instant absolu. Les heures inexistantes
        /// (passage a l'heure d'ete) sont decalees d'une heure ; les heures ambigues
        /// prennent l'offset standard.
        /// </summary>
        public static DateTimeOffset ToOffset(DateTime localWallTime, TimeZoneInfo timeZone)
        {
            var wall = DateTime.SpecifyKind(localWallTime, DateTimeKind.Unspecified);
            if (timeZone.IsInvalidTime(wall))
            {
                wall = wall.AddHours(1);
            }

            return new DateTimeOffset(wall, timeZone.GetUtcOffset(wall));
        }

        private static void AddOnce(OofRule rule, DateTimeOffset from, DateTimeOffset to, TimeZoneInfo tz, List<Occurrence> target)
        {
            var start = ToOffset(rule.Schedule.Start.Value, tz);
            var end = ToOffset(rule.Schedule.End.Value, tz);
            if (end <= start) return;
            if (end <= from || start >= to) return;
            target.Add(new Occurrence(rule, start, end));
        }

        private static void AddWeekly(OofRule rule, DateTimeOffset from, DateTimeOffset to, TimeZoneInfo tz, List<Occurrence> target)
        {
            if (!RuleValidator.TryParseTime(rule.Schedule.StartTime, out var startTime)) return;
            if (!RuleValidator.TryParseTime(rule.Schedule.EndTime, out var endTime)) return;

            var endDayOffset = rule.Schedule.EndDayOffset;
            if (endDayOffset == 0 && endTime <= startTime) endDayOffset = 1;

            var fromLocalDate = TimeZoneInfo.ConvertTime(from, tz).Date.AddDays(-MaxWeeklyLookBackDays);
            var toLocalDate = TimeZoneInfo.ConvertTime(to, tz).Date.AddDays(1);

            if (rule.Schedule.ValidFrom.HasValue && rule.Schedule.ValidFrom.Value.Date > fromLocalDate)
            {
                fromLocalDate = rule.Schedule.ValidFrom.Value.Date;
            }

            if (rule.Schedule.ValidTo.HasValue && rule.Schedule.ValidTo.Value.Date < toLocalDate)
            {
                toLocalDate = rule.Schedule.ValidTo.Value.Date;
            }

            for (var date = fromLocalDate; date <= toLocalDate; date = date.AddDays(1))
            {
                if (rule.Schedule.Days == null || !rule.Schedule.Days.Contains(date.DayOfWeek)) continue;
                if (rule.Schedule.ValidFrom.HasValue && date < rule.Schedule.ValidFrom.Value.Date) continue;
                if (rule.Schedule.ValidTo.HasValue && date > rule.Schedule.ValidTo.Value.Date) continue;

                var startWall = date + startTime;
                var endWall = date.AddDays(endDayOffset) + endTime;
                var start = ToOffset(startWall, tz);
                var end = ToOffset(endWall, tz);

                if (end <= start) continue;
                if (end <= from || start >= to) continue;

                target.Add(new Occurrence(rule, start, end));
            }
        }

        private static int CompareOccurrences(Occurrence a, Occurrence b)
        {
            var byStart = a.Start.CompareTo(b.Start);
            if (byStart != 0) return byStart;
            var byPriority = b.Rule.Priority.CompareTo(a.Rule.Priority);
            if (byPriority != 0) return byPriority;
            return a.End.CompareTo(b.End);
        }
    }
}
