using System;
using System.Collections.Generic;
using System.Globalization;

namespace OutlookOof.Core.Model
{
    public static class RuleValidator
    {
        public static List<string> Validate(OofRule rule)
        {
            var errors = new List<string>();
            if (rule == null)
            {
                errors.Add("regle nulle");
                return errors;
            }

            if (string.IsNullOrWhiteSpace(rule.Name))
            {
                errors.Add("nom vide");
            }

            if (string.IsNullOrWhiteSpace(rule.InternalMessage))
            {
                errors.Add("message interne vide");
            }

            if (string.IsNullOrWhiteSpace(rule.ExternalMessage))
            {
                errors.Add("message externe vide");
            }

            if (rule.Priority < 0 || rule.Priority > 10000)
            {
                errors.Add("priorite hors bornes (0-10000)");
            }

            var schedule = rule.Schedule;
            if (schedule == null)
            {
                errors.Add("planning manquant");
                return errors;
            }

            if (schedule.Kind == ScheduleKind.Once)
            {
                if (!schedule.Start.HasValue) errors.Add("date de debut manquante");
                if (!schedule.End.HasValue) errors.Add("date de fin manquante");
                if (schedule.Start.HasValue && schedule.End.HasValue && schedule.End.Value <= schedule.Start.Value)
                {
                    errors.Add("la fin doit etre posterieure au debut");
                }
            }
            else
            {
                if (schedule.Days == null || schedule.Days.Count == 0)
                {
                    errors.Add("aucun jour selectionne");
                }

                if (!TryParseTime(schedule.StartTime, out _))
                {
                    errors.Add("heure de debut invalide (format HH:mm)");
                }

                if (!TryParseTime(schedule.EndTime, out _))
                {
                    errors.Add("heure de fin invalide (format HH:mm)");
                }

                if (schedule.EndDayOffset < 0 || schedule.EndDayOffset > 7)
                {
                    errors.Add("decalage de fin hors bornes (0-7)");
                }

                if (schedule.ValidFrom.HasValue && schedule.ValidTo.HasValue &&
                    schedule.ValidTo.Value.Date < schedule.ValidFrom.Value.Date)
                {
                    errors.Add("periode de validite incoherente");
                }
            }

            return errors;
        }

        public static bool TryParseTime(string text, out TimeSpan value)
        {
            value = TimeSpan.Zero;
            if (string.IsNullOrWhiteSpace(text)) return false;

            var formats = new[]
            {
                "h\\:mm", "hh\\:mm", "h\\:mm\\:ss", "hh\\:mm\\:ss",
                "h'h'mm", "hh'h'mm"
            };

            if (!TimeSpan.TryParseExact(text.Trim(), formats, CultureInfo.InvariantCulture, out value))
            {
                return false;
            }

            return value >= TimeSpan.Zero && value < TimeSpan.FromDays(1);
        }
    }
}
