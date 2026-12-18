using System;
using System.Collections.Generic;
using System.Globalization;
using OutlookOof.Core.Model;
using OutlookOof.Core.Recurrence;
using OutlookOof.Core.Reporting;
using OutlookOof.Core.Storage;
using OutlookOof.Core.Text;
using OutlookOof.Scheduler.Apply;
using OutlookOof.Scheduler.Ews;
using OutlookOof.Scheduler.Logging;

namespace OutlookOof.Scheduler.Reporting
{
    public static class StatusBuilder
    {
        public static StatusReport Build(AppSettings settings, SchedulerState state, EwsOofClient client, ILog log, bool includeExchange)
        {
            var now = DateTimeOffset.UtcNow;
            var timeZone = TimeZones.Resolve(settings.TimeZoneId, log);
            var culture = SafeCulture(settings.Culture);

            var report = new StatusReport
            {
                Ok = true,
                Home = AppPaths.Root,
                GeneratedAtUtc = now.UtcDateTime.ToString("o"),
                SmtpAddress = settings.SmtpAddress ?? "",
                EwsUrl = settings.EwsUrl ?? "",
                Configured = !string.IsNullOrWhiteSpace(settings.SmtpAddress),
                LastRun = state.LastRun,
                ManualOverride = state.ManualOverride != null
            };

            if (state.ManualOverride != null)
            {
                report.Warning = state.ManualOverride.Detail;
            }

            var rules = RulesStore.Load().Rules;
            foreach (var rule in rules)
            {
                if (rule == null) continue;
                report.Rules.Add(new RuleSummary
                {
                    Id = rule.Id,
                    Name = rule.Name,
                    Enabled = rule.Enabled,
                    Priority = rule.Priority,
                    ScheduleText = ScheduleText.Describe(rule)
                });
            }

            var warnings = new List<string>();
            var occurrences = RecurrenceEngine.Expand(
                rules,
                now.AddDays(-8),
                now.AddDays(Math.Max(1, settings.HorizonDays)),
                timeZone,
                Math.Max(1, settings.MaxOccurrences),
                warnings);

            if (warnings.Count > 0 && report.Warning == null)
            {
                report.Warning = warnings[0];
            }

            foreach (var occurrence in occurrences)
            {
                if (occurrence.End <= now) continue;
                report.Occurrences.Add(new OccurrenceSummary
                {
                    RuleId = occurrence.Rule.Id,
                    RuleName = occurrence.Rule.Name,
                    StartUtc = occurrence.Start.UtcDateTime.ToString("o"),
                    EndUtc = occurrence.End.UtcDateTime.ToString("o"),
                    StartLocal = TimeZoneInfo.ConvertTime(occurrence.Start, timeZone).ToString("yyyy-MM-dd HH:mm", culture),
                    EndLocal = TimeZoneInfo.ConvertTime(occurrence.End, timeZone).ToString("yyyy-MM-dd HH:mm", culture)
                });
                if (report.Occurrences.Count >= 10) break;
            }

            if (!report.Configured)
            {
                report.Exchange = new ExchangeStatus
                {
                    Reachable = false,
                    Error = "Adresse SMTP non configuree (ouvrez Parametres)"
                };
            }
            else if (includeExchange && client != null)
            {
                try
                {
                    var oof = client.GetOof();
                    report.EwsUrl = client.EwsUrl;
                    report.Exchange = new ExchangeStatus
                    {
                        Reachable = true,
                        State = oof.State,
                        StartUtc = oof.StartUtc.HasValue ? oof.StartUtc.Value.ToString("o") : null,
                        EndUtc = oof.EndUtc.HasValue ? oof.EndUtc.Value.ToString("o") : null,
                        InternalMessage = oof.InternalMessage,
                        ExternalMessage = oof.ExternalMessage,
                        Audience = EwsXml.ToApiAudience(oof.Audience),
                        OwnedByUs = OofComparer.IsOurs(oof, state.LastApplied)
                    };
                }
                catch (Exception ex)
                {
                    report.Exchange = new ExchangeStatus { Reachable = false, Error = ex.Message };
                    log?.Warn("Etat Exchange indisponible : " + ex.Message);
                }
            }
            else
            {
                report.Exchange = new ExchangeStatus { Reachable = false, Error = "Mode hors ligne" };
            }

            return report;
        }

        private static CultureInfo SafeCulture(string name)
        {
            try
            {
                return string.IsNullOrWhiteSpace(name) ? CultureInfo.GetCultureInfo("fr-FR") : CultureInfo.GetCultureInfo(name.Trim());
            }
            catch (CultureNotFoundException)
            {
                return CultureInfo.GetCultureInfo("fr-FR");
            }
        }
    }
}
