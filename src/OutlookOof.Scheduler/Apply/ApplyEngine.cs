using System;
using System.Collections.Generic;
using System.Globalization;
using OutlookOof.Core.Model;
using OutlookOof.Core.Recurrence;
using OutlookOof.Core.Security;
using OutlookOof.Core.Storage;
using OutlookOof.Core.Text;
using OutlookOof.Scheduler.Ews;
using OutlookOof.Scheduler.Logging;

namespace OutlookOof.Scheduler.Apply
{
    public sealed class ApplyOutcome
    {
        public string Result { get; set; }
        public int ExitCode { get; set; }
        public string Detail { get; set; }
        public string RuleId { get; set; }
        public string RuleName { get; set; }
        public string StartUtc { get; set; }
        public string EndUtc { get; set; }
        public string InternalMessage { get; set; }
        public string ExternalMessage { get; set; }
        public string Audience { get; set; }
    }

    /// <summary>
    /// Calcule l'occurrence a appliquer et la programme dans Exchange en mode Scheduled.
    /// Exchange ne gere qu'une seule fenetre a la fois : on programme la prochaine
    /// (ou celle en cours). Securite : une absence modifiee manuellement n'est pas ecrasee.
    /// </summary>
    public sealed class ApplyEngine
    {
        private readonly AppSettings _settings;
        private readonly SchedulerState _state;
        private readonly EwsOofClient _client;
        private readonly ILog _log;
        private readonly TimeZoneInfo _timeZone;
        private readonly CultureInfo _culture;

        public ApplyEngine(AppSettings settings, SchedulerState state, EwsOofClient client, ILog log)
        {
            _settings = settings ?? throw new ArgumentNullException(nameof(settings));
            _state = state ?? throw new ArgumentNullException(nameof(state));
            _client = client ?? throw new ArgumentNullException(nameof(client));
            _log = log;
            _timeZone = TimeZones.Resolve(settings.TimeZoneId, log);
            _culture = ResolveCulture(settings.Culture);
        }

        public ApplyOutcome Run(bool dryRun, bool force)
        {
            try
            {
                return RunCore(dryRun, force);
            }
            catch (EwsException ex)
            {
                _state.LastRun = new LastRunInfo
                {
                    AtUtc = DateTime.UtcNow.ToString("o"),
                    Result = "error",
                    Detail = ex.Message
                };
                if (!dryRun) TrySave();
                throw;
            }
        }

        private ApplyOutcome RunCore(bool dryRun, bool force)
        {
            var now = DateTimeOffset.UtcNow;
            var horizon = Math.Max(1, _settings.HorizonDays);
            var rules = RulesStore.Load().Rules;
            var warnings = new List<string>();
            var occurrences = RecurrenceEngine.Expand(
                rules,
                now.AddDays(-8),
                now.AddDays(horizon),
                _timeZone,
                Math.Max(1, _settings.MaxOccurrences),
                warnings);

            foreach (var warning in warnings) _log?.Warn(warning);

            var active = RecurrenceEngine.FindActive(occurrences, now);
            var next = RecurrenceEngine.FindNext(occurrences, now);
            var target = active ?? next;

            if (target == null)
            {
                return HandleNothing(now, dryRun);
            }

            var internalMessage = MessageFormatter.Format(target.Rule.InternalMessage, target, _timeZone, _culture);
            var externalMessage = MessageFormatter.Format(target.Rule.ExternalMessage, target, _timeZone, _culture);
            var hash = OofFingerprint.Compute(internalMessage, externalMessage, target.Rule.ExternalAudience);

            var outcome = new ApplyOutcome
            {
                RuleId = target.Rule.Id,
                RuleName = target.Rule.Name,
                StartUtc = target.Start.UtcDateTime.ToString("o"),
                EndUtc = target.End.UtcDateTime.ToString("o"),
                InternalMessage = internalMessage,
                ExternalMessage = externalMessage,
                Audience = EwsXml.ToApiAudience(EwsXml.ToEwsAudience(target.Rule.ExternalAudience))
            };

            if (dryRun)
            {
                outcome.Result = "dry-run";
                outcome.ExitCode = 0;
                outcome.Detail = "simulation : " + (active != null ? "en cours" : "a venir") + " - « " + target.Rule.Name + " » " + FormatWindow(target);
                _log?.Info(outcome.Detail);
                return outcome;
            }

            var oof = _client.GetOof();
            var ours = OofComparer.IsOurs(oof, _state.LastApplied);
            var inactive = OofComparer.IsInactive(oof);

            if (!force && !ours && !inactive)
            {
                var detail = "absence actuelle non geree par OutlookOof (" + DescribeOof(oof) + ") : aucune modification";
                _state.ManualOverride = new ManualOverrideInfo
                {
                    DetectedAtUtc = now.UtcDateTime.ToString("o"),
                    Detail = detail
                };
                outcome.Result = "manual-override";
                outcome.ExitCode = 4;
                outcome.Detail = detail;
                _log?.Warn(detail);
                RecordRun(now, outcome);
                return outcome;
            }

            var alreadyApplied =
                string.Equals(oof.State, "Scheduled", StringComparison.OrdinalIgnoreCase) &&
                OofComparer.SameWindow(oof, target.Start.UtcDateTime, target.End.UtcDateTime) &&
                EwsXml.FromEwsAudience(oof.Audience) == target.Rule.ExternalAudience &&
                OofFingerprint.Compute(oof.InternalMessage, oof.ExternalMessage, target.Rule.ExternalAudience) == hash;

            if (alreadyApplied)
            {
                outcome.Result = "already-applied";
                outcome.ExitCode = 0;
                outcome.Detail = "absence deja programmee pour « " + target.Rule.Name + " » " + FormatWindow(target);
                SetLastApplied(target, hash, now);
                _state.ManualOverride = null;
                RecordRun(now, outcome);
                _log?.Info(outcome.Detail);
                return outcome;
            }

            _client.SetScheduled(
                target.Start.UtcDateTime,
                target.End.UtcDateTime,
                internalMessage,
                externalMessage,
                target.Rule.ExternalAudience);

            SetLastApplied(target, hash, now);
            _state.ManualOverride = null;
            outcome.Result = "applied";
            outcome.ExitCode = 0;
            outcome.Detail = "absence programmee pour « " + target.Rule.Name + " » " + FormatWindow(target);
            RecordRun(now, outcome);
            _log?.Info(outcome.Detail);
            return outcome;
        }

        private ApplyOutcome HandleNothing(DateTimeOffset now, bool dryRun)
        {
            var outcome = new ApplyOutcome
            {
                Result = "nothing-to-schedule",
                ExitCode = 0,
                Detail = "aucune occurrence a venir dans l'horizon (" + Math.Max(1, _settings.HorizonDays) + " jours)"
            };

            if (_state.LastApplied == null)
            {
                _log?.Info(outcome.Detail);
                return outcome;
            }

            var oof = _client.GetOof();

            if (OofComparer.IsOurs(oof, _state.LastApplied))
            {
                if (dryRun)
                {
                    outcome.Result = "dry-run";
                    outcome.Detail = "simulation : l'absence precedemment programmee serait desactivee";
                }
                else
                {
                    _client.SetDisabled();
                    _state.LastApplied = null;
                    _state.ManualOverride = null;
                    outcome.Result = "disabled-expired";
                    outcome.Detail = "absence precedemment programmee desactivee (plus aucune occurrence)";
                }

                RecordRun(now, outcome);
                _log?.Info(outcome.Detail);
                return outcome;
            }

            if (!OofComparer.IsInactive(oof))
            {
                _state.ManualOverride = new ManualOverrideInfo
                {
                    DetectedAtUtc = now.UtcDateTime.ToString("o"),
                    Detail = "absence manuelle active (" + DescribeOof(oof) + ") ; aucune regle a venir"
                };
            }

            if (!dryRun)
            {
                _state.LastApplied = null;
            }

            RecordRun(now, outcome);
            _log?.Info(outcome.Detail);
            return outcome;
        }

        private void SetLastApplied(Occurrence target, string hash, DateTimeOffset now)
        {
            _state.LastApplied = new AppliedOof
            {
                RuleId = target.Rule.Id,
                RuleName = target.Rule.Name,
                StartUtc = target.Start.UtcDateTime.ToString("o"),
                EndUtc = target.End.UtcDateTime.ToString("o"),
                MessageHash = hash,
                Audience = EwsXml.ToApiAudience(EwsXml.ToEwsAudience(target.Rule.ExternalAudience)),
                AppliedAtUtc = now.UtcDateTime.ToString("o")
            };
        }

        private void RecordRun(DateTimeOffset now, ApplyOutcome outcome)
        {
            _state.LastRun = new LastRunInfo
            {
                AtUtc = now.UtcDateTime.ToString("o"),
                Result = outcome.Result,
                Detail = outcome.Detail,
                TargetRuleId = outcome.RuleId,
                TargetStartUtc = outcome.StartUtc,
                TargetEndUtc = outcome.EndUtc
            };
            TrySave();
        }

        private void TrySave()
        {
            try
            {
                StateStore.Save(_state);
            }
            catch (Exception ex)
            {
                _log?.Error("Impossible d'enregistrer state.json", ex);
            }
        }

        private string FormatWindow(Occurrence occurrence)
        {
            var start = TimeZoneInfo.ConvertTime(occurrence.Start, _timeZone);
            var end = TimeZoneInfo.ConvertTime(occurrence.End, _timeZone);
            return "du " + start.ToString("dddd dd/MM/yyyy HH:mm", _culture) + " au " + end.ToString("dddd dd/MM/yyyy HH:mm", _culture);
        }

        private string DescribeOof(OofInfo oof)
        {
            var text = "etat " + oof.State;
            if (oof.StartUtc.HasValue && oof.EndUtc.HasValue)
            {
                var start = TimeZoneInfo.ConvertTime(oof.StartUtc.Value, TimeZoneInfo.Utc, _timeZone);
                var end = TimeZoneInfo.ConvertTime(oof.EndUtc.Value, TimeZoneInfo.Utc, _timeZone);
                text += ", " + start.ToString("dd/MM/yyyy HH:mm", _culture) + " -> " + end.ToString("dd/MM/yyyy HH:mm", _culture);
            }

            return text;
        }

        private static CultureInfo ResolveCulture(string name)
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
