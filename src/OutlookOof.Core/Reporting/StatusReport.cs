using System.Collections.Generic;
using OutlookOof.Core.Model;

namespace OutlookOof.Core.Reporting
{
    /// <summary>
    /// Rapport machine-lisible produit par « OutlookOof.Scheduler.exe --status --json »
    /// et consomme par l'add-in Outlook.
    /// </summary>
    public sealed class StatusReport
    {
        public bool Ok { get; set; }
        public string Home { get; set; }
        public string GeneratedAtUtc { get; set; }
        public bool Configured { get; set; }
        public string SmtpAddress { get; set; }
        public string EwsUrl { get; set; }
        public ExchangeStatus Exchange { get; set; }
        public List<RuleSummary> Rules { get; set; } = new List<RuleSummary>();
        public List<OccurrenceSummary> Occurrences { get; set; } = new List<OccurrenceSummary>();
        public LastRunInfo LastRun { get; set; }
        public bool ManualOverride { get; set; }
        public string Warning { get; set; }
    }

    public sealed class ExchangeStatus
    {
        public bool Reachable { get; set; }
        public string Error { get; set; }
        public string State { get; set; }
        public string StartUtc { get; set; }
        public string EndUtc { get; set; }
        public string InternalMessage { get; set; }
        public string ExternalMessage { get; set; }
        public string Audience { get; set; }
        public bool OwnedByUs { get; set; }
    }

    public sealed class RuleSummary
    {
        public string Id { get; set; }
        public string Name { get; set; }
        public bool Enabled { get; set; }
        public int Priority { get; set; }
        public string ScheduleText { get; set; }
    }

    public sealed class OccurrenceSummary
    {
        public string RuleId { get; set; }
        public string RuleName { get; set; }
        public string StartUtc { get; set; }
        public string EndUtc { get; set; }
        public string StartLocal { get; set; }
        public string EndLocal { get; set; }
    }
}
