namespace OutlookOof.Core.Model
{
    public sealed class SchedulerState
    {
        public int Version { get; set; } = 1;
        public AppliedOof LastApplied { get; set; }
        public LastRunInfo LastRun { get; set; }
        public ManualOverrideInfo ManualOverride { get; set; }
    }

    public sealed class AppliedOof
    {
        public string RuleId { get; set; }
        public string RuleName { get; set; }
        public string StartUtc { get; set; }
        public string EndUtc { get; set; }
        public string MessageHash { get; set; }
        public string Audience { get; set; }
        public string AppliedAtUtc { get; set; }
    }

    public sealed class LastRunInfo
    {
        public string AtUtc { get; set; }
        public string Result { get; set; }
        public string Detail { get; set; }
        public string TargetRuleId { get; set; }
        public string TargetStartUtc { get; set; }
        public string TargetEndUtc { get; set; }
    }

    public sealed class ManualOverrideInfo
    {
        public string DetectedAtUtc { get; set; }
        public string Detail { get; set; }
    }
}
