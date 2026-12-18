using System.Collections.Generic;

namespace OutlookOof.Scheduler.Reporting
{
    public sealed class TestEwsReport
    {
        public bool Ok { get; set; }
        public string Error { get; set; }
        public string ErrorKind { get; set; }
        public string SmtpAddress { get; set; }
        public string EwsUrl { get; set; }
        public string AuthMode { get; set; }
        public string RequestServerVersion { get; set; }
        public string State { get; set; }
        public string Audience { get; set; }
        public string StartUtc { get; set; }
        public string EndUtc { get; set; }
        public string InternalMessage { get; set; }
        public string ExternalMessage { get; set; }
        public int InternalLength { get; set; }
        public int ExternalLength { get; set; }
    }

    public sealed class ErrorReport
    {
        public bool Ok { get; set; }
        public string Error { get; set; }
        public string Kind { get; set; }
    }

    public sealed class DetectReport
    {
        public bool Ok { get; set; } = true;
        public string WindowsUser { get; set; }
        public string Machine { get; set; }
        public string DnsDomain { get; set; }
        public bool DomainJoined { get; set; }
        public string NetbiosDomain { get; set; }
        public string DirectoryEmail { get; set; }
        public string SettingsSmtp { get; set; }
        public string SettingsEwsUrl { get; set; }
        public bool UseDefaultCredentials { get; set; }
        public bool CredentialsFileExists { get; set; }
        public List<string> AutodiscoverCandidates { get; set; } = new List<string>();
    }

    public sealed class CredentialReport
    {
        public bool Ok { get; set; }
        public string UserName { get; set; }
        public string File { get; set; }
        public string Message { get; set; }
    }

    public sealed class SelfTestCheck
    {
        public string Name { get; set; }
        public bool Passed { get; set; }
    }

    public sealed class SelfTestReport
    {
        public bool Ok { get; set; }
        public List<SelfTestCheck> Checks { get; set; } = new List<SelfTestCheck>();
    }
}
