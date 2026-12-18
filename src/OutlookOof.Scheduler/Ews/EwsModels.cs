using System;

namespace OutlookOof.Scheduler.Ews
{
    public enum EwsErrorKind
    {
        Network,
        Authentication,
        Protocol,
        Soap,
        Ews,
        Configuration
    }

    public sealed class EwsException : Exception
    {
        public EwsException(EwsErrorKind kind, string message, Exception inner = null)
            : base(message, inner)
        {
            Kind = kind;
        }

        public EwsErrorKind Kind { get; }

        public int ExitCode => Kind == EwsErrorKind.Configuration ? 2 : 3;
    }

    public sealed class OofInfo
    {
        /// <summary>Disabled, Enabled ou Scheduled (valeurs EWS).</summary>
        public string State { get; set; } = "Disabled";
        /// <summary>None, Known ou All (valeurs EWS).</summary>
        public string Audience { get; set; } = "All";
        public DateTime? StartUtc { get; set; }
        public DateTime? EndUtc { get; set; }
        public string InternalMessage { get; set; } = "";
        public string ExternalMessage { get; set; } = "";

        public bool IsActiveState
        {
            get
            {
                return string.Equals(State, "Enabled", StringComparison.OrdinalIgnoreCase) ||
                       string.Equals(State, "Scheduled", StringComparison.OrdinalIgnoreCase);
            }
        }
    }
}
