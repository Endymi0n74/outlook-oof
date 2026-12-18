using System;
using System.Globalization;
using OutlookOof.Core.Model;
using OutlookOof.Core.Security;
using OutlookOof.Scheduler.Ews;

namespace OutlookOof.Scheduler.Apply
{
    public static class OofComparer
    {
        public const double WindowToleranceSeconds = 120;

        public static bool SameWindow(OofInfo oof, DateTime startUtc, DateTime endUtc, double toleranceSeconds = WindowToleranceSeconds)
        {
            if (oof == null || !oof.StartUtc.HasValue || !oof.EndUtc.HasValue) return false;
            return Math.Abs((oof.StartUtc.Value - startUtc).TotalSeconds) <= toleranceSeconds &&
                   Math.Abs((oof.EndUtc.Value - endUtc).TotalSeconds) <= toleranceSeconds;
        }

        /// <summary>
        /// Vrai si l'absence en cours correspond exactement a la derniere absence programmee
        /// par OutlookOof (meme fenetre, meme message, meme audience).
        /// </summary>
        public static bool IsOurs(OofInfo oof, AppliedOof last)
        {
            if (oof == null || last == null) return false;
            if (!string.Equals(oof.State, "Scheduled", StringComparison.OrdinalIgnoreCase)) return false;

            var start = ParseUtc(last.StartUtc);
            var end = ParseUtc(last.EndUtc);
            if (!start.HasValue || !end.HasValue) return false;
            if (!SameWindow(oof, start.Value, end.Value)) return false;

            var hash = OofFingerprint.Compute(oof.InternalMessage, oof.ExternalMessage, EwsXml.FromEwsAudience(oof.Audience));
            return string.Equals(hash, last.MessageHash, StringComparison.Ordinal);
        }

        public static bool IsInactive(OofInfo oof)
        {
            return oof == null || string.IsNullOrWhiteSpace(oof.State) ||
                   string.Equals(oof.State, "Disabled", StringComparison.OrdinalIgnoreCase);
        }

        public static DateTime? ParseUtc(string text)
        {
            if (string.IsNullOrWhiteSpace(text)) return null;
            if (DateTime.TryParse(text, CultureInfo.InvariantCulture, DateTimeStyles.RoundtripKind, out var value))
            {
                return DateTime.SpecifyKind(value, DateTimeKind.Utc);
            }

            return null;
        }
    }
}
