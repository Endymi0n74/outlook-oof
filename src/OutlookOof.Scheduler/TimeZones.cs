using System;
using OutlookOof.Scheduler.Logging;

namespace OutlookOof.Scheduler
{
    public static class TimeZones
    {
        public static TimeZoneInfo Resolve(string id, ILog log)
        {
            if (!string.IsNullOrWhiteSpace(id))
            {
                try
                {
                    return TimeZoneInfo.FindSystemTimeZoneById(id.Trim());
                }
                catch (Exception ex)
                {
                    log?.Warn("Fuseau horaire introuvable '" + id + "' : " + ex.Message + " ; utilisation du fuseau local.");
                }
            }

            return TimeZoneInfo.Local;
        }
    }
}
