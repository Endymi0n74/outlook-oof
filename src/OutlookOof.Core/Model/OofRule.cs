using System;
using System.Collections.Generic;

namespace OutlookOof.Core.Model
{
    public enum ScheduleKind
    {
        Once,
        Weekly
    }

    public enum ExternalAudience
    {
        None,
        Contacts,
        All
    }

    /// <summary>
    /// Une règle d'absence : un message (interne/externe) appliqué sur un planning.
    /// </summary>
    public sealed class OofRule
    {
        public string Id { get; set; } = Guid.NewGuid().ToString("N");
        public string Name { get; set; } = "Nouvelle règle";
        public bool Enabled { get; set; } = true;
        public int Priority { get; set; } = 100;
        public string InternalMessage { get; set; } = "";
        public string ExternalMessage { get; set; } = "";
        public ExternalAudience ExternalAudience { get; set; } = ExternalAudience.All;
        public ScheduleSpec Schedule { get; set; } = new ScheduleSpec();

        public OofRule Clone()
        {
            return new OofRule
            {
                Id = Id,
                Name = Name,
                Enabled = Enabled,
                Priority = Priority,
                InternalMessage = InternalMessage,
                ExternalMessage = ExternalMessage,
                ExternalAudience = ExternalAudience,
                Schedule = Schedule == null ? new ScheduleSpec() : Schedule.Clone()
            };
        }
    }

    /// <summary>
    /// Planning d'une règle. Toutes les heures sont des heures murales locales
    /// (fuseau configure dans settings.json, par defaut Europe/Paris).
    /// </summary>
    public sealed class ScheduleSpec
    {
        public ScheduleKind Kind { get; set; } = ScheduleKind.Once;

        // Ponctuel
        public DateTime? Start { get; set; }
        public DateTime? End { get; set; }

        // Hebdomadaire
        public List<DayOfWeek> Days { get; set; } = new List<DayOfWeek>();
        public string StartTime { get; set; } = "09:00";
        public string EndTime { get; set; } = "18:00";
        /// <summary>0 = la fin tombe le jour de debut. 1..7 = la fin tombe N jours plus tard.</summary>
        public int EndDayOffset { get; set; }

        // Bornes de validite (dates incluses, optionnelles)
        public DateTime? ValidFrom { get; set; }
        public DateTime? ValidTo { get; set; }

        public ScheduleSpec Clone()
        {
            return new ScheduleSpec
            {
                Kind = Kind,
                Start = Start,
                End = End,
                Days = Days == null ? new List<DayOfWeek>() : new List<DayOfWeek>(Days),
                StartTime = StartTime,
                EndTime = EndTime,
                EndDayOffset = EndDayOffset,
                ValidFrom = ValidFrom,
                ValidTo = ValidTo
            };
        }
    }
}
