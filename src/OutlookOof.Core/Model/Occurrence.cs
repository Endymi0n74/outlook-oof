using System;

namespace OutlookOof.Core.Model
{
    /// <summary>
    /// Une occurrence concrete d'une regle (intervalle absolu).
    /// </summary>
    public sealed class Occurrence
    {
        public Occurrence(OofRule rule, DateTimeOffset start, DateTimeOffset end)
        {
            Rule = rule ?? throw new ArgumentNullException(nameof(rule));
            if (end <= start)
            {
                throw new ArgumentException("La fin de l'occurrence doit etre posterieure au debut.");
            }

            Start = start;
            End = end;
        }

        public OofRule Rule { get; }
        public DateTimeOffset Start { get; }
        public DateTimeOffset End { get; }
        public TimeSpan Duration => End - Start;

        public bool IsActiveAt(DateTimeOffset instant)
        {
            return Start <= instant && instant < End;
        }

        public override string ToString()
        {
            return Rule.Name + " : " + Start.ToString("u") + " -> " + End.ToString("u");
        }
    }
}
