using System.Collections.Generic;

namespace OutlookOof.Core.Model
{
    public sealed class RulesFile
    {
        public int Version { get; set; } = 1;
        public List<OofRule> Rules { get; set; } = new List<OofRule>();
    }
}
