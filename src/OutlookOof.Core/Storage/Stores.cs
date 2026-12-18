using System;
using OutlookOof.Core.Model;

namespace OutlookOof.Core.Storage
{
    public static class RulesStore
    {
        public static RulesFile Load()
        {
            return JsonStore.Load(AppPaths.RulesFile, () => new RulesFile());
        }

        public static void Save(RulesFile file)
        {
            JsonStore.Save(AppPaths.RulesFile, file ?? new RulesFile());
        }
    }

    public static class SettingsStore
    {
        public static AppSettings Load()
        {
            return JsonStore.Load(AppPaths.SettingsFile, () => new AppSettings());
        }

        public static void Save(AppSettings settings)
        {
            JsonStore.Save(AppPaths.SettingsFile, settings ?? new AppSettings());
        }
    }

    public static class StateStore
    {
        public static SchedulerState Load()
        {
            return JsonStore.Load(AppPaths.StateFile, () => new SchedulerState());
        }

        public static void Save(SchedulerState state)
        {
            JsonStore.Save(AppPaths.StateFile, state ?? new SchedulerState());
        }
    }
}
