using System;
using System.IO;

namespace OutlookOof.Core.Storage
{
    public static class AppPaths
    {
        private static readonly Lazy<string> LazyRoot = new Lazy<string>(ResolveRoot);

        /// <summary>
        /// %LOCALAPPDATA%\OutlookOof, ou la valeur de OUTLOOKOOF_HOME si definie
        /// (utilise pour les tests et le developpement).
        /// </summary>
        public static string Root => LazyRoot.Value;
        public static string DataDir => Path.Combine(Root, "data");
        public static string LogsDir => Path.Combine(Root, "logs");
        public static string BinDir => Path.Combine(Root, "bin");
        public static string RulesFile => Path.Combine(DataDir, "rules.json");
        public static string SettingsFile => Path.Combine(DataDir, "settings.json");
        public static string StateFile => Path.Combine(DataDir, "state.json");
        public static string CredentialsFile => Path.Combine(DataDir, "credentials.dat");

        public static string SchedulerExe
        {
            get
            {
                var overridden = Environment.GetEnvironmentVariable("OUTLOOKOOF_SCHEDULER");
                if (!string.IsNullOrWhiteSpace(overridden)) return overridden;
                return Path.Combine(BinDir, "OutlookOof.Scheduler.exe");
            }
        }

        public static void EnsureCreated()
        {
            Directory.CreateDirectory(Root);
            Directory.CreateDirectory(DataDir);
            Directory.CreateDirectory(LogsDir);
        }

        private static string ResolveRoot()
        {
            var overridden = Environment.GetEnvironmentVariable("OUTLOOKOOF_HOME");
            if (!string.IsNullOrWhiteSpace(overridden))
            {
                return Path.GetFullPath(overridden.Trim());
            }

            var localAppData = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
            return Path.Combine(localAppData, "OutlookOof");
        }
    }
}
