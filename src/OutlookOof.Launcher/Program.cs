using System;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Text;

namespace OutlookOof.Launcher
{
    /// <summary>
    /// Lanceur sans fenetre (sous-systeme Windows) utilise par la tache planifiee :
    /// execute OutlookOof.Scheduler.exe a cote de lui sans afficher de console.
    /// </summary>
    internal static class Program
    {
        private static int Main(string[] args)
        {
            try
            {
                var dir = Path.GetDirectoryName(Assembly.GetExecutingAssembly().Location);
                if (string.IsNullOrEmpty(dir)) dir = AppDomain.CurrentDomain.BaseDirectory;
                var exe = Path.Combine(dir, "OutlookOof.Scheduler.exe");
                if (!File.Exists(exe)) return 2;

                var arguments = args != null && args.Length > 0 ? JoinArguments(args) : "run";
                var psi = new ProcessStartInfo
                {
                    FileName = exe,
                    Arguments = arguments,
                    WorkingDirectory = dir,
                    UseShellExecute = false,
                    CreateNoWindow = true
                };

                using (var process = Process.Start(psi))
                {
                    if (process == null) return 1;
                    process.WaitForExit();
                    return process.ExitCode;
                }
            }
            catch (Exception)
            {
                return 1;
            }
        }

        private static string JoinArguments(string[] args)
        {
            var builder = new StringBuilder();
            foreach (var arg in args)
            {
                if (builder.Length > 0) builder.Append(' ');
                builder.Append('"').Append((arg ?? "").Replace("\"", "\\\"")).Append('"');
            }

            return builder.ToString();
        }
    }
}
