using System;
using System.Collections.Generic;

namespace OutlookOof.Scheduler.Cli
{
    public sealed class Options
    {
        public string Command { get; private set; } = "run";
        public bool Json { get; private set; }
        public bool DryRun { get; private set; }
        public bool Force { get; private set; }
        public bool Offline { get; private set; }
        public bool Insecure { get; private set; }
        public bool Verbose { get; private set; }
        public bool Help { get; private set; }
        public string Email { get; private set; }
        public string EwsUrl { get; private set; }
        public string UserName { get; private set; }
        public string Domain { get; private set; }
        public bool StdinBase64 { get; private set; }
        public int TimeoutSeconds { get; private set; }

        private static readonly HashSet<string> Commands = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "run", "test-ews", "status", "apply-now", "disable", "selftest", "detect",
            "save-credentials", "clear-credentials", "help"
        };

        public static Options Parse(string[] args)
        {
            var options = new Options();
            if (args == null) return options;

            for (var i = 0; i < args.Length; i++)
            {
                var arg = args[i];
                if (string.IsNullOrWhiteSpace(arg)) continue;

                switch (arg.ToLowerInvariant())
                {
                    case "--json": options.Json = true; break;
                    case "--dry-run": options.DryRun = true; break;
                    case "--force": options.Force = true; break;
                    case "--offline": options.Offline = true; break;
                    case "--insecure": options.Insecure = true; break;
                    case "--verbose": options.Verbose = true; break;
                    case "-h":
                    case "--help":
                    case "/?":
                        options.Help = true;
                        break;
                    case "--test-ews": options.Command = "test-ews"; break;
                    case "--status": options.Command = "status"; break;
                    case "--apply-now": options.Command = "apply-now"; break;
                    case "--disable": options.Command = "disable"; break;
                    case "--selftest": options.Command = "selftest"; break;
                    case "--detect": options.Command = "detect"; break;
                    case "--save-credentials": options.Command = "save-credentials"; break;
                    case "--clear-credentials": options.Command = "clear-credentials"; break;
                    case "--email": options.Email = Next(args, ref i, arg); break;
                    case "--ews-url": options.EwsUrl = Next(args, ref i, arg); break;
                    case "--user": options.UserName = Next(args, ref i, arg); break;
                    case "--domain": options.Domain = Next(args, ref i, arg); break;
                    case "--stdin-base64": options.StdinBase64 = true; break;
                    case "--timeout": options.TimeoutSeconds = ParseInt(Next(args, ref i, arg), arg); break;
                    default:
                        if (Commands.Contains(arg))
                        {
                            options.Command = arg.ToLowerInvariant();
                        }
                        else
                        {
                            throw new ArgumentException("Argument inconnu : " + arg);
                        }

                        break;
                }
            }

            return options;
        }

        private static string Next(string[] args, ref int index, string option)
        {
            if (index + 1 >= args.Length)
            {
                throw new ArgumentException("Valeur manquante pour " + option);
            }

            index++;
            return args[index];
        }

        private static int ParseInt(string text, string option)
        {
            if (!int.TryParse(text, out var value) || value <= 0 || value > 600)
            {
                throw new ArgumentException("Valeur entiere positive attendue pour " + option);
            }

            return value;
        }
    }
}
