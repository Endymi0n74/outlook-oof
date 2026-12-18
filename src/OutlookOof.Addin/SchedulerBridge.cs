using System;
using System.Diagnostics;
using System.IO;
using System.Text;
using OutlookOof.Core.Reporting;
using OutlookOof.Core.Storage;

namespace OutlookOof.Addin
{
    public sealed class CommandResult
    {
        public int ExitCode { get; set; }
        public string Stdout { get; set; } = "";
        public string Stderr { get; set; } = "";
    }

    public sealed class SchedulerOutcomeDto
    {
        public string Result { get; set; }
        public int ExitCode { get; set; }
        public string Detail { get; set; }
        public string RuleId { get; set; }
        public string RuleName { get; set; }
        public string StartUtc { get; set; }
        public string EndUtc { get; set; }
        public string InternalMessage { get; set; }
        public string ExternalMessage { get; set; }
        public string Audience { get; set; }
        public string Error { get; set; }
        public string Kind { get; set; }
    }

    public sealed class CredentialResult
    {
        public bool Ok { get; set; }
        public string Error { get; set; }
    }

    /// <summary>
    /// Pont vers OutlookOof.Scheduler.exe : toutes les operations Exchange passent par le planificateur.
    /// </summary>
    public static class SchedulerBridge
    {
        public static CommandResult Run(string[] args, string stdin, int timeoutMs)
        {
            var exe = AppPaths.SchedulerExe;
            if (!File.Exists(exe))
            {
                throw new FileNotFoundException("Planificateur introuvable : " + exe, exe);
            }

            var psi = new ProcessStartInfo
            {
                FileName = exe,
                Arguments = BuildArguments(args),
                UseShellExecute = false,
                RedirectStandardOutput = true,
                RedirectStandardError = true,
                RedirectStandardInput = stdin != null,
                CreateNoWindow = true,
                StandardOutputEncoding = Encoding.UTF8,
                StandardErrorEncoding = Encoding.UTF8
            };

            using (var process = Process.Start(psi))
            {
                if (process == null) throw new InvalidOperationException("Impossible de demarrer " + exe);

                if (stdin != null)
                {
                    process.StandardInput.WriteLine(stdin);
                    process.StandardInput.Close();
                }

                var outTask = process.StandardOutput.ReadToEndAsync();
                var errTask = process.StandardError.ReadToEndAsync();

                if (!process.WaitForExit(timeoutMs))
                {
                    try { process.Kill(); } catch (Exception) { }
                    return new CommandResult
                    {
                        ExitCode = -1,
                        Stderr = "Delai depasse (" + (timeoutMs / 1000) + " s)"
                    };
                }

                process.WaitForExit();
                return new CommandResult
                {
                    ExitCode = process.ExitCode,
                    Stdout = outTask.Result,
                    Stderr = errTask.Result
                };
            }
        }

        public static StatusReport GetStatus(out string error)
        {
            error = null;
            try
            {
                var result = Run(new[] { "--status", "--json", "--timeout", "15" }, null, 45000);
                if (string.IsNullOrWhiteSpace(result.Stdout))
                {
                    error = string.IsNullOrWhiteSpace(result.Stderr)
                        ? "Le planificateur n'a renvoye aucune reponse (code " + result.ExitCode + ")."
                        : result.Stderr.Trim();
                    return null;
                }

                return JsonStore.Deserialize<StatusReport>(result.Stdout.Trim());
            }
            catch (Exception ex)
            {
                error = ex.Message;
                return null;
            }
        }

        public static CommandResult Apply(bool force)
        {
            var args = force
                ? new[] { "--apply-now", "--json", "--timeout", "20" }
                : new[] { "--json", "--timeout", "20" };
            return Run(args, null, 60000);
        }

        public static CommandResult Disable()
        {
            return Run(new[] { "--disable", "--json", "--timeout", "20" }, null, 60000);
        }

        public static CommandResult TestEws()
        {
            return Run(new[] { "--test-ews", "--json", "--timeout", "15" }, null, 60000);
        }

        public static CredentialResult SaveCredentials(string userName, string domain, string password)
        {
            try
            {
                var args = string.IsNullOrWhiteSpace(domain)
                    ? new[] { "--save-credentials", "--json", "--user", userName, "--stdin-base64" }
                    : new[] { "--save-credentials", "--json", "--user", userName, "--domain", domain, "--stdin-base64" };

                // Mot de passe transmis en base64 (ASCII) : encodage independant de la page de code console.
                var payload = Convert.ToBase64String(Encoding.UTF8.GetBytes(password ?? ""));
                var result = Run(args, payload, 30000);
                if (string.IsNullOrWhiteSpace(result.Stdout))
                {
                    return new CredentialResult { Ok = false, Error = string.IsNullOrWhiteSpace(result.Stderr) ? "Echec (code " + result.ExitCode + ")" : result.Stderr.Trim() };
                }

                var dto = JsonStore.Deserialize<SchedulerOutcomeDto>(result.Stdout.Trim());
                if (result.ExitCode == 0 && (dto == null || string.IsNullOrEmpty(dto.Error)))
                {
                    return new CredentialResult { Ok = true };
                }

                return new CredentialResult { Ok = false, Error = dto != null && !string.IsNullOrEmpty(dto.Error) ? dto.Error : result.Stdout.Trim() };
            }
            catch (Exception ex)
            {
                return new CredentialResult { Ok = false, Error = ex.Message };
            }
        }

        public static SchedulerOutcomeDto ParseOutcome(CommandResult result)
        {
            if (result == null)
            {
                return new SchedulerOutcomeDto { Result = "error", Error = "Aucun resultat." };
            }

            if (string.IsNullOrWhiteSpace(result.Stdout))
            {
                return new SchedulerOutcomeDto
                {
                    Result = "error",
                    ExitCode = result.ExitCode,
                    Error = string.IsNullOrWhiteSpace(result.Stderr) ? "Le planificateur n'a rien renvoye." : result.Stderr.Trim()
                };
            }

            try
            {
                var dto = JsonStore.Deserialize<SchedulerOutcomeDto>(result.Stdout.Trim()) ?? new SchedulerOutcomeDto();
                if (dto.ExitCode == 0) dto.ExitCode = result.ExitCode;
                return dto;
            }
            catch (Exception)
            {
                return new SchedulerOutcomeDto
                {
                    Result = "error",
                    ExitCode = result.ExitCode,
                    Error = "Reponse illisible du planificateur : " + result.Stdout.Trim()
                };
            }
        }

        public static string DescribeOutcome(SchedulerOutcomeDto outcome)
        {
            if (outcome == null)
            {
                return "Aucun resultat.";
            }

            if (!string.IsNullOrEmpty(outcome.Error))
            {
                return "Erreur : " + outcome.Error;
            }

            switch (outcome.Result)
            {
                case "applied":
                    return "Absence programmee dans Exchange.\r\n" + outcome.Detail;
                case "already-applied":
                    return "L'absence est deja programmee.\r\n" + outcome.Detail;
                case "nothing-to-schedule":
                    return "Aucune occurrence a venir : rien a programmer.\r\n" + outcome.Detail;
                case "disabled-expired":
                    return "Absence desactivee.\r\n" + outcome.Detail;
                case "manual-override":
                    return "Une absence geree manuellement est active dans Exchange : elle n'a pas ete modifiee.\r\n\r\n" + outcome.Detail;
                case "dry-run":
                    return "Simulation :\r\n" + outcome.Detail;
                default:
                    return (outcome.Result ?? "resultat") + " : " + (outcome.Detail ?? "");
            }
        }

        public static string FormatTestEws(CommandResult result)
        {
            if (result == null) return "Aucun resultat.";
            if (string.IsNullOrWhiteSpace(result.Stdout))
            {
                return "Echec : " + (string.IsNullOrWhiteSpace(result.Stderr) ? "code " + result.ExitCode : result.Stderr.Trim());
            }

            try
            {
                var report = JsonStore.Deserialize<TestEwsDto>(result.Stdout.Trim());
                if (report == null) return result.Stdout.Trim();

                if (!report.Ok)
                {
                    return "Connexion EWS : ECHEC\r\n" +
                           (string.IsNullOrEmpty(report.EwsUrl) ? "" : "URL EWS : " + report.EwsUrl + "\r\n") +
                           "Erreur : " + report.Error;
                }

                return "Connexion EWS : OK\r\n" +
                       "URL EWS : " + report.EwsUrl + "\r\n" +
                       "Boite : " + report.SmtpAddress + "\r\n" +
                       "Authentification : " + (report.AuthMode == "windows" ? "Windows (identite courante)" : "Identifiants enregistres (DPAPI)") + "\r\n" +
                       "Version demandee : " + report.RequestServerVersion + "\r\n" +
                       "Etat absence : " + report.State + "\r\n" +
                       "Audience externe : " + report.Audience + "\r\n" +
                       "Message interne : " + report.InternalLength + " caractere(s)\r\n" +
                       "Message externe : " + report.ExternalLength + " caractere(s)";
            }
            catch (Exception)
            {
                return result.Stdout.Trim();
            }
        }

        private static string BuildArguments(string[] args)
        {
            var builder = new StringBuilder();
            foreach (var arg in args)
            {
                if (builder.Length > 0) builder.Append(' ');
                builder.Append(Quote(arg ?? ""));
            }

            return builder.ToString();
        }

        private static string Quote(string value)
        {
            if (value.Length > 0 && value.IndexOfAny(new[] { ' ', '\t', '"' }) < 0) return value;

            var builder = new StringBuilder("\"");
            var backslashes = 0;
            foreach (var c in value)
            {
                if (c == '\\')
                {
                    backslashes++;
                    continue;
                }

                if (c == '"')
                {
                    builder.Append('\\', backslashes * 2 + 1);
                    builder.Append('"');
                    backslashes = 0;
                    continue;
                }

                if (backslashes > 0)
                {
                    builder.Append('\\', backslashes);
                    backslashes = 0;
                }

                builder.Append(c);
            }

            if (backslashes > 0) builder.Append('\\', backslashes * 2);
            builder.Append('"');
            return builder.ToString();
        }

        private sealed class TestEwsDto
        {
            public bool Ok { get; set; }
            public string Error { get; set; }
            public string EwsUrl { get; set; }
            public string SmtpAddress { get; set; }
            public string AuthMode { get; set; }
            public string RequestServerVersion { get; set; }
            public string State { get; set; }
            public string Audience { get; set; }
            public int InternalLength { get; set; }
            public int ExternalLength { get; set; }
        }
    }
}
