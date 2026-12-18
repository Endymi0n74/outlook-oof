using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Net;
using System.Net.NetworkInformation;
using System.Security.Principal;
using System.Text;
using OutlookOof.Core.Model;
using OutlookOof.Core.Recurrence;
using OutlookOof.Core.Reporting;
using OutlookOof.Core.Storage;
using OutlookOof.Scheduler.Apply;
using OutlookOof.Scheduler.Cli;
using OutlookOof.Scheduler.Diagnostics;
using OutlookOof.Scheduler.Ews;
using OutlookOof.Scheduler.Logging;
using OutlookOof.Scheduler.Reporting;
using OutlookOof.Scheduler.Security;

namespace OutlookOof.Scheduler
{
    public static class Program
    {
        public static int Main(string[] args)
        {
            Options options;
            try
            {
                options = Options.Parse(args);
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine(ex.Message);
                PrintUsage();
                return 2;
            }

            if (options.Help)
            {
                PrintUsage();
                return 0;
            }

            EnableTls();
            ConfigureConsole();
            AppPaths.EnsureCreated();
            var log = new FileLog(AppPaths.LogsDir, echo: !options.Json);

            try
            {
                switch (options.Command)
                {
                    case "selftest":
                        return RunSelfTest(options);
                    case "detect":
                        return RunDetect(options);
                    case "save-credentials":
                        return RunSaveCredentials(options, log);
                    case "clear-credentials":
                        return RunClearCredentials(options);
                }

                var settings = SettingsStore.Load();
                ApplyOverrides(settings, options);

                switch (options.Command)
                {
                    case "test-ews":
                        return RunTestEws(settings, options, log);
                    case "status":
                        return RunStatus(settings, options, log);
                    case "apply-now":
                        return RunScheduler(settings, options, true, log);
                    case "disable":
                        return RunDisable(settings, options, log);
                    default:
                        return RunScheduler(settings, options, options.Force, log);
                }
            }
            catch (EwsException ex)
            {
                log.Error("Echec", ex);
                WriteError(options, ex.Message, ex.Kind.ToString());
                return ex.ExitCode;
            }
            catch (Exception ex)
            {
                log.Error("Erreur inattendue", ex);
                WriteError(options, ex.Message, "Unexpected");
                return 1;
            }
        }

        private static int RunScheduler(AppSettings settings, Options options, bool force, ILog log)
        {
            var state = StateStore.Load();
            var rules = RulesStore.Load().Rules;

            var anyEnabled = false;
            foreach (var rule in rules)
            {
                if (rule != null && rule.Enabled)
                {
                    anyEnabled = true;
                    break;
                }
            }

            if (!anyEnabled && state.LastApplied == null && string.IsNullOrWhiteSpace(settings.SmtpAddress))
            {
                var idle = new ApplyOutcome { Result = "nothing-to-schedule", ExitCode = 0, Detail = "aucune regle activee" };
                log.Info(idle.Detail);
                WriteOutcome(options, idle);
                return 0;
            }

            var address = RequireAddress(settings);
            var client = new EwsOofClient(settings, address, log);
            var engine = new ApplyEngine(settings, state, client, log);
            var outcome = engine.Run(options.DryRun, force);

            WriteOutcome(options, outcome);
            return outcome.ExitCode;
        }

        private static int RunDisable(AppSettings settings, Options options, ILog log)
        {
            var address = RequireAddress(settings);
            var state = StateStore.Load();
            var client = new EwsOofClient(settings, address, log);
            var now = DateTime.UtcNow;

            var oof = client.GetOof();
            var outcome = new ApplyOutcome();

            if (!oof.IsActiveState)
            {
                outcome.Result = "already-disabled";
                outcome.ExitCode = 0;
                outcome.Detail = "l'absence est deja desactivee";
                if (!options.DryRun)
                {
                    state.LastApplied = null;
                    state.ManualOverride = null;
                }
            }
            else if (options.Force || OofComparer.IsOurs(oof, state.LastApplied))
            {
                if (!options.DryRun)
                {
                    client.SetDisabled();
                    state.LastApplied = null;
                    state.ManualOverride = null;
                }

                outcome.Result = options.DryRun ? "dry-run" : "disabled";
                outcome.ExitCode = 0;
                outcome.Detail = options.DryRun
                    ? "simulation : l'absence serait desactivee"
                    : "absence desactivee";
            }
            else
            {
                var detail = "absence actuelle non geree par OutlookOof (etat " + oof.State + ") : aucune modification (utilisez --force)";
                outcome.Result = "manual-override";
                outcome.ExitCode = 4;
                outcome.Detail = detail;
                if (!options.DryRun)
                {
                    state.ManualOverride = new ManualOverrideInfo { DetectedAtUtc = now.ToString("o"), Detail = detail };
                }

                log.Warn(detail);
            }

            if (!options.DryRun)
            {
                state.LastRun = new LastRunInfo
                {
                    AtUtc = now.ToString("o"),
                    Result = outcome.Result,
                    Detail = outcome.Detail
                };
                StateStore.Save(state);
            }

            log.Info(outcome.Detail);
            WriteOutcome(options, outcome);
            return outcome.ExitCode;
        }

        private static int RunStatus(AppSettings settings, Options options, ILog log)
        {
            var state = StateStore.Load();
            EwsOofClient client = null;
            if (!string.IsNullOrWhiteSpace(settings.SmtpAddress))
            {
                client = new EwsOofClient(settings, settings.SmtpAddress.Trim(), log);
            }

            var report = StatusBuilder.Build(settings, state, client, log, !options.Offline);

            if (options.Json)
            {
                Console.Out.WriteLine(JsonStore.Serialize(report));
            }
            else
            {
                PrintStatus(report);
            }

            return 0;
        }

        private static int RunTestEws(AppSettings settings, Options options, ILog log)
        {
            var address = RequireAddress(settings);
            var client = new EwsOofClient(settings, address, log);
            var report = new TestEwsReport
            {
                SmtpAddress = address,
                AuthMode = settings.UseDefaultCredentials ? "windows" : "stored",
                RequestServerVersion = settings.RequestServerVersion
            };

            try
            {
                var url = client.EwsUrl;
                report.EwsUrl = url;

                var oof = client.GetOof();
                report.Ok = true;
                report.State = oof.State;
                report.Audience = EwsXml.ToApiAudience(oof.Audience);
                report.StartUtc = oof.StartUtc.HasValue ? oof.StartUtc.Value.ToString("o") : null;
                report.EndUtc = oof.EndUtc.HasValue ? oof.EndUtc.Value.ToString("o") : null;
                report.InternalMessage = oof.InternalMessage;
                report.ExternalMessage = oof.ExternalMessage;
                report.InternalLength = (oof.InternalMessage ?? "").Length;
                report.ExternalLength = (oof.ExternalMessage ?? "").Length;

                log.Info("Test EWS OK : " + url + " etat=" + oof.State);

                if (options.Json) Console.Out.WriteLine(JsonStore.Serialize(report));
                else PrintTestReport(report);
                return 0;
            }
            catch (EwsException ex)
            {
                log.Error("Test EWS en echec", ex);
                report.Ok = false;
                report.Error = ex.Message;
                report.ErrorKind = ex.Kind.ToString();
                report.EwsUrl = client.ResolvedUrl ?? (settings.EwsUrl ?? "");

                if (options.Json)
                {
                    Console.Out.WriteLine(JsonStore.Serialize(report));
                }
                else
                {
                    Console.Out.WriteLine("Connexion EWS : ECHEC");
                    if (!string.IsNullOrEmpty(report.EwsUrl)) Console.Out.WriteLine("URL EWS       : " + report.EwsUrl);
                    Console.Out.WriteLine("Erreur        : " + ex.Message);
                }

                return ex.ExitCode;
            }
        }

        private static int RunDetect(Options options)
        {
            var settings = SettingsStore.Load();
            if (!string.IsNullOrWhiteSpace(options.Email)) settings.SmtpAddress = options.Email.Trim();

            var report = new DetectReport
            {
                WindowsUser = WindowsIdentity.GetCurrent().Name,
                Machine = Environment.MachineName,
                SettingsSmtp = settings.SmtpAddress ?? "",
                SettingsEwsUrl = settings.EwsUrl ?? "",
                UseDefaultCredentials = settings.UseDefaultCredentials,
                CredentialsFileExists = CredentialStore.Exists(AppPaths.CredentialsFile)
            };

            try
            {
                var properties = IPGlobalProperties.GetIPGlobalProperties();
                report.DnsDomain = properties.DomainName ?? "";
                report.DomainJoined = !string.IsNullOrWhiteSpace(report.DnsDomain);
            }
            catch (Exception ex)
            {
                report.DnsDomain = "(indisponible : " + ex.Message + ")";
            }

            try
            {
                report.NetbiosDomain = System.DirectoryServices.ActiveDirectory.Domain.GetCurrentDomain().Name;
            }
            catch (Exception ex)
            {
                report.NetbiosDomain = "(indisponible : " + ex.Message + ")";
            }

            try
            {
                using (var user = System.DirectoryServices.AccountManagement.UserPrincipal.Current)
                {
                    report.DirectoryEmail = user.EmailAddress ?? "";
                }
            }
            catch (Exception ex)
            {
                report.DirectoryEmail = "(indisponible : " + ex.Message + ")";
            }

            if (!string.IsNullOrWhiteSpace(settings.SmtpAddress))
            {
                report.AutodiscoverCandidates.AddRange(Autodiscover.BuildCandidates(settings.SmtpAddress, settings.AutodiscoverUrl));
            }

            if (options.Json)
            {
                Console.Out.WriteLine(JsonStore.Serialize(report));
            }
            else
            {
                var sb = new StringBuilder();
                sb.AppendLine("Utilisateur Windows     : " + report.WindowsUser);
                sb.AppendLine("Machine                 : " + report.Machine);
                sb.AppendLine("Domaine DNS             : " + (string.IsNullOrEmpty(report.DnsDomain) ? "(aucun)" : report.DnsDomain) +
                              (report.DomainJoined ? " [poste dans le domaine]" : " [poste hors domaine]"));
                sb.AppendLine("Domaine NetBIOS         : " + report.NetbiosDomain);
                sb.AppendLine("Email annuaire (AD)     : " + report.DirectoryEmail);
                sb.AppendLine("settings.smtpAddress   : " + (string.IsNullOrEmpty(report.SettingsSmtp) ? "(vide)" : report.SettingsSmtp));
                sb.AppendLine("settings.ewsUrl        : " + (string.IsNullOrEmpty(report.SettingsEwsUrl) ? "(vide -> autodiscover)" : report.SettingsEwsUrl));
                sb.AppendLine("Identite Windows        : " + (report.UseDefaultCredentials ? "oui" : "non (identifiants DPAPI)"));
                sb.AppendLine("credentials.dat         : " + (report.CredentialsFileExists ? "present" : "absent"));
                sb.AppendLine("OVH Hosted Exchange     : URL EWS = https://ex?.mail.ovh.net/EWS/Exchange.asmx (remplacer ? par le numero du serveur, " +
                              "espace client OVHcloud ; Private Exchange : nom d'hote de la plateforme)");
                foreach (var candidate in report.AutodiscoverCandidates)
                {
                    sb.AppendLine("Candidat autodiscover   : " + candidate);
                }

                Console.Out.Write(sb.ToString());
            }

            return 0;
        }

        private static int RunSaveCredentials(Options options, ILog log)
        {
            var settings = SettingsStore.Load();
            var user = !string.IsNullOrWhiteSpace(options.UserName) ? options.UserName : settings.CredentialUserName;
            if (string.IsNullOrWhiteSpace(user))
            {
                throw new EwsException(EwsErrorKind.Configuration,
                    "--user requis (adresse email de la boite, ex. prenom.nom@entreprise.fr ; ou DOMAINE\\utilisateur pour un Exchange on-premise)");
            }

            if (!options.Json)
            {
                Console.Error.Write("Mot de passe pour " + user + " : ");
            }

            var raw = Console.In.ReadLine() ?? "";
            string password;
            if (options.StdinBase64)
            {
                try
                {
                    password = Encoding.UTF8.GetString(Convert.FromBase64String(raw.Trim()));
                }
                catch (FormatException)
                {
                    throw new EwsException(EwsErrorKind.Configuration, "Mot de passe base64 invalide sur l'entree standard");
                }
            }
            else
            {
                password = raw;
            }

            if (password.Length == 0)
            {
                throw new EwsException(EwsErrorKind.Configuration, "Mot de passe vide");
            }

            CredentialStore.Save(AppPaths.CredentialsFile, user, options.Domain, password);
            settings.UseDefaultCredentials = false;
            settings.CredentialUserName = user;
            SettingsStore.Save(settings);
            log.Info("Identifiants enregistres (DPAPI) pour " + user);

            var report = new CredentialReport
            {
                Ok = true,
                UserName = user,
                File = AppPaths.CredentialsFile,
                Message = "Identifiants enregistres (DPAPI, utilisateur courant)"
            };

            if (options.Json) Console.Out.WriteLine(JsonStore.Serialize(report));
            else Console.Out.WriteLine(report.Message);
            return 0;
        }

        private static int RunClearCredentials(Options options)
        {
            CredentialStore.Delete(AppPaths.CredentialsFile);
            var report = new CredentialReport { Ok = true, Message = "Identifiants supprimes" };
            if (options.Json) Console.Out.WriteLine(JsonStore.Serialize(report));
            else Console.Out.WriteLine(report.Message);
            return 0;
        }

        private static int RunSelfTest(Options options)
        {
            var report = SelfTest.Run();
            if (options.Json)
            {
                Console.Out.WriteLine(JsonStore.Serialize(report));
            }
            else
            {
                foreach (var check in report.Checks)
                {
                    Console.Out.WriteLine((check.Passed ? "[OK]   " : "[ECHEC] ") + check.Name);
                }

                Console.Out.WriteLine(report.Ok ? "Autotest reussi." : "Autotest en echec.");
            }

            return report.Ok ? 0 : 1;
        }

        private static void ApplyOverrides(AppSettings settings, Options options)
        {
            if (!string.IsNullOrWhiteSpace(options.Email)) settings.SmtpAddress = options.Email.Trim();
            if (!string.IsNullOrWhiteSpace(options.EwsUrl)) settings.EwsUrl = options.EwsUrl.Trim();
            if (options.Insecure) settings.AllowUntrustedCertificate = true;
            if (options.TimeoutSeconds > 0) settings.HttpTimeoutSeconds = options.TimeoutSeconds;
        }

        private static string RequireAddress(AppSettings settings)
        {
            if (string.IsNullOrWhiteSpace(settings.SmtpAddress))
            {
                throw new EwsException(EwsErrorKind.Configuration,
                    "Adresse SMTP non configuree : renseignez-la dans Parametres (add-in) ou avec --email adresse@domaine.");
            }

            return settings.SmtpAddress.Trim();
        }

        private static void WriteOutcome(Options options, ApplyOutcome outcome)
        {
            if (options.Json)
            {
                Console.Out.WriteLine(JsonStore.Serialize(outcome));
            }
            else
            {
                Console.Out.WriteLine("[" + outcome.Result + "] " + outcome.Detail);
            }
        }

        private static void WriteError(Options options, string message, string kind)
        {
            if (options.Json)
            {
                Console.Out.WriteLine(JsonStore.Serialize(new ErrorReport { Ok = false, Error = message, Kind = kind }));
            }
            else
            {
                Console.Error.WriteLine("ERREUR : " + message);
            }
        }

        /// <summary>
        /// Force la sortie standard en UTF-8 (sans BOM) : l'add-in lit stdout en UTF-8
        /// et les noms de regles / dates formatees contiennent des accents.
        /// </summary>
        private static void ConfigureConsole()
        {
            try
            {
                Console.OutputEncoding = new UTF8Encoding(false);
            }
            catch (Exception)
            {
                // Pas de console (tache planifiee) : rien a configurer.
            }
        }

        private static void EnableTls()
        {
            try
            {
                ServicePointManager.SecurityProtocol |= SecurityProtocolType.Tls12 | SecurityProtocolType.Tls11 | SecurityProtocolType.Tls;
                ServicePointManager.Expect100Continue = false;
                ServicePointManager.DefaultConnectionLimit = 4;
            }
            catch (Exception)
            {
                // Ignore.
            }
        }

        private static void PrintTestReport(TestEwsReport report)
        {
            var sb = new StringBuilder();
            sb.AppendLine("Connexion EWS    : OK");
            sb.AppendLine("URL EWS          : " + report.EwsUrl);
            sb.AppendLine("Boite            : " + report.SmtpAddress);
            sb.AppendLine("Authentification : " + (report.AuthMode == "windows" ? "Windows (identite courante)" : "Identifiants enregistres (DPAPI)"));
            sb.AppendLine("Version demandee : " + report.RequestServerVersion);
            sb.AppendLine("Etat absence     : " + report.State);
            sb.AppendLine("Debut (UTC)      : " + FormatUtc(report.StartUtc));
            sb.AppendLine("Fin (UTC)        : " + FormatUtc(report.EndUtc));
            sb.AppendLine("Audience externe : " + report.Audience);
            sb.AppendLine("Message interne  : " + report.InternalLength + " caractere(s)");
            sb.AppendLine("Message externe  : " + report.ExternalLength + " caractere(s)");
            Console.Out.Write(sb.ToString());
        }

        private static void PrintStatus(StatusReport report)
        {
            var sb = new StringBuilder();
            sb.AppendLine("Dossier               : " + report.Home);
            sb.AppendLine("Genere le (UTC)       : " + report.GeneratedAtUtc);
            sb.AppendLine("Exchange configure    : " + (report.Configured ? "oui (" + report.SmtpAddress + ")" : "non (adresse SMTP vide)"));

            if (report.Configured)
            {
                sb.AppendLine("URL EWS               : " + (string.IsNullOrEmpty(report.EwsUrl) ? "(non resolue)" : report.EwsUrl));
                var exchange = report.Exchange;
                if (exchange != null && exchange.Reachable)
                {
                    var owned = exchange.OwnedByUs
                        ? " [programmee par OutlookOof]"
                        : (string.Equals(exchange.State, "Disabled", StringComparison.OrdinalIgnoreCase) ? "" : " [hors OutlookOof]");
                    sb.AppendLine("Absence Exchange      : " + exchange.State + DescribeExchangeWindow(exchange) + owned);
                    sb.AppendLine("Message interne       : " + FirstLine(exchange.InternalMessage));
                    sb.AppendLine("Message externe       : " + FirstLine(exchange.ExternalMessage) + " (audience " + exchange.Audience + ")");
                }
                else
                {
                    sb.AppendLine("Absence Exchange      : injoignable - " + ((exchange == null ? null : exchange.Error) ?? "erreur inconnue"));
                }
            }

            if (!string.IsNullOrEmpty(report.Warning))
            {
                sb.AppendLine("Avertissement         : " + report.Warning);
            }

            if (report.LastRun != null)
            {
                sb.AppendLine("Derniere execution    : " + report.LastRun.AtUtc + " " + report.LastRun.Result + " - " + report.LastRun.Detail);
            }

            sb.AppendLine("Regles (" + report.Rules.Count + ") :");
            if (report.Rules.Count == 0) sb.AppendLine("  (aucune)");
            foreach (var rule in report.Rules)
            {
                sb.AppendLine("  " + (rule.Enabled ? "[x]" : "[ ]") + " " + rule.Name + " (priorite " + rule.Priority + ") : " + rule.ScheduleText);
            }

            sb.AppendLine("Prochaines occurrences :");
            if (report.Occurrences.Count == 0) sb.AppendLine("  (aucune)");
            foreach (var occurrence in report.Occurrences)
            {
                sb.AppendLine("  " + occurrence.StartLocal + " -> " + occurrence.EndLocal + "  " + occurrence.RuleName);
            }

            Console.Out.Write(sb.ToString());
        }

        private static string DescribeExchangeWindow(ExchangeStatus exchange)
        {
            var start = ParseUtc(exchange.StartUtc);
            var end = ParseUtc(exchange.EndUtc);
            if (!start.HasValue || !end.HasValue) return "";

            var localStart = TimeZoneInfo.ConvertTimeFromUtc(start.Value, TimeZoneInfo.Local);
            var localEnd = TimeZoneInfo.ConvertTimeFromUtc(end.Value, TimeZoneInfo.Local);
            return " du " + localStart.ToString("dd/MM/yyyy HH:mm") + " au " + localEnd.ToString("dd/MM/yyyy HH:mm");
        }

        private static DateTime? ParseUtc(string text)
        {
            if (string.IsNullOrWhiteSpace(text)) return null;
            if (DateTime.TryParse(text, CultureInfo.InvariantCulture, DateTimeStyles.RoundtripKind, out var value))
            {
                return DateTime.SpecifyKind(value, DateTimeKind.Utc);
            }

            return null;
        }

        private static string FormatUtc(string text)
        {
            var value = ParseUtc(text);
            return value.HasValue ? value.Value.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture) + "Z" : "(non defini)";
        }

        private static string FirstLine(string text)
        {
            if (string.IsNullOrEmpty(text)) return "(vide)";
            var line = text.Replace("\r", "").Split('\n')[0].Trim();
            if (line.Length > 80) line = line.Substring(0, 80) + "...";
            return line;
        }

        private static void PrintUsage()
        {
            Console.Out.WriteLine("OutlookOof.Scheduler - planificateur d'absence Outlook / Exchange (OVH Hosted Exchange, Private Exchange, on-premise)");
            Console.Out.WriteLine();
            Console.Out.WriteLine("Utilisation : OutlookOof.Scheduler.exe [commande] [options]");
            Console.Out.WriteLine();
            Console.Out.WriteLine("Commandes :");
            Console.Out.WriteLine("  (aucune) / run        Applique l'occurrence active ou la prochaine (utilise par la tache planifiee)");
            Console.Out.WriteLine("  --apply-now           Force l'application immediate (ignore une absence manuelle)");
            Console.Out.WriteLine("  --disable             Desactive l'absence (si geree par OutlookOof, ou --force)");
            Console.Out.WriteLine("  --status              Etat : regles, prochaines occurrences, absence Exchange");
            Console.Out.WriteLine("  --test-ews            Teste la connexion EWS et relit l'absence");
            Console.Out.WriteLine("  --detect              Affiche domaine, utilisateur, email annuaire, candidats autodiscover, URL OVH");
            Console.Out.WriteLine("  --save-credentials    Enregistre l'adresse email de la boite + mot de passe (DPAPI), lus sur l'entree standard");
            Console.Out.WriteLine("  --clear-credentials   Supprime credentials.dat");
            Console.Out.WriteLine("  --selftest            Verifie le moteur de recurrence embarque");
            Console.Out.WriteLine();
            Console.Out.WriteLine("Options :");
            Console.Out.WriteLine("  --json                Sortie JSON (stdout)");
            Console.Out.WriteLine("  --dry-run             Simulation sans ecriture Exchange");
            Console.Out.WriteLine("  --force               Ignore la protection en cas d'absence manuelle");
            Console.Out.WriteLine("  --offline             --status sans interroger Exchange");
            Console.Out.WriteLine("  --insecure            Accepte un certificat serveur non approuve");
            Console.Out.WriteLine("  --email <adresse>     Adresse SMTP (sinon settings.json)");
            Console.Out.WriteLine("  --ews-url <url>       URL EWS (sinon autodiscover / settings.json)");
            Console.Out.WriteLine("  --timeout <secondes>  Delai HTTP (defaut 30)");
            Console.Out.WriteLine("  --user <adresse>      Utilisateur pour --save-credentials (adresse email OVH ; ou DOMAINE\\u en on-premise)");
            Console.Out.WriteLine("  --domain <domaine>    Domaine pour --save-credentials (on-premise uniquement ; vide pour OVH)");
            Console.Out.WriteLine();
            Console.Out.WriteLine("Codes de sortie : 0 OK, 2 configuration, 3 EWS/reseau/auth, 4 absence manuelle protegee, 1 erreur.");
        }
    }
}
