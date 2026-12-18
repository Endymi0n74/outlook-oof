using System;
using System.Net;
using System.Security.Cryptography;
using System.Text;
using OutlookOof.Core.Storage;
using OutlookOof.Scheduler.Ews;

namespace OutlookOof.Scheduler.Security
{
    public sealed class CredentialRecord
    {
        public string UserName { get; set; }
        public string Domain { get; set; }
        public string ProtectedPassword { get; set; }
    }

    /// <summary>
    /// Identifiants optionnels chiffres par DPAPI (portee utilisateur courant).
    /// Utilises uniquement si settings.UseDefaultCredentials = false.
    /// </summary>
    public static class CredentialStore
    {
        private static readonly byte[] Entropy = Encoding.UTF8.GetBytes("OutlookOof.v1");

        public static bool Exists(string path)
        {
            return System.IO.File.Exists(path);
        }

        public static NetworkCredential Load(string path)
        {
            if (!System.IO.File.Exists(path))
            {
                throw new EwsException(EwsErrorKind.Configuration,
                    "Identifiants absents. Enregistrez-les avec : OutlookOof.Scheduler.exe --save-credentials --user adresse@domaine " +
                    "(adresse email de la boite OVH ; ou --user DOMAINE\\utilisateur pour un Exchange on-premise)");
            }

            try
            {
                var record = JsonStore.Load(path, () => (CredentialRecord)null);
                if (record == null || string.IsNullOrWhiteSpace(record.UserName) || string.IsNullOrWhiteSpace(record.ProtectedPassword))
                {
                    throw new EwsException(EwsErrorKind.Configuration, "Fichier d'identifiants invalide : " + path);
                }

                var encrypted = Convert.FromBase64String(record.ProtectedPassword);
                var plain = ProtectedData.Unprotect(encrypted, Entropy, DataProtectionScope.CurrentUser);
                var password = Encoding.UTF8.GetString(plain);

                var userName = record.UserName;
                var domain = record.Domain ?? "";
                SplitDomain(ref userName, ref domain);
                return new NetworkCredential(userName, password, domain);
            }
            catch (EwsException)
            {
                throw;
            }
            catch (Exception ex)
            {
                throw new EwsException(EwsErrorKind.Configuration, "Impossible de dechiffrer les identifiants : " + ex.Message, ex);
            }
        }

        public static void Save(string path, string userName, string domain, string password)
        {
            if (string.IsNullOrWhiteSpace(userName)) throw new ArgumentException("Nom d'utilisateur requis");
            if (string.IsNullOrEmpty(password)) throw new ArgumentException("Mot de passe requis");

            SplitDomain(ref userName, ref domain);
            var encrypted = ProtectedData.Protect(Encoding.UTF8.GetBytes(password), Entropy, DataProtectionScope.CurrentUser);
            var record = new CredentialRecord
            {
                UserName = userName,
                Domain = domain ?? "",
                ProtectedPassword = Convert.ToBase64String(encrypted)
            };

            JsonStore.Save(path, record);
        }

        public static void Delete(string path)
        {
            if (System.IO.File.Exists(path)) System.IO.File.Delete(path);
        }

        private static void SplitDomain(ref string userName, ref string domain)
        {
            if (string.IsNullOrEmpty(userName)) return;
            var slash = userName.IndexOf('\\');
            if (slash > 0)
            {
                if (string.IsNullOrWhiteSpace(domain)) domain = userName.Substring(0, slash);
                userName = userName.Substring(slash + 1);
            }

            domain = domain ?? "";
        }
    }
}
