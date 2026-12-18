using System;
using System.Security.Cryptography;
using System.Text;
using OutlookOof.Core.Model;

namespace OutlookOof.Core.Security
{
    public static class OofFingerprint
    {
        public static string Compute(string internalMessage, string externalMessage, ExternalAudience audience)
        {
            var payload = Normalize(internalMessage) + "\u0001" +
                          Normalize(externalMessage) + "\u0001" +
                          audience.ToString();

            using (var sha = SHA256.Create())
            {
                var hash = sha.ComputeHash(Encoding.UTF8.GetBytes(payload));
                var sb = new StringBuilder(hash.Length * 2);
                foreach (var b in hash)
                {
                    sb.Append(b.ToString("x2"));
                }

                return sb.ToString();
            }
        }

        public static string Normalize(string text)
        {
            if (string.IsNullOrEmpty(text)) return "";
            var normalized = text.Replace("\r\n", "\n").Replace('\r', '\n');
            var lines = normalized.Split('\n');
            for (var i = 0; i < lines.Length; i++)
            {
                lines[i] = lines[i].TrimEnd();
            }

            return string.Join("\n", lines).Trim();
        }
    }
}
