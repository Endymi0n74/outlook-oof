using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Xml.Linq;

namespace OutlookOof.Scheduler.Ews
{
    /// <summary>
    /// Autodiscover POX (Outlook 2006/2006a) : decouverte de l'URL EWS a partir de l'adresse SMTP.
    /// </summary>
    public static class Autodiscover
    {
        public const string RequestSchema = "http://schemas.microsoft.com/exchange/autodiscover/outlook/requestschema/2006";
        public const string ResponseSchema = "http://schemas.microsoft.com/exchange/autodiscover/outlook/responseschema/2006a";

        public static IReadOnlyList<string> BuildCandidates(string smtpAddress, string explicitUrl)
        {
            var candidates = new List<string>();
            if (!string.IsNullOrWhiteSpace(explicitUrl))
            {
                candidates.Add(explicitUrl.Trim());
            }

            var at = smtpAddress == null ? -1 : smtpAddress.LastIndexOf('@');
            if (at < 0 || at == smtpAddress.Length - 1) return candidates;

            var domain = smtpAddress.Substring(at + 1).Trim().ToLowerInvariant();
            AddDomainCandidates(domain, candidates);

            var dot = domain.IndexOf('.');
            if (dot > 0)
            {
                var parent = domain.Substring(dot + 1);
                if (parent.Contains(".")) AddDomainCandidates(parent, candidates);
            }

            return candidates;
        }

        public static string BuildRequest(string smtpAddress)
        {
            XNamespace ns = RequestSchema;
            var doc = new XDocument(
                new XDeclaration("1.0", "utf-8", null),
                new XElement(ns + "Autodiscover",
                    new XElement(ns + "Request",
                        new XElement(ns + "EMailAddress", smtpAddress),
                        new XElement(ns + "AcceptableResponseSchema", ResponseSchema))));

            return doc.ToString(SaveOptions.DisableFormatting);
        }

        public static string ParseResponse(string xml, string requestUrl)
        {
            if (string.IsNullOrWhiteSpace(xml))
            {
                throw new EwsException(EwsErrorKind.Protocol, "Reponse autodiscover vide.");
            }

            XDocument doc;
            try
            {
                doc = XDocument.Parse(xml);
            }
            catch (Exception ex)
            {
                throw new EwsException(EwsErrorKind.Protocol, "Reponse autodiscover non XML.", ex);
            }

            string exchangeFromServer = null;
            string external = null;

            foreach (var protocol in doc.Descendants().Where(e => e.Name.LocalName == "Protocol"))
            {
                var type = ChildValue(protocol, "Type");
                var ewsUrl = ChildValue(protocol, "EwsUrl") ?? ChildValue(protocol, "ExternalEwsUrl");
                var server = ChildValue(protocol, "Server");

                if (string.Equals(type, "EXCH", StringComparison.OrdinalIgnoreCase))
                {
                    if (!string.IsNullOrWhiteSpace(ewsUrl)) return MakeAbsolute(requestUrl, ewsUrl);
                    if (!string.IsNullOrWhiteSpace(server))
                    {
                        exchangeFromServer = "https://" + server.TrimEnd('/') + "/EWS/Exchange.asmx";
                    }
                }
                else if (string.Equals(type, "EXPR", StringComparison.OrdinalIgnoreCase))
                {
                    if (!string.IsNullOrWhiteSpace(ewsUrl)) external = MakeAbsolute(requestUrl, ewsUrl);
                }
            }

            if (exchangeFromServer != null) return exchangeFromServer;
            if (external != null) return external;

            var error = doc.Descendants().FirstOrDefault(e => e.Name.LocalName == "Error");
            if (error != null)
            {
                var message = ChildValue(error, "Message") ?? error.Value.Trim();
                throw new EwsException(EwsErrorKind.Ews, "Autodiscover a renvoye une erreur : " + message);
            }

            return null;
        }

        private static void AddDomainCandidates(string domain, List<string> candidates)
        {
            var urls = new[]
            {
                "https://autodiscover." + domain + "/autodiscover/autodiscover.xml",
                "https://" + domain + "/autodiscover/autodiscover.xml"
            };

            foreach (var url in urls)
            {
                if (!candidates.Contains(url, StringComparer.OrdinalIgnoreCase)) candidates.Add(url);
            }
        }

        private static string ChildValue(XElement parent, string localName)
        {
            var child = parent.Elements().FirstOrDefault(e => e.Name.LocalName == localName);
            return child == null ? null : child.Value.Trim();
        }

        private static string MakeAbsolute(string requestUrl, string value)
        {
            if (Uri.TryCreate(value, UriKind.Absolute, out var absolute))
            {
                return absolute.AbsoluteUri;
            }

            if (Uri.TryCreate(new Uri(requestUrl), value, out var combined))
            {
                return combined.AbsoluteUri;
            }

            return value;
        }
    }
}
