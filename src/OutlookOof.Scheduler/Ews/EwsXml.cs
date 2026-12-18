using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using OutlookOof.Core.Model;

namespace OutlookOof.Scheduler.Ews
{
    /// <summary>
    /// Construction et lecture des messages SOAP Exchange Web Services pour l'absence.
    /// Les reponses sont lues par nom local (independant de la version du serveur).
    /// </summary>
    public static class EwsXml
    {
        public const string GetAction = "http://schemas.microsoft.com/exchange/services/2006/messages/GetUserOofSettings";
        public const string SetAction = "http://schemas.microsoft.com/exchange/services/2006/messages/SetUserOofSettings";

        private static readonly XNamespace Soap = "http://schemas.xmlsoap.org/soap/envelope/";
        private static readonly XNamespace Types = "http://schemas.microsoft.com/exchange/services/2006/types";
        private static readonly XNamespace Messages = "http://schemas.microsoft.com/exchange/services/2006/messages";

        public static string ToEwsAudience(ExternalAudience audience)
        {
            switch (audience)
            {
                case ExternalAudience.None: return "None";
                case ExternalAudience.Contacts: return "Known";
                default: return "All";
            }
        }

        public static string ToApiAudience(string ewsAudience)
        {
            switch ((ewsAudience ?? "").Trim().ToLowerInvariant())
            {
                case "none": return "none";
                case "known":
                case "contacts":
                case "contactsonly": return "contacts";
                default: return "all";
            }
        }

        public static ExternalAudience FromEwsAudience(string ewsAudience)
        {
            switch (ToApiAudience(ewsAudience))
            {
                case "none": return ExternalAudience.None;
                case "contacts": return ExternalAudience.Contacts;
                default: return ExternalAudience.All;
            }
        }

        public static string BuildGetUserOofRequest(string smtpAddress, string serverVersion)
        {
            var body = new XElement(Messages + "GetUserOofSettingsRequest",
                new XElement(Types + "Mailbox",
                    new XElement(Types + "Address", smtpAddress)));
            return BuildEnvelope(body, serverVersion);
        }

        public static string BuildSetUserOofRequest(
            string smtpAddress,
            string serverVersion,
            string state,
            DateTime? startUtc,
            DateTime? endUtc,
            string internalMessage,
            string externalMessage,
            string ewsAudience)
        {
            var settings = new XElement(Types + "UserOofSettings",
                new XElement(Types + "OofState", state),
                new XElement(Types + "ExternalAudience", ewsAudience));

            if (startUtc.HasValue && endUtc.HasValue)
            {
                settings.Add(new XElement(Types + "Duration",
                    new XElement(Types + "StartTime", FormatUtc(startUtc.Value)),
                    new XElement(Types + "EndTime", FormatUtc(endUtc.Value))));
            }

            if (internalMessage != null)
            {
                settings.Add(new XElement(Types + "InternalReply",
                    new XElement(Types + "Message", internalMessage)));
            }

            if (externalMessage != null)
            {
                settings.Add(new XElement(Types + "ExternalReply",
                    new XElement(Types + "Message", externalMessage)));
            }

            var body = new XElement(Messages + "SetUserOofSettingsRequest",
                new XElement(Types + "Mailbox",
                    new XElement(Types + "Address", smtpAddress)),
                settings);

            return BuildEnvelope(body, serverVersion);
        }

        public static OofInfo ParseGetUserOofResponse(string xml)
        {
            var doc = ParseEnvelope(xml);
            ThrowIfResponseError(doc);

            var oof = First(doc.Root, "OofSettings");
            if (oof == null)
            {
                throw new EwsException(EwsErrorKind.Protocol, "Reponse GetUserOofSettings sans element OofSettings.");
            }

            var info = new OofInfo
            {
                State = Value(oof, "OofState") ?? "Disabled",
                Audience = Value(oof, "ExternalAudience") ?? "All",
                InternalMessage = Value(First(oof, "InternalReply"), "Message") ?? "",
                ExternalMessage = Value(First(oof, "ExternalReply"), "Message") ?? ""
            };

            var duration = First(oof, "Duration");
            if (duration != null)
            {
                info.StartUtc = ParseUtc(Value(duration, "StartTime"));
                info.EndUtc = ParseUtc(Value(duration, "EndTime"));
            }

            return info;
        }

        public static void ParseSetUserOofResponse(string xml)
        {
            var doc = ParseEnvelope(xml);
            ThrowIfResponseError(doc);
        }

        /// <summary>Extrait un message d'erreur lisible d'une reponse SOAP ou EWS, ou null.</summary>
        public static string TryExtractFault(string xml)
        {
            if (string.IsNullOrWhiteSpace(xml)) return null;
            try
            {
                var doc = XDocument.Parse(xml);
                var fault = First(doc.Root, "Fault");
                if (fault != null)
                {
                    var code = Value(fault, "faultcode") ?? Value(fault, "Value") ?? "Fault";
                    var message = Value(fault, "faultstring") ?? Value(fault, "Text") ?? fault.Value;
                    return code + " : " + message.Trim();
                }

                var responseCode = Value(doc.Root, "ResponseCode");
                if (!string.IsNullOrEmpty(responseCode) &&
                    !string.Equals(responseCode, "NoError", StringComparison.OrdinalIgnoreCase))
                {
                    var messageText = Value(doc.Root, "MessageText");
                    return responseCode + (string.IsNullOrWhiteSpace(messageText) ? "" : " : " + messageText);
                }
            }
            catch (Exception)
            {
                // Pas du XML exploitable.
            }

            return null;
        }

        public static string FormatUtc(DateTime value)
        {
            var utc = value.Kind == DateTimeKind.Utc ? value : value.ToUniversalTime();
            return utc.ToString("yyyy-MM-dd'T'HH:mm:ss'Z'", CultureInfo.InvariantCulture);
        }

        private static string BuildEnvelope(XElement body, string serverVersion)
        {
            if (string.IsNullOrWhiteSpace(serverVersion)) serverVersion = "Exchange2010_SP1";

            var doc = new XDocument(
                new XDeclaration("1.0", "utf-8", null),
                new XElement(Soap + "Envelope",
                    new XAttribute(XNamespace.Xmlns + "soap", Soap.NamespaceName),
                    new XAttribute(XNamespace.Xmlns + "t", Types.NamespaceName),
                    new XAttribute(XNamespace.Xmlns + "m", Messages.NamespaceName),
                    new XElement(Soap + "Header",
                        new XElement(Types + "RequestServerVersion", new XAttribute("Version", serverVersion.Trim()))),
                    new XElement(Soap + "Body", body)));

            using (var stream = new MemoryStream())
            {
                var settings = new XmlWriterSettings { Encoding = new UTF8Encoding(false), Indent = false };
                using (var writer = XmlWriter.Create(stream, settings))
                {
                    doc.Save(writer);
                }

                return Encoding.UTF8.GetString(stream.ToArray());
            }
        }

        private static XDocument ParseEnvelope(string xml)
        {
            if (string.IsNullOrWhiteSpace(xml))
            {
                throw new EwsException(EwsErrorKind.Protocol, "Reponse vide d'Exchange.");
            }

            XDocument doc;
            try
            {
                doc = XDocument.Parse(xml);
            }
            catch (Exception ex)
            {
                throw new EwsException(EwsErrorKind.Protocol, "Reponse Exchange non XML (" + ex.Message + ") : " + Truncate(xml, 200), ex);
            }

            if (doc.Root == null)
            {
                throw new EwsException(EwsErrorKind.Protocol, "Reponse Exchange vide.");
            }

            var fault = First(doc.Root, "Fault");
            if (fault != null)
            {
                var code = Value(fault, "faultcode") ?? Value(fault, "Value") ?? "Fault";
                var message = Value(fault, "faultstring") ?? Value(fault, "Text") ?? fault.Value;
                throw new EwsException(EwsErrorKind.Soap, "Erreur SOAP Exchange " + code + " : " + message.Trim());
            }

            return doc;
        }

        private static void ThrowIfResponseError(XDocument doc)
        {
            var code = Value(doc.Root, "ResponseCode");
            if (string.IsNullOrEmpty(code) || string.Equals(code, "NoError", StringComparison.OrdinalIgnoreCase))
            {
                return;
            }

            var messageText = Value(doc.Root, "MessageText");
            throw new EwsException(EwsErrorKind.Ews,
                "Erreur Exchange " + code + (string.IsNullOrWhiteSpace(messageText) ? "" : " : " + messageText));
        }

        private static XElement First(XElement parent, string localName)
        {
            if (parent == null) return null;
            return parent.Descendants().FirstOrDefault(e => e.Name.LocalName == localName);
        }

        private static string Value(XElement parent, string localName)
        {
            var element = First(parent, localName);
            return element == null ? null : element.Value;
        }

        private static DateTime? ParseUtc(string text)
        {
            if (string.IsNullOrWhiteSpace(text)) return null;
            if (DateTime.TryParse(text, CultureInfo.InvariantCulture,
                DateTimeStyles.AdjustToUniversal | DateTimeStyles.AssumeUniversal, out var value))
            {
                return DateTime.SpecifyKind(value, DateTimeKind.Utc);
            }

            return null;
        }

        private static string Truncate(string text, int length)
        {
            if (string.IsNullOrEmpty(text) || text.Length <= length) return text ?? "";
            return text.Substring(0, length) + "...";
        }
    }
}
