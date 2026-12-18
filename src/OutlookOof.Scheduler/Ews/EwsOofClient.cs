using System;
using System.IO;
using System.Net;
using System.Text;
using OutlookOof.Core.Model;
using OutlookOof.Core.Storage;
using OutlookOof.Scheduler.Ews;
using OutlookOof.Scheduler.Logging;
using OutlookOof.Scheduler.Security;

namespace OutlookOof.Scheduler.Ews
{
    /// <summary>
    /// Client EWS minimal pour l'absence : GetUserOofSettings / SetUserOofSettings.
    /// Authentification : identifiants stockes (adresse email + mot de passe, DPAPI) par defaut
    /// pour un Exchange heberge (OVH), ou identite Windows pour un Exchange on-premise.
    /// </summary>
    public sealed class EwsOofClient
    {
        private readonly AppSettings _settings;
        private readonly string _smtpAddress;
        private readonly ILog _log;
        private readonly int _timeoutMs;
        private string _resolvedUrl;

        public EwsOofClient(AppSettings settings, string smtpAddress, ILog log)
        {
            _settings = settings ?? throw new ArgumentNullException(nameof(settings));
            _smtpAddress = smtpAddress ?? throw new ArgumentNullException(nameof(smtpAddress));
            _log = log;
            var seconds = settings.HttpTimeoutSeconds > 0 ? settings.HttpTimeoutSeconds : 30;
            _timeoutMs = seconds * 1000;
        }

        public string SmtpAddress => _smtpAddress;

        /// <summary>URL EWS resolue (configuree ou via autodiscover).</summary>
        public string EwsUrl
        {
            get
            {
                if (_resolvedUrl == null) _resolvedUrl = ResolveUrl();
                return _resolvedUrl;
            }
        }

        /// <summary>URL deja resolue, sans relancer de decouverte.</summary>
        public string ResolvedUrl => _resolvedUrl;

        public OofInfo GetOof()
        {
            var body = EwsXml.BuildGetUserOofRequest(_smtpAddress, _settings.RequestServerVersion);
            var xml = SendSoap(EwsUrl, body, EwsXml.GetAction);
            return EwsXml.ParseGetUserOofResponse(xml);
        }

        public void SetScheduled(DateTime startUtc, DateTime endUtc, string internalMessage, string externalMessage, ExternalAudience audience)
        {
            var body = EwsXml.BuildSetUserOofRequest(
                _smtpAddress,
                _settings.RequestServerVersion,
                "Scheduled",
                DateTime.SpecifyKind(startUtc, DateTimeKind.Utc),
                DateTime.SpecifyKind(endUtc, DateTimeKind.Utc),
                internalMessage,
                externalMessage,
                EwsXml.ToEwsAudience(audience));

            var xml = SendSoap(EwsUrl, body, EwsXml.SetAction);
            EwsXml.ParseSetUserOofResponse(xml);
        }

        public void SetDisabled()
        {
            var body = EwsXml.BuildSetUserOofRequest(
                _smtpAddress,
                _settings.RequestServerVersion,
                "Disabled",
                null,
                null,
                null,
                null,
                "All");

            var xml = SendSoap(EwsUrl, body, EwsXml.SetAction);
            EwsXml.ParseSetUserOofResponse(xml);
        }

        private string ResolveUrl()
        {
            if (!string.IsNullOrWhiteSpace(_settings.EwsUrl))
            {
                return _settings.EwsUrl.Trim();
            }

            var candidates = Autodiscover.BuildCandidates(_smtpAddress, _settings.AutodiscoverUrl);
            foreach (var candidate in candidates)
            {
                try
                {
                    var xml = SendAutodiscover(candidate);
                    var url = Autodiscover.ParseResponse(xml, candidate);
                    if (!string.IsNullOrWhiteSpace(url))
                    {
                        _log?.Info("Autodiscover OK via " + candidate + " -> " + url);
                        return url;
                    }

                    _log?.Warn("Autodiscover " + candidate + " : aucune URL EWS dans la reponse.");
                }
                catch (Exception ex)
                {
                    _log?.Warn("Autodiscover " + candidate + " : " + ex.Message);
                }
            }

            var at = _smtpAddress.LastIndexOf('@');
            var domain = at >= 0 ? _smtpAddress.Substring(at + 1) : _smtpAddress;
            var fallback = "https://" + domain + "/EWS/Exchange.asmx";
            _log?.Warn("Autodiscover en echec ; utilisation de l'URL par defaut " + fallback +
                       " (OVH Hosted Exchange : renseignez l'URL EWS https://ex?.mail.ovh.net/EWS/Exchange.asmx, numero de serveur visible dans l'espace client OVHcloud)");
            return fallback;
        }

        private string SendAutodiscover(string url)
        {
            var body = Autodiscover.BuildRequest(_smtpAddress);
            var result = PostXml(url, body, "text/xml; charset=utf-8", "text/xml", null, 5);
            if (result.StatusCode == 401 || result.StatusCode == 403)
            {
                throw new EwsException(EwsErrorKind.Authentication, "autodiscover refuse l'authentification (HTTP " + result.StatusCode + ")");
            }

            if (result.StatusCode < 200 || result.StatusCode >= 300)
            {
                var fault = EwsXml.TryExtractFault(result.Body);
                throw new EwsException(EwsErrorKind.Protocol, "HTTP " + result.StatusCode + (fault != null ? " : " + fault : ""));
            }

            return result.Body;
        }

        private string SendSoap(string url, string body, string soapAction)
        {
            var result = PostXml(url, body, "text/xml; charset=utf-8", "text/xml", soapAction, 0);

            if (result.StatusCode == 401 || result.StatusCode == 403)
            {
                throw new EwsException(EwsErrorKind.Authentication,
                    "Authentification refusee par Exchange (HTTP " + result.StatusCode + "). " +
                    "Verifiez l'adresse email de la boite et le mot de passe enregistres (OutlookOof : Parametres, " +
                    "ou --save-credentials --user adresse@domaine). Pour OVH : l'identite Windows ne s'applique pas ; " +
                    "verifiez aussi que la politique d'authentification OVHcloud n'interdit pas l'authentification " +
                    "heritee (Basic) sur Web Services et Autodiscover.");
            }

            if (result.StatusCode == 404)
            {
                throw new EwsException(EwsErrorKind.Protocol, "URL EWS introuvable (HTTP 404) : " + url);
            }

            if (result.StatusCode < 200 || result.StatusCode >= 300)
            {
                var fault = EwsXml.TryExtractFault(result.Body);
                var detail = fault ?? Truncate(result.Body, 400);
                throw new EwsException(EwsErrorKind.Soap, "Exchange a repondu HTTP " + result.StatusCode + (string.IsNullOrEmpty(detail) ? "" : " : " + detail));
            }

            return result.Body;
        }

        private HttpResult PostXml(string url, string body, string contentType, string accept, string soapAction, int maxRedirects)
        {
            var current = url;
            for (var hop = 0; hop <= maxRedirects; hop++)
            {
                var request = (HttpWebRequest)WebRequest.Create(current);
                request.Method = "POST";
                request.ContentType = contentType;
                request.Accept = accept;
                if (!string.IsNullOrEmpty(soapAction)) request.Headers["SOAPAction"] = "\"" + soapAction + "\"";
                request.UserAgent = "OutlookOof/1.0";
                request.Credentials = BuildCredentials();
                request.PreAuthenticate = false;
                request.AllowAutoRedirect = false;
                request.Timeout = _timeoutMs;
                request.ReadWriteTimeout = _timeoutMs;
                request.ServicePoint.Expect100Continue = false;

                if (!_settings.UseSystemProxy)
                {
                    request.Proxy = null;
                }
                else if (!string.IsNullOrWhiteSpace(_settings.ProxyUrl))
                {
                    request.Proxy = new WebProxy(_settings.ProxyUrl.Trim());
                }

                if (_settings.AllowUntrustedCertificate)
                {
                    request.ServerCertificateValidationCallback = (sender, certificate, chain, errors) => true;
                }

                var bytes = Encoding.UTF8.GetBytes(body);
                HttpWebResponse response = null;
                try
                {
                    request.ContentLength = bytes.Length;
                    using (var stream = request.GetRequestStream())
                    {
                        stream.Write(bytes, 0, bytes.Length);
                    }

                    response = (HttpWebResponse)request.GetResponse();
                }
                catch (WebException ex)
                {
                    response = ex.Response as HttpWebResponse;
                    if (response == null)
                    {
                        throw new EwsException(EwsErrorKind.Network,
                            "Connexion impossible a " + current + " : " + ex.Message, ex);
                    }
                }
                catch (IOException ex)
                {
                    throw new EwsException(EwsErrorKind.Network,
                        "Connexion impossible a " + current + " : " + ex.Message, ex);
                }

                using (response)
                {
                    var text = ReadBody(response);
                    var code = (int)response.StatusCode;
                    var location = response.Headers["Location"];

                    if (code >= 300 && code < 400 && !string.IsNullOrEmpty(location) && hop < maxRedirects)
                    {
                        current = new Uri(new Uri(current), location).AbsoluteUri;
                        continue;
                    }

                    return new HttpResult { StatusCode = code, Body = text, FinalUrl = current };
                }
            }

            throw new EwsException(EwsErrorKind.Network, "Trop de redirections HTTP pour " + url);
        }

        private ICredentials BuildCredentials()
        {
            if (_settings.UseDefaultCredentials)
            {
                return CredentialCache.DefaultCredentials;
            }

            return CredentialStore.Load(AppPaths.CredentialsFile);
        }

        private static string ReadBody(HttpWebResponse response)
        {
            try
            {
                using (var stream = response.GetResponseStream())
                {
                    if (stream == null) return "";
                    using (var reader = new StreamReader(stream, Encoding.UTF8))
                    {
                        return reader.ReadToEnd();
                    }
                }
            }
            catch (Exception)
            {
                return "";
            }
        }

        private static string Truncate(string text, int length)
        {
            if (string.IsNullOrEmpty(text) || text.Length <= length) return text ?? "";
            return text.Substring(0, length) + "...";
        }

        private sealed class HttpResult
        {
            public int StatusCode;
            public string Body;
            public string FinalUrl;
        }
    }
}
