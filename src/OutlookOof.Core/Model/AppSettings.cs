namespace OutlookOof.Core.Model
{
    /// <summary>
    /// Configuration utilisateur, stockee dans data\settings.json.
    /// </summary>
    public sealed class AppSettings
    {
        public int Version { get; set; } = 1;

        /// <summary>Adresse SMTP de la boite (ex. prenom.nom@entreprise.fr). Requise pour EWS.</summary>
        public string SmtpAddress { get; set; } = "";

        /// <summary>URL EWS complete. Vide = autodiscover.</summary>
        /// <remarks>
        /// OVH Hosted Exchange : https://ex?.mail.ovh.net/EWS/Exchange.asmx (remplacer ? par le
        /// numero du serveur, visible dans l'espace client OVHcloud). Private Exchange : nom
        /// d'hote choisi pour la plateforme.
        /// </remarks>
        public string EwsUrl { get; set; } = "";

        /// <summary>URL d'autodiscover explicite (optionnelle).</summary>
        public string AutodiscoverUrl { get; set; } = "";

        /// <summary>Version annoncee au serveur Exchange (Exchange2010_SP1 par defaut, accepte par Exchange 2010 SP1+ et par Exchange SE/OVH).</summary>
        public string RequestServerVersion { get; set; } = "Exchange2010_SP1";

        /// <summary>
        /// Utiliser l'identite Windows (NTLM/Kerberos). Reserve a un Exchange on-premise dans le
        /// domaine. Desactive par defaut : un Exchange heberge (OVH) s'authentifie avec l'adresse
        /// email de la boite et son mot de passe (identifiants DPAPI).
        /// </summary>
        public bool UseDefaultCredentials { get; set; } = false;

        /// <summary>Nom d'utilisateur si UseDefaultCredentials = false (adresse email OVH, ou DOMAINE\utilisateur en on-premise).</summary>
        public string CredentialUserName { get; set; } = "";

        /// <summary>Fuseau Windows (Romance Standard Time = Europe/Paris).</summary>
        public string TimeZoneId { get; set; } = "Romance Standard Time";

        /// <summary>Horizon de programmation : on programme l'occurrence la plus proche dans cette fenetre.</summary>
        public int HorizonDays { get; set; } = 60;

        /// <summary>Accepter un certificat serveur non approuve (diagnostic uniquement).</summary>
        public bool AllowUntrustedCertificate { get; set; } = false;

        public bool UseSystemProxy { get; set; } = true;
        public string ProxyUrl { get; set; } = "";

        /// <summary>Culture utilisee pour formater les dates dans les messages.</summary>
        public string Culture { get; set; } = "fr-FR";

        /// <summary>Audience externe par defaut (none|contacts|all).</summary>
        public string DefaultExternalAudience { get; set; } = "all";

        public int MaxOccurrences { get; set; } = 500;
        public int HttpTimeoutSeconds { get; set; } = 30;
    }
}
