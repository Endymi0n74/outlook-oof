# outlook-oof — mémoire projet

## Objet

Add-in COM Outlook classique Windows + planificateur (`OutlookOof.Scheduler.exe`) + tâche
planifiée utilisateur pour gérer **plusieurs messages d'absence (Out-of-Office) programmés**
dans Exchange on-premise : dates ponctuelles et récurrence hebdomadaire (plages de nuit
incluses), plusieurs règles avec priorité, jetons `{name}` `{start}` `{end}` `{startDate}`
`{endDate}` `{startTime}` `{endTime}` `{startDay}` `{endDay}`, audience externe par règle.

Contraintes cibles : PC pro, Outlook classique, Exchange on-premise, auth Windows/domaine,
EWS joignable sans VPN, **aucun droit admin** (installation par utilisateur dans
`%LOCALAPPDATA%\OutlookOof`), **pas d'Entra ID / Azure / Graph / Power Automate**, PC
pouvant être éteint (l'absence est programmée côté Exchange via EWS `SetUserOofSettings`
avec `OofState=Scheduled`).

## État (2026-12-18)

- **Livrable prêt** : `dist\OutlookOof-1.0.0.zip` (359 783 octets, SHA-256
  `297260B01363D92580475920D2ED582217A26ADFCFBC8F005C1863419398F86F`) contenant le dossier
  `OutlookOof-1.0.0\` (install.ps1, uninstall.ps1, README.md, payload\ avec Addin/Core/
  Scheduler/Launcher/Newtonsoft + `.exe.config`). Stage : `dist\OutlookOof-1.0.0\`.
  `payload\OutlookOof.Addin.dll` : 59 392 octets, SHA-256
  `053B58D84BA24503BC2A28B7AA1F9FEC115E2FADA5279F10832E059E0EFC2FC2` (Core 31 744 o /
  `96FAC6D7A97536E5CC91B5435A12BF189F782AEF62E71C1B26A4C1F0938A08DA`, Scheduler 68 608 o /
  `1A705A82C74DDF4BEA487515F633E8243D7224E4BEEC3786C150E46C86AF279F`).
- **Exchange cible = OVH** (Hosted Exchange ou Private Exchange ; OVHcloud a migré toutes ses
  plateformes vers Exchange Server SE, schéma EWS `Exchange2016`). Conséquence : le PC cible
  n'a pas besoin d'être dans le domaine ; `AppSettings.UseDefaultCredentials = false` par
  défaut (identifiants stockés : adresse email complète de la boîte + mot de passe DPAPI) ;
  URL EWS Hosted = `https://ex?.mail.ovh.net/EWS/Exchange.asmx` (n° de serveur dans l'espace
  client OVHcloud ; Private Exchange = nom d'hôte de la plateforme) ; autodiscover via
  CNAME/SRV `autodiscover` → `ex?.mail.ovh.net`. 2FA OVH = OWA uniquement (EWS reste mot de
  passe). Attention : une politique d'authentification OVHcloud peut bloquer
  l'authentification héritée (Basic) sur `Web Services` (EWS) / `Autodiscover` → 401/403
  malgré des identifiants corrects (OutlookOof n'implémente pas OAuth) ; à faire autoriser
  côté OVH/administrateur.
- **Aucune installation réelle ni tâche planifiée ni clé HKCU laissée sur le PC de dev.**
  `D:\codex\outlook-oof\dev-data` sert aux essais locaux (`OUTLOOKOOF_HOME`).
- **Crash Outlook signalé par l'utilisateur : causes probables corrigées, pas de reproduction
  réelle possible sur ce PC de dev** (pas d'enregistrement HKCU sans accord, Outlook local
  hotmail). Corrections livrées : plus d'initialisation WinForms (`EnableVisualStyles` /
  `SetCompatibleTextRenderingDefault`) dans un constructeur statique atteignable pendant
  `OnDisconnection` (`EnsureVisualStyles` différée au premier affichage d'une fenêtre) ;
  `GetCustomUI` retourne `null` hors `Microsoft.Outlook.Explorer` et dans le `catch` ;
  interfaces locales duales alignées sur les PIAs (vérifié par `interop-contract.ps1`) ;
  enregistrement COM dans les deux vues du registre (64 bits + `Wow6432Node` pour Office 32
  bits) avec sous-clé de version `InprocServer32\1.0.0.0` ; garde `try/catch` autour des
  gestionnaires d'événements WinForms (`Guard` dans ManagerForm/SettingsForm/RuleEditForm) et
  `ShowUnexpected`/messages d'erreur sûrs si la fenêtre est déjà fermée.
- **Si le crash persiste**, il faut les symptômes du PC pro (étape : démarrage / affichage
  ruban / clic bouton / fermeture ; événement Observateur d'événements `Application Error` ou
  `.NET Runtime` avec module fautif et code d'exception ; `logs\addin-*.log` ; bitness
  d'Outlook 32/64 et version ; état `LoadBehavior` / liste « Compléments COM » désactivés).
- **Reste à valider sur le PC pro** (ce PC n'est pas dans le domaine, Outlook local =
  hotmail, KEYRA-PC hors domaine) : `--detect`, `--test-ews --verbose`, connexion réelle
  Exchange, essai de l'add-in dans Outlook. Rien n'a été testé contre un vrai Exchange.

## Architecture

- `src\OutlookOof.Core` (netstandard2.0, Newtonsoft.Json 13.0.3) : modèle `OofRule` /
  `ScheduleSpec` / `Occurrence`, `RuleValidator`, `RecurrenceEngine`, `ScheduleText`,
  `MessageFormatter`, `OofFingerprint` (SHA-256 du message normalisé), `AppPaths`
  (`%LOCALAPPDATA%\OutlookOof` ou `OUTLOOKOOF_HOME` ; `SchedulerExe` =
  `<Root>\bin\OutlookOof.Scheduler.exe` ou `OUTLOOKOOF_SCHEDULER`), `JsonStore`,
  `RulesStore`/`SettingsStore`/`StateStore`, DTO `StatusReport`.
- `src\OutlookOof.Scheduler` (net48, exe console) : `Program.cs` (CLI complète : `run`,
  `--apply-now`, `--disable`, `--status [--json] [--offline]`, `--test-ews`, `--detect`
  [affiche aussi le rappel URL EWS OVH], `--selftest`, `--save-credentials`,
  `--clear-credentials`, options `--dry-run`, `--force`, `--insecure`, `--email`,
  `--ews-url`, `--timeout`, `--verbose`, `--json`, `--stdin-base64`, `--user`, `--domain` ;
  codes 0/1/2/3/4), `StatusBuilder`, `CommandReports`, `SelfTest`, `FileLog` (UTF-8 sans
  BOM), `CredentialStore` (DPAPI CurrentUser, entropie `OutlookOof.v1` ; message orienté
  adresse email OVH ou `DOMAINE\utilisateur`), `Ews` (SOAP écrit à la main
  `GetUserOofSettings`/`SetUserOofSettings`, autodiscover POX, `RequestServerVersion` défaut
  `Exchange2010_SP1` accepté par Exchange SE/OVH qui annonce `Exchange2016` ; erreurs 401/403
  et fallback autodiscover mentionnant OVH et la politique d'authentification Basic/EWS),
  `ApplyEngine` / `OofComparer` (tolérance 120 s, protection `manual-override` exit 4,
  `--force` pour écraser, purge `disabled-expired` -> `SetDisabled`).
- `src\OutlookOof.Addin` (net48, DLL COM, pas de `.config`) : `Connect.cs` (CLSID
  `{2F8A6D41-7B3C-4E59-9A10-6C4D8E2B5F71}`, ProgId `OutlookOof.Addin`, `GetCustomUI` renvoie
  le ruban uniquement pour `Microsoft.Outlook.Explorer`, `null` pour les autres contextes et
  dans le `catch`, `imageMso` `CalendarInsert`, `SendDefault`, `ApplicationOptionsDialog`) ;
  `Interop\OfficeInterop.cs` (interfaces locales duales alignées PIAs, vérifiées par
  `tests\interop-contract.ps1`) ; `SchedulerBridge.cs` (lance le scheduler avec
  `CreateNoWindow`, stdout lu en UTF-8, mot de passe sur stdin en base64 via
  `--stdin-base64`) ; `Ui\ManagerForm.cs` (`EnsureVisualStyles()` différée au premier
  affichage, `Guard` autour des gestionnaires, `ShowUnexpected` sûr), `Ui\RuleEditForm.cs`,
  `Ui\SettingsForm.cs` (mêmes gardes `Guard`), `Ui\WindowWrapper.cs` ; `AddinLog.cs`.
- `src\OutlookOof.Launcher` (net48, WinExe sous-système Windows GUI = pas de console) : c'est
  lui que la tâche planifiée lance ; il exécute `OutlookOof.Scheduler.exe run` avec
  `CreateNoWindow=true` et relaie le code de sortie. Testé : exit 0, PE subsystem 2, mock
  passe à `Scheduled`.
- `install\install.ps1` / `uninstall.ps1` (ASCII pur, PS 5.1 ; relance auto en PowerShell
  64 bits si lancés depuis un processus 32 bits) : copie `payload\` dans `<InstallDir>\bin`
  (défaut `%LOCALAPPDATA%\OutlookOof`), `Unblock-File` ; enregistre l'add-in dans les **deux
  vues** du registre (`HKCU:\Software\Classes` + `HKCU:\Software\Classes\Wow6432Node` sur
  OS 64 bits) : par vue CLSID/InprocServer32 `mscoree.dll` + `ThreadingModel`/`Class`/
  `Assembly`/`RuntimeVersion`/`CodeBase`, sous-clé de version `InprocServer32\1.0.0.0`
  (`Class`/`Assembly`/`RuntimeVersion`/`CodeBase`), `CLSID\ProgId`, `ProgId`, `ProgId\CLSID`
  (14 écritures par vue), puis `Addins\OutlookOof.Addin` (`LoadBehavior=3` en dernier, 4
  écritures) = 32 écritures ; tâche planifiée `OutlookOof` (déclencheurs logon utilisateur +
  répétition `PT15M`, `StartWhenAvailable`, batterie autorisée, `MultipleInstances IgnoreNew`,
  `ExecutionTimeLimit PT10M`, principal `Interactive`/`Limited`) ; fallback échec tâche =
  avertissement + exit 1. `uninstall.ps1` supprime d'abord la tâche, puis Addins, ProgId et
  CLSID de chaque vue, `bin\` ; garde `data\`/`logs\` sauf `-RemoveData` ; `-Yes`, `-WhatIf`.
- `build.ps1` (pwsh, ASCII pur) : build Release des 4 projets, tests xunit, stage
  `dist\OutlookOof-1.0.0\` (+ `install.ps1`, `uninstall.ps1`, `README.md`), smoke `--selftest`
  + `--status --offline --json` dans `OUTLOOKOOF_HOME` temporaire, `tests\interop-contract.ps1`
  sous Windows PowerShell 5.1 s'il est présent avec les PIAs Office, ZIP
  `dist\OutlookOof-1.0.0.zip` (dossier racine `OutlookOof-1.0.0\`). Redirige caches
  .NET/NuGet/TMP sous `D:\codex` si présents.

## Tests (tous verts au 2026-12-18)

- `dotnet test tests\OutlookOof.Tests` : **20/20** (récurrence, messages, stockage, défauts
  de `AppSettings` : identifiants stockés activés par défaut pour Exchange hébergé).
- `tests\mock-ews.ps1` : faux serveur EWS + autodiscover (PowerShell HttpListener, port
  paramétrable, état dans `-StateFile`).
- `tests\e2e-mock.ps1` (pwsh, port 18089, `D:\codex\tmp\oof-e2e`) : **28/28** — dry-run,
  applied, already-applied, status, manual-override (code 4), apply-now --force, test-ews,
  accents UTF-8, purge disabled-expired, autodiscover, code 2 sans adresse, save/clear
  credentials DPAPI (forme `DOMAINE\test` et forme OVH `boite@entreprise.fr` : userName =
  email, domain vide, settings basculés sur identifiants stockés). À lancer avec
  `[Console]::OutputEncoding` UTF-8 (déjà dans le script).
- `tests\interop-contract.ps1` (Windows PowerShell 5.1 + PIAs Office, sans Outlook ni
  enregistrement) : **73/73** — compare GUID/dual/DispId/marshaling des interfaces locales
  `IDTExtensibility2`/`IRibbonExtensibility` aux PIAs `Extensibility.dll`/`office.dll`,
  vérifie le QI `IDTExtensibility2`, puis appelle réellement `GetCustomUI` par le slot de
  vtable 7 du pointeur COM (`Marshal.GetComInterfaceForObject`), y compris retour `null`
  hors Explorer. Exécuté aussi par `build.ps1`.
- `tests\addin-smoke.ps1` (Windows PowerShell 5.1) : **17/17** — chargement des assemblies
  net48, défaut `AppSettings.UseDefaultCredentials=false` (identifiants stockés OVH), XML du
  ruban valide (TabMail, grpOutlookOof, 3 callbacks), `GetCustomUI` vide/null hors Explorer
  (`[string]::IsNullOrEmpty`), absence de constructeur statique sur `ManagerForm`,
  `OnConnection` crée data/logs, formulaires constructibles, aucune erreur loguée.
- `tests\bridge-smoke.ps1` (PS 5.1, ASCII pur, port 18090) : **22/22** — `SchedulerBridge`
  contre le mock : status, apply, accents UTF-8, manual-override + force, already-applied,
  disable, save-credentials DPAPI avec mot de passe accentué (stdin base64).
- `tests\install-mock-test.ps1` (pwsh) : **62/62** — install.ps1/uninstall.ps1 avec registre,
  tâche et processus simulés, copies réelles dans `D:\codex\tmp\outlookoof-install-mock` ;
  vérifie les 32 écritures registre (14 par vue native + Wow6432Node + 4 Addins), le
  sous-key `InprocServer32\1.0.0.0`, `LoadBehavior` en dernier, l'ordre tâche après registre,
  déclencheurs PT15M + logon, principal Interactive/Limited, désinstallation des deux vues,
  `-RemoveData`, `-WhatIf` ; garde-fou « aucune tâche réelle créée ».
- Relais 32 → 64 bits vérifié en `-WhatIf` depuis `SysWOW64\WindowsPowerShell` (aucune clé ni
  dossier créé) et état dev vérifié propre (0 tâche, 0 clé HKCU, pas de dossier
  `%LOCALAPPDATA%\OutlookOof`).
- Launcher vérifié manuellement contre le mock (état `Scheduled`, PE subsystem 2).

## Pièges appris

- **Mock de cmdlets ScheduledTasks** : après appel à `New-ScheduledTaskAction` etc., le module
  `ScheduledTasks` s'auto-charge et ses fonctions exportées **priment sur une fonction locale**
  du script (même en scope script). Utiliser un **alias** (`Set-Alias -Name
  Register-ScheduledTask -Value Invoke-Mock... -Force`) : les alias gagnent toujours. Un
  premier essai sans alias a créé une vraie tâche `OutlookOofTest` sur le PC de dev
  (supprimée aussitôt, vérifié : plus aucune tâche `OutlookOof*`, aucune clé HKCU).
- **Encodage** : les scripts `.ps1` sont ASCII pur (PS 5.1 lit sans BOM en ANSI). Les tests
  PS 5.1 qui vérifient des accents construisent les caractères via `[char]0x00E9` ; le test
  install-mock écrit ses scripts enfants en UTF-8 sans BOM depuis pwsh (les enfants sont
  exécutés par `powershell.exe -File`, qui lit UTF-8 avec BOM sinon ANSI — vérifié OK car
  scripts enfants ASCII). `e2e-mock.ps1` (pwsh uniquement) peut contenir des accents.
- **Sortie console / UTF-8** : le scheduler force `Console.OutputEncoding` en UTF-8 sans BOM
  et lit stdin base64 pour `--save-credentials` (évite la page de code OEM 850). Les captures
  shell de l'outil peuvent afficher « � » pour `«`/accents alors que les octets sont bons.
- Les scripts de test placent leurs dossiers de travail sous `D:\codex\tmp` quand `D:\codex`
  existe (jamais sous `C:`).
- `tests\e2e-mock.ps1` : le scheduler écrit en UTF-8 ; sous PowerShell 7 il faut
  `[Console]::OutputEncoding = UTF8` avant de capturer le JSON pour les comparaisons regex.
- `build.ps1` : `Compress-Archive` du stage produit un ZIP dont la racine est le dossier
  `OutlookOof-1.0.0\` (l'utilisateur extrait puis lance `.\install.ps1` dans ce dossier).
- **Crash Outlook / COM** :
  - Ne jamais mettre `Application.EnableVisualStyles()` ni
    `SetCompatibleTextRenderingDefault` dans un constructeur statique d'un type WinForms
    atteignable depuis `OnConnection`/`OnDisconnection` (déclenchement possible pendant
    l'arrêt d'Outlook). Initialisation différée via `ManagerForm.EnsureVisualStyles()`.
  - `IRibbonExtensibility.GetCustomUI` doit renvoyer `null` (et non `''`) pour les contextes
    non personnalisés (`Mail.Read`, `Mail.Compose`, `Microsoft.Mso.IMLayerUI`…) : c'est
    documenté comme retour valide ; sous PowerShell, `$null -eq ''` est faux, d'où
    `[string]::IsNullOrEmpty(...)` dans le smoke test.
  - Sondes COM : `tests`/`D:\codex\tmp\bad-ribbon-probe.ps1` montre qu'une interface
    `InterfaceIsIDispatch` répondait aussi correctement au slot 7 dans ce montage .NET ; ne
    pas présenter la correction dual comme la cause prouvée du crash. Le contrat dual est
    néanmoins aligné sur les PIAs (`TypeLibType=0x1040`) et vérifié par
    `interop-contract.ps1`.
  - `HKCU\Software\Classes\CLSID` et `ProgId` sont redirigés par Wow64 (vue 64 bits = 4013
    clés vs 15 dans `Wow6432Node` sur ce poste) : écrire/supprimer dans
    `HKCU:\Software\Classes` ET `HKCU:\Software\Classes\Wow6432Node` depuis un processus 64
    bits ; la clé `HKCU\Software\Microsoft\Office\Outlook\Addins` est en revanche partagée
    entre vues (pas de `Wow6432Node` sous `HKCU\Software\Microsoft\Office`).
  - `GetCustomUI` est toujours entièrement sous `try/catch` et `AddinLog.Write` ne propage
    jamais ; le ruban XML est inline et statique.
- Comptage des `[OK]` en PowerShell : `-like '*[OK]*'` est un motif de caractères (matche
  n'importe quelle ligne contenant O ou K) → utiliser `StartsWith('[OK]')` ou `-match '^\[OK\]'`.
- **OVH Exchange** :
  - Offres Hosted / Private / Dedicated Exchange ; depuis oct. 2025 toutes les plateformes
    OVHcloud sont sur Exchange Server SE (schéma EWS annoncé `Exchange2016`).
    `RequestServerVersion="Exchange2010_SP1"` reste accepté (compatibilité descendante) ;
    `Exchange2016` est proposé dans Paramètres.
  - URL EWS Hosted : `https://ex?.mail.ovh.net/EWS/Exchange.asmx` (Canada :
    `ex.mail.ovh.ca`) ; Private Exchange : `https://<hote-plateforme>/EWS/Exchange.asmx`.
    Numéro de serveur `ex?` visible dans l'espace client OVHcloud (Web Cloud > Emails >
    Exchange > Vue d'ensemble, ligne Serveur). DNS : SRV `_autodiscover._tcp` et CNAME
    `autodiscover` → `ex?.mail.ovh.net`. Notre autodiscover n'interroge que HTTPS
    `https://autodiscover.<domaine>/autodiscover/autodiscover.xml` (OK si CNAME en place ;
    pas de résolution SRV) → sinon saisir l'URL EWS manuellement.
  - Authentification EWS OVH : adresse email complète comme utilisateur + mot de passe de
    la boîte, domaine vide. L'identité Windows (NTLM) ne s'applique pas à OVH.
    `UseDefaultCredentials=false` par défaut.
  - La 2FA OVHcloud des boîtes Exchange ne protège que le webmail OWA (pas EWS/ActiveSync/
    IMAP/POP) : le mot de passe du compte reste utilisé par EWS.
  - Politiques d'authentification OVHcloud (API/console) : peuvent bloquer
    l'authentification héritée (Basic/Digest/NTLM) ou moderne par protocole, dont
    `Web Services` (EWS) et `Autodiscover` → HTTP 401/403 malgré des identifiants corrects.
    OutlookOof n'implémente pas OAuth : faire autoriser l'authentification héritée sur EWS
    et Autodiscover côté OVH. Documenté dans README (prérequis, dépannage) et messages
    d'erreur du client EWS.

## Commandes utiles

```powershell
# Reconstruire + tests + ZIP (pwsh)
pwsh -NoProfile -File D:\codex\outlook-oof\build.ps1
# Tests complémentaires
pwsh -NoProfile -File D:\codex\outlook-oof\tests\e2e-mock.ps1
pwsh -NoProfile -File D:\codex\outlook-oof\tests\install-mock-test.ps1
powershell.exe -NoProfile -ExecutionPolicy Bypass -File D:\codex\outlook-oof\tests\addin-smoke.ps1
powershell.exe -NoProfile -ExecutionPolicy Bypass -File D:\codex\outlook-oof\tests\bridge-smoke.ps1
```

## Reste à faire / non validé

- **Crash Outlook** : si le nouveau ZIP ne corrige pas le plantage, demander les symptômes
  précis (étape, événement `Application Error` / `.NET Runtime` avec module et code
  d'exception, `logs\addin-*.log`, version et bitness d'Outlook, `LoadBehavior`/liste des
  compléments désactivés). Les correctifs livrés couvrent : init WinForms pendant
  `OnDisconnection`, retour `GetCustomUI` hors Explorer, contrat COM dual + enregistrement
  double vue/version, exceptions des gestionnaires WinForms.
- Validation EWS réelle sur le PC cible (Exchange OVH, aucun accès OVH depuis le poste de
  dev) : extraire `OutlookOof-1.0.0.zip`, fermer Outlook,
  `powershell -ExecutionPolicy Bypass -File .\install.ps1`, ouvrir Outlook > Accueil >
  Absences > Paramètres : Boîte = adresse email complète, Utilisateur = même adresse,
  Domaine vide, Mot de passe = mot de passe de la boîte, identité Windows décochée, URL EWS
  vide (ou `https://ex?.mail.ovh.net/EWS/Exchange.asmx` avec le n° de serveur OVH) ;
  « Tester la connexion » (ou `--test-ews --verbose`). En cas de 401/403 vérifier la
  politique d'authentification OVH (Basic autorisé sur Web Services + Autodiscover), puis
  créer une règle et vérifier l'état dans Outlook (Réponses automatiques) et la
  programmation à l'heure dite.
- Selon le niveau de patch Exchange, `RequestServerVersion` par défaut `Exchange2010_SP1`
  est prévu pour fonctionner sur 2010 SP1+ ; si un serveur exige une autre version (OVH =
  Exchange SE, schéma `Exchange2016`), le paramètre est modifiable dans Paramètres
  (`exchangeVersion` dans settings.json).
- Pas d'OAuth / d'authentification moderne EWS (limite : dépend de la politique
  d'authentification hébergée).
- Pas de RRULE complet ni d'exceptions par occurrence (limites assumées, voir README).
- Aucun dépôt git, rien commité ni poussé.
