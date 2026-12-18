# OutlookOof — messages d'absence programmés pour Outlook et Exchange (OVH)

OutlookOof est un add-in COM pour **Outlook classique Windows** accompagné d'un petit
**planificateur** (`OutlookOof.Scheduler.exe`) et d'une **tâche planifiée** utilisateur.
Il gère plusieurs messages d'absence (Out-of-Office) :

- **dates ponctuelles** (du … au …) ;
- **récurrence hebdomadaire** (jours de la semaine + heure de début/fin, y compris les plages
  de nuit qui se terminent le lendemain, avec période de validité optionnelle) ;
- **plusieurs règles simultanées** avec une priorité : en cas de chevauchement, la priorité
  la plus haute gagne ;
- jetons dans les messages : `{name}`, `{start}`, `{end}`, `{startDate}`, `{endDate}`,
  `{startTime}`, `{endTime}`, `{startDay}`, `{endDay}` ;
- audience externe par règle : aucune, contacts uniquement, tout le monde.

Tout est **programmé dans Exchange** en mode `Scheduled` via EWS : même PC éteint ou Outlook
fermé, Exchange active et coupe l'absence aux bonnes heures.

L'Exchange cible est **hébergé chez OVH** (Hosted Exchange ou Private Exchange ; OVHcloud
a migré ses plateformes vers Exchange Server SE). L'application reste compatible avec un
Exchange on-premise classique (authentification Windows du domaine en option), mais la
configuration par défaut vise OVH : **adresse e-mail de la boîte + mot de passe** (chiffré
en DPAPI), **EWS en HTTPS** chez OVH. Aucune dépendance à Entra ID, Azure, Microsoft Graph
ou Power Automate.

---

## 1. Fonctionnement

```
Outlook (ruban « Absences ») ──► %LOCALAPPDATA%\OutlookOof\data\rules.json / settings.json
        │ (édition des règles, « Appliquer maintenant », « Tester EWS »)
        ▼
OutlookOof.Scheduler.exe (EWS SOAP : GetUserOofSettings / SetUserOofSettings)
        ▲
        │ toutes les 15 min + au logon (tâche planifiée « OutlookOof »)
OutlookOof.Launcher.exe (lanceur sans fenêtre)
```

- L'add-in Outlook **ne parle jamais à Exchange** : il lit/écrit les règles et paramètres
  locaux, et délègue au planificateur (processus enfant, échange JSON).
- Le planificateur calcule l'occurrence **en cours** ou à défaut la **prochaine** dans
  l'horizon configuré (60 jours par défaut) et l'écrit dans Exchange avec `OofState = Scheduled`.
- **Exchange ne gère qu'une seule fenêtre d'absence à la fois** : le planificateur programme
  donc la fenêtre active ou la prochaine, et la remplace par la suivante au fil des passages.
  Exchange étant en mode `Scheduled`, l'absence s'active et se coupe toute seule entre-temps.
- Si plus aucune occurrence n'existe et que l'absence dans Exchange est bien celle programmée
  par OutlookOof, elle est désactivée (`OofState = Disabled`).
- **Protection des absences manuelles** : si une absence active/modifiée dans Outlook
  (« Réponses automatiques ») ne correspond pas à la dernière absence programmée par
  OutlookOof (même fenêtre, même message, même audience), OutlookOof ne la touche pas et
  signale `manual-override`. Le bouton « Appliquer maintenant » propose alors de l'écraser
  explicitement.

### Limites assumées

- Une seule fenêtre Outlook/Exchange à la fois : pas de RRULE complet, pas d'exceptions par
  occurrence (on peut désactiver une règle, la modifier ou utiliser plusieurs règles).
- L'absence est stockée côté Exchange pour la boîte configurée ; l'adresse SMTP doit être
  celle de la boîte (pas d'accès délégué).
- Tolérance de 120 secondes sur la comparaison des fenêtres (arrondis Exchange).
- Les heures sont des heures murales dans le fuseau `TimeZoneId` (par défaut
  `Romance Standard Time` = Europe/Paris) ; les changements d'heure été/hiver sont gérés par
  Windows. Une heure inexistante (passage à l'heure d'été) est décalée d'une heure.

---

## 2. Prérequis

Sur le PC professionnel cible :

- Windows 10/11, **Outlook classique** (compatible Office 2010 et plus ; testé en
  développement avec Office 16 / 2019-2021-365 classique) ;
- **.NET Framework 4.8** (présent par défaut sur Windows 10 récent et Windows 11 ; sinon
  l'installer une fois avec les droits administrateur) ;
- une **boîte Exchange hébergée chez OVH** et ses identifiants : adresse e-mail complète
  (ex. `prenom.nom@entreprise.fr`) et mot de passe de la boîte. Le PC **n'a pas besoin
  d'être joint au domaine** ;
- le point d'accès **EWS OVH** est joignable en HTTPS sur le port 443 :
  `https://ex?.mail.ovh.net/EWS/Exchange.asmx` pour Hosted Exchange (le numéro du serveur
  `?` est indiqué dans l'espace client OVHcloud : **Web Cloud > Emails > Exchange > Vue
  d'ensemble**, ligne « Serveur ») ; pour Private Exchange, le nom d'hôte choisi pour la
  plateforme. Aucun VPN n'est nécessaire, le certificat HTTPS OVH est reconnu par Windows ;
- côté OVHcloud, l'**authentification héritée (Basic) sur HTTPS** ne doit pas être bloquée
  pour les protocoles **Web Services (EWS)** et **Autodiscover** (politiques
  d'authentification Exchange). Si un administrateur les a bloqués, demandez leur
  réactivation pour ces deux protocoles : OutlookOof n'utilise pas OAuth ;
  la double authentification (2FA) OVHcloud des boîtes Exchange ne protège que le webmail
  OWA et ne bloque pas EWS ;
- **aucun droit administrateur** n'est nécessaire pour l'installation : elle est entièrement
  par utilisateur (`HKCU`, `%LOCALAPPDATA%`, tâche planifiée de l'utilisateur).

---

## 3. Installation sur le PC professionnel

1. Copier le ZIP `OutlookOof-1.0.0.zip` et l'extraire dans un dossier du PC.
   **Débloquer le ZIP avant extraction** (clic droit > Propriétés > cocher « Débloquer »),
   ou après extraction exécuter `Get-ChildItem -Recurse | Unblock-File` dans le dossier extrait
   (le script d'installation retire aussi la marque de provenance des binaires copiés).
2. **Fermer Outlook**.
3. Ouvrir **PowerShell** dans le dossier extrait (`OutlookOof-1.0.0`) et lancer :

   ```powershell
   powershell -ExecutionPolicy Bypass -File .\install.ps1
   ```

   Options : `-WhatIf` (simulation sans aucune modification), `-SkipTask` (ne pas créer la
   tâche planifiée), `-InstallDir <chemin>` (développement uniquement), `-PayloadDir <chemin>`,
   `-TaskName <nom>`.
4. Le script :
   - copie les binaires dans `%LOCALAPPDATA%\OutlookOof\bin` et les débloque ;
   - enregistre l'add-in COM sous `HKCU`, dans les **deux vues du registre** (64 bits et
     `Wow6432Node` pour un Office 32 bits) afin que l'add-in soit visible quel que soit le
     bitness d'Outlook (si le script est lancé depuis un PowerShell 32 bits, il se relance
     automatiquement en 64 bits) :
     - `HKCU\Software\Classes\CLSID\{2F8A6D41-7B3C-4E59-9A10-6C4D8E2B5F71}`
       (`InprocServer32` : `mscoree.dll`, `ThreadingModel = Both`, `Class`, `Assembly`,
       `RuntimeVersion`, `CodeBase` ; sous-clé de version `InprocServer32\1.0.0.0` avec
       `Class`, `Assembly`, `RuntimeVersion`, `CodeBase` ; `ProgId`) ;
     - `HKCU\Software\Classes\OutlookOof.Addin` (ProgId → CLSID) ;
     - `HKCU\Software\Microsoft\Office\Outlook\Addins\OutlookOof.Addin`
       (`LoadBehavior = 3`, écrit en dernier une fois les fichiers et le CLSID en place) ;
   - crée la tâche planifiée **OutlookOof** : déclenchement **au logon** + **toutes les
     15 minutes**, session interactive de l'utilisateur (pour bénéficier de l'identité
     Windows sur le réseau), `StartWhenAvailable` (rattrapage si le PC était éteint),
     `MultipleInstances = IgnoreNew`, limite d'exécution 10 minutes ;
   - affiche un récapitulatif.
5. Ouvrir Outlook : l'onglet **Accueil** affiche un groupe **Absences** avec les boutons
   **Absences…**, **Appliquer** et **Paramètres**.

> Si la création de la tâche planifiée échoue (politique de sécurité), le script le signale
> et indique comment la créer manuellement (ou relancer `install.ps1` dans une console
> « Exécuter en tant qu'administrateur »).

---

## 4. Première configuration

Dans Outlook : **Accueil > Absences > Paramètres** (ou bouton « Paramètres » de la fenêtre
de gestion).

| Champ | Rôle |
|---|---|
| Boîte (adresse SMTP) | Adresse e-mail complète de la boîte OVH, ex. `prenom.nom@entreprise.fr` (obligatoire ; sert aussi d'identifiant EWS). |
| URL EWS | Vide = résolution par **autodiscover** (`https://autodiscover.<domaine>/autodiscover/autodiscover.xml`, enregistrements OVH). Si l'autodiscover échoue : `https://ex?.mail.ovh.net/EWS/Exchange.asmx` (remplacer `?` par le numéro du serveur OVH ; Private Exchange : `https://<hôte>/EWS/Exchange.asmx`). |
| URL autodiscover | Optionnelle, en général inutile chez OVH ; ex. `https://autodiscover.entreprise.fr/autodiscover/autodiscover.xml`. |
| Utiliser l'identité Windows | **Décoché par défaut** pour OVH. À cocher uniquement pour un Exchange on-premise dans le domaine (NTLM/Kerberos). |
| Utilisateur / Mot de passe / Domaine | Utilisateur = adresse e-mail complète OVH (ex. `prenom.nom@entreprise.fr`), Domaine = **vide**, Mot de passe = celui de la boîte. Le mot de passe est chiffré par **DPAPI** (portée utilisateur courant) dans `data\credentials.dat` ; il n'est jamais écrit en clair. Laisser le mot de passe vide conserve celui déjà enregistré. |
| Fuseau horaire | Identifiant Windows (`Romance Standard Time` par défaut). |
| Culture | `fr-FR` par défaut (formatage des dates dans les messages et l'interface). |
| Horizon (jours) | Fenêtre de recherche de la prochaine occurrence (60 jours par défaut). |
| Version Exchange | Version annoncée dans l'en-tête SOAP `RequestServerVersion` (`Exchange2010_SP1` par défaut ; accepté par Exchange 2010 SP1 et suivants, y compris Exchange Server SE d'OVHcloud qui annonce le schéma `Exchange2016`, sélectionnable dans la liste). |
| Accepter un certificat non approuvé | Dépannage uniquement. |
| Utiliser le proxy système | Coché par défaut. |

Pour OVH : renseigner **Boîte** et **Utilisateur** avec la même adresse e-mail, saisir le
**Mot de passe** de la boîte, laisser **Domaine** vide et **Utiliser l'identité Windows**
décoché, puis cliquer sur **Tester la connexion** : le test affiche l'URL EWS résolue par
autodiscover. Si ce n'est pas `https://ex?.mail.ovh.net/EWS/Exchange.asmx` (ou si
l'autodiscover échoue), saisir cette URL dans **URL EWS** avec le numéro de serveur indiqué
dans l'espace client OVHcloud, puis retester. Équivalent en ligne de commande :
`OutlookOof.Scheduler.exe --test-ews --verbose`.

Cliquer sur **Tester la connexion** : équivalent de `OutlookOof.Scheduler.exe --test-ews`.
La fenêtre de gestion affiche aussi l'état de l'absence côté Exchange, les règles et les
prochaines occurrences (bouton « Actualiser »).

---

## 5. Utilisation

### Créer une règle

**Absences… > Ajouter**. Champs :

- **Nom** ;
- **Activée** (case à cocher) et **Priorité** (0–10000 ; la plus haute gagne en cas de
  chevauchement) ;
- **Type** :
  - *Ponctuelle* : date/heure de début et de fin (heures locales) ;
  - *Hebdomadaire* : jours cochés, heure de début, heure de fin. Si l'heure de fin est
    antérieure ou égale à l'heure de début, la fin tombe le lendemain (plage de nuit) ; le
    champ « Fin le » permet de forcer 0 à 7 jours après le début. Période de validité
    optionnelle (du … au …), bornes incluses sur le jour de début ;
- **Message interne** et **Message externe** (obligatoires), avec jetons :
  `{name}`, `{start}`, `{end}`, `{startDate}`, `{endDate}`, `{startTime}`, `{endTime}`,
  `{startDay}`, `{endDay}` ;
- **Audience externe** : aucune, contacts uniquement, ou tout le monde.

À l'enregistrement, OutlookOof propose d'appliquer tout de suite dans Exchange ; sinon la
tâche planifiée s'en charge au prochain passage (sous 15 minutes).

### Actions de la fenêtre de gestion

- **Modifier / Supprimer / Activer-Désactiver** une règle (ou double-clic, touche Suppr) ;
- **Appliquer maintenant** : programme immédiatement l'occurrence active ou la prochaine ;
  si une absence gérée manuellement est active, une confirmation est demandée avant de
  l'écraser ;
- **Désactiver l'absence** : coupe l'absence dans Exchange (refuse si elle n'appartient pas à
  OutlookOof, sauf forçage en ligne de commande) ;
- **Tester EWS**, **Paramètres**, **Actualiser**, **Dossier** (ouvre le dossier de données).

Le ruban propose aussi **Appliquer** (équivalent de « Appliquer maintenant » hors de la
fenêtre de gestion).

---

## 6. Ligne de commande (`OutlookOof.Scheduler.exe`)

Toutes les commandes acceptent `--json` (sortie JSON sur stdout ; les journaux restent
sur stderr et dans `logs\`). En cas de succès/erreur avec `--json`, stdout contient un
unique objet JSON.

| Commande | Effet |
|---|---|
| *(aucune)* / `run` | Comportement de la tâche planifiée : applique l'occurrence active ou la prochaine, ou désactive l'absence expirée. `--dry-run` simule, `--force` ignore la protection manuelle. |
| `--apply-now` | Force l'application immédiate (implique `--force`). |
| `--disable` | Désactive l'absence si elle est gérée par OutlookOof (`--force` pour passer outre). |
| `--status` | État : configuration, règles, occurrences, absence Exchange (`--offline` pour ne pas interroger Exchange ; `--json` pour l'add-in). |
| `--test-ews` | Résout l'URL EWS, fait un `GetUserOofSettings` et affiche l'état. |
| `--detect` | Diagnostics : utilisateur, poste, domaine (facultatif), e-mail de l'annuaire AD si disponible, candidats autodiscover et rappel de l'URL EWS OVH. |
| `--save-credentials` | Enregistre les identifiants (mot de passe lu sur l'entrée standard) : `--user prenom.nom@entreprise.fr` (adresse e-mail de la boîte OVH, sans `--domain` ; ou `--user DOMAINE\utilisateur [--domain <domaine>]` pour un Exchange on-premise). Bascule `settings.json` sur les identifiants stockés. |
| `--clear-credentials` | Supprime `data\credentials.dat`. |
| `--selftest` | Vérifie le moteur de récurrence embarqué (sans Exchange). |

Options : `--email <adresse>`, `--ews-url <url>`, `--timeout <secondes>`, `--insecure`,
`--offline`, `--verbose`, `--json`, `--dry-run`, `--force`, `--user`, `--domain`, `--help`.

**Codes de sortie** : `0` succès, `2` erreur de configuration, `3` erreur réseau /
authentification / EWS, `4` absence manuelle protégée (`manual-override`), `1` autre erreur.

Résultats JSON possibles : `applied`, `already-applied`, `nothing-to-schedule`,
`disabled-expired`, `dry-run`, `manual-override`, `error`.

Exemples :

```powershell
$exe = "$env:LOCALAPPDATA\OutlookOof\bin\OutlookOof.Scheduler.exe"

# Diagnostic sur le PC cible
& $exe --detect
& $exe --selftest
& $exe --test-ews --email prenom.nom@entreprise.fr --verbose

# Voir l'état courant (sans appel Exchange)
& $exe --status --offline

# Programme en ligne de commande si l'add-in n'est pas encore utilise
& $exe --status --json

# Identifiants OVH (adresse email de la boite + mot de passe, chiffres en DPAPI)
'MonMotDePasse' | & $exe --save-credentials --user prenom.nom@entreprise.fr --json

# Variante Exchange on-premise dans le domaine : cocher « Utiliser l'identite Windows »
# dans Parametres (ou enregistrer des identifiants de domaine avec --user DOMAINE\utilisateur)
```

---

## 7. Fichiers et journaux

Tout est sous `%LOCALAPPDATA%\OutlookOof` :

```
bin\                         binaires installés + OutlookOof.Scheduler.exe.config
data\rules.json              règles d'absence (schéma versionné)
data\settings.json           paramètres
data\state.json              dernière application, état courant, dernier passage
data\credentials.dat         identifiants DPAPI optionnels (utilisateur courant)
logs\scheduler-yyyyMMdd.log  journal du planificateur
logs\addin-yyyyMMdd.log      journal de l'add-in (démarrage, ruban, erreurs)
```

Variables d'environnement utiles (développement/dépannage) :

- `OUTLOOKOOF_HOME` : remplace `%LOCALAPPDATA%\OutlookOof` ;
- `OUTLOOKOOF_SCHEDULER` : chemin explicite de `OutlookOof.Scheduler.exe`.

Un `rules.json` ou `settings.json` illisible est sauvegardé en `.corrupt-*` puis remplacé
par des valeurs par défaut.

---

## 8. Dépannage

1. **L'onglet Accueil n'affiche pas le groupe « Absences »** : vérifier
   `HKCU\Software\Microsoft\Office\Outlook\Addins\OutlookOof.Addin` (`LoadBehavior = 3`)
   et la présence du CLSID dans les deux vues (`HKCU\Software\Classes\CLSID\...` et, sur
   Windows 64 bits, `HKCU\Software\Classes\Wow6432Node\CLSID\...`), fermer/relancer Outlook,
   consulter `logs\addin-*.log`. Si Outlook a désactivé l'add-in (crash précédent) :
   Fichier > Options > Compléments > Gérer « Compléments COM » > activer OutlookOof.
   **Si Outlook plante** : se mettre d'abord à jour avec le ZIP courant (l'add-in n'initialise
   plus WinForms pendant la fermeture d'Outlook, le ruban n'est plus déclaré que pour la
   fenêtre principale, et l'enregistrement COM couvre Office 32 et 64 bits). Si le plantage
   persiste, ouvrir l'Observateur d'événements > Journaux Windows > Application et relever
   l'événement `Application Error` / `.NET Runtime` (module fautif, code d'exception, pile)
   ainsi que le contenu de `%LOCALAPPDATA%\OutlookOof\logs\addin-*.log` ; purger aussi
   l'entrée de liste « Compléments COM » le cas échéant.
2. **Tester EWS en échec** (Exchange chez OVH) :
   - lancer `--detect` : vérifier `settings.smtpAddress` (adresse e-mail complète de la
     boîte) et `credentials.dat` ; un PC hors domaine est normal pour OVH (l'identité Windows
     ne s'applique pas) ;
   - `--test-ews --verbose` : lire l'URL EWS résolue et l'erreur ;
   - **HTTP 401/403** : l'identité Windows ne fonctionne pas chez OVH ; décocher « Utiliser
     l'identité Windows », renseigner **Utilisateur** = adresse e-mail complète, **Domaine**
     vide, **Mot de passe** = mot de passe de la boîte (ou
     `'MotDePasse' | OutlookOof.Scheduler.exe --save-credentials --user boite@entreprise.fr`).
     Si le mot de passe a changé côté OVH, le réenregistrer. Si l'erreur persiste avec des
     identifiants corrects, demander à l'administrateur OVHcloud/Exchange de vérifier la
     **politique d'authentification** de la plateforme : l'authentification héritée
     (Basic) doit être autorisée pour **Web Services (EWS)** et **Autodiscover**
     (OutlookOof n'utilise pas OAuth) ;
   - **HTTP 404 / connexion impossible** : l'URL EWS n'est pas la bonne. Pour Hosted
     Exchange, saisir `https://ex?.mail.ovh.net/EWS/Exchange.asmx` en remplaçant `?` par le
     numéro du serveur indiqué dans l'espace client OVHcloud (Web Cloud > Emails > Exchange >
     Vue d'ensemble, ligne « Serveur ») ; pour Private Exchange, `https://<hôte-de-la-plateforme>/EWS/Exchange.asmx` ;
     si l'autodiscover échoue (CNAME/SRV `autodiscover` absent ou non encore propagé),
     renseigner directement cette URL dans **URL EWS** ;
   - **certificat** : le certificat OVH est normalement reconnu ; `--insecure` uniquement
     pour diagnostic ;
   - **derrière un proxy** : décocher/cocher « Utiliser le proxy système » selon le cas.
3. **`manual-override` dans le journal / la fenêtre** : une absence gérée manuellement est
   active dans Exchange ; elle est respectée. Dans Outlook : Fichier > Réponses automatiques
   pour la couper, puis « Appliquer maintenant » (ou `--apply-now`).
4. **La tâche planifiée ne tourne pas** : `Get-ScheduledTask -TaskName OutlookOof` puis
   `Get-ScheduledTaskInfo -TaskName OutlookOof` ; vérifier `logs\scheduler-*.log`.
   La tâche ne s'exécute que si l'utilisateur Windows est connecté (c'est voulu : les
   identifiants OVH chiffrés par DPAPI et le profil utilisateur sont disponibles).
5. **Autotest** : `OutlookOof.Scheduler.exe --selftest` doit afficher 5 vérifications `[OK]`.

---

## 9. Désinstallation

Fermer Outlook, puis dans le dossier extrait :

```powershell
powershell -ExecutionPolicy Bypass -File .\uninstall.ps1
```

Le script supprime la tâche planifiée `OutlookOof`, les clés `HKCU` de l'add-in (dans les
deux vues du registre : `Classes` et `Classes\Wow6432Node` sur Windows 64 bits) et le dossier
`bin`. Les règles, paramètres et journaux (`data\`, `logs\`) sont **conservés** ; ajouter
`-RemoveData` pour tout supprimer. Options : `-Yes` (pas de confirmation), `-WhatIf`,
`-InstallDir`, `-TaskName`.

---

## 10. Développement et reconstruction

Structure du dépôt (tout sous `D:\codex\outlook-oof`) :

```
src\OutlookOof.Core\        netstandard2.0 : modèle, validation, récurrence, formatage,
                            empreinte SHA-256, stockage JSON, AppPaths, DTO StatusReport
src\OutlookOof.Scheduler\   net48 (exe console) : CLI, EWS SOAP, autodiscover, DPAPI,
                            moteur d'application, rapports, autotest
src\OutlookOof.Addin\       net48 (DLL COM) : Connect (IDTExtensibility2 + IRibbonExtensibility),
                            SchedulerBridge, ManagerForm, RuleEditForm, SettingsForm
src\OutlookOof.Launcher\    net48 (WinExe) : lanceur sans fenêtre pour la tâche planifiée
install\                    install.ps1, uninstall.ps1
tests\OutlookOof.Tests\     tests xunit (net8.0) : récurrence, messages, stockage
tests\mock-ews.ps1          faux serveur EWS + autodiscover local (PowerShell, HttpListener)
tests\e2e-mock.ps1          test de bout en bout du planificateur contre le mock (28 points)
tests\addin-smoke.ps1       smoke test de l'add-in sous .NET Framework (ruban, fenêtres, journal)
tests\interop-contract.ps1  contrat COM de l'add-in : comparaison aux PIAs Office + appel
                            réel de GetCustomUI par la vtable (Windows PowerShell 5.1 + PIAs)
tests\bridge-smoke.ps1      pont add-in → planificateur contre le mock (accents UTF-8, DPAPI)
tests\install-mock-test.ps1 test de install.ps1 / uninstall.ps1 avec registre et tâche simulés
build.ps1                   build + tests + assemblage dist\OutlookOof-1.0.0\ + ZIP
Directory.Build.props       version 1.0.0, LangVersion latest, deterministic
NuGet.config                globalPackagesFolder = D:\codex\.nuget-packages
```

Commandes de développement (sur ce PC de dev, les caches NuGet/.NET sont redirigés sous
`D:\codex` ; `build.ps1` le fait automatiquement si `D:\codex` existe) :

```powershell
# Tout construire, tester et produire le ZIP
pwsh -NoProfile -File D:\codex\outlook-oof\build.ps1

# Tests unitaires seuls
dotnet test D:\codex\outlook-oof\tests\OutlookOof.Tests\OutlookOof.Tests.csproj -c Release

# Test de bout en bout contre le faux serveur EWS (PowerShell 7)
pwsh -NoProfile -File D:\codex\outlook-oof\tests\e2e-mock.ps1

# Smoke tests add-in / pont / installation (Windows PowerShell 5.1 pour les deux premiers ;
# le test d'installation simule registre et tâche planifiée, aucune écriture réelle)
powershell.exe -NoProfile -ExecutionPolicy Bypass -File D:\codex\outlook-oof\tests\interop-contract.ps1
powershell.exe -NoProfile -ExecutionPolicy Bypass -File D:\codex\outlook-oof\tests\addin-smoke.ps1
powershell.exe -NoProfile -ExecutionPolicy Bypass -File D:\codex\outlook-oof\tests\bridge-smoke.ps1
pwsh -NoProfile -File D:\codex\outlook-oof\tests\install-mock-test.ps1
```

`build.ps1` exécute aussi `tests\interop-contract.ps1` lorsqu'il est lancé sur un poste
Windows disposant de Windows PowerShell 5.1 et des PIAs Office (`office.dll` dans le GAC).
Ce test compare les interfaces locales `IDTExtensibility2` / `IRibbonExtensibility` aux PIAs
et appelle réellement `GetCustomUI` sur le pointeur COM de l'add-in par le slot de vtable
attendu (sans Outlook ni enregistrement COM). `GetCustomUI` ne renvoie le XML du ruban que
pour `Microsoft.Outlook.Explorer` et `null` pour les autres contextes.

Le test de bout en bout démarre `tests\mock-ews.ps1` sur `127.0.0.1:18089`, écrit des règles
et paramètres dans un dossier temporaire (`OUTLOOKOOF_HOME`), puis vérifie : simulation,
application (`OofState = Scheduled`), idempotence (`already-applied`), statut JSON,
protection d'une absence manuelle (`manual-override`, code 4), forçage (`--apply-now`),
`--test-ews`, désactivation à la purge (`disabled-expired`), autodiscover, erreur de
configuration (code 2), chiffrement DPAPI (`--save-credentials` / `--clear-credentials`,
dont le cas OVH avec adresse e-mail comme utilisateur et domaine vide).

### Validation sur le PC professionnel (Exchange OVH)

Le poste de développement n'a pas d'accès à l'Exchange OVH de l'entreprise : la validation
EWS réelle doit être faite sur le PC cible via `OutlookOof.Scheduler.exe --test-ews --verbose`
après avoir renseigné l'adresse e-mail de la boîte, le mot de passe OVH (Paramètres ou
`--save-credentials`), et si besoin l'URL EWS `https://ex?.mail.ovh.net/EWS/Exchange.asmx`.

---

## 11. Sécurité

- Aucun secret dans les fichiers de règles : l'adresse e-mail et le mot de passe OVH
  chiffré DPAPI (`DataProtectionScope.CurrentUser`, entropie applicative) figurent dans
  `credentials.dat`, et uniquement si l'identité Windows n'est pas utilisée.
- L'add-in et le planificateur n'écrivent jamais dans Exchange sans passer par la
  vérification d'appartenance (`OofComparer.IsOurs`) ou un forçage explicite.
- Aucun accès réseau sortant autre que les points d'accès Exchange (EWS et autodiscover,
  en HTTPS : `ex?.mail.ovh.net`, `autodiscover.<domaine>` ou l'hôte Private Exchange).
- Installation et désinstallation strictement par utilisateur (pas de droits admin, pas de
  service, pas de tâche système).
