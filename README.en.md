# OutlookOof — Scheduled out-of-office messages for Outlook and Exchange (OVH)

OutlookOof is a COM add-in for **Classic Windows Outlook** accompanied by a small
**scheduler** (`OutlookOof.Scheduler.exe`) and a **user scheduled task**.
It manages multiple out-of-office messages:

- **Single dates** (from … to …) ;
- **Weekly recurrence** (weekdays + start/end times, including night time slots
  that end the next day, with optional validity period) ;
- **Multiple simultaneous rules** with priority: in case of overlap, the highest priority wins ;
- **Tokens in messages** : `{name}`, `{start}`, `{end}`, `{startDate}`, `{endDate}`,
  `{startTime}`, `{endTime}`, `{startDay}`, `{endDay}` ;
- **External audience** per rule : none, contacts only, or everyone .

Everything is **scheduled in Exchange** in `Scheduled` mode : even if the PC is turned off
or Outlook is closed, Exchange activates and removes the absence at the right hours.

The target Exchange is **hosted at OVH** (Hosted Exchange or Private Exchange ; OVHcloud
has migrated its platforms to Exchange Server SE). The application remains compatible with
a classic on-premise Exchange (optional Windows domain authentication), but the
default configuration targets OVH : **email address + password** (encrypted via DPAPI),
**EWS over HTTPS** at OVH. No dependency on Entra ID, Azure, Microsoft Graph or Power Automate.

---

## 1. How it works

![Capture 1 : Outlook Ribbon "Absences"](images/outlook-ribbon.png)
*Outlook Ribbon > Absences group : "Out of Office…", "Apply", "Settings" buttons.*

![Capture 2 : Architecture diagram](images/architecture.png)
*Data flow : Outlook → local files (%LOCALAPPDATA%\OutlookOof\data\)
→ OutlookOof.Scheduler.exe (EWS SOAP) → Exchange in Scheduled mode.*

- The Outlook add-in **never talks directly to Exchange** : it reads/writes local rules
  and settings, and delegates to the scheduler (child process, JSON exchange).
- The scheduler calculates the current or, if none exists, the next occurrence within
  the configured horizon (60 days default) and writes it to Exchange with `OofState = Scheduled`.
- **Exchange only manages one absence window at a time** : the scheduler therefore schedules
  the active or next window, and replaces it with the next one as time passes.
- Since Exchange is in `Scheduled` mode, the absence activates and automatically turns off
  in the meantime.
- If no more occurrences exist and the absence in Exchange is the one scheduled by OutlookOof,
  it is disabled (`OofState = Disabled`).
- **Manual override protection** : if an active/modified absence in Outlook
  ("Automatic Replies") does not match the last absence scheduled by OutlookOof (same window,
  same message, same audience), OutlookOof will not touch it and reports `manual-override`.
  The "Apply now" button then offers to explicitly override it.
- Only one Outlook/Exchange window at a time : no full RRULE, no exceptions by occurrence
  (you can disable a rule, modify it, or use multiple rules).

---

## 2. Prerequisites

On the target professional PC :

- Windows 10/11, **Classic Outlook** (compatible Office 2010 and more ; tested with
  Office 16 / 2019-2021-365 classic) ;
- **.NET Framework 4.8** (present by default on recent Windows 10 and Windows 11 ; otherwise
  install once with admin rights) ;
- an **Exchange mailbox hosted at OVH** and its credentials : full email address
  (e.g. `firstname.lastname@company.fr`) and mailbox password. The PC **does not need**
  to be joined to a domain ;
- the **OVH EWS endpoint** is reachable over HTTPS on port 443 :
  `https://ex?.mail.ovh.net/EWS/Exchange.asmx` for Hosted Exchange (the server number
  `?` is indicated in the OVHcloud control panel : **Web Cloud > Emails > Exchange > Overview**,
  "Server" line) ; for Private Exchange, the chosen platform hostname. No VPN is needed,
  the OVH HTTPS certificate is recognized by Windows ;
- at OVHcloud, **legacy (Basic) authentication over HTTPS** must not be blocked
  for the **EWS** and **Autodiscover** protocols (Exchange authentication policies).
  If an administrator has blocked them, ask them to re-enable these two protocols :
  OutlookOof does not use OAuth ; the 2FA (two-factor authentication) on OVHcloud Exchange
  boxes only protects the OWA webmail and does not block EWS ;
- **no administrator rights** are required for installation : it is fully user-based
  (`HKCU`, `%LOCALAPPDATA%`, user scheduled task).

---

## 3. Installation on the professional PC

![Capture 4 : Windows Explorer showing the ZIP](images/zip-extract.png)
*Windows Explorer showing the `OutlookOof-1.0.0.zip` ZIP file unlocked and extracted,
with the `OutlookOof-1.0.0\` folder containing install.ps1, README.md, payload\*.*

1. Copy the `OutlookOof-1.0.0.zip` ZIP and extract it to a PC folder.
   **Unlock the ZIP before extraction** (right-click > Properties > check "Unlock"),
   or after extraction run `Get-ChildItem -Recurse | Unblock-File` in the extracted folder
   (the installation script also removes the provenance mark from copied binaries).
2. **Close Outlook**.
3. Open **PowerShell** in the extracted folder (`OutlookOof-1.0.0`) and run :

   ```powershell
   powershell -ExecutionPolicy Bypass -File .\install.ps1
   ```

   Options : `-WhatIf` (simulation without any modifications), `-SkipTask` (do not create
   the scheduled task), `-InstallDir <path>` (development only), `-PayloadDir <path>`,
   `-TaskName <name>`.
4. The script :
   - copies the binaries to `%LOCALAPPDATA%\OutlookOof\bin` and unlocks them ;
   - registers the COM add-in under `HKCU`, in **both 64-bit and `Wow6432Node` registry views**
     so the add-in is visible regardless of Outlook's bitness (if the script is launched from
     32-bit PowerShell, it automatically relaunches in 64-bit) :
   - `HKCU\Software\Classes\CLSID\{2F8A6D41-7B3C-4E59-9A10-6C4D8E2B5F71}`
     (`InprocServer32` : `mscoree.dll`, `ThreadingModel = Both`, `Class`, `Assembly`,
     `RuntimeVersion`, `CodeBase` ; version sub-key `InprocServer32\1.0.0.0` with
     `Class`, `Assembly`, `RuntimeVersion`, `CodeBase` ; `ProgId`) ;
   - `HKCU\Software\Classes\OutlookOof.Addin` (ProgId → CLSID) ;
   - `HKCU\Software\Microsoft\Office\Outlook\Addins\OutlookOof.Addin`
     (`LoadBehavior = 3`, written last once files and CLSID are in place) ;
   - creates the **OutlookOof** scheduled task : logon trigger + **every 15 minutes**,
     interactive user session (to benefit from Windows identity on the network),
     `StartWhenAvailable` (catch-up if the PC was turned off),
     `MultipleInstances = IgnoreNew`, 10-minute execution limit ;
   - displays a summary.
5. Open Outlook : the **Home** tab displays an **Absences** group with **Out of Office…**,
   **Apply** and **Settings** buttons.

> If the scheduled task creation fails (security policy), the script reports it and indicates
  how to create it manually (or relaunch `install.ps1` in an administrator command prompt).

---

## 4. First configuration

In Outlook : **Home > Out of Office > Settings** (or "Settings" button on the management window).

| Field | Role |
|---|---|
| **Email box (SMTP)** | Full OVH email address, e.g. `firstname.lastname@company.fr` (mandatory ; also serves as EWS identifier). |
| **EWS URL** | Empty = resolution by **autodiscover** (`https://autodiscover.<domain>/autodiscover/autodiscover.xml`, OVH records).
  If autodiscover fails : `https://ex?.mail.ovh.net/EWS/Exchange.asmx` (replace `?` with the
  OVH server number ; Private Exchange : `https://<hostname>/EWS/Exchange.asmx`). |
| **EWS autodiscover URL** | Optional, generally useless at OVH ; e.g. `https://autodiscover.company.fr/autodiscover/autodiscover.xml`. |
| **Use Windows identity** | **Unchecked by default** for OVH. Check only for on-premise Exchange in the domain (NTLM/Kerberos). |
| **User / Password / Domain** | User = full OVH email address (e.g. `firstname.lastname@company.fr`), Domain = **empty**,
  Password = mailbox password. Password is encrypted by **DPAPI** (current user scope) in
  `data\credentials.dat` ; it is never written in clear. Leaving the password empty keeps the
  already recorded one. |
| **Time zone** | Windows identifier (`Romance Standard Time` default). |
| **Culture** | `fr-FR` default (date formatting in messages and interface). |
| ** Horizon (days)** | Window for searching the next occurrence (60 days default). |
| **Exchange version** | Version announced in the SOAP `RequestServerVersion` header (`Exchange2010_SP1` default ;
  accepted by Exchange 2010 SP1 and later, including OVHcloud Exchange SE which announces
  the `Exchange2016` schema, selectable in the list). |
| **Accept untrusted certificate** | Troubleshooting only. |
| **Use system proxy** | Checked by default. |

For OVH : fill in **Email box** and **User** with the same email address, enter the
**Password** of the mailbox, leave **Domain** empty and **Use Windows identity**
unchecked, then click **Test Connection** : the test displays the EWS URL resolved by
autodiscover. If it is not `https://ex?.mail.ovh.net/EWS/Exchange.asmx` (or if
autodiscover fails), enter this URL in **EWS URL** with the OVH server number indicated
in the OVHcontrol panel, then retest. Equivalent from the command line :
`OutlookOof.Scheduler.exe --test-ews --verbose`.

Click **Test Connection** : equivalent of `OutlookOof.Scheduler.exe --test-ews`.
The management window also displays the absence status on Exchange, rules and next occurrences
(button "Refresh").

---

## 5. Usage

### Creating a rule

**Out of Office > Add**. Fields :

- **Name** ;
- **Enabled** (checkbox) and **Priority** (0–10000 ; highest wins on overlap) ;
- **Type** :
  - *Single* : start/date and time (local hours) ;
  - *Weekly* : checked days, start time, end time. If end time is before or equal to start time,
    the end falls the next day (night slot) ; the "End on" field allows forcing 0 to 7 days
    after start. Optional validity period (from … to …), inclusive on start day ;
- **External message** and **External message** (mandatory), with tokens :
  `{name}`, `{start}`, `{end}`, `{startDate}`, `{endDate}`, `{startTime}`, `{endTime}`,
  `{startDay}`, `{endDay}` ;
- **External audience** : none, contacts only, or everyone.

On saving, OutlookOof proposes applying immediately in Exchange ; otherwise the scheduled task
handles it at the next pass (within 15 minutes).

### Management window actions

- **Modify / Delete / Enable-Disable** a rule (or double-click, Del key) ;
- **Apply now** : immediately schedules the active or next occurrence ;
  if a manually managed absence is active, confirmation is requested before overriding it ;
- **Disable absence** : cuts the absence in Exchange (refuses if it does not belong to OutlookOof,
  unless forced from the command line) ;
- **Test EWS**, **Settings**, **Refresh**, **Folder** (opens data folder).

The ribbon also proposes **Apply** (equivalent of "Apply now" outside the management window).

---

## 6. Command line (`OutlookOof.Scheduler.exe`)

All commands accept `--json` (JSON output on stdout ; logs remain on stderr and in `logs\`).
In case of success/error with `--json`, stdout contains a single JSON object.

| Command | Effect |
|---|---|
| *(none)* / `run` | Scheduled task behavior : applies the active or next occurrence, or disables expired absence. `--dry-run` simulates, `--force` ignores manual override. |
| `--apply-now` | Forces immediate application (implies `--force`). |
| `--disable` | Disables the absence if managed by OutlookOof (`--force` to override). |
| `--status` | State : configuration, rules, occurrences, absence Exchange (`--offline` to not query Exchange ; `--json` for add-in). |
| `--test-ews` | Resolves EWS URL, performs `GetUserOofSettings` and displays state. |
| `--detect` | Diagnostics : user, machine, domain (optional), AD email address if available,
  autodiscover candidates and reminder of OVH EWS URL. |
| `--save-credentials` | Saves credentials (password read from standard input) : `--user firstname.lastname@company.fr`
  (OVH email address, without `--domain` ; or `--user DOMAIN\user [--domain <domain>]` for on-premise Exchange).
  Switches `settings.json` to stored credentials. |
| `--clear-credentials` | Removes `data\credentials.dat`. |
| `--selftest` | Verifies the embedded recurrence engine (without Exchange). |

Options : `--email <address>`, `--ews-url <url>`, `--timeout <seconds>`, `--insecure`,
`--offline`, `--verbose`, `--json`, `--dry-run`, `--force`, `--user`, `--domain`, `--help`.

**Exit codes** : `0` success, `2` configuration error, `3` network / authentication / EWS error,
`4` manual override protected (`manual-override`), `1` other error.

Possible JSON results : `applied`, `already-applied`, `nothing-to-schedule`,
`disabled-expired`, `dry-run`, `manual-override`, `error`.

Examples :

```powershell
$exe = "$env:LOCALAPPDATA\OutlookOof\bin\OutlookOof.Scheduler.exe"

# Diagnostic on the target PC
& $exe --detect
& $exe --selftest
& $exe --test-ews --email firstname.lastname@company.fr --verbose

# View current state (without Exchange call)
& $exe --status --offline

# Schedule via command line if the add-in is not yet used
& $exe --status --json

# OVH credentials (email address + password, encrypted via DPAPI)
'MyPassword' | & $exe --save-credentials --user firstname.lastname@company.fr --json

# On-premise Exchange in the domain : check "Use Windows identity"
# in Settings (or save domain credentials with --user DOMAIN\user)
```

---

## 7. Files and journals

Everything is under `%LOCALAPPDATA%\OutlookOof` :

```
bin\                         installed binaries + OutlookOof.Scheduler.exe.config
data\rules.json              out-of-office rules (versioned schema)
data\settings.json           settings
data\state.json              last application, current state, last run
data\credentials.dat         optional DPAPI-encrypted credentials (current user)
logs\scheduler-yyyyMMdd.log  scheduler journal
logs\addin-yyyyMMdd.log      add-in journal (start, ribbon, errors)
```

Useful environment variables (development/diagnostics) :

- `OUTLOOKOOF_HOME` : replaces `%LOCALAPPDATA%\OutlookOof` ;
- `OUTLOOKOOF_SCHEDULER` : explicit path to `OutlookOof.Scheduler.exe`.

An unreadable `rules.json` or `settings.json` is saved as `.corrupt-*` then replaced
by default values.

---

## 8. Troubleshooting

1. **The "Absences" group does not appear on the Outlook Home tab** : check
   `HKCU\Software\Microsoft\Office\Outlook\Addins\OutlookOof.Addin` (`LoadBehavior = 3`)
   and the CLSID presence in both views (`HKCU\Software\Classes\CLSID\...` and, on 64-bit Windows,
   `HKCU\Software\Classes\Wow6432Node\CLSID\...`), close/reopen Outlook,
   consult `logs\addin-*.log`. If Outlook has disabled the add-in (previous crash) :
   File > Options > Add-ins > Manage "COM Add-ins" > enable OutlookOof.
   **If Outlook crashes** : first update with the current ZIP (the add-in no longer initializes
   during Outlook shutdown, the ribbon is only declared for the main window, and the COM registration
   covers Office 32 and 64 bits). If the crash persists, open Event Viewer > Windows Logs > Application
   and note the `Application Error` / `.NET Runtime` event (faulting module, exception code, stack)
   as well as the content of `%LOCALAPPDATA%\OutlookOof\logs\addin-*.log` ; also purge the
   "COM Add-ins" list if present.
2. **EWS test failure** (Exchange at OVH) :
   - run `--detect` : check `settings.smtpAddress` (full mailbox email) and `credentials.dat` ;
     a domain-joined PC is normal for OVH (Windows identity does not apply) ;
   - `--test-ews --verbose` : read the resolved EWS URL and the error ;
   - **HTTP 401/403** : Windows identity does not work at OVH ; uncheck "Use Windows identity",
     set **User** = full email address, **Domain** empty, **Password** = mailbox password
     (or `'Password' | OutlookOof.Scheduler.exe --save-credentials --user boite@company.fr`).
     If the password changed at OVH, re-register it. If the error persists with correct credentials,
     ask the OVHcloud/Exchange administrator to check the platform's authentication policy :
     legacy (Basic) must be enabled for **EWS** and **Autodiscover** (OutlookOof does not use OAuth) ;
   - **HTTP 404 / cannot connect** : the EWS URL is not correct. For Hosted Exchange,
     enter `https://ex?.mail.ovh.net/EWS/Exchange.asmx` replacing `?` with the server number
     indicated in the OVHcontrol panel (Web Cloud > Emails > Exchange > Overview, "Server" line) ;
     for Private Exchange, `https://<platform-hostname>/EWS/Exchange.asmx` ;
     if autodiscover fails (absent or not yet propagated CNAME/SRV `autodiscover`),
     enter this URL directly in **EWS URL** ;
   - **Certificate** : the OVH certificate is normally recognized ; `--insecure` only for diagnosis ;
   - **Behind a proxy** : uncheck/check "Use system proxy" as appropriate.
3. **`manual-override` in the journal / window** : a manually managed absence is active in Exchange ;
  it is respected. In Outlook : File > Automatic Replies to turn it off, then "Apply now" (or `--apply-now`).
4. **The scheduled task does not run** : `Get-ScheduledTask -TaskName OutlookOof` then
   `Get-ScheduledTaskInfo -TaskName OutlookOof` ; consult `logs\scheduler-*.log`.
   The task only runs if the Windows user is connected (intended : OVH encrypted credentials
   via DPAPI and the user profile are available).
5. **Autotest** : `OutlookOof.Scheduler.exe --selftest` should display 5 `[OK]` checks.

---

## 9. Uninstallation

Close Outlook, then in the extracted folder :

```powershell
powershell -ExecutionPolicy Bypass -File .\uninstall.ps1
```

The script removes the `OutlookOof` scheduled task, the `HKCU` add-in keys (in both registry views :
`Classes` and `Classes\Wow6432Node` on 64-bit Windows) and the `bin` folder. Rules, settings and journals
(`data\`, `logs\`) are **preserved** ; add `-RemoveData` to delete everything. Options : `-Yes`
(no confirmation), `-WhatIf`, `-InstallDir`, `-TaskName`.

---

## 10. Development and rebuild

Repository structure (all under `D:\codex\outlook-oof`) :

```
src\OutlookOof.Core\        netstandard2.0 : model, validation, recurrence, formatting,
                            SHA-256 fingerprint, JSON storage, AppPaths, StatusReport DTO
src\OutlookOof.Scheduler\   net48 (exe console) : CLI, EWS SOAP, autodiscover, DPAPI,
                            application engine, reports, autotest
src\OutlookOof.Addin\       net48 (COM DLL) : Connect (IDTExtensibility2 + IRibbonExtensibility),
                            SchedulerBridge, ManagerForm, RuleEditForm, SettingsForm
src\OutlookOof.Launcher\    net48 (WinExe) : windowless launcher for the scheduled task
install\                    install.ps1, uninstall.ps1
tests\OutlookOof.Tests\     xunit tests (net8.0) : recurrence, messages, storage
tests\mock-ews.ps1          fake EWS server + autodiscover local (PowerShell, HttpListener)
tests\addin-smoke.ps1       add-in smoke test under .NET Framework (ribbon, windows, journal)
tests\interop-contract.ps1  COM add-in contract : comparison to Office PIAs + real
                            GetCustomUI call by expected vtable slot (Windows PowerShell 5.1 + PIAs)
tests\bridge-smoke.ps1      add-in → scheduler bridge against the mock (UTF-8 accents, DPAPI)
tests\install-mock-test.ps1  install.ps1 / uninstall.ps1 test with simulated registry and task
build.ps1                   build + tests + assembly dist\OutlookOof-1.0.0\ + ZIP
Directory.Build.props       version 1.0.0, LangVersion latest, deterministic
NuGet.config                globalPackagesFolder = D:\codex\.nuget-packages
```

Development commands (on this dev PC, NuGet/.NET caches are redirected under `D:\codex` ;
`build.ps1` does this automatically if `D:\codex` exists) :

```powershell
# Build everything, test and produce the ZIP
pwsh -NoProfile -File D:\codex\outlook-oof\build.ps1

# Unit tests only
dotnet test D:\codex\outlook-oof\tests\OutlookOof.Tests\OutlookOof.Tests.csproj -c Release

# End-to-end test against the fake EWS server (PowerShell 7)
pwsh -NoProfile -File D:\codex\outlook-oof\tests\e2e-mock.ps1

# Smoke tests add-in / bridge / install (Windows PowerShell 5.1 for the first two ;
# install test simulates registry and scheduled task, no real writing)
powershell.exe -NoProfile -ExecutionPolicy Bypass -File D:\codex\outlook-oof\tests\interop-contract.ps1
powershell.exe -NoProfile -ExecutionPolicy Bypass -File D:\codex\outlook-oof\tests\addin-smoke.ps1
powershell.exe -NoProfile -ExecutionPolicy Bypass -File D:\codex\outlook-oof\tests\bridge-smoke.ps1
pwsh -NoProfile -File D:\codex\outlook-oof\tests\install-mock-test.ps1

# build.ps1 also runs interop-contract.ps1 when launched on a Windows PC with
# Windows PowerShell 5.1 and Office PIAs (`office.dll` in the GAC).
# This test compares local `IDTExtensibility2` / `IRibbonExtensibility` interfaces
# to the PIAs and actually calls `GetCustomUI` on the COM add-in's vtable pointer
# (without Outlook or COM registration). `GetCustomUI` returns the ribbon XML only
# for `Microsoft.Outlook.Explorer` and `null` for other contexts.

# The end-to-end test starts `tests\mock-ews.ps1` on `127.0.0.1:18089`, writes rules
# and settings to a temporary folder (`OUTLOOKOOF_HOME`), then checks :
# simulation, application (`OofState = Scheduled`), idempotence (`already-applied`),
# status JSON, manual override protection (`manual-override`, code 4), forcing (`--apply-now`),
# `--test-ews`, disable at purge (`disabled-expired`), autodiscover, configuration error
# (code 2), DPAPI encryption (`--save-credentials` / `--clear-credentials`,
# including OVH case with email as user and empty domain).

### Validation on the professional PC (Exchange OVH)

The development PC does not have access to the company's OVH Exchange : real EWS validation
must be done on the target PC via `OutlookOof.Scheduler.exe --test-ews --verbose`
after entering the mailbox password, OVH password (Settings or
`--save-credentials`), and if needed the EWS URL `https://ex?.mail.ovh.net/EWS/Exchange.asmx`.

---

## 11. Security

- No secrets in rule files : the email address and OVH password encrypted via DPAPI
  (`DataProtectionScope.CurrentUser`, application entropy) appear in
  `credentials.dat`, and only if Windows identity is not used.
- The add-in and scheduler never write to Exchange without passing the membership check
  (`OofComparer.IsOurs`) or an explicit force.
- No outgoing network access other than Exchange access points (EWS and autodiscover,
  HTTPS : `ex?.mail.ovh.net`, `autodiscover.<domain>` or the Private Exchange host).
- Installation and uninstallation strictly user-only (no admin rights, no service, no system task).

---

**GitHub repository**: https://github.com/Endymi0n74/outlook-oof
**Tag**: `v1.0.0` — 222/222 tests green, adaptations for OVH Cloud Exchange.