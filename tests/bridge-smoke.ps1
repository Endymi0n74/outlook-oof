param(
    [int]$Port = 18090,
    [string]$PayloadDir = (Join-Path (Split-Path -Parent $PSScriptRoot) 'dist\OutlookOof-1.0.0\payload'),
    [string]$WorkDir = ''
)

# Test d'integration du pont add-in -> planificateur (SchedulerBridge) contre le faux serveur EWS.
# A lancer avec Windows PowerShell 5.1 (assembly net48). Aucun acces a C:\ hors TEMP redirige.
# Script volontairement en ASCII pur (Windows PowerShell 5.1 lit les .ps1 sans BOM en ANSI) :
# les accents attendus sont construits depuis leurs codes Unicode.

$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = New-Object System.Text.UTF8Encoding($false)
if (-not $WorkDir) {
    $base = if (Test-Path -LiteralPath 'D:\codex') { 'D:\codex\tmp' } else { $env:TEMP }
    $WorkDir = Join-Path $base 'outlookoof-bridge'
}
if (Test-Path -LiteralPath $WorkDir) { Remove-Item -LiteralPath $WorkDir -Recurse -Force }
New-Item -ItemType Directory -Force -Path (Join-Path $WorkDir 'data') | Out-Null
Add-Type -AssemblyName System.Security

$E = [string][char]0x00C9   # E accent aigu majuscule
$e = [string][char]0x00E9   # e accent aigu
$a = [string][char]0x00E0   # a accent grave
$RuleName = $E + 't' + $e + ' ' + $a + ' No' + [string][char]0x00EB + 'l'
$PatternEnd = 'd' + $e + 'cembre'

$failures = 0
function Check([string]$name, [bool]$condition, [string]$info = '') {
    if ($condition) { Write-Output ("[OK]   " + $name) }
    else { $script:failures++; Write-Output ("[ECHEC] " + $name + $(if ($info) { " :: " + $info } else { "" })) }
}

function Write-Utf8NoBom([string]$Path, [string]$Text) {
    [System.IO.File]::WriteAllText($Path, $Text, (New-Object System.Text.UTF8Encoding($false)))
}

$mockScript = Join-Path $PSScriptRoot 'mock-ews.ps1'
$mockState = Join-Path $WorkDir 'mock-state.json'
$mockLog = Join-Path $WorkDir 'mock.log'
$mock = Start-Process pwsh -ArgumentList @('-NoProfile', '-File', $mockScript, '-Port', $Port, '-StateFile', $mockState, '-LogFile', $mockLog) -PassThru -WindowStyle Hidden

try {
    $ready = $false
    for ($k = 0; $k -lt 60; $k++) {
        try {
            $client = New-Object System.Net.Sockets.TcpClient
            $client.Connect('127.0.0.1', $Port)
            $client.Close()
            $ready = $true
            break
        }
        catch { Start-Sleep -Milliseconds 250 }
    }
    if (-not $ready) { throw 'Le serveur mock ne demarre pas' }

    $data = Join-Path $WorkDir 'data'
    $now = Get-Date
    $settings = [ordered]@{
        version               = 1
        smtpAddress           = 'utilisateur@entreprise.fr'
        ewsUrl                = "http://127.0.0.1:$Port/EWS/Exchange.asmx"
        useDefaultCredentials = $true
        timeZoneId            = 'Romance Standard Time'
        horizonDays           = 60
        httpTimeoutSeconds    = 10
        culture               = 'fr-FR'
    }
    Write-Utf8NoBom (Join-Path $data 'settings.json') ($settings | ConvertTo-Json)

    $rules = @{
        version = 1
        rules   = @(
            [ordered]@{
                id               = 'ete'
                name             = $RuleName
                enabled          = $true
                priority         = 100
                internalMessage  = "Absent jusqu'au {end}."
                externalMessage  = 'De retour le {endDate} a {endTime}.'
                externalAudience = 'all'
                schedule         = [ordered]@{ kind = 'once'; start = $now.AddHours(-1).ToString('s'); end = $now.AddHours(1).ToString('s') }
            }
        )
    }
    Write-Utf8NoBom (Join-Path $data 'rules.json') ($rules | ConvertTo-Json -Depth 8)

    $env:OUTLOOKOOF_HOME = $WorkDir
    $env:OUTLOOKOOF_SCHEDULER = Join-Path $PayloadDir 'OutlookOof.Scheduler.exe'

    [void][System.Reflection.Assembly]::LoadFrom((Join-Path $PayloadDir 'Newtonsoft.Json.dll'))
    [void][System.Reflection.Assembly]::LoadFrom((Join-Path $PayloadDir 'OutlookOof.Core.dll'))
    [void][System.Reflection.Assembly]::LoadFrom((Join-Path $PayloadDir 'OutlookOof.Addin.dll'))

    # 1. Status avant application
    $errorText = $null
    $status = [OutlookOof.Addin.SchedulerBridge]::GetStatus([ref]$errorText)
    Check 'GetStatus renvoie un rapport' ($status -ne $null) $errorText
    Check 'GetStatus : configure' ($status.Configured -eq $true)
    Check 'GetStatus : Exchange joignable' ($status.Exchange.Reachable -eq $true) $status.Exchange.Error
    Check 'GetStatus : absence initiale Disabled' ($status.Exchange.State -eq 'Disabled') $status.Exchange.State
    Check 'GetStatus : occurrence a venir listee' ($status.Occurrences.Count -ge 1)
    Check 'GetStatus : accents preserves dans le nom de regle' ($status.Rules[0].Name -eq $RuleName) $status.Rules[0].Name

    # 2. Apply (sans forcer)
    $apply = [OutlookOof.Addin.SchedulerBridge]::Apply($false)
    $outcome = [OutlookOof.Addin.SchedulerBridge]::ParseOutcome($apply)
    Check 'Apply : code 0' ($apply.ExitCode -eq 0) $apply.Stderr
    Check 'Apply : resultat applied' ($outcome.Result -eq 'applied') ($outcome.Result + ' / ' + $outcome.Error)
    Check 'Apply : message interne formate en UTF-8 (decembre)' ($outcome.InternalMessage -match $PatternEnd) $outcome.InternalMessage
    Check 'Apply : nom accentue preserve dans le detail' ($outcome.Detail.Contains($RuleName)) $outcome.Detail

    # 3. Status apres application
    $status2 = [OutlookOof.Addin.SchedulerBridge]::GetStatus([ref]$errorText)
    Check 'GetStatus apres : Scheduled et possede par nous' ($status2.Exchange.State -eq 'Scheduled' -and $status2.Exchange.OwnedByUs -eq $true)
    Check 'GetStatus apres : message interne accentue' ($status2.Exchange.InternalMessage -match $PatternEnd) $status2.Exchange.InternalMessage

    # 4. Test EWS formate
    $formatted = [OutlookOof.Addin.SchedulerBridge]::FormatTestEws([OutlookOof.Addin.SchedulerBridge]::TestEws())
    Check 'TestEws formate : OK' ($formatted -match 'Connexion EWS : OK') $formatted

    # 5. Absence manuelle -> manual-override puis forcage
    Write-Utf8NoBom $mockState (@{
        state = 'Enabled'; audience = 'All'; startUtc = $null; endUtc = $null
        internal = 'Absence manuelle'; external = 'Manual out of office'
    } | ConvertTo-Json)
    $manual = [OutlookOof.Addin.SchedulerBridge]::ParseOutcome([OutlookOof.Addin.SchedulerBridge]::Apply($false))
    Check 'Apply sur absence manuelle : manual-override' ($manual.Result -eq 'manual-override' -and $manual.ExitCode -eq 4) ($manual.Result + ' / code ' + $manual.ExitCode)
    $forced = [OutlookOof.Addin.SchedulerBridge]::ParseOutcome([OutlookOof.Addin.SchedulerBridge]::Apply($true))
    Check 'Apply force : applied' ($forced.Result -eq 'applied') ($forced.Result + ' / ' + $forced.Error)

    # 6. Relance : idempotence (empreinte SHA-256 du message UTF-8)
    $again = [OutlookOof.Addin.SchedulerBridge]::ParseOutcome([OutlookOof.Addin.SchedulerBridge]::Apply($false))
    Check 'Apply relance : already-applied' ($again.Result -eq 'already-applied') ($again.Result + ' / ' + $again.Error)

    # 7. Desactivation
    $disabled = [OutlookOof.Addin.SchedulerBridge]::ParseOutcome([OutlookOof.Addin.SchedulerBridge]::Disable())
    Check 'Disable : absence desactivee' ($disabled.Result -eq 'disabled') ($disabled.Result + ' / ' + $disabled.Error)
    $st = [System.IO.File]::ReadAllText($mockState, [System.Text.Encoding]::UTF8) | ConvertFrom-Json
    Check 'Disable : etat mock Disabled' ($st.state -eq 'Disabled') $st.state

    # 8. Identifiants DPAPI : mot de passe accentue transmis en base64 sur stdin
    $secret = 'MotDePasse' + $E + 't' + $e + '123!'
    $saved = [OutlookOof.Addin.SchedulerBridge]::SaveCredentials('DOMAINE\utilisateur', '', $secret)
    Check 'SaveCredentials : OK' ($saved.Ok -eq $true) $saved.Error
    $credFile = Join-Path $data 'credentials.dat'
    Check 'SaveCredentials : credentials.dat cree' (Test-Path -LiteralPath $credFile)
    if (Test-Path -LiteralPath $credFile) {
        $cred = [System.IO.File]::ReadAllText($credFile, [System.Text.Encoding]::UTF8) | ConvertFrom-Json
        $entropy = [System.Text.Encoding]::UTF8.GetBytes('OutlookOof.v1')
        $plainBytes = [System.Security.Cryptography.ProtectedData]::Unprotect([Convert]::FromBase64String($cred.protectedPassword), $entropy, [System.Security.Cryptography.DataProtectionScope]::CurrentUser)
        $plain = [System.Text.Encoding]::UTF8.GetString($plainBytes)
        Check 'SaveCredentials : mot de passe intact apres aller-retour DPAPI' ($plain -eq $secret) $plain
        Check 'SaveCredentials : utilisateur et domaine separes' ($cred.userName -eq 'utilisateur' -and $cred.domain -eq 'DOMAINE') ($cred.userName + ' / ' + $cred.domain)
    }
}
finally {
    if ($mock -and -not $mock.HasExited) { Stop-Process -Id $mock.Id -Force -ErrorAction SilentlyContinue }
    Remove-Item Env:\OUTLOOKOOF_SCHEDULER -ErrorAction SilentlyContinue
}

Write-Output ''
if ($failures -eq 0) { Write-Output 'Bridge add-in : TOUT EST OK'; exit 0 }
Write-Output ("Bridge add-in : " + $failures + " echec(s)"); exit 1
