$ErrorActionPreference = 'Stop'
# Le planificateur ecrit son stdout en UTF-8 ; aligner le decodage de PowerShell sur ce flux.
[Console]::OutputEncoding = [System.Text.UTF8Encoding]::new($false)

# Test de bout en bout du planificateur contre le faux serveur EWS.
# Sortie : une ligne par etape, code 0 si tout passe.

$root = Split-Path -Parent $PSScriptRoot
$exe = Join-Path $root 'src\OutlookOof.Scheduler\bin\Release\net48\OutlookOof.Scheduler.exe'
if (-not (Test-Path $exe)) { throw "Executable introuvable : $exe (lancer dotnet build -c Release d'abord)" }

$work = 'D:\codex\tmp\oof-e2e'
Remove-Item $work -Recurse -Force -ErrorAction SilentlyContinue
New-Item -ItemType Directory -Force $work, (Join-Path $work 'data') | Out-Null
$env:OUTLOOKOOF_HOME = $work

$port = 18089
$data = Join-Path $work 'data'
$mockState = Join-Path $work 'mock-state.json'
$mockLog = Join-Path $work 'mock.log'
$failures = 0

function Check([string]$name, [bool]$condition, [string]$info = '') {
    if ($condition) { Write-Output ("[OK]   " + $name) }
    else { $script:failures++; Write-Output ("[ECHEC] " + $name + $(if ($info) { " :: $info" } else { '' })) }
}

$mock = Start-Process pwsh -ArgumentList @('-NoProfile', '-File', (Join-Path $root 'tests\mock-ews.ps1'), '-Port', $port, '-StateFile', $mockState, '-LogFile', $mockLog) -PassThru -WindowStyle Hidden
try {
    $ready = $false
    for ($i = 0; $i -lt 60; $i++) {
        try {
            $c = [System.Net.Sockets.TcpClient]::new()
            $c.Connect('127.0.0.1', $port)
            $c.Close()
            $ready = $true
            break
        }
        catch { Start-Sleep -Milliseconds 250 }
    }
    if (-not $ready) { throw 'Le serveur mock ne demarre pas' }

    $settings = [ordered]@{
        version               = 1
        smtpAddress           = 'test@exemple.fr'
        ewsUrl                = "http://127.0.0.1:$port/EWS/Exchange.asmx"
        useDefaultCredentials = $true
        timeZoneId            = 'Romance Standard Time'
        horizonDays           = 60
        httpTimeoutSeconds    = 10
        culture               = 'fr-FR'
    }
    $settings | ConvertTo-Json | Set-Content (Join-Path $data 'settings.json') -Encoding UTF8

    $now = Get-Date
    $rules = @{
        version = 1
        rules   = @(
            [ordered]@{
                id                = 'r1'
                name              = 'Test actif'
                enabled           = $true
                priority          = 100
                internalMessage   = 'Bonjour, absent jusqu''au {end}.'
                externalMessage   = 'Out of office, back {endDate}.'
                externalAudience  = 'all'
                schedule          = [ordered]@{ kind = 'once'; start = $now.AddHours(-1).ToString('s'); end = $now.AddHours(1).ToString('s') }
            },
            [ordered]@{
                id                = 'r2'
                name              = 'Test futur'
                enabled           = $true
                priority          = 50
                internalMessage   = 'Futur interne'
                externalMessage   = 'Futur externe'
                externalAudience  = 'contacts'
                schedule          = [ordered]@{ kind = 'once'; start = $now.AddDays(1).ToString('s'); end = $now.AddDays(1).AddHours(2).ToString('s') }
            }
        )
    }
    $rules | ConvertTo-Json -Depth 8 | Set-Content (Join-Path $data 'rules.json') -Encoding UTF8

    function Invoke-Scheduler([string[]]$arguments) {
        $out = & $exe @arguments 2>$null
        $code = $LASTEXITCODE
        $json = $null
        try { $json = ($out -join "`n") | ConvertFrom-Json } catch { }
        return [pscustomobject]@{ Code = $code; Json = $json; Raw = ($out -join "`n") }
    }

    # 1. Simulation
    $r = Invoke-Scheduler @('--dry-run', '--json')
    Check 'dry-run : resultat dry-run, code 0' ($r.Code -eq 0 -and $r.Json.result -eq 'dry-run') $r.Raw
    Check 'dry-run : regle active ciblee' ($r.Json.ruleId -eq 'r1') $r.Raw
    Check 'dry-run : jeton {end} remplace' ($r.Json.internalMessage -notmatch '\{end\}') $r.Raw

    # 2. Application
    $r = Invoke-Scheduler @('--json')
    Check 'run : applied, code 0' ($r.Code -eq 0 -and $r.Json.result -eq 'applied') $r.Raw
    $st = Get-Content $mockState -Raw | ConvertFrom-Json
    Check 'Exchange : etat Scheduled' ($st.state -eq 'Scheduled') ($st | ConvertTo-Json -Compress)
    Check 'Exchange : audience All' ($st.audience -eq 'All') $st.audience
    Check 'Exchange : message interne formate' ($st.internal -match 'absent jusqu''au') $st.internal

    # 3. Relance : idempotence
    $r = Invoke-Scheduler @('--json')
    Check 'relance : already-applied' ($r.Code -eq 0 -and $r.Json.result -eq 'already-applied') $r.Raw

    # 4. Status
    $r = Invoke-Scheduler @('--status', '--json')
    Check 'status : Exchange joignable' ($r.Code -eq 0 -and $r.Json.exchange.reachable -eq $true) $r.Raw
    Check 'status : absence possedee par nous' ($r.Json.exchange.ownedByUs -eq $true) $r.Raw
    Check 'status : occurrences listees' ($r.Json.occurrences.Count -ge 1) $r.Raw

    # 5. Modification manuelle dans Outlook -> protection
    [ordered]@{
        state = 'Enabled'; audience = 'All'; startUtc = $null; endUtc = $null
        internal = 'Absence manuelle'; external = 'Manual out of office'
    } | ConvertTo-Json | Set-Content $mockState -Encoding UTF8
    $r = Invoke-Scheduler @('--json')
    Check 'manuel : manual-override, code 4' ($r.Code -eq 4 -and $r.Json.result -eq 'manual-override') $r.Raw
    $st = Get-Content $mockState -Raw | ConvertFrom-Json
    Check 'manuel : absence manuelle non ecrasee' ($st.internal -eq 'Absence manuelle') $st.internal

    # 6. Forcage explicite (bouton Appliquer maintenant)
    $r = Invoke-Scheduler @('--apply-now', '--json')
    Check 'apply-now : applied, code 0' ($r.Code -eq 0 -and $r.Json.result -eq 'applied') $r.Raw
    $st = Get-Content $mockState -Raw | ConvertFrom-Json
    Check 'apply-now : etat Scheduled' ($st.state -eq 'Scheduled') $st.state

    # 7. test-ews
    $r = Invoke-Scheduler @('--test-ews', '--json')
    Check 'test-ews : OK' ($r.Code -eq 0 -and $r.Json.ok -eq $true -and $r.Json.state -eq 'Scheduled') $r.Raw
    Check 'test-ews : accents UTF-8 preserves (decembre)' ($r.Json.internalMessage -match 'décembre') $r.Json.internalMessage

    # 8. Plus aucune regle -> desactivation de notre absence
    @{ version = 1; rules = @() } | ConvertTo-Json -Depth 5 | Set-Content (Join-Path $data 'rules.json') -Encoding UTF8
    $r = Invoke-Scheduler @('--json')
    Check 'purge : disabled-expired, code 0' ($r.Code -eq 0 -and $r.Json.result -eq 'disabled-expired') $r.Raw
    $st = Get-Content $mockState -Raw | ConvertFrom-Json
    Check 'purge : etat Disabled' ($st.state -eq 'Disabled') $st.state

    # 9. Autodiscover (sans ewsUrl, URL autodiscover explicite vers le mock)
    $settings.Remove('ewsUrl')
    $settings['autodiscoverUrl'] = "http://127.0.0.1:$port/autodiscover/autodiscover.xml"
    $settings | ConvertTo-Json | Set-Content (Join-Path $data 'settings.json') -Encoding UTF8
    $r = Invoke-Scheduler @('--test-ews', '--json')
    Check 'autodiscover : URL EWS resolue' ($r.Code -eq 0 -and $r.Json.ewsUrl -eq "http://127.0.0.1:$port/EWS/Exchange.asmx") $r.Raw

    # 10. Sans adresse SMTP : erreur de configuration (code 2)
    $settings.smtpAddress = ''
    $settings | ConvertTo-Json | Set-Content (Join-Path $data 'settings.json') -Encoding UTF8
    $r = Invoke-Scheduler @('--test-ews', '--json')
    Check 'sans adresse : code 2' ($r.Code -eq 2) $r.Raw

    # 11. Identifiants DPAPI (mot de passe lu sur l'entree standard)
    $out = 'Secret123!' | & $exe --save-credentials --user 'DOMAINE\test' --json 2>$null
    $code = $LASTEXITCODE
    $json = $null
    try { $json = ($out -join "`n") | ConvertFrom-Json } catch { }
    Check 'save-credentials : OK' ($code -eq 0 -and $json.ok -eq $true) ($out -join ' ')
    Check 'save-credentials : fichier present' (Test-Path (Join-Path $data 'credentials.dat')) ''
    $r = Invoke-Scheduler @('--clear-credentials', '--json')
    Check 'clear-credentials : fichier supprime' (-not (Test-Path (Join-Path $data 'credentials.dat'))) $r.Raw

    # 12. Identifiants OVH : adresse email complete comme utilisateur, domaine vide
    $out = 'OvhSecret42!' | & $exe --save-credentials --user 'boite@entreprise.fr' --json 2>$null
    $code = $LASTEXITCODE
    $json = $null
    try { $json = ($out -join "`n") | ConvertFrom-Json } catch { }
    Check 'save-credentials OVH : OK' ($code -eq 0 -and $json.ok -eq $true) ($out -join ' ')
    $credOvh = Get-Content (Join-Path $data 'credentials.dat') -Raw | ConvertFrom-Json
    Check 'save-credentials OVH : utilisateur = adresse email, domaine vide' ($credOvh.userName -eq 'boite@entreprise.fr' -and $credOvh.domain -eq '') ($credOvh.userName + ' / ' + $credOvh.domain)
    $savedSettings = Get-Content (Join-Path $data 'settings.json') -Raw | ConvertFrom-Json
    Check 'save-credentials OVH : settings -> identifiants stockes' ($savedSettings.useDefaultCredentials -eq $false -and $savedSettings.credentialUserName -eq 'boite@entreprise.fr') ($savedSettings.useDefaultCredentials.ToString() + ' / ' + $savedSettings.credentialUserName)
    $r = Invoke-Scheduler @('--clear-credentials', '--json')
    Check 'clear-credentials OVH : fichier supprime' (-not (Test-Path (Join-Path $data 'credentials.dat'))) $r.Raw
}
finally {
    if ($mock -and -not $mock.HasExited) { Stop-Process -Id $mock.Id -Force -ErrorAction SilentlyContinue }
}

Write-Output ''
if ($failures -eq 0) { Write-Output 'E2E mock : TOUT EST OK'; exit 0 }
Write-Output ("E2E mock : " + $failures + ' echec(s)'); exit 1
