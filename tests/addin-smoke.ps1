param(
    [string]$PayloadDir = (Join-Path (Split-Path -Parent $PSScriptRoot) 'dist\OutlookOof-1.0.0\payload'),
    [string]$HomeDir = ''
)

# Verification de l'add-in cote .NET Framework (sans Outlook, sans enregistrement COM) :
# charge les assemblies, lit le ruban, instancie les fenetres, appelle OnConnection.
# A lancer de preference avec Windows PowerShell 5.1 (net48).

$ErrorActionPreference = 'Stop'
if (-not $HomeDir) {
    $base = if (Test-Path -LiteralPath 'D:\codex') { 'D:\codex\tmp' } else { $env:TEMP }
    $HomeDir = Join-Path $base 'outlookoof-addin-smoke'
}
$env:OUTLOOKOOF_HOME = $HomeDir
if (Test-Path -LiteralPath $HomeDir) { Remove-Item -LiteralPath $HomeDir -Recurse -Force }

$failures = 0
function Check([string]$name, [bool]$condition) {
    if ($condition) { Write-Output ("[OK]   " + $name) }
    else { $script:failures++; Write-Output ("[ECHEC] " + $name) }
}

Check 'CLR 4.x (Windows PowerShell)' ($PSVersionTable.CLRVersion.Major -ge 4)

[void][System.Reflection.Assembly]::LoadFrom((Join-Path $PayloadDir 'Newtonsoft.Json.dll'))
[void][System.Reflection.Assembly]::LoadFrom((Join-Path $PayloadDir 'OutlookOof.Core.dll'))
$asm = [System.Reflection.Assembly]::LoadFrom((Join-Path $PayloadDir 'OutlookOof.Addin.dll'))

$connect = $asm.CreateInstance('OutlookOof.Addin.Connect')
Check 'Connect instancie' ($connect -ne $null)
Check 'Parametres par defaut : identifiants stockes (OVH, pas identite Windows)' ([OutlookOof.Core.Model.AppSettings]::new().UseDefaultCredentials -eq $false)

$xml = $connect.GetCustomUI('Microsoft.Outlook.Explorer')
$valid = $false
try { $doc = [xml]$xml; $valid = $true } catch { }
Check 'GetCustomUI(Explorer) renvoie un XML valide' $valid
if ($valid) {
    $ns = New-Object System.Xml.XmlNamespaceManager($doc.NameTable)
    $ns.AddNamespace('c', 'http://schemas.microsoft.com/office/2009/07/customui')
    Check 'onglet TabMail personnalise' ($doc.SelectSingleNode("//c:tab[@idMso='TabMail']", $ns) -ne $null)
    Check 'groupe Absences present' ($doc.SelectSingleNode("//c:group[@id='grpOutlookOof']", $ns) -ne $null)
    Check '3 boutons onAction' ($doc.SelectNodes("//c:button[@onAction]", $ns).Count -eq 3)
    $actions = @($doc.SelectNodes("//c:button[@onAction]", $ns) | ForEach-Object { $_.onAction })
    Check 'callbacks OnOpenManager/OnApplyNow/OnOpenSettings' (($actions -contains 'OnOpenManager') -and ($actions -contains 'OnApplyNow') -and ($actions -contains 'OnOpenSettings'))
}
Check 'GetCustomUI(autre contexte) vide' ([string]::IsNullOrEmpty($connect.GetCustomUI('Microsoft.Outlook.Mail.Read')))
Check 'ManagerForm sans constructeur statique (aucune init WinForms pendant OnDisconnection)' ($null -eq [OutlookOof.Addin.Ui.ManagerForm].TypeInitializer)

$custom = $null
$connect.OnConnection($null, [OutlookOof.Addin.Interop.ext_ConnectMode]::ext_cm_Startup, $null, [ref]$custom)
Check 'OnConnection cree data/logs sous OUTLOOKOOF_HOME' ((Test-Path (Join-Path $HomeDir 'data')) -and (Test-Path (Join-Path $HomeDir 'logs')))
Check 'journal add-in ecrit' (@(Get-ChildItem (Join-Path $HomeDir 'logs') -Filter 'addin-*.log').Count -ge 1)

$manager = [OutlookOof.Addin.Ui.ManagerForm]::new()
Check 'ManagerForm constructible' ($manager.Text -like '*Absences*')
$manager.Dispose()

$settings = [OutlookOof.Addin.Ui.SettingsForm]::new()
Check 'SettingsForm constructible' ($settings.Text -like '*Parametres*')
$settings.Dispose()

$rule = [OutlookOof.Core.Model.OofRule]::new()
$rule.Name = 'Test hebdo'
$rule.InternalMessage = 'Absent jusqu au {end}'
$rule.ExternalMessage = 'Out until {endDate} {endTime}'
$rule.Schedule.Kind = [OutlookOof.Core.Model.ScheduleKind]::Weekly
$rule.Schedule.Days.Add([System.DayOfWeek]::Thursday)
$rule.Schedule.StartTime = '13:00'
$rule.Schedule.EndTime = '18:00'
$edit = [OutlookOof.Addin.Ui.RuleEditForm]::new($rule)
Check 'RuleEditForm (hebdo) constructible' ($edit.Text -like '*Modifier*')
$edit.Dispose()

$edit2 = [OutlookOof.Addin.Ui.RuleEditForm]::new($null)
Check 'RuleEditForm (nouvelle regle) constructible' ($edit2.Text -like '*Nouvelle*')
$edit2.Dispose()

$connect.OnDisconnection([OutlookOof.Addin.Interop.ext_DisconnectMode]::ext_dm_HostShutdown, [ref]$custom)

$errors = @(Select-String -Path (Join-Path $HomeDir 'logs\*.log') -Pattern 'ERROR' -ErrorAction SilentlyContinue)
Check 'aucune erreur journalisee' ($errors.Count -eq 0)
if ($errors.Count -gt 0) {
    Get-ChildItem (Join-Path $HomeDir 'logs') -File | ForEach-Object { Get-Content $_.FullName }
}

Write-Output ''
if ($failures -eq 0) { Write-Output 'Smoke add-in : TOUT EST OK'; exit 0 }
Write-Output ("Smoke add-in : " + $failures + " echec(s)"); exit 1
