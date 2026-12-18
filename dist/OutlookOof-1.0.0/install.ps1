[CmdletBinding(SupportsShouldProcess = $true)]
param(
    [string]$InstallDir = (Join-Path $env:LOCALAPPDATA 'OutlookOof'),
    [string]$PayloadDir = (Join-Path $PSScriptRoot 'payload'),
    [string]$TaskName = 'OutlookOof',
    [switch]$SkipTask
)

# Installation par utilisateur (aucun droit administrateur) de l'add-in OutlookOof :
#   - copie les binaires dans %LOCALAPPDATA%\OutlookOof\bin
#   - enregistre l'add-in COM sous HKCU (CLSID, InprocServer32, ProgId, Addins\Outlook\...)
#   - cree la tache planifiee OutlookOof (au logon + toutes les 15 minutes, StartWhenAvailable)
# Le dossier de donnees %LOCALAPPDATA%\OutlookOof\data est conserve d'une installation a l'autre.

$ErrorActionPreference = 'Stop'
Set-StrictMode -Version 2.0

# Sur Windows 64 bits, relancer en PowerShell 64 bits si besoin : les deux vues du registre
# (64 bits + Wow6432Node pour Office 32 bits) doivent etre accessibles.
if ([Environment]::Is64BitOperatingSystem -and -not [Environment]::Is64BitProcess) {
    $sysnative = Join-Path $env:SystemRoot 'Sysnative\WindowsPowerShell\v1.0\powershell.exe'
    if (-not (Test-Path -LiteralPath $sysnative)) {
        throw "Lancez install.ps1 depuis Windows PowerShell 64 bits."
    }
    $forward = @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', $PSCommandPath)
    foreach ($entry in $PSBoundParameters.GetEnumerator()) {
        if ($entry.Value -is [switch]) {
            if ($entry.Value.IsPresent) { $forward += ('-' + $entry.Key) }
        }
        else {
            $forward += ('-' + $entry.Key)
            $forward += [string]$entry.Value
        }
    }
    & $sysnative @forward
    exit $LASTEXITCODE
}

$Clsid = '{2F8A6D41-7B3C-4E59-9A10-6C4D8E2B5F71}'
$ProgId = 'OutlookOof.Addin'
$AddinDll = 'OutlookOof.Addin.dll'
$LauncherExe = 'OutlookOof.Launcher.exe'
$Files = @(
    'OutlookOof.Addin.dll',
    'OutlookOof.Core.dll',
    'Newtonsoft.Json.dll',
    'OutlookOof.Scheduler.exe',
    'OutlookOof.Scheduler.exe.config',
    'OutlookOof.Launcher.exe'
)

function Set-RegDefault {
    param([string]$Path, [string]$Value)
    if ($PSCmdlet.ShouldProcess($Path + ' :: (default)', 'Ecrire la valeur de registre')) {
        if (-not (Test-Path -LiteralPath $Path)) { New-Item -Path $Path -Force | Out-Null }
        Set-Item -LiteralPath $Path -Value $Value
    }
}

function Set-RegValue {
    param([string]$Path, [string]$Name, $Value, [string]$Type = 'String')
    if ($PSCmdlet.ShouldProcess($Path + ' :: ' + $Name, 'Ecrire la valeur de registre')) {
        if (-not (Test-Path -LiteralPath $Path)) { New-Item -Path $Path -Force | Out-Null }
        New-ItemProperty -LiteralPath $Path -Name $Name -Value $Value -PropertyType $Type -Force | Out-Null
    }
}

if (-not (Test-Path -LiteralPath $PayloadDir)) {
    throw "Dossier de paquet introuvable : $PayloadDir (extrayez tout le contenu du ZIP puis relancez install.ps1)."
}

foreach ($file in $Files) {
    $source = Join-Path $PayloadDir $file
    if (-not (Test-Path -LiteralPath $source)) {
        throw "Fichier manquant dans le paquet : $source"
    }
}

if (-not $WhatIfPreference) {
    $outlook = Get-Process -Name 'OUTLOOK' -ErrorAction SilentlyContinue
    if ($outlook) {
        throw "Outlook est ouvert. Fermez Outlook puis relancez install.ps1."
    }
}

$InstallDir = [System.IO.Path]::GetFullPath($InstallDir)
$bin = Join-Path $InstallDir 'bin'
$data = Join-Path $InstallDir 'data'
$logs = Join-Path $InstallDir 'logs'

# 1. Arreter les processus OutlookOof en cours (planificateur / lanceur).
foreach ($name in @('OutlookOof.Scheduler', 'OutlookOof.Launcher')) {
    foreach ($process in @(Get-Process -Name $name -ErrorAction SilentlyContinue)) {
        if ($PSCmdlet.ShouldProcess(($name + ' (PID ' + $process.Id + ')'), 'Arreter le processus')) {
            try { $process.Kill() } catch { }
        }
    }
}

# 2. Copier les binaires et retirer la marque de provenance (Mark-of-the-Web).
foreach ($dir in @($InstallDir, $bin, $data, $logs)) {
    if ($PSCmdlet.ShouldProcess($dir, 'Creer le dossier')) {
        if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
    }
}

foreach ($file in $Files) {
    $source = Join-Path $PayloadDir $file
    $destination = Join-Path $bin $file
    if ($PSCmdlet.ShouldProcess($destination, 'Copier le fichier')) {
        Copy-Item -LiteralPath $source -Destination $destination -Force
        try { Unblock-File -LiteralPath $destination -ErrorAction Stop } catch { }
    }
}

# 3. Enregistrer l'add-in COM sous HKCU (par utilisateur, sans droits administrateur).
#    Sur Windows 64 bits, Outlook peut etre 32 bits (vue Wow6432Node) ou 64 bits (vue
#    native) : CLSID et ProgId sont ecrits dans les deux vues. La cle Addins
#    Microsoft\Office\Outlook\Addins est commune aux deux.
$dllPath = Join-Path $bin $AddinDll
$payloadDll = Join-Path $PayloadDir $AddinDll
$assemblyName = [System.Reflection.AssemblyName]::GetAssemblyName($payloadDll).FullName
$assemblyVersion = [System.Reflection.AssemblyName]::GetAssemblyName($payloadDll).Version.ToString()
$codeBase = ([System.Uri]$dllPath).AbsoluteUri

$classRoots = @('HKCU:\Software\Classes')
if ([Environment]::Is64BitOperatingSystem) {
    $classRoots += 'HKCU:\Software\Classes\Wow6432Node'
}

foreach ($classesRoot in $classRoots) {
    $clsidKey = Join-Path $classesRoot ('CLSID\' + $Clsid)
    $inprocKey = Join-Path $clsidKey 'InprocServer32'
    $versionKey = Join-Path $inprocKey $assemblyVersion
    $progIdKey = Join-Path $classesRoot $ProgId
    $progIdClsidKey = Join-Path $progIdKey 'CLSID'

    # 3a. CLSID -> InprocServer32 (mscoree.dll = objet COM .NET) + assembly managee,
    #     y compris la sous-cle de version (comme RegAsm).
    Set-RegDefault -Path $clsidKey -Value 'OutlookOof Outlook Add-in'
    Set-RegDefault -Path $inprocKey -Value 'mscoree.dll'
    Set-RegValue -Path $inprocKey -Name 'ThreadingModel' -Value 'Both'
    Set-RegValue -Path $inprocKey -Name 'Class' -Value 'OutlookOof.Addin.Connect'
    Set-RegValue -Path $inprocKey -Name 'Assembly' -Value $assemblyName
    Set-RegValue -Path $inprocKey -Name 'RuntimeVersion' -Value 'v4.0.30319'
    Set-RegValue -Path $inprocKey -Name 'CodeBase' -Value $codeBase
    Set-RegValue -Path $versionKey -Name 'Class' -Value 'OutlookOof.Addin.Connect'
    Set-RegValue -Path $versionKey -Name 'Assembly' -Value $assemblyName
    Set-RegValue -Path $versionKey -Name 'RuntimeVersion' -Value 'v4.0.30319'
    Set-RegValue -Path $versionKey -Name 'CodeBase' -Value $codeBase
    Set-RegDefault -Path (Join-Path $clsidKey 'ProgId') -Value $ProgId

    # 3b. ProgId -> CLSID.
    Set-RegDefault -Path $progIdKey -Value 'OutlookOof Outlook Add-in'
    Set-RegDefault -Path $progIdClsidKey -Value $Clsid
}

# 3c. Declaration de l'add-in pour Outlook ; LoadBehavior = 3 (charge au demarrage) en dernier,
#     une fois la DLL et les CLSID (les deux vues) entierement en place.
$outlookKey = 'HKCU:\Software\Microsoft\Office\Outlook\Addins\' + $ProgId
Set-RegDefault -Path $outlookKey -Value 'OutlookOof Outlook Add-in'
Set-RegValue -Path $outlookKey -Name 'FriendlyName' -Value 'OutlookOof - Absences programmees'
Set-RegValue -Path $outlookKey -Name 'Description' -Value "Programmation des messages d'absence dans Exchange (dates ponctuelles ou recurrence hebdomadaire)."
Set-RegValue -Path $outlookKey -Name 'LoadBehavior' -Value 3 -Type 'DWord'

# 4. Tache planifiee par utilisateur : session interactive (identite Windows pour Exchange),
#    declenchee au logon + toutes les 15 minutes, rattrapage si le poste etait eteint.
$taskError = $null
$launcherPath = Join-Path $bin $LauncherExe
if ($SkipTask) {
    Write-Host "Tache planifiee ignoree (-SkipTask)."
}
elseif ($WhatIfPreference) {
    Write-Host ("WhatIf: creer la tache planifiee '{0}' -> {1} (au logon + toutes les 15 min)" -f $TaskName, $launcherPath)
}
else {
    try {
        $user = "$env:USERDOMAIN\$env:USERNAME"
        $action = New-ScheduledTaskAction -Execute $launcherPath -WorkingDirectory $bin
        $logon = New-ScheduledTaskTrigger -AtLogOn -User $user
        $repeat = New-ScheduledTaskTrigger -Once -At ((Get-Date).AddMinutes(1)) -RepetitionInterval (New-TimeSpan -Minutes 15)
        try { $repeat.Repetition.StopAtDurationEnd = $false } catch { }
        $settings = New-ScheduledTaskSettingsSet -StartWhenAvailable -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -MultipleInstances IgnoreNew -ExecutionTimeLimit (New-TimeSpan -Minutes 10)
        $principal = New-ScheduledTaskPrincipal -UserId $user -LogonType Interactive -RunLevel Limited
        Register-ScheduledTask -TaskName $TaskName -TaskPath '\' -Action $action -Trigger @($logon, $repeat) -Settings $settings -Principal $principal -Description 'OutlookOof - application des absences programmees dans Exchange' -Force | Out-Null
    }
    catch {
        $taskError = $_.Exception.Message
    }
}

Write-Host ""
if ($WhatIfPreference) {
    Write-Host "Simulation terminee (aucune modification)."
    exit 0
}

Write-Host ("OutlookOof installe dans : " + $InstallDir)
Write-Host ("  - add-in COM (HKCU) : " + $ProgId + " -> " + $dllPath)
if ($SkipTask) {
    Write-Host "  - tache planifiee : ignoree (-SkipTask)"
}
elseif ($taskError) {
    Write-Host ("  - tache planifiee : ECHEC - " + $taskError)
    Write-Host "    Relancez install.ps1 depuis une console 'Executer en tant qu'administrateur',"
    Write-Host "    ou creez manuellement une tache planifiee '$TaskName' au logon + toutes les 15 min"
    Write-Host ("    executant : " + $launcherPath)
}
else {
    Write-Host ("  - tache planifiee : " + $TaskName + " (au logon + toutes les 15 min, demarrage differe rattrape)")
}

Write-Host ""
Write-Host "Etapes suivantes :"
Write-Host "  1. Ouvrez Outlook : l'onglet Accueil affiche le groupe 'Absences'."
Write-Host "  2. Absences... > Parametres : renseignez l'adresse SMTP (et l'URL EWS si besoin),"
Write-Host "     laissez 'Utiliser l'identite Windows' coche sur un poste du domaine, puis 'Tester la connexion'."
Write-Host "  3. Absences... : creez vos regles (dates ponctuelles ou jours de la semaine)."

if ($taskError) { exit 1 }
exit 0
