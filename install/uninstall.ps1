[CmdletBinding(SupportsShouldProcess = $true)]
param(
    [string]$InstallDir = (Join-Path $env:LOCALAPPDATA 'OutlookOof'),
    [string]$TaskName = 'OutlookOof',
    [switch]$RemoveData,
    [switch]$Yes
)

# Desinstallation par utilisateur d'OutlookOof :
#   - tache planifiee OutlookOof
#   - enregistrement COM de l'add-in sous HKCU
#   - binaires dans %LOCALAPPDATA%\OutlookOof\bin
# Les donnees (data\rules.json, data\settings.json, journaux) sont conservees sauf avec -RemoveData.

$ErrorActionPreference = 'Stop'
Set-StrictMode -Version 2.0

# Sur Windows 64 bits, relancer en PowerShell 64 bits si besoin pour supprimer les cles
# dans les deux vues du registre (64 bits + Wow6432Node pour Office 32 bits).
if ([Environment]::Is64BitOperatingSystem -and -not [Environment]::Is64BitProcess) {
    $sysnative = Join-Path $env:SystemRoot 'Sysnative\WindowsPowerShell\v1.0\powershell.exe'
    if (-not (Test-Path -LiteralPath $sysnative)) {
        throw "Lancez uninstall.ps1 depuis Windows PowerShell 64 bits."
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

$InstallDir = [System.IO.Path]::GetFullPath($InstallDir)

if (-not $Yes -and -not $WhatIfPreference) {
    $answer = Read-Host ("Desinstaller OutlookOof (tache '{0}', add-in Outlook, binaires de {1}) ? [O/N]" -f $TaskName, $InstallDir)
    if ($answer -notmatch '^(o|oui|y|yes)$') {
        Write-Host "Desinstallation annulee."
        exit 0
    }
}

if (-not $WhatIfPreference) {
    $outlook = Get-Process -Name 'OUTLOOK' -ErrorAction SilentlyContinue
    if ($outlook) {
        throw "Outlook est ouvert. Fermez Outlook puis relancez uninstall.ps1."
    }
}

# 1. Tache planifiee.
if ($PSCmdlet.ShouldProcess(("tache planifiee '" + $TaskName + "'"), 'Supprimer')) {
    try {
        Unregister-ScheduledTask -TaskName $TaskName -Confirm:$false -ErrorAction Stop
    }
    catch {
        Write-Host ("Tache planifiee absente ou deja supprimee : " + $_.Exception.Message)
    }
}

# 2. Arreter les processus OutlookOof eventuels.
foreach ($name in @('OutlookOof.Scheduler', 'OutlookOof.Launcher')) {
    foreach ($process in @(Get-Process -Name $name -ErrorAction SilentlyContinue)) {
        if ($PSCmdlet.ShouldProcess(($name + ' (PID ' + $process.Id + ')'), 'Arreter le processus')) {
            try { $process.Kill() } catch { }
        }
    }
}

# 3. Enregistrements HKCU (add-in d'abord, puis ProgId et CLSID dans chaque vue de registre).
$keys = @('HKCU:\Software\Microsoft\Office\Outlook\Addins\' + $ProgId)
$classRoots = @('HKCU:\Software\Classes')
if ([Environment]::Is64BitOperatingSystem) {
    $classRoots += 'HKCU:\Software\Classes\Wow6432Node'
}
foreach ($classesRoot in $classRoots) {
    $keys += (Join-Path $classesRoot $ProgId)
    $keys += (Join-Path $classesRoot ('CLSID\' + $Clsid))
}

foreach ($key in $keys) {
    if (Test-Path -LiteralPath $key) {
        if ($PSCmdlet.ShouldProcess($key, 'Supprimer la cle de registre')) {
            Remove-Item -LiteralPath $key -Recurse -Force
        }
    }
}

# 4. Fichiers.
$bin = Join-Path $InstallDir 'bin'
if ($RemoveData) {
    if (Test-Path -LiteralPath $InstallDir) {
        if ($PSCmdlet.ShouldProcess($InstallDir, 'Supprimer le dossier (binaires, donnees, journaux)')) {
            Remove-Item -LiteralPath $InstallDir -Recurse -Force
        }
    }
}
elseif (Test-Path -LiteralPath $bin) {
    if ($PSCmdlet.ShouldProcess($bin, 'Supprimer les binaires')) {
        Remove-Item -LiteralPath $bin -Recurse -Force
    }
}

Write-Host ""
if ($WhatIfPreference) {
    Write-Host "Simulation terminee (aucune modification)."
    exit 0
}

Write-Host "OutlookOof desinstalle (add-in Outlook, tache planifiee et binaires)."
if ($RemoveData) {
    Write-Host ("Donnees supprimees : " + $InstallDir)
}
else {
    Write-Host ("Donnees conservees (regles, parametres, journaux) dans : " + $InstallDir)
    Write-Host "Pour tout supprimer : relancez uninstall.ps1 -RemoveData"
}
exit 0
