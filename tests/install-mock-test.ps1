param(
    [string]$Stage = (Join-Path (Split-Path -Parent $PSScriptRoot) 'dist\OutlookOof-1.0.0')
)

# Test non intrusif de install.ps1 / uninstall.ps1 sous Windows PowerShell 5.1 :
# les cmdlets de registre, de tache planifiee et de processus sont remplacees par des mocks
# qui enregistrent les operations ; seules les copies de fichiers se font dans un dossier
# temporaire sous TEMP. Aucune ecriture dans le vrai registre HKCU ni tache planifiee.

$ErrorActionPreference = 'Stop'
$base = if (Test-Path -LiteralPath 'D:\codex') { 'D:\codex\tmp' } else { $env:TEMP }
$work = Join-Path $base 'outlookoof-install-mock'
if (Test-Path -LiteralPath $work) { Remove-Item -LiteralPath $work -Recurse -Force }
New-Item -ItemType Directory -Path $work -Force | Out-Null

$failures = 0
function Check([string]$name, [bool]$condition, [string]$info = '') {
    if ($condition) { Write-Output ("[OK]   " + $name) }
    else { $script:failures++; Write-Output ("[ECHEC] " + $name + $(if ($info) { " :: " + $info } else { "" })) }
}

function Read-Records([string]$path) {
    $records = @()
    if (Test-Path -LiteralPath $path) {
        foreach ($line in [System.IO.File]::ReadAllLines($path, [System.Text.Encoding]::UTF8)) {
            if (-not [string]::IsNullOrWhiteSpace($line)) { $records += ($line | ConvertFrom-Json) }
        }
    }
    return $records
}

function Find-First($records, [scriptblock]$predicate) {
    foreach ($r in $records) { if (& $predicate $r) { return $r } }
    return $null
}

function Find-Index($records, [scriptblock]$predicate) {
    for ($idx = 0; $idx -lt $records.Count; $idx++) { if (& $predicate $records[$idx]) { return $idx } }
    return -1
}

# --- Scripts enfants (Windows PowerShell 5.1, ASCII) ---------------------------------
$installChild = @'
param([string]$Stage, [string]$Work, [string]$Record)
$ErrorActionPreference = 'Stop'
function Log([string]$Op, $Data) {
    $obj = [ordered]@{ op = $Op }
    foreach ($k in $Data.Keys) { $obj[$k] = $Data[$k] }
    [System.IO.File]::AppendAllText($Record, ($obj | ConvertTo-Json -Compress -Depth 6) + "`n", (New-Object System.Text.UTF8Encoding($false)))
}
function Has-Prop($Object, [string]$Name) {
    if ($null -eq $Object) { return $false }
    return ($null -ne $Object.PSObject.Properties[$Name])
}
function New-Item {
    param([string]$Path, [string]$ItemType = 'Directory', [switch]$Force, [string]$Name)
    if (($Path -like 'HKCU:*') -or $Name) { Log 'NewKey' @{ path = [string]$Path } }
    else { Microsoft.PowerShell.Management\New-Item -ItemType $ItemType -Path $Path -Force | Out-Null }
}
function Set-Item {
    param([string]$LiteralPath, [string]$Path, $Value)
    $target = if ($LiteralPath) { $LiteralPath } else { $Path }
    if ($target -like 'HKCU:*') { Log 'SetDefault' @{ path = $target; value = [string]$Value } }
    else { Microsoft.PowerShell.Management\Set-Item -LiteralPath $target -Value $Value }
}
function New-ItemProperty {
    param([string]$LiteralPath, [string]$Path, [string]$Name, $Value, [string]$PropertyType = 'String', [switch]$Force)
    $target = if ($LiteralPath) { $LiteralPath } else { $Path }
    Log 'SetValue' @{ path = $target; name = $Name; value = [string]$Value; type = $PropertyType }
}
# Alias obligatoire : apres l'auto-chargement du module ScheduledTasks (declenche par
# New-ScheduledTaskAction...), ses fonctions exportees priment sur une fonction locale.
# Les alias, eux, restent prioritaires : aucun appel ne peut atteindre la vraie cmdlet.
function Invoke-MockRegisterScheduledTask {
    [CmdletBinding(SupportsShouldProcess = $true)]
    param([string]$TaskName, [string]$TaskPath, $Action, $Trigger, $Settings, $Principal, [string]$Description, [switch]$Force)
    $triggers = @()
    foreach ($t in @($Trigger)) {
        $rep = $null
        if ((Has-Prop $t 'Repetition') -and $t.Repetition) { $rep = [string]$t.Repetition.Interval }
        $uid = $null
        if ((Has-Prop $t 'UserId') -and $t.UserId) { $uid = [string]$t.UserId }
        $triggers += [ordered]@{ repetition = $rep; userId = $uid; enabled = [bool]$t.Enabled }
    }
    Log 'RegisterTask' @{
        taskName = $TaskName
        taskPath = $TaskPath
        execute = [string]$Action.Execute
        workingDirectory = [string]$Action.WorkingDirectory
        triggerCount = $triggers.Count
        triggers = $triggers
        startWhenAvailable = [bool]$Settings.StartWhenAvailable
        disallowStartIfOnBatteries = [bool]$Settings.DisallowStartIfOnBatteries
        stopIfGoingOnBatteries = [bool]$Settings.StopIfGoingOnBatteries
        multipleInstances = [string]$Settings.MultipleInstances
        executionTimeLimit = [string]$Settings.ExecutionTimeLimit
        logonType = [string]$Principal.LogonType
        runLevel = [string]$Principal.RunLevel
        userId = [string]$Principal.UserId
        description = $Description
    }
}
Set-Alias -Name Register-ScheduledTask -Value Invoke-MockRegisterScheduledTask -Force
. (Join-Path $Stage 'install.ps1') -InstallDir (Join-Path $Work 'install') -PayloadDir (Join-Path $Stage 'payload') -TaskName 'OutlookOofTest'
'@

$uninstallChild = @'
param([string]$Stage, [string]$Work, [string]$Record, [string]$InstallDir, [string]$TaskName, [switch]$RemoveData)
$ErrorActionPreference = 'Stop'
function Log([string]$Op, $Data) {
    $obj = [ordered]@{ op = $Op }
    foreach ($k in $Data.Keys) { $obj[$k] = $Data[$k] }
    [System.IO.File]::AppendAllText($Record, ($obj | ConvertTo-Json -Compress -Depth 6) + "`n", (New-Object System.Text.UTF8Encoding($false)))
}
function Test-Path {
    param([string]$LiteralPath, [string]$Path)
    $target = if ($LiteralPath) { $LiteralPath } else { $Path }
    if ($target -like 'HKCU:*') { return $true }
    return (Microsoft.PowerShell.Management\Test-Path -LiteralPath $target)
}
function Remove-Item {
    param([string]$LiteralPath, [string]$Path, [switch]$Recurse, [switch]$Force)
    $target = if ($LiteralPath) { $LiteralPath } else { $Path }
    if ($target -like 'HKCU:*') { Log 'RemoveKey' @{ path = $target } }
    else { Microsoft.PowerShell.Management\Remove-Item -LiteralPath $target -Recurse:$Recurse -Force:$Force }
}
function Invoke-MockUnregisterScheduledTask {
    [CmdletBinding(SupportsShouldProcess = $true)]
    param([string]$TaskName)
    Log 'UnregisterTask' @{ taskName = $TaskName }
}
Set-Alias -Name Unregister-ScheduledTask -Value Invoke-MockUnregisterScheduledTask -Force
if ($RemoveData) {
    . (Join-Path $Stage 'uninstall.ps1') -InstallDir $InstallDir -TaskName $TaskName -Yes -RemoveData
} else {
    . (Join-Path $Stage 'uninstall.ps1') -InstallDir $InstallDir -TaskName $TaskName -Yes
}
'@

$installChildPath = Join-Path $work 'run-install.ps1'
$uninstallChildPath = Join-Path $work 'run-uninstall.ps1'
[System.IO.File]::WriteAllText($installChildPath, $installChild, (New-Object System.Text.UTF8Encoding($false)))
[System.IO.File]::WriteAllText($uninstallChildPath, $uninstallChild, (New-Object System.Text.UTF8Encoding($false)))

$installDir = Join-Path $work 'install'
$binDir = Join-Path $installDir 'bin'
$record = Join-Path $work 'install-record.jsonl'
$outFile = Join-Path $work 'install-out.txt'

# 1. Installation simulee
$proc = Start-Process powershell.exe -ArgumentList @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', $installChildPath, '-Stage', $Stage, '-Work', $work, '-Record', $record) -Wait -PassThru -RedirectStandardOutput $outFile -RedirectStandardError ($outFile + '.err') -WindowStyle Hidden
$outText = [System.IO.File]::ReadAllText($outFile)
$errText = [System.IO.File]::ReadAllText($outFile + '.err')
Check 'install.ps1 (mock) : code sortie 0' ($proc.ExitCode -eq 0) ("code " + $proc.ExitCode + " / " + $errText + " / " + $outText)

$expectedFiles = @('OutlookOof.Addin.dll', 'OutlookOof.Core.dll', 'Newtonsoft.Json.dll', 'OutlookOof.Scheduler.exe', 'OutlookOof.Scheduler.exe.config', 'OutlookOof.Launcher.exe')
foreach ($f in $expectedFiles) {
    Check ("installe : bin\" + $f) (Test-Path -LiteralPath (Join-Path $binDir $f))
}
Check 'installe : dossiers data et logs crees' ((Test-Path -LiteralPath (Join-Path $installDir 'data')) -and (Test-Path -LiteralPath (Join-Path $installDir 'logs')))
Check 'installe : resume affiche' ($outText -match 'OutlookOof installe dans' -and $outText -match 'tache planifiee : OutlookOofTest')

$records = Read-Records $record
$clsid = '{2F8A6D41-7B3C-4E59-9A10-6C4D8E2B5F71}'
$progId = 'OutlookOof.Addin'
$addinsKey = 'HKCU:\Software\Microsoft\Office\Outlook\Addins\OutlookOof.Addin'
$dllPath = Join-Path $binDir 'OutlookOof.Addin.dll'
$expectedCodeBase = ([System.Uri]$dllPath).AbsoluteUri
$payloadDll = Join-Path $Stage 'payload\OutlookOof.Addin.dll'
$assembly = [System.Reflection.AssemblyName]::GetAssemblyName($payloadDll)
$assemblyName = $assembly.FullName
$assemblyVersion = $assembly.Version.ToString()

$classRoots = @('HKCU:\Software\Classes')
if ([Environment]::Is64BitOperatingSystem) {
    $classRoots += 'HKCU:\Software\Classes\Wow6432Node'
}

$regOps = @($records | Where-Object { $_.op -eq 'SetDefault' -or $_.op -eq 'SetValue' })
$expectedRegCount = 14 * $classRoots.Count + 4
Check ("registre : " + $expectedRegCount + " ecritures (" + $classRoots.Count + " vue(s) CLSID/ProgId + Addins)") ($regOps.Count -eq $expectedRegCount) ("" + $regOps.Count)

foreach ($root in $classRoots) {
    $tag = if ($root -like '*Wow6432Node') { ' [Wow6432Node]' } else { ' [vue native]' }
    $ck = $root + '\CLSID\' + $clsid
    $ik = $ck + '\InprocServer32'
    $vk = $ik + '\' + $assemblyVersion
    $pk = $root + '\' + $progId
    $def = Find-First $regOps { param($r) $r.op -eq 'SetDefault' -and $r.path -eq $ck }
    Check ('registre' + $tag + ' : CLSID (default)') ($def -ne $null -and $def.value -eq 'OutlookOof Outlook Add-in')
    $def = Find-First $regOps { param($r) $r.op -eq 'SetDefault' -and $r.path -eq $ik }
    Check ('registre' + $tag + ' : InprocServer32 (default) = mscoree.dll') ($def -ne $null -and $def.value -eq 'mscoree.dll')
    foreach ($pair in @(@('ThreadingModel', 'Both'), @('Class', 'OutlookOof.Addin.Connect'), @('Assembly', $assemblyName), @('RuntimeVersion', 'v4.0.30319'), @('CodeBase', $expectedCodeBase))) {
        $name = $pair[0]; $value = $pair[1]
        $rec = Find-First $regOps { param($r) $r.op -eq 'SetValue' -and $r.path -eq $ik -and $r.name -eq $name }
        Check ('registre' + $tag + ' : InprocServer32\' + $name) ($rec -ne $null -and $rec.value -eq $value) ($(if ($rec) { $rec.value } else { '(absent)' }))
    }
    foreach ($pair in @(@('Class', 'OutlookOof.Addin.Connect'), @('Assembly', $assemblyName), @('RuntimeVersion', 'v4.0.30319'), @('CodeBase', $expectedCodeBase))) {
        $name = $pair[0]; $value = $pair[1]
        $rec = Find-First $regOps { param($r) $r.op -eq 'SetValue' -and $r.path -eq $vk -and $r.name -eq $name }
        Check ('registre' + $tag + ' : InprocServer32\' + $assemblyVersion + '\' + $name) ($rec -ne $null -and $rec.value -eq $value) ($(if ($rec) { $rec.value } else { '(absent)' }))
    }
    $def = Find-First $regOps { param($r) $r.op -eq 'SetDefault' -and $r.path -eq ($ck + '\ProgId') }
    Check ('registre' + $tag + ' : CLSID\ProgId') ($def -ne $null -and $def.value -eq $progId)
    $def = Find-First $regOps { param($r) $r.op -eq 'SetDefault' -and $r.path -eq $pk }
    Check ('registre' + $tag + ' : ProgId (default)') ($def -ne $null -and $def.value -eq 'OutlookOof Outlook Add-in')
    $def = Find-First $regOps { param($r) $r.op -eq 'SetDefault' -and $r.path -eq ($pk + '\CLSID') }
    Check ('registre' + $tag + ' : ProgId\CLSID') ($def -ne $null -and $def.value -eq $clsid)
}

$def = Find-First $regOps { param($r) $r.op -eq 'SetDefault' -and $r.path -eq $addinsKey }
Check 'registre : Addins\OutlookOof.Addin (default)' ($def -ne $null)
$rec = Find-First $regOps { param($r) $r.op -eq 'SetValue' -and $r.path -eq $addinsKey -and $r.name -eq 'FriendlyName' }
Check 'registre : FriendlyName' ($rec -ne $null -and $rec.value -eq 'OutlookOof - Absences programmees')
$rec = Find-First $regOps { param($r) $r.op -eq 'SetValue' -and $r.path -eq $addinsKey -and $r.name -eq 'LoadBehavior' }
Check 'registre : LoadBehavior = 3 (DWord)' ($rec -ne $null -and $rec.value -eq '3' -and $rec.type -eq 'DWord')
Check 'registre : LoadBehavior ecrit en dernier' ($regOps[$regOps.Count - 1].path -eq $addinsKey -and $regOps[$regOps.Count - 1].name -eq 'LoadBehavior')

$task = Find-First $records { param($r) $r.op -eq 'RegisterTask' }
Check 'tache : enregistree apres le registre' ($task -ne $null -and (Find-Index $records { param($r) $r.op -eq 'RegisterTask' }) -gt (Find-Index $records { param($r) $r.name -eq 'LoadBehavior' }))
Check 'tache : nom OutlookOofTest, racine' ($task.taskName -eq 'OutlookOofTest' -and $task.taskPath -eq '\')
Check 'tache : action = Launcher dans bin' ($task.execute -eq (Join-Path $binDir 'OutlookOof.Launcher.exe') -and $task.workingDirectory -eq $binDir) ($task.execute)
Check 'tache : 2 declencheurs (logon + repete)' ($task.triggerCount -eq 2)
Check 'tache : repetition PT15M' (@($task.triggers | Where-Object { $_.repetition -eq 'PT15M' }).Count -eq 1)
Check 'tache : logon pour l utilisateur courant' (@($task.triggers | Where-Object { $_.userId -eq "$env:USERDOMAIN\$env:USERNAME" }).Count -eq 1)
Check 'tache : StartWhenAvailable, batterie autorisee' ($task.startWhenAvailable -eq $true -and $task.disallowStartIfOnBatteries -eq $false -and $task.stopIfGoingOnBatteries -eq $false)
Check 'tache : MultipleInstances IgnoreNew, limite PT10M' ($task.multipleInstances -eq 'IgnoreNew' -and $task.executionTimeLimit -eq 'PT10M') ($task.multipleInstances + ' / ' + $task.executionTimeLimit)
Check 'tache : principal Interactive / Limited / utilisateur courant' ($task.logonType -eq 'Interactive' -and $task.runLevel -eq 'Limited' -and $task.userId -eq "$env:USERDOMAIN\$env:USERNAME")

# 2. Desinstallation simulee (sans -RemoveData : garde data/logs)
$unrecord = Join-Path $work 'uninstall-record.jsonl'
$uout = Join-Path $work 'uninstall-out.txt'
$uproc = Start-Process powershell.exe -ArgumentList @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', $uninstallChildPath, '-Stage', $Stage, '-Work', $work, '-Record', $unrecord, '-InstallDir', $installDir, '-TaskName', 'OutlookOofTest') -Wait -PassThru -RedirectStandardOutput $uout -RedirectStandardError ($uout + '.err') -WindowStyle Hidden
$uoutText = [System.IO.File]::ReadAllText($uout)
$uerrText = [System.IO.File]::ReadAllText($uout + '.err')
Check 'uninstall.ps1 (mock) : code sortie 0' ($uproc.ExitCode -eq 0) ("code " + $uproc.ExitCode + " / " + $uerrText)

$urecords = Read-Records $unrecord
$first = $urecords[0]
Check 'desinstall : tache supprimee en premier' ($first.op -eq 'UnregisterTask' -and $first.taskName -eq 'OutlookOofTest')
$keyOps = @($urecords | Where-Object { $_.op -eq 'RemoveKey' })
$expectedKeys = @($addinsKey)
foreach ($root in $classRoots) {
    $expectedKeys += ($root + '\OutlookOof.Addin')
    $expectedKeys += ($root + '\CLSID\' + $clsid)
}
$actualKeys = @($keyOps | ForEach-Object { $_.path })
Check ("desinstall : " + $expectedKeys.Count + " cles supprimees (Addins puis ProgId/CLSID par vue)") (($actualKeys -join ' | ') -eq ($expectedKeys -join ' | ')) ($actualKeys -join ' ; ')
Check 'desinstall : bin supprime' (-not (Test-Path -LiteralPath $binDir))
Check 'desinstall : data et logs conserves' ((Test-Path -LiteralPath (Join-Path $installDir 'data')) -and (Test-Path -LiteralPath (Join-Path $installDir 'logs')))
Check 'desinstall : message donnees conservees' ($uoutText -match 'Donnees conservees')

# 3. Desinstallation avec -RemoveData : tout le dossier disparait
$unrecord2 = Join-Path $work 'uninstall2-record.jsonl'
$uout2 = Join-Path $work 'uninstall2-out.txt'
$uproc2 = Start-Process powershell.exe -ArgumentList @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', $uninstallChildPath, '-Stage', $Stage, '-Work', $work, '-Record', $unrecord2, '-InstallDir', $installDir, '-TaskName', 'OutlookOofTest', '-RemoveData') -Wait -PassThru -RedirectStandardOutput $uout2 -RedirectStandardError ($uout2 + '.err') -WindowStyle Hidden
Check 'uninstall.ps1 -RemoveData : code sortie 0' ($uproc2.ExitCode -eq 0) ([System.IO.File]::ReadAllText($uout2 + '.err'))
Check 'uninstall.ps1 -RemoveData : dossier installe supprime' (-not (Test-Path -LiteralPath $installDir))

# 4. -WhatIf : aucune modification
$whatifDir = Join-Path $work 'whatif'
$wiOut = Join-Path $work 'whatif-out.txt'
$wproc = Start-Process powershell.exe -ArgumentList @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', (Join-Path $Stage 'install.ps1'), '-InstallDir', $whatifDir, '-PayloadDir', (Join-Path $Stage 'payload'), '-WhatIf') -Wait -PassThru -RedirectStandardOutput $wiOut -RedirectStandardError ($wiOut + '.err') -WindowStyle Hidden
$wiText = [System.IO.File]::ReadAllText($wiOut)
Check 'install.ps1 -WhatIf : code 0 et aucune modification' ($wproc.ExitCode -eq 0 -and -not (Test-Path -LiteralPath $whatifDir) -and ($wiText -match 'Simulation terminee'))
$wproc2 = Start-Process powershell.exe -ArgumentList @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', (Join-Path $Stage 'uninstall.ps1'), '-InstallDir', (Join-Path $work 'absent'), '-Yes', '-WhatIf') -Wait -PassThru -RedirectStandardOutput (Join-Path $work 'uwhatif-out.txt') -RedirectStandardError (Join-Path $work 'uwhatif-err.txt') -WindowStyle Hidden
Check 'uninstall.ps1 -WhatIf : code 0' ($wproc2.ExitCode -eq 0) ([System.IO.File]::ReadAllText((Join-Path $work 'uwhatif-err.txt')))

# 5. Garde-fou : le mock doit avoir intercepte Register-ScheduledTask (aucune tache reelle creee).
$realTask = Get-ScheduledTask -TaskName 'OutlookOofTest' -ErrorAction SilentlyContinue
Check 'aucune tache planifiee reelle creee par le test' ($null -eq $realTask)

Write-Output ''
if ($failures -eq 0) { Write-Output 'Installation simulee : TOUT EST OK'; exit 0 }
Write-Output ("Installation simulee : " + $failures + " echec(s)"); exit 1
