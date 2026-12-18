[CmdletBinding()]
param(
    [switch]$SkipTests,
    [switch]$SkipZip
)

# Construit OutlookOof (Core, Scheduler, Add-in, Launcher), lance les tests,
# prepare dist\OutlookOof-<version>\ et produit l'archive ZIP portable.

$ErrorActionPreference = 'Stop'
Set-StrictMode -Version 2.0

$root = $PSScriptRoot
if (-not $root) { $root = Split-Path -Parent $MyInvocation.MyCommand.Path }

# Environnement de build : rediriger caches et fichiers temporaires sous D:\codex s'il existe.
if (Test-Path -LiteralPath 'D:\codex') {
    $defaults = @{
        DOTNET_CLI_HOME  = 'D:\codex\.dotnet-cli'
        NUGET_PACKAGES   = 'D:\codex\.nuget-packages'
        TMP              = 'D:\codex\tmp'
        TEMP             = 'D:\codex\tmp'
    }
    foreach ($name in $defaults.Keys) {
        $current = [Environment]::GetEnvironmentVariable($name)
        if ([string]::IsNullOrWhiteSpace($current)) {
            $value = $defaults[$name]
            [Environment]::SetEnvironmentVariable($name, $value, 'Process')
            if (-not (Test-Path -LiteralPath $value)) { New-Item -ItemType Directory -Path $value -Force | Out-Null }
        }
    }
}
$env:DOTNET_NOLOGO = '1'
$env:DOTNET_CLI_TELEMETRY_OPTOUT = '1'

function Invoke-DotNet {
    param([string[]]$Arguments)
    Write-Host ("dotnet " + ($Arguments -join ' '))
    & dotnet @Arguments
    if ($LASTEXITCODE -ne 0) {
        throw ("Echec de dotnet " + ($Arguments -join ' ') + " (code " + $LASTEXITCODE + ")")
    }
}

$props = [xml](Get-Content -LiteralPath (Join-Path $root 'Directory.Build.props') -Raw)
$version = [string]$props.Project.PropertyGroup.Version
if ([string]::IsNullOrWhiteSpace($version)) { $version = '1.0.0' }

$projects = @(
    'src\OutlookOof.Core\OutlookOof.Core.csproj',
    'src\OutlookOof.Scheduler\OutlookOof.Scheduler.csproj',
    'src\OutlookOof.Launcher\OutlookOof.Launcher.csproj',
    'src\OutlookOof.Addin\OutlookOof.Addin.csproj'
)

foreach ($project in $projects) {
    Invoke-DotNet @('build', (Join-Path $root $project), '-c', 'Release', '--nologo')
}

if (-not $SkipTests) {
    Invoke-DotNet @('test', (Join-Path $root 'tests\OutlookOof.Tests\OutlookOof.Tests.csproj'), '-c', 'Release', '--nologo', '--no-restore')
}

# --- Assemblage du paquet portable ------------------------------------------------
$distRoot = Join-Path $root 'dist'
$stageName = 'OutlookOof-' + $version
$stage = Join-Path $distRoot $stageName
$payload = Join-Path $stage 'payload'
$zip = Join-Path $distRoot ('OutlookOof-' + $version + '.zip')

if (Test-Path -LiteralPath $stage) { Remove-Item -LiteralPath $stage -Recurse -Force }
if (Test-Path -LiteralPath $zip) { Remove-Item -LiteralPath $zip -Force }
New-Item -ItemType Directory -Path $payload -Force | Out-Null

$copyMap = @(
    @{ Source = 'src\OutlookOof.Addin\bin\Release\net48\OutlookOof.Addin.dll'; Name = 'OutlookOof.Addin.dll' },
    @{ Source = 'src\OutlookOof.Addin\bin\Release\net48\OutlookOof.Core.dll'; Name = 'OutlookOof.Core.dll' },
    @{ Source = 'src\OutlookOof.Addin\bin\Release\net48\Newtonsoft.Json.dll'; Name = 'Newtonsoft.Json.dll' },
    @{ Source = 'src\OutlookOof.Scheduler\bin\Release\net48\OutlookOof.Scheduler.exe'; Name = 'OutlookOof.Scheduler.exe' },
    @{ Source = 'src\OutlookOof.Scheduler\bin\Release\net48\OutlookOof.Scheduler.exe.config'; Name = 'OutlookOof.Scheduler.exe.config' },
    @{ Source = 'src\OutlookOof.Launcher\bin\Release\net48\OutlookOof.Launcher.exe'; Name = 'OutlookOof.Launcher.exe' }
)

foreach ($item in $copyMap) {
    $source = Join-Path $root $item.Source
    if (-not (Test-Path -LiteralPath $source)) { throw ("Binaire introuvable : " + $source) }
    Copy-Item -LiteralPath $source -Destination (Join-Path $payload $item.Name) -Force
}

Copy-Item -LiteralPath (Join-Path $root 'install\install.ps1') -Destination (Join-Path $stage 'install.ps1') -Force
Copy-Item -LiteralPath (Join-Path $root 'install\uninstall.ps1') -Destination (Join-Path $stage 'uninstall.ps1') -Force
Copy-Item -LiteralPath (Join-Path $root 'README.md') -Destination (Join-Path $stage 'README.md') -Force

# --- Verification rapide du binaire assemble (sans Exchange) ------------------------
$stagedScheduler = Join-Path $payload 'OutlookOof.Scheduler.exe'
$smokeHome = Join-Path $stage '_smoke'
$previousHome = $env:OUTLOOKOOF_HOME
try {
    $env:OUTLOOKOOF_HOME = $smokeHome
    & $stagedScheduler --selftest
    if ($LASTEXITCODE -ne 0) { throw ("Autotest du planificateur en echec (code " + $LASTEXITCODE + ")") }
    $statusJson = & $stagedScheduler --status --offline --json
    if ($LASTEXITCODE -ne 0) { throw ("--status --offline en echec (code " + $LASTEXITCODE + ")") }
    $null = ($statusJson -join "`n") | ConvertFrom-Json
}
finally {
    $env:OUTLOOKOOF_HOME = $previousHome
    if (Test-Path -LiteralPath $smokeHome) { Remove-Item -LiteralPath $smokeHome -Recurse -Force }
}

if (-not $SkipTests) {
    # --- Contrat COM (Windows PowerShell 5.1 + PIAs Office sur le poste de build) --------
    $interopTest = Join-Path $root 'tests\interop-contract.ps1'
    $ps5 = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
    $officePia = 'C:\Windows\assembly\GAC_MSIL\office'
    if ((Test-Path -LiteralPath $interopTest) -and (Test-Path -LiteralPath $ps5) -and (Test-Path -LiteralPath $officePia)) {
        Write-Host ("powershell.exe -File " + $interopTest)
        & $ps5 -NoProfile -ExecutionPolicy Bypass -File $interopTest -PayloadDir $payload
        if ($LASTEXITCODE -ne 0) { throw ("Contrat COM add-in en echec (code " + $LASTEXITCODE + ")") }
    }
}

if (-not $SkipZip) {
    Compress-Archive -Path $stage -DestinationPath $zip -Force
}

Write-Host ""
Write-Host ("Paquet prepare   : " + $stage)
if (-not $SkipZip) { Write-Host ("Archive ZIP      : " + $zip) }
Write-Host "Contenu du paquet :"
Get-ChildItem -LiteralPath $stage -Recurse -File | ForEach-Object {
    Write-Host ("  " + $_.FullName.Substring($stage.Length + 1) + " (" + $_.Length + " octets)")
}
Write-Host ""
Write-Host "Installation sur le PC cible : extraire le ZIP, puis dans PowerShell :"
Write-Host "  powershell -ExecutionPolicy Bypass -File .\install.ps1"
