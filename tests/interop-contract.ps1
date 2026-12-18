param(
    [string]$PayloadDir = (Join-Path (Split-Path -Parent $PSScriptRoot) 'dist\OutlookOof-1.0.0\payload'),
    [string]$HomeDir = ''
)

# Contrat COM de l'add-in, sans Outlook et sans enregistrement :
#  1. compare les interfaces locales (GUID, type dual/dispatch, DispId, marshaling) aux PIAs
#     Office (office.dll) et Extensibility (Extensibility.dll) ;
#  2. appelle GetCustomUI par le slot de vtable reel (slot 7, apres IUnknown+IDispatch)
#     sur le pointeur COM du CCW retourne par Marshal.GetComInterfaceForObject.
# Un decalage de vtable ou de signature exposerait Outlook a un appel incorrect.
# A lancer avec Windows PowerShell 5.1 (net48).

$ErrorActionPreference = 'Stop'
if (-not $HomeDir) {
    $base = if (Test-Path -LiteralPath 'D:\codex') { 'D:\codex\tmp' } else { $env:TEMP }
    $HomeDir = Join-Path $base 'outlookoof-interop'
}
$env:OUTLOOKOOF_HOME = $HomeDir
if (Test-Path -LiteralPath $HomeDir) { Remove-Item -LiteralPath $HomeDir -Recurse -Force }

$failures = 0
function Check([string]$name, [bool]$condition, [string]$info = '') {
    if ($condition) { Write-Output ("[OK]   " + $name) }
    else { $script:failures++; Write-Output ("[ECHEC] " + $name + $(if ($info) { " :: " + $info } else { "" })) }
}

function Find-Pia([string]$root, [string]$pattern) {
    if (-not (Test-Path -LiteralPath $root)) { return $null }
    $hits = @(Get-ChildItem -LiteralPath $root -Recurse -Filter $pattern -ErrorAction SilentlyContinue | Sort-Object FullName)
    if ($hits.Count -eq 0) { return $null }
    return $hits[0].FullName
}

function Get-Attr($member, [string]$typeName) {
    foreach ($a in $member.GetCustomAttributes($false)) {
        if ($a.GetType().Name -eq $typeName) { return $a }
    }
    return $null
}

function Get-DispId($method) {
    $a = Get-Attr $method 'DispIdAttribute'
    if ($null -eq $a) { return -1 }
    return [int]$a.Value
}

function Describe-Marshal($member) {
    $a = Get-Attr $member 'MarshalAsAttribute'
    if ($null -eq $a) { return 'none' }
    return [string][int]$a.Value
}

function Compare-Interface([string]$label, $ours, $pia) {
    Check ("$label : type present cote add-in") ($null -ne $ours) $label
    Check ("$label : type present cote PIA") ($null -ne $pia) $label
    if ($null -eq $ours -or $null -eq $pia) { return }

    Check ("$label : GUID identique") ([string]$ours.GUID -eq [string]$pia.GUID) ([string]$ours.GUID + ' vs ' + [string]$pia.GUID)

    $ourIt = Get-Attr $ours 'InterfaceTypeAttribute'
    $piaTl = Get-Attr $pia 'TypeLibTypeAttribute'
    $dualValue = [int][System.Runtime.InteropServices.ComInterfaceType]::InterfaceIsDual
    $ourDual = ($null -ne $ourIt -and [int]$ourIt.Value -eq $dualValue)
    $piaFlags = if ($piaTl) { [int]$piaTl.Value } else { 0 }
    $piaDual = (($piaFlags -band 0x1000) -ne 0) -and (($piaFlags -band 0x0040) -ne 0)
    Check ("$label : interface duale (comme la PIA)") ($ourDual -and $piaDual) ("nous=" + $(if ($ourIt) { [int]$ourIt.Value } else { 'aucun' }) + " (attendu " + $dualValue + ") pia=" + $piaFlags)

    $piaMethods = @($pia.GetMethods() | Where-Object { (Get-DispId $_) -gt 0 })
    $ourMethods = @($ours.GetMethods() | Where-Object { (Get-DispId $_) -gt 0 })
    Check ("$label : meme nombre de methodes") ($piaMethods.Count -eq $ourMethods.Count -and $ourMethods.Count -gt 0) ("nous=" + $ourMethods.Count + " pia=" + $piaMethods.Count)

    foreach ($pm in $piaMethods) {
        $id = Get-DispId $pm
        $om = $ourMethods | Where-Object { (Get-DispId $_) -eq $id } | Select-Object -First 1
        Check ("$label : DispId $id ($($pm.Name)) present") ($null -ne $om)
        if ($null -eq $om) { continue }
        Check ("$label : DispId $id nom identique") ($om.Name -eq $pm.Name) ($om.Name + ' vs ' + $pm.Name)
        Check ("$label : $($pm.Name) retour BStr identique") ((Describe-Marshal $om.ReturnParameter) -eq (Describe-Marshal $pm.ReturnParameter)) ((Describe-Marshal $om.ReturnParameter) + ' vs ' + (Describe-Marshal $pm.ReturnParameter))

        $op = @($om.GetParameters())
        $pp = @($pm.GetParameters())
        Check ("$label : $($pm.Name) meme nombre de parametres") ($op.Count -eq $pp.Count) ("nous=" + $op.Count + " pia=" + $pp.Count)
        if ($op.Count -ne $pp.Count) { continue }
        for ($i = 0; $i -lt $pp.Count; $i++) {
            $o = $op[$i]; $p = $pp[$i]
            $oIn = $null -ne (Get-Attr $o 'InAttribute')
            $pIn = $null -ne (Get-Attr $p 'InAttribute')
            Check ("$label : $($pm.Name)#$i [In] identique") ($oIn -eq $pIn) ("nous=$oIn pia=$pIn")
            Check ("$label : $($pm.Name)#$i MarshalAs identique") ((Describe-Marshal $o) -eq (Describe-Marshal $p)) ((Describe-Marshal $o) + ' vs ' + (Describe-Marshal $p))
            Check ("$label : $($pm.Name)#$i byref identique") ($o.ParameterType.IsByRef -eq $p.ParameterType.IsByRef)
        }
    }
}

Check 'CLR 4.x (Windows PowerShell)' ($PSVersionTable.CLRVersion.Major -ge 4)

$officePiaPath = Find-Pia 'C:\Windows\assembly\GAC_MSIL\office' 'office.dll'
$extPiaPath = Find-Pia 'C:\Windows\assembly\GAC\Extensibility' 'Extensibility.dll'
Check 'PIA office.dll trouvee' ($null -ne $officePiaPath) 'C:\Windows\assembly\GAC_MSIL\office'
Check 'PIA Extensibility.dll trouvee' ($null -ne $extPiaPath) 'C:\Windows\assembly\GAC\Extensibility'

[void][System.Reflection.Assembly]::LoadFrom((Join-Path $PayloadDir 'Newtonsoft.Json.dll'))
[void][System.Reflection.Assembly]::LoadFrom((Join-Path $PayloadDir 'OutlookOof.Core.dll'))
$asm = [System.Reflection.Assembly]::LoadFrom((Join-Path $PayloadDir 'OutlookOof.Addin.dll'))

if ($officePiaPath) {
    $officePia = [System.Reflection.Assembly]::LoadFrom($officePiaPath)
    Compare-Interface 'IRibbonExtensibility' `
        $asm.GetType('OutlookOof.Addin.Interop.IRibbonExtensibility') `
        $officePia.GetType('Microsoft.Office.Core.IRibbonExtensibility')
}
if ($extPiaPath) {
    $extPia = [System.Reflection.Assembly]::LoadFrom($extPiaPath)
    Compare-Interface 'IDTExtensibility2' `
        $asm.GetType('OutlookOof.Addin.Interop.IDTExtensibility2') `
        $extPia.GetType('Extensibility.IDTExtensibility2')
}

# --- Appel reel par la vtable COM (slot 7 = premiere methode apres IDispatch) -------
Add-Type -Language CSharp -TypeDefinition @'
using System;
using System.Runtime.InteropServices;

public static class VtableProbe
{
    [UnmanagedFunctionPointer(CallingConvention.StdCall)]
    private delegate int GetCustomUIProc(
        IntPtr self,
        [MarshalAs(UnmanagedType.BStr)] string ribbonId,
        [MarshalAs(UnmanagedType.BStr)] out string result);

    public static string CallGetCustomUI(IntPtr comPtr, string ribbonId)
    {
        if (comPtr == IntPtr.Zero) throw new ArgumentNullException("comPtr");
        IntPtr vtable = Marshal.ReadIntPtr(comPtr);
        // IUnknown = 0..2, IDispatch = 3..6, premiere methode de l'interface duale = 7.
        IntPtr fn = Marshal.ReadIntPtr(vtable, 7 * IntPtr.Size);
        var call = (GetCustomUIProc)Marshal.GetDelegateForFunctionPointer(fn, typeof(GetCustomUIProc));
        string result;
        int hr = call(comPtr, ribbonId, out result);
        if (hr != 0) Marshal.ThrowExceptionForHR(hr);
        return result;
    }
}
'@

$connect = $asm.CreateInstance('OutlookOof.Addin.Connect')
Check 'Connect instancie' ($null -ne $connect)

$ribbonIface = $asm.GetType('OutlookOof.Addin.Interop.IRibbonExtensibility')
$extIface = $asm.GetType('OutlookOof.Addin.Interop.IDTExtensibility2')

$ribbonPtr = [System.Runtime.InteropServices.Marshal]::GetComInterfaceForObject($connect, $ribbonIface)
Check 'QI COM IRibbonExtensibility reussi' ($ribbonPtr -ne [IntPtr]::Zero)
if ($ribbonPtr -ne [IntPtr]::Zero) {
    try {
        $xml = [VtableProbe]::CallGetCustomUI($ribbonPtr, 'Microsoft.Outlook.Explorer')
        Check 'vtable slot 7 : GetCustomUI(Explorer) renvoie le ruban' ((-not [string]::IsNullOrEmpty($xml)) -and $xml.Contains('<customUI')) ([string]$xml).Substring(0, [Math]::Min(60, ([string]$xml).Length))
        $doc = $null
        $valid = $false
        try { $doc = [xml]$xml; $valid = $true } catch { }
        Check 'vtable slot 7 : XML du ruban valide' $valid
        $empty = [VtableProbe]::CallGetCustomUI($ribbonPtr, 'Microsoft.Outlook.Mail.Read')
        Check 'vtable slot 7 : GetCustomUI(autre contexte) vide' ([string]::IsNullOrEmpty($empty)) ([string]$empty)
    }
    finally {
        [void][System.Runtime.InteropServices.Marshal]::Release($ribbonPtr)
    }
}

$extPtr = [System.Runtime.InteropServices.Marshal]::GetComInterfaceForObject($connect, $extIface)
Check 'QI COM IDTExtensibility2 reussi' ($extPtr -ne [IntPtr]::Zero)
if ($extPtr -ne [IntPtr]::Zero) { [void][System.Runtime.InteropServices.Marshal]::Release($extPtr) }

Write-Output ''
if ($failures -eq 0) { Write-Output 'Contrat COM add-in : TOUT EST OK'; exit 0 }
Write-Output ("Contrat COM add-in : " + $failures + " echec(s)"); exit 1
