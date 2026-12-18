param(
    [int]$Port = 18080,
    [string]$StateFile = "$PSScriptRoot\mock-state.json",
    [string]$LogFile = "$PSScriptRoot\mock.log"
)

# Faux serveur EWS/Autodiscover minimal pour tester OutlookOof.Scheduler hors Exchange.
# Etat conserve dans $StateFile (json) pour permettre les verifications cote test.

$ErrorActionPreference = 'Stop'
$listener = [System.Net.HttpListener]::new()
$listener.Prefixes.Add("http://127.0.0.1:$Port/")
$listener.Start()

function Read-MockState {
    if (Test-Path $StateFile) {
        try { return Get-Content $StateFile -Raw -Encoding UTF8 | ConvertFrom-Json } catch { }
    }
    return [pscustomobject]@{ state = 'Disabled'; audience = 'All'; startUtc = $null; endUtc = $null; internal = ''; external = '' }
}

function Escape-Xml([string]$text) {
    if ($null -eq $text) { return '' }
    return [System.Security.SecurityElement]::Escape($text)
}

try {
    while ($listener.IsListening) {
        $ctx = $listener.GetContext()
        $reader = [System.IO.StreamReader]::new($ctx.Request.InputStream, [System.Text.Encoding]::UTF8)
        $body = $reader.ReadToEnd()
        $reader.Dispose()
        $action = [string]$ctx.Request.Headers['SOAPAction']
        $path = $ctx.Request.Url.AbsolutePath
        $resp = ''

        Add-Content -Path $LogFile -Value ("{0:HH:mm:ss} {1} {2}" -f (Get-Date), $ctx.Request.HttpMethod, $path) -Encoding UTF8

        if ($path -like '*autodiscover*') {
            $resp = @"
<?xml version="1.0" encoding="utf-8"?>
<Autodiscover xmlns="http://schemas.microsoft.com/exchange/autodiscover/responseschema/2006">
  <Response xmlns="http://schemas.microsoft.com/exchange/autodiscover/outlook/responseschema/2006a">
    <Account>
      <Protocol>
        <Type>EXCH</Type>
        <Server>127.0.0.1</Server>
        <EwsUrl>http://127.0.0.1:$Port/EWS/Exchange.asmx</EwsUrl>
      </Protocol>
    </Account>
  </Response>
</Autodiscover>
"@
        }
        elseif ($action -match 'GetUserOofSettings') {
            $st = Read-MockState
            $dur = ''
            if ($st.startUtc -and $st.endUtc) {
                $dur = "<Duration><StartTime>$($st.startUtc)</StartTime><EndTime>$($st.endUtc)</EndTime></Duration>"
            }
            $resp = @"
<?xml version="1.0" encoding="utf-8"?>
<s:Envelope xmlns:s="http://schemas.xmlsoap.org/soap/envelope/"><s:Body>
<GetUserOofSettingsResponse xmlns="http://schemas.microsoft.com/exchange/services/2006/messages">
  <ResponseMessage ResponseClass="Success"><ResponseCode>NoError</ResponseCode></ResponseMessage>
  <t:OofSettings xmlns:t="http://schemas.microsoft.com/exchange/services/2006/types">
    <OofState>$($st.state)</OofState>
    <ExternalAudience>$($st.audience)</ExternalAudience>
    $dur
    <InternalReply><Message>$(Escape-Xml ([string]$st.internal))</Message></InternalReply>
    <ExternalReply><Message>$(Escape-Xml ([string]$st.external))</Message></ExternalReply>
  </t:OofSettings>
</GetUserOofSettingsResponse></s:Body></s:Envelope>
"@
        }
        elseif ($action -match 'SetUserOofSettings') {
            [xml]$x = $body
            $ns = @{ t = 'http://schemas.microsoft.com/exchange/services/2006/types' }
            $get = {
                param($xpath)
                $n = Select-Xml -Xml $x -XPath $xpath -Namespace $ns
                if ($n) { $n.Node.InnerText } else { $null }
            }

            $new = [ordered]@{
                state     = & $get '//t:UserOofSettings/t:OofState'
                audience  = & $get '//t:UserOofSettings/t:ExternalAudience'
                startUtc  = & $get '//t:UserOofSettings/t:Duration/t:StartTime'
                endUtc    = & $get '//t:UserOofSettings/t:Duration/t:EndTime'
                internal  = & $get '//t:UserOofSettings/t:InternalReply/t:Message'
                external  = & $get '//t:UserOofSettings/t:ExternalReply/t:Message'
            }

            if (-not $new.audience) { $new.audience = 'All' }
            $new | ConvertTo-Json | Set-Content -Path $StateFile -Encoding UTF8
            Add-Content -Path $LogFile -Value ("  -> SetUserOofSettings state=$($new.state) start=$($new.startUtc) end=$($new.endUtc)") -Encoding UTF8

            $resp = @"
<?xml version="1.0" encoding="utf-8"?>
<s:Envelope xmlns:s="http://schemas.xmlsoap.org/soap/envelope/"><s:Body>
<SetUserOofSettingsResponse xmlns="http://schemas.microsoft.com/exchange/services/2006/messages">
  <ResponseMessage ResponseClass="Success"><ResponseCode>NoError</ResponseCode></ResponseMessage>
</SetUserOofSettingsResponse></s:Body></s:Envelope>
"@
        }
        else {
            $resp = '<?xml version="1.0" encoding="utf-8"?><error>action inconnue</error>'
            $ctx.Response.StatusCode = 400
        }

        $bytes = [System.Text.Encoding]::UTF8.GetBytes($resp)
        $ctx.Response.ContentType = 'text/xml; charset=utf-8'
        $ctx.Response.ContentLength64 = $bytes.Length
        $ctx.Response.OutputStream.Write($bytes, 0, $bytes.Length)
        $ctx.Response.Close()
    }
}
finally {
    $listener.Stop()
    $listener.Close()
}
