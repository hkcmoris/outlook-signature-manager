#requires -Version 5.1
# Extend only the existing Outlook site. The service and HTTP.sys remain on WIN-ABRA.
[CmdletBinding(SupportsShouldProcess)]
param()

$ErrorActionPreference = 'Stop'
$siteName = 'OutlookSignatureProxy'
$folder = 'C:\inetpub\outlook-signature-proxy'
$file = Join-Path $folder 'web.config'
$backupFolder = 'C:\ProgramData\HagemannOutlookIIS'

function Set-OutlookAdminRoutes([xml]$Document) {
    $rules = $Document.SelectSingleNode('/configuration/system.webServer/rewrite/rules')
    $expected = @('Outlook HTTPS only', 'Outlook start page', 'Outlook static status', 'Restrict Outlook requests')
    # Accept both the original pilot and the version with size-specific ribbon icons.
    if ($rules -and $rules.rule[4].name -ceq 'Outlook toolbar icons') {
        if ($rules.rule[4].action.url -cne 'https://win-abra.hgmann.local:3187/addin/icon.bmp' -or
            $rules.rule[4].action.appendQueryString -cne 'true' -or
            $rules.rule[4].match.url -cne '^addin/icon\.bmp$' -or
            $rules.rule[4].conditions.add.input -cne '{QUERY_STRING}' -or
            $rules.rule[4].conditions.add.pattern -cne '^size=(16|32|80)$') {
            throw 'Unexpected Outlook toolbar icon rule.'
        }
        $expected += 'Outlook toolbar icons'
    }
    $expected += @('Outlook add-in assets', 'Outlook signature', 'No other endpoints')
    if (!$rules -or ($rules.rule.name -join '|') -cne ($expected -join '|') -or
        $rules.rule[0].action.url -ne 'https://outlook.hgmann.local/' -or
        $rules.rule[1].action.url -ne 'status.html' -or
        $rules.rule[-3].action.url -ne 'https://win-abra.hgmann.local:3187/{R:1}' -or
        $rules.rule[-2].action.url -ne 'https://win-abra.hgmann.local:3187/api/v1/signature' -or
        $rules.rule[-1].action.statusCode -ne '404' -or
        $Document.SelectSingleNode('/configuration/location')) {
        throw 'Unexpected site configuration or administration already installed.'
    }

    $status = $rules.rule[1]
    $status.SetAttribute('name', 'Outlook service status')
    $status.match.SetAttribute('url', '^status$')
    $status.match.SetAttribute('ignoreCase', 'false')
    $raw = $status.SelectSingleNode("conditions/add[@input='{UNENCODED_URL}']")
    $raw.SetAttribute('pattern', '^/status$')
    $raw.SetAttribute('ignoreCase', 'false')
    $null = $rules.rule[2].conditions.AppendChild($raw.CloneNode($true))
    $guard = $rules.rule[3]

    # Validate both the original request and the normalized IIS path. The indexed
    # match is the only value substituted into the fixed upstream URL.
    function Add-OutlookAdminRoute($Name, $Path, $Method, $Query = '') {
        [xml]$template = @'
<rule stopProcessing="true">
  <match ignoreCase="false" />
  <conditions logicalGrouping="MatchAll">
    <add input="{HTTPS}" pattern="^on$" />
    <add input="{HTTP_HOST}" pattern="^outlook\.hgmann\.local(:443)?$" />
    <add input="{REQUEST_METHOD}" ignoreCase="false" />
    <add input="{UNENCODED_URL}" ignoreCase="false" />
  </conditions>
  <action type="Rewrite" url="https://win-abra.hgmann.local:3189/{R:1}" />
</rule>
'@
        $rule = $template.DocumentElement
        $rule.SetAttribute('name', "Outlook admin $Name")
        $rule.match.SetAttribute('url', '^(' + $Path + ')$')
        $rule.conditions.add[2].SetAttribute('pattern', $Method)
        $rule.conditions.add[3].SetAttribute('pattern', '^/(' + $Path + ')' + $Query + '$')
        $rule.action.SetAttribute('appendQueryString', $(if ($Query) { 'true' } else { 'false' }))
        $null = $rules.InsertBefore($Document.ImportNode($rule, $true), $guard)
    }
    $read = '^(GET|HEAD)$'
    Add-OutlookAdminRoute 'home' '' $read '(\?auth=(failed|denied|logout|expired))?'
    Add-OutlookAdminRoute 'callback' 'auth/callback' $read '(\?.*)?'
    Add-OutlookAdminRoute 'read' 'assets/[a-zA-Z0-9_-]+\.(js|css)|auth/(login|session)|api/v1/dashboard' $read
    $version = '[0-9a-f]{8}-([0-9a-f]{4}-){3}[0-9a-f]{12}'
    $account = 'accounts/ondrej\.moravec(@|%40)hagemann\.cz/(resolve|versions(/' + $version + '/verify)?)'
    Add-OutlookAdminRoute 'write' ('auth/logout|api/v1/(campaign/(assign|restore|end)|' + $account + ')') '^POST$'

    # Microsoft Entra may return a long authorization code. Only this endpoint
    # needs a larger query limit than the IIS default.
    [xml]$callback = @'
<location path="auth/callback">
  <system.webServer>
    <security>
      <requestFiltering>
        <requestLimits maxQueryString="8192" />
      </requestFiltering>
    </security>
  </system.webServer>
</location>
'@
    $null = $Document.DocumentElement.AppendChild($Document.ImportNode($callback.DocumentElement, $true))
}

function Assert-OutlookAdminBackend([bool]$PreserveHost) {
    $backend = 'win-abra.hgmann.local'
    $tcp = [Net.Sockets.TcpClient]::new()
    try {
        if (!$tcp.ConnectAsync($backend, 3189).Wait(8000)) { throw 'WIN-ABRA connection timed out.' }
        $tls = [Net.Security.SslStream]::new($tcp.GetStream(), $false)
        try {
            $tls.ReadTimeout = 8000
            $tls.WriteTimeout = 8000
            $tls.AuthenticateAsClient($backend, $null, [Security.Authentication.SslProtocols]::Tls12, $false)
            $cert = [Security.Cryptography.X509Certificates.X509Certificate2]::new($tls.RemoteCertificate)
            $chain = [Security.Cryptography.X509Certificates.X509Chain]::new($true)
            try {
                if (!$cert.Extensions['2.5.29.31'] -and !$cert.Extensions['2.5.29.46'] -and !$cert.Extensions['1.3.6.1.5.5.7.1.1']) {
                    $chain.ChainPolicy.RevocationMode = 'NoCheck'
                }
                if (!$chain.Build($cert) -or $chain.ChainElements.Count -ne 2 -or
                    $chain.ChainElements[1].Certificate.Thumbprint -ne '0F860B2DF488369507773F2048AAFE3F82FC9C9D') {
                    throw 'WIN-ABRA failed the HAGEMANN CA check.'
                }
            } finally { $chain.Dispose(); $cert.Dispose() }
            $httpName = if ($PreserveHost) { 'outlook.hgmann.local' } else { 'win-abra.hgmann.local:3189' }
            $request = [Text.Encoding]::ASCII.GetBytes("GET /auth/session HTTP/1.1`r`nHost: $httpName`r`nConnection: close`r`n`r`n")
            $tls.Write($request, 0, $request.Length)
            $status = [IO.StreamReader]::new($tls).ReadLine()
            if ($status -notmatch '^HTTP/1\.1 401 ') { throw 'Unexpected anonymous administration session response.' }
        } finally { $tls.Dispose() }
    } finally { $tcp.Dispose() }
}

if ($env:COMPUTERNAME -ne 'TERMINAL2016' -or ![Environment]::Is64BitProcess) {
    throw 'Run this script in 64-bit Windows PowerShell on TERMINAL2016.'
}
Add-Type -Path (Join-Path $env:SystemRoot 'System32\inetsrv\Microsoft.Web.Administration.dll')
$manager = [Microsoft.Web.Administration.ServerManager]::new()
try {
    $site = $manager.Sites[$siteName]
    $config = $manager.GetApplicationHostConfiguration()
    $proxy = $config.GetSection('system.webServer/proxy')
    if (!$site -or !$proxy.GetAttributeValue('enabled') -or $site.Bindings.Count -ne 2 -or
        $site.Applications.Count -ne 1 -or $site.Applications['/'].VirtualDirectories.Count -ne 1 -or
        $site.Applications['/'].VirtualDirectories['/'].PhysicalPath -ne $folder -or
        !($site.Bindings | Where-Object { $_.Protocol -eq 'https' -and $_.SslFlags -eq 'Sni' -and
            $_.BindingInformation -eq '192.168.1.13:443:outlook.hgmann.local' }) -or
        !($site.Bindings | Where-Object { $_.Protocol -eq 'http' -and
            $_.BindingInformation -eq '192.168.1.13:80:outlook.hgmann.local' }) -or
        !(Test-Path -LiteralPath (Join-Path $folder 'status.html') -PathType Leaf)) {
        throw 'Expected existing Outlook IIS site with status page and HTTP redirect.'
    }
    if ($site.LogFile.Enabled -or $site.TraceFailedRequestsLogging.Enabled -or
        $config.GetSection('system.applicationHost/log').GetAttributeValue('centralLogFileMode') -notin 'Site', '0') {
        throw 'IIS request logging must be disabled for the Outlook site.'
    }
    $arrKey = 'HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\IIS Extensions\Application Request Routing\Parameters'
    $ignore = [Microsoft.Win32.Registry]::GetValue($arrKey, 'SecureConnectionIgnoreFlags', $null)
    if ($null -ne $ignore -and $ignore -notin 0, 0x1000) { throw 'Unexpected ARR certificate exceptions.' }
    $original = (Get-FileHash -LiteralPath $file).Hash
    [xml]$xml = [IO.File]::ReadAllText($file)
    Set-OutlookAdminRoutes $xml
    if (!$PSCmdlet.ShouldProcess($siteName, 'Enable administration through HTTPS 3189 and move status to /status')) { return }
    Assert-OutlookAdminBackend $proxy.GetAttributeValue('preserveHostHeader')
    if (!(Test-Path -LiteralPath $backupFolder)) { $null = New-Item -ItemType Directory -Path $backupFolder }
    $backup = Join-Path $backupFolder ('before-admin-' + [guid]::NewGuid().ToString() + '.config')
    $temp = Join-Path $backupFolder ('new-admin-' + [guid]::NewGuid().ToString() + '.config')
    $xml.Save($temp)
    if ((Get-FileHash -LiteralPath $file).Hash -ne $original) { throw 'Site configuration changed concurrently.' }
    [IO.File]::Replace($temp, $file, $backup)
    Write-Output "Administration enabled. Previous site configuration saved to $backup"
} finally { $manager.Dispose() }
