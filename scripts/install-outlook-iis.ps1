#requires -Version 5.1
[CmdletBinding(SupportsShouldProcess, DefaultParameterSetName = 'Existing')]
param(
    [Parameter(ParameterSetName = 'Existing')]
    [ValidatePattern('^[0-9A-Fa-f]{40}$')][string] $CertificateThumbprint,
    [Parameter(Mandatory, ParameterSetName = 'Issue')][switch] $IssueCertificate
)

$ErrorActionPreference = 'Stop'
$publicName = 'outlook.hgmann.local'
$binding = "192.168.1.13:443:$publicName"
$siteName = 'OutlookSignatureProxy'
$siteRoot = 'C:\inetpub\outlook-signature-proxy'
$caPin = '0F860B2DF488369507773F2048AAFE3F82FC9C9D'
$serverAuth = '1.3.6.1.5.5.7.3.1'

if ($env:COMPUTERNAME -ne 'TERMINAL2016' -or ![Environment]::Is64BitProcess) {
    throw 'Run this installer in 64-bit Windows PowerShell on TERMINAL2016.'
}

$webConfig = @'
<?xml version="1.0" encoding="utf-8"?>
<configuration>
  <system.webServer>
    <httpErrors existingResponse="PassThrough" errorMode="Custom" />
    <caching enabled="false" enableKernelCache="false" />
    <rewrite>
      <rules>
        <clear />
        <rule name="Restrict Outlook requests" stopProcessing="true">
          <match url=".*" />
          <conditions logicalGrouping="MatchAny">
            <add input="{HTTPS}" pattern="^on$" negate="true" />
            <add input="{HTTP_HOST}" pattern="^outlook\.hgmann\.local(:443)?$" negate="true" />
            <add input="{REQUEST_METHOD}" pattern="^(GET|HEAD)$" ignoreCase="false" negate="true" />
            <add input="{UNENCODED_URL}" pattern="^/(manifest\.xml|addin/runtime\.(js|html)|addin/icon\.bmp|\.well-known/microsoft-officeaddins-allowed\.json|api/v1/signature)(\?.*)?$" ignoreCase="false" negate="true" />
          </conditions>
          <action type="CustomResponse" statusCode="404" statusReason="Not Found" statusDescription="Not Found" />
        </rule>
        <rule name="Outlook toolbar icons" stopProcessing="true">
          <match url="^addin/icon\.bmp$" ignoreCase="false" />
          <conditions>
            <add input="{QUERY_STRING}" pattern="^size=(16|32|80)$" ignoreCase="false" />
          </conditions>
          <action type="Rewrite" url="https://win-abra.hgmann.local:3187/addin/icon.bmp" appendQueryString="true" />
        </rule>
        <rule name="Outlook add-in assets" stopProcessing="true">
          <match url="^(manifest\.xml|addin/runtime\.(js|html)|addin/icon\.bmp|\.well-known/microsoft-officeaddins-allowed\.json)$" ignoreCase="false" />
          <action type="Rewrite" url="https://win-abra.hgmann.local:3187/{R:1}" appendQueryString="false" />
        </rule>
        <rule name="Outlook signature" stopProcessing="true">
          <match url="^api/v1/signature$" ignoreCase="false" />
          <action type="Rewrite" url="https://win-abra.hgmann.local:3187/api/v1/signature" appendQueryString="true" />
        </rule>
        <rule name="No other endpoints" stopProcessing="true">
          <match url=".*" />
          <action type="CustomResponse" statusCode="404" statusReason="Not Found" statusDescription="Not Found" />
        </rule>
      </rules>
    </rewrite>
  </system.webServer>
</configuration>
'@

function Test-OutlookServerChain([System.Security.Cryptography.X509Certificates.X509Certificate2] $Certificate) {
    $chain = [System.Security.Cryptography.X509Certificates.X509Chain]::new($true)
    try {
        $policy = $chain.ChainPolicy
        $null = $policy.ApplicationPolicy.Add([System.Security.Cryptography.Oid]::new($serverAuth))
        $policy.UrlRetrievalTimeout = [TimeSpan]::FromSeconds(10)
        $policy.RevocationFlag = 'ExcludeRoot'
        $policy.RevocationMode = 'Online'
        $aia = $Certificate.Extensions['1.3.6.1.5.5.7.1.1']
        # This internal root also issues direct leaves with neither a CRL nor an OCSP endpoint.
        $ocsp = $aia -and [BitConverter]::ToString($aia.RawData).Contains('06-08-2B-06-01-05-05-07-30-01')
        if (!$ocsp -and !$Certificate.Extensions['2.5.29.31'] -and !$Certificate.Extensions['2.5.29.46']) {
            $policy.RevocationMode = 'NoCheck'
        }
        return ($chain.Build($Certificate) -and $chain.ChainElements.Count -eq 2 -and
            $chain.ChainElements[1].Certificate.Thumbprint -eq $caPin)
    } finally { $chain.Dispose() }
}

function Test-OutlookLeaf([System.Security.Cryptography.X509Certificates.X509Certificate2] $Certificate) {
    $dns = [Text.Encoding]::ASCII.GetBytes($publicName)
    # One DER dNSName, no extra names or wildcards.
    [byte[]]$expected = @(0x30, ($dns.Length + 2), 0x82, $dns.Length) + $dns
    $san = $Certificate.Extensions['2.5.29.17']
    $eku = $Certificate.Extensions['2.5.29.37']
    $usage = $Certificate.Extensions['2.5.29.15']
    if (!$Certificate.HasPrivateKey -or $Certificate.Subject -ne "CN=$publicName" -or !$san -or
        [Convert]::ToBase64String($san.RawData) -cne [Convert]::ToBase64String($expected) -or
        $Certificate.Extensions['2.5.29.19'].CertificateAuthority -or !$eku -or
        $eku.EnhancedKeyUsages.Count -ne 1 -or $eku.EnhancedKeyUsages[0].Value -ne $serverAuth -or
        ($usage -and ($usage.KeyUsages -band [System.Security.Cryptography.X509Certificates.X509KeyUsageFlags]'KeyCertSign, CrlSign'))) {
        return $false
    }
    return (Test-OutlookServerChain $Certificate)
}

function Assert-OutlookBackendTls {
    $backend = 'win-abra.hgmann.local'
    $tcp = [Net.Sockets.TcpClient]::new()
    try {
        if (!$tcp.ConnectAsync($backend, 3187).Wait(8000)) { throw 'WIN-ABRA connection timed out.' }
        $tls = [Net.Security.SslStream]::new($tcp.GetStream(), $false)
        try {
            $tls.ReadTimeout = 8000
            $tls.WriteTimeout = 8000
            $tls.AuthenticateAsClient($backend, $null, [Security.Authentication.SslProtocols]::Tls12, $false)
            $remote = [System.Security.Cryptography.X509Certificates.X509Certificate2]::new($tls.RemoteCertificate)
            try {
                if (!(Test-OutlookServerChain $remote)) { throw 'WIN-ABRA failed the HAGEMANN CA check.' }
            } finally { $remote.Dispose() }
            $httpName = if ($config.GetSection('system.webServer/proxy').GetAttributeValue('preserveHostHeader')) {
                $publicName
            } else { "${backend}:3187" }
            $request = [Text.Encoding]::ASCII.GetBytes("GET /manifest.xml HTTP/1.1`r`nHost: $httpName`r`nConnection: close`r`n`r`n")
            $tls.Write($request, 0, $request.Length)
            $response = [IO.StreamReader]::new($tls).ReadToEnd()
            if (!$response.StartsWith('HTTP/1.1 200 ') -or !$response.Contains('api://outlook.hgmann.local/')) {
                throw "Backend check failed from $($tcp.Client.LocalEndPoint) with Host $httpName. Check IIS routing before creating a site."
            }
        } finally { $tls.Dispose() }
    } finally { $tcp.Dispose() }
}

Add-Type -Path (Join-Path $env:SystemRoot 'System32\inetsrv\Microsoft.Web.Administration.dll')
$manager = [Microsoft.Web.Administration.ServerManager]::new()
try {
    $config = $manager.GetApplicationHostConfiguration()
    $modules = @($config.GetSection('system.webServer/globalModules').GetCollection() |
        ForEach-Object { $_.GetAttributeValue('name') })
    if ($modules -notcontains 'RewriteModule' -or $modules -notcontains 'ApplicationRequestRouting' -or
        !$config.GetSection('system.webServer/proxy').GetAttributeValue('enabled')) {
        throw 'IIS needs existing URL Rewrite and ARR with proxy enabled.'
    }
    if ($config.GetSection('system.applicationHost/log').GetAttributeValue('centralLogFileMode') -notin 'Site', '0') {
        throw 'Cannot isolate request logging for this site while central IIS logging is enabled.'
    }
    $arrKey = 'HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\IIS Extensions\Application Request Routing\Parameters'
    $ignore = [Microsoft.Win32.Registry]::GetValue($arrKey, 'SecureConnectionIgnoreFlags', $null)
    if ($null -ne $ignore -and $ignore -notin 0, 0x1000) {
        throw 'ARR has additional TLS certificate validation exceptions. Review them before deployment.'
    }
    Write-Warning 'ARR can ignore TLS name mismatches. The installation checks WIN-ABRA separately. No global setting is changed.'
    if (!(Get-NetIPAddress -AddressFamily IPv4 -IPAddress '192.168.1.13')) { throw 'Missing IIS address.' }
    if ($manager.Sites[$siteName] -or $manager.ApplicationPools[$siteName] -or (Test-Path -LiteralPath $siteRoot)) {
        throw "This installer only creates a new $siteName site, application pool and folder."
    }
    foreach ($other in $manager.Sites) {
        foreach ($otherBinding in $other.Bindings) {
            if ($otherBinding.Protocol -eq 'https' -and $otherBinding.Host -eq $publicName -and
                $otherBinding.EndPoint.Port -eq 443) { throw 'Conflicting IIS SNI binding.' }
        }
        foreach ($app in $other.Applications) {
            if ($app.ApplicationPoolName -eq $siteName) { throw 'Application pool name already referenced.' }
            foreach ($vdir in $app.VirtualDirectories) {
                if ([Environment]::ExpandEnvironmentVariables($vdir.PhysicalPath).TrimEnd('\') -eq $siteRoot) {
                    throw 'Site root already referenced.'
                }
            }
        }
    }
    $now = Get-Date
    $root = Get-Item -LiteralPath "Cert:\LocalMachine\Root\$caPin"
    $usage = $root.Extensions['2.5.29.15']
    if ($root.Thumbprint -ne $caPin -or !$root.Extensions['2.5.29.19'].CertificateAuthority -or
        $root.NotBefore -gt $now -or $root.NotAfter -le $now -or
        ($usage -and !($usage.KeyUsages -band [System.Security.Cryptography.X509Certificates.X509KeyUsageFlags]::KeyCertSign))) {
        throw 'The pinned HAGEMANN CA is not a trusted current issuer.'
    }
    $matching = @(Get-ChildItem -LiteralPath Cert:\LocalMachine\My | Where-Object {
        $_.Subject -eq "CN=$publicName" -and $_.NotAfter -gt $now -and
        (!$CertificateThumbprint -or $_.Thumbprint -eq $CertificateThumbprint)
    })
    if ($matching.Count -gt 1) { throw 'Found several certificates. Specify one using -CertificateThumbprint.' }
    if ($matching.Count) {
        $leaf = $matching[0]
        if (!(Test-OutlookLeaf $leaf)) { throw 'The existing Outlook TLS certificate failed validation.' }
        $action = 'Reuse the existing TLS certificate'
    } else {
        if (!$IssueCertificate) { throw 'No matching TLS certificate. Review issuance with -IssueCertificate.' }
        $issuer = Get-Item -LiteralPath "Cert:\LocalMachine\My\$caPin"
        if ($issuer.Thumbprint -ne $caPin -or !$issuer.HasPrivateKey) {
            throw 'The pinned HAGEMANN CA signing key is not available here.'
        }
        $action = 'Issue a nonexportable TLS certificate for this host'
    }
    if (!$PSCmdlet.ShouldProcess($binding, "$action and create the $siteName IIS proxy")) { return }
    Assert-OutlookBackendTls

    if (!$matching.Count) {
        $expiry = $now.AddYears(1)
        if ($expiry -gt $root.NotAfter) { $expiry = $root.NotAfter }
        $options = @{
            Type              = 'Custom'
            Subject           = "CN=$publicName"
            DnsName           = $publicName
            FriendlyName      = "HAGEMANN IIS $publicName"
            Signer            = $issuer
            CertStoreLocation = 'Cert:\LocalMachine\My'
            Provider          = 'Microsoft Software Key Storage Provider'
            KeyAlgorithm      = 'RSA'
            KeyLength         = 2048
            KeyExportPolicy   = 'NonExportable'
            HashAlgorithm     = 'SHA256'
            KeyUsage          = @('DigitalSignature', 'KeyEncipherment')
            TextExtension     = @('2.5.29.19={critical}{text}ca=false', "2.5.29.37={text}$serverAuth")
            NotAfter          = $expiry
        }
        $issued = New-SelfSignedCertificate @options
        $leaf = Get-Item -LiteralPath "Cert:\LocalMachine\My\$($issued.Thumbprint)"
        if (!(Test-OutlookLeaf $leaf)) { throw 'Issued TLS certificate failed validation.' }
        $key = [System.Security.Cryptography.X509Certificates.RSACertificateExtensions]::GetRSAPrivateKey($leaf)
        try {
            if ($key -isnot [System.Security.Cryptography.RSACng] -or $key.Key.ExportPolicy -ne 'None') {
                throw 'Expected a nonexportable CNG key.'
            }
        } finally { if ($key) { $key.Dispose() } }
    }
    $pool = $manager.ApplicationPools.Add($siteName)
    $pool.ManagedRuntimeVersion = ''
    $pool.ProcessModel.IdentityType = 'ApplicationPoolIdentity'
    $site = $manager.Sites.Add($siteName, $binding, $siteRoot, $leaf.GetCertHash(), 'My', [Microsoft.Web.Administration.SslFlags]::Sni)
    $site.Applications['/'].ApplicationPoolName = $siteName
    $site.LogFile.Enabled = $false
    $site.TraceFailedRequestsLogging.Enabled = $false
    $site.ServerAutoStart = $true
    foreach ($scheme in 'anonymous', 'windows', 'basic', 'digest') {
        if ($scheme -ne 'anonymous' -and $modules -notcontains "$($scheme)AuthenticationModule") { continue }
        $auth = $config.GetSection("system.webServer/security/authentication/$($scheme)Authentication", $siteName)
        $auth.SetAttributeValue('enabled', ($scheme -eq 'anonymous'))
        if ($scheme -eq 'anonymous') { $auth.SetAttributeValue('userName', '') }
    }
    $null = New-Item -ItemType Directory -Path $siteRoot
    [IO.File]::WriteAllText((Join-Path $siteRoot 'web.config'), $webConfig, [Text.UTF8Encoding]::new($false))
    $manager.CommitChanges()
    if ($pool.State -eq 'Stopped') { $null = $pool.Start() }
    if ($site.State -eq 'Stopped') { $null = $site.Start() }
    Write-Output "Configured $siteName on $binding. Verify /manifest.xml and the protected API."
} finally { $manager.Dispose() }
