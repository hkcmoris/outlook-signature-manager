#requires -Version 5.1
# Install beside the existing pilot. Restrict HTTP to a fixed redirect for this host.
[CmdletBinding(SupportsShouldProcess)]
param([string]$Page = (Join-Path $PSScriptRoot 'status.html'))

$ErrorActionPreference = 'Stop'
if ($env:COMPUTERNAME -ne 'TERMINAL2016' -or ![Environment]::Is64BitProcess) {
    throw 'Run this script in 64-bit Windows PowerShell on TERMINAL2016.'
}
$siteName = 'OutlookSignatureProxy'
$publicName = 'outlook.hgmann.local'
$http = '192.168.1.13:80:outlook.hgmann.local'
$https = '192.168.1.13:443:outlook.hgmann.local'
$folder = 'C:\inetpub\outlook-signature-proxy'
$file = Join-Path $folder 'web.config'
$landing = Join-Path $folder 'status.html'
$html = [IO.File]::ReadAllText((Resolve-Path -LiteralPath $Page).ProviderPath)
if (!$html.Contains('4e49a598-7c58-4c36-ab62-a3fb92fd45e9') -or !$html.Contains('/manifest.xml') -or
    $html.Contains('/api/v1/dashboard') -or $html.Contains('X-Signature-Admin')) { throw 'Unexpected status page.' }

Add-Type -Path (Join-Path $env:SystemRoot 'System32\inetsrv\Microsoft.Web.Administration.dll')
$manager = [Microsoft.Web.Administration.ServerManager]::new()
try {
    $site = $manager.Sites[$siteName]
    if (!$site -or $site.Applications['/'].VirtualDirectories['/'].PhysicalPath -ne $folder -or
        @($site.Bindings | Where-Object { $_.Protocol -eq 'https' -and $_.BindingInformation -eq $https }).Count -ne 1) {
        throw 'Missing OutlookSignatureProxy HTTPS site.'
    }
    foreach ($other in $manager.Sites) {
        if ($other.Name -ne $siteName -and ($other.Bindings | Where-Object {
            $_.Protocol -eq 'http' -and $_.Host -eq $publicName -and $_.EndPoint.Port -eq 80
        })) { throw 'The specified HTTP host belongs to another site.' }
    }
    $existing = @($site.Bindings | Where-Object { $_.Protocol -eq 'http' })
    if ($existing.Count -gt 1 -or ($existing.Count -and $existing[0].BindingInformation -ne $http)) {
        throw 'Unexpected HTTP binding.'
    }
    [xml]$xml = [IO.File]::ReadAllText($file)
    $rules = $xml.configuration.'system.webServer'.rewrite.rules
    $guard = $rules.SelectSingleNode("rule[@name='Restrict Outlook requests']")
    if (!$guard -or !$rules.SelectSingleNode("rule[@name='Outlook signature']") -or
        !$rules.SelectSingleNode("rule[@name='No other endpoints']")) { throw 'Unexpected rewrite rules.' }
    if ($rules.SelectSingleNode("rule[@name='Outlook HTTPS only']") -or (Test-Path -LiteralPath $landing)) {
        throw 'Start page already configured. Do not overwrite an existing deployment.'
    }
    # Keep the existing deny list, signature endpoint and Office assets intact.
    [xml]$addition = @'
<rules>
  <rule name="Outlook HTTPS only" stopProcessing="true">
    <match url=".*" />
    <conditions logicalGrouping="MatchAll">
      <add input="{HTTPS}" pattern="^off$" />
      <add input="{HTTP_HOST}" pattern="^outlook\.hgmann\.local(:80)?$" />
      <add input="{REQUEST_METHOD}" pattern="^(GET|HEAD)$" />
    </conditions>
    <action type="Redirect" url="https://outlook.hgmann.local/" appendQueryString="false" redirectType="Found" />
  </rule>
  <rule name="Outlook start page" stopProcessing="true">
    <match url="^$" />
    <conditions logicalGrouping="MatchAll">
      <add input="{HTTPS}" pattern="^on$" />
      <add input="{HTTP_HOST}" pattern="^outlook\.hgmann\.local(:443)?$" />
      <add input="{REQUEST_METHOD}" pattern="^(GET|HEAD)$" />
      <add input="{UNENCODED_URL}" pattern="^/(\?.*)?$" />
    </conditions>
    <action type="Rewrite" url="status.html" appendQueryString="false" />
  </rule>
  <rule name="Outlook static status" stopProcessing="true">
    <match url="^status\.html$" ignoreCase="false" />
    <conditions logicalGrouping="MatchAll">
      <add input="{HTTPS}" pattern="^on$" />
      <add input="{HTTP_HOST}" pattern="^outlook\.hgmann\.local(:443)?$" />
      <add input="{REQUEST_METHOD}" pattern="^(GET|HEAD)$" />
    </conditions>
    <action type="None" />
  </rule>
</rules>
'@
    foreach ($rule in $addition.rules.rule) {
        $null = $rules.InsertBefore($xml.ImportNode($rule, $true), $guard)
    }
    if (!$PSCmdlet.ShouldProcess($siteName, 'Serve HTTPS status and redirect HTTP only for outlook.hgmann.local')) { return }
    $backupFolder = 'C:\ProgramData\HagemannOutlookIIS'
    if (!(Test-Path $backupFolder)) { $null = New-Item -ItemType Directory -Path $backupFolder }
    $backup = Join-Path $backupFolder ('before-status-' + [guid]::NewGuid().ToString() + '.config')
    $temp = Join-Path $folder ('web-' + [guid]::NewGuid().ToString() + '.config')
    $xml.Save($temp)
    [IO.File]::WriteAllText($landing, $html, [Text.UTF8Encoding]::new($false))
    [IO.File]::Replace($temp, $file, $backup)
    if (!$existing.Count) {
        $null = $site.Bindings.Add($http,'http')
        $manager.CommitChanges()
    }
    Write-Output "Status page installed. Previous site configuration: $backup"
} finally { $manager.Dispose() }
