#requires -Version 5.1
# Existing Outlook proxy only. New installations include this rule by default.
[CmdletBinding(SupportsShouldProcess)]
param()

$ErrorActionPreference = 'Stop'
if ($env:COMPUTERNAME -ne 'TERMINAL2016' -or ![Environment]::Is64BitProcess) {
    throw 'Run this script in 64-bit Windows PowerShell on TERMINAL2016.'
}
$file = 'C:\inetpub\outlook-signature-proxy\web.config'
$backupFolder = 'C:\ProgramData\HagemannOutlookIIS'
$original = (Get-FileHash -LiteralPath $file).Hash
[xml]$xml = [IO.File]::ReadAllText($file)
$rules = $xml.SelectSingleNode('/configuration/system.webServer/rewrite/rules')
$assets = $rules.SelectSingleNode("rule[@name='Outlook add-in assets']")
if (!$assets -or $assets.action.url -cne 'https://win-abra.hgmann.local:3187/{R:1}' -or
    $assets.PreviousSibling.name -cne 'Restrict Outlook requests' -or
    $assets.NextSibling.name -cne 'Outlook signature' -or
    $rules.SelectSingleNode("rule[@name='Outlook toolbar icons']")) {
    throw 'Unexpected site rules or icon sizes already enabled.'
}
[xml]$icon = @'
<rule name="Outlook toolbar icons" stopProcessing="true">
  <match url="^addin/icon\.bmp$" ignoreCase="false" />
  <conditions>
    <add input="{QUERY_STRING}" pattern="^size=(16|32|80)$" ignoreCase="false" />
  </conditions>
  <action type="Rewrite" url="https://win-abra.hgmann.local:3187/addin/icon.bmp" appendQueryString="true" />
</rule>
'@
$null = $rules.InsertBefore($xml.ImportNode($icon.DocumentElement,$true),$assets)
if (!$PSCmdlet.ShouldProcess($file, 'Back up Outlook web.config and enable size-specific icons')) { return }
$tag = [guid]::NewGuid().ToString()
$temp = Join-Path $backupFolder "toolbar-$tag.config"
$backup = Join-Path $backupFolder "before-toolbar-$tag.config"
$xml.Save($temp)
if ((Get-FileHash -LiteralPath $file).Hash -ne $original) { throw 'Concurrent configuration change.' }
[IO.File]::Replace($temp,$file,$backup)
Write-Output "Toolbar sizes enabled. Previous site configuration saved to $backup"
