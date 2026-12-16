#requires -Version 5.1
# One-time installation. The existing private key and SQLite database stay on WIN-ABRA.
[CmdletBinding(SupportsShouldProcess)]
param(
    [Parameter(Mandatory)][string]$Stage,
    [Parameter(Mandatory)][guid]$Client,
    [Parameter(Mandatory)][guid]$Tenant,
    [Parameter(Mandatory)][guid]$Admin,
    [Parameter(Mandatory)][ValidatePattern('^[0-9A-Fa-f]{40}$')][string]$Thumbprint
)

$ErrorActionPreference = 'Stop'
$root = 'C:\ProgramData\HagemannOutlookAdmin'
$store = 'C:\ProgramData\HagemannOutlookPilot\data\Hagemann\OutlookSignatureManager'
$app = Join-Path (Resolve-Path -LiteralPath $Stage).ProviderPath 'service\apps'
$assets = Join-Path $app 'client\dist\assets'
$index = [IO.File]::ReadAllText((Join-Path $app 'client\dist\index.html'))
$files = @{
    'app\service\apps\server\dist\admin.mjs' = Join-Path $app 'server\dist\admin.mjs'
    'app\service\apps\client\dist\index.html' = Join-Path $app 'client\dist\index.html'
    'OutlookAdminService.cs' = Join-Path $PSScriptRoot 'OutlookAdminService.cs'
    'install-admin-iis.ps1' = Join-Path $PSScriptRoot 'install-admin-iis.ps1'
}
foreach ($extension in 'js','css') {
    $names = @([regex]::Matches($index, ('(?:src|href)="/assets/(index-[\w-]{8,}\.' + $extension + ')"')))
    if ($names.Count -ne 1) { throw 'Expected one built JS and CSS file. Rebuild the admin stage.' }
    $name = $names[0].Groups[1].Value
    $files["app\service\apps\client\dist\assets\$name"] = Join-Path $assets $name
}
$hashes = @{}
foreach ($path in $files.Keys) {
    $entry = Get-Item -LiteralPath $files[$path]
    if ($entry.PSIsContainer -or ($entry.Attributes -band [IO.FileAttributes]::ReparsePoint)) {
        throw 'Unexpected stage file type.'
    }
    $hashes[$path] = (Get-FileHash -LiteralPath $entry.FullName).Hash
}

$session = New-PSSession -ComputerName WIN-ABRA -Authentication Kerberos
try {
    Invoke-Command -Session $session -ArgumentList $root,$store,$Thumbprint -ScriptBlock {
        param($dir,$data,$pin)
        $ErrorActionPreference = 'Stop'
        if ($env:COMPUTERNAME -ne 'WIN-ABRA' -or ![Environment]::Is64BitProcess -or
            (Get-Service -Name HagemannOutlookAdmin -ErrorAction SilentlyContinue) -or
            (Get-NetTCPConnection -LocalPort 3189 -State Listen -ErrorAction SilentlyContinue) -or
            (Get-NetFirewallRule -Name 'HagemannOutlookAdmin-IIS' -ErrorAction SilentlyContinue)) {
            throw 'Unexpected backend host or administration already installed.'
        }
        foreach ($item in 'app','OutlookAdminService.cs','install-admin-iis.ps1') {
            if (Test-Path -LiteralPath "$dir\$item") { throw 'Admin installation files already exist.' }
        }
        foreach ($item in $dir,"$dir\keys","$dir\keys\client.cer","$dir\keys\client.pem") {
            $entry = Get-Item -LiteralPath $item
            if (($entry.Attributes -band [IO.FileAttributes]::ReparsePoint) -or
                ($entry.PSIsContainer -ne ($item -in $dir,"$dir\keys"))) { throw 'Unexpected admin directory or key file.' }
            $acl = Get-Acl -LiteralPath $item
            $allowed = @($acl.GetAccessRules($true, $true, [Security.Principal.SecurityIdentifier]) |
                Where-Object { $_.AccessControlType -eq 'Allow' })
            if (!$allowed.Count -or ($allowed | Where-Object { $_.IdentityReference.Value -notin 'S-1-5-18','S-1-5-32-544' })) {
                throw 'Expected a private administration directory accessible only to SYSTEM and Administrators.'
            }
        }
        if (!(Test-Path -LiteralPath 'C:\Program Files\nodejs\node.exe' -PathType Leaf) -or
            !(Test-Path -LiteralPath "$data\pilot.sqlite" -PathType Leaf) -or
            ((Get-Item -LiteralPath $data).Attributes -band [IO.FileAttributes]::ReparsePoint) -or
            ((Get-Item -LiteralPath "$data\pilot.sqlite").Attributes -band [IO.FileAttributes]::ReparsePoint)) {
            throw 'Missing Node.js or unexpected pilot database.'
        }
        $cert = Get-Item -LiteralPath "Cert:\LocalMachine\My\$pin"
        if (!$cert.HasPrivateKey -or 'win-abra.hgmann.local' -notin $cert.DnsNameList.Unicode -or
            '1.3.6.1.5.5.7.3.1' -notin $cert.Extensions['2.5.29.37'].EnhancedKeyUsages.Value) {
            throw 'Unexpected backend TLS certificate.'
        }
        $chain = [Security.Cryptography.X509Certificates.X509Chain]::new($true)
        try {
            if (!$cert.Extensions['2.5.29.31'] -and !$cert.Extensions['1.3.6.1.5.5.7.1.1'] -and !$cert.Extensions['2.5.29.46']) {
                $chain.ChainPolicy.RevocationMode = 'NoCheck'
            }
            if (!$chain.Build($cert) -or $chain.ChainElements.Count -ne 2 -or
                $chain.ChainElements[1].Certificate.Thumbprint -ne '0F860B2DF488369507773F2048AAFE3F82FC9C9D') {
                throw 'Untrusted backend certificate.'
            }
        } finally { $chain.Dispose() }
        Write-Output 'WIN-ABRA admin preflight OK'
    }
    if (!$PSCmdlet.ShouldProcess('WIN-ABRA', 'Back up pilot.sqlite, install authenticated administration with PF off and allow TLS 3189 from IIS')) { return }

    Invoke-Command -Session $session -ArgumentList $root,$store -ScriptBlock {
        param($dir,$data)
        $ErrorActionPreference = 'Stop'
        $backup = Join-Path $dir ('before-admin-' + [guid]::NewGuid().ToString() + '.sqlite')
        $snapshot = @'
const { DatabaseSync, backup } = require('node:sqlite');
const [source, target] = process.argv.slice(1);
(async () => {
    if (require('node:fs').existsSync(target)) throw new Error();
    const live = new DatabaseSync(source, { readOnly: true });
    try { await backup(live, target); } finally { live.close(); }
    const copy = new DatabaseSync(target, { readOnly: true });
    try {
        if (copy.prepare('PRAGMA quick_check').get().quick_check !== 'ok' ||
            copy.prepare('SELECT mode FROM settings WHERE id=1').get()?.mode !== 'pilot') throw new Error();
    } finally { copy.close(); }
})().catch(() => { process.exitCode = 1; });
'@
        & 'C:\Program Files\nodejs\node.exe' --input-type=commonjs -e $snapshot "$data\pilot.sqlite" $backup
        if ($LASTEXITCODE) { throw 'Pilot backup failed.' }
        Write-Output "Validated backup at $backup"
        $null = New-Item -ItemType Directory -Path "$dir\app"
        foreach ($item in 'server\dist','client\dist\assets') {
            $null = New-Item -ItemType Directory -Path "$dir\app\service\apps\$item"
        }
    }
    foreach ($path in $files.Keys) {
        Copy-Item -LiteralPath $files[$path] -ToSession $session -Destination "$root\$path"
    }
    Invoke-Command -Session $session -ArgumentList $root,$store,$Thumbprint,$Client,$Tenant,$Admin,$hashes -ScriptBlock {
        param($dir,$data,$pin,$clientId,$tenantId,$objectId,$expected)
        $ErrorActionPreference = 'Stop'
        foreach ($path in $expected.Keys) {
            if ((Get-FileHash -LiteralPath "$dir\$path").Hash -ne $expected[$path]) { throw 'Artifact changed in transit.' }
        }
        $service = 'HagemannOutlookAdmin'
        $exe = "$dir\app\$service.exe"
        @("ADMIN_CLIENT_ID=$clientId","ADMIN_TENANT_ID=$tenantId","ADMIN_OID=$objectId",
            "ADMIN_CERT_PATH=$dir\keys\client.cer","ADMIN_KEY_PATH=$dir\keys\client.pem",
            'PF_EXCHANGE_CLEARED=false') | Set-Content -LiteralPath "$dir\app\admin.env" -Encoding ASCII
        & "$env:WINDIR\Microsoft.NET\Framework64\v4.0.30319\csc.exe" /nologo /target:exe "/out:$exe" /reference:System.Net.Http.dll /reference:System.ServiceProcess.dll "$dir\OutlookAdminService.cs"
        if ($LASTEXITCODE) { throw 'Service compilation failed.' }
        & sc.exe create $service binPath= $exe start= demand obj= 'NT AUTHORITY\LocalService'
        if ($LASTEXITCODE) { throw 'Could not create service.' }
        & sc.exe sidtype $service unrestricted
        if ($LASTEXITCODE) { throw 'Could not set service SID.' }
        # Node checks ancestors while resolving real paths. No directory listing or inheritance.
        $pilot = 'C:\ProgramData\HagemannOutlookPilot'
        foreach ($path in $dir,$pilot,"$pilot\data","$pilot\data\Hagemann") {
            & icacls.exe $path /grant "NT SERVICE\HagemannOutlookAdmin:(X,RA,REA,RC,S)"
            if ($LASTEXITCODE) { throw 'Could not grant traversal and metadata access.' }
        }
        foreach ($path in "$dir\app","$dir\keys") {
            & icacls.exe $path /grant "NT SERVICE\HagemannOutlookAdmin:(OI)(CI)RX"
            if ($LASTEXITCODE) { throw 'Could not grant service read access.' }
        }
        & icacls.exe $data /grant "NT SERVICE\HagemannOutlookAdmin:(OI)(CI)M"
        if ($LASTEXITCODE) { throw 'Could not grant service access to the SQLite folder.' }
        foreach ($name in 'win-abra.hgmann.local','outlook.hgmann.local') {
            & netsh.exe http add urlacl "url=https://$($name):3189/" 'user=NT SERVICE\HagemannOutlookAdmin'
            if ($LASTEXITCODE) { throw 'HTTP.sys URL reservation failed.' }
        }
        & netsh.exe http add sslcert hostnameport=win-abra.hgmann.local:3189 "certhash=$pin" "appid={$clientId}" certstorename=MY
        if ($LASTEXITCODE) { throw 'TLS binding failed.' }
        Start-Service -Name $service
    }
    Invoke-Command -Session $session -FilePath "$PSScriptRoot\enable-admin-backend.ps1" -ArgumentList $Client,$Tenant
} finally { Remove-PSSession $session }
