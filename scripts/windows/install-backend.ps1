#requires -Version 5.1
# One-time bootstrap over Kerberos. This installer intentionally never changes an existing service.
[CmdletBinding(SupportsShouldProcess)]
param(
    [Parameter(Mandatory)][string]$Stage,
    [Parameter(Mandatory)][guid]$Client,
    [Parameter(Mandatory)][guid]$Tenant,
    [Parameter(Mandatory)][guid]$Pilot,
    [Parameter(Mandatory)][ValidatePattern('^[0-9A-Fa-f]{40}$')][string]$Thumbprint
)
$ErrorActionPreference = 'Stop'
$root = 'C:\ProgramData\HagemannOutlookPilot'
$assets = Join-Path $Stage 'service\apps\server\dist'
$public = Join-Path $assets 'public'
$files = @('manifest.xml', 'addin\runtime.html', 'addin\runtime.js', 'addin\icon.bmp', '.well-known\microsoft-officeaddins-allowed.json')
$origin = 'https://outlook.hgmann.local'
[xml]$manifest = Get-Content -Raw -LiteralPath (Join-Path $public 'manifest.xml')
$info = $manifest.SelectSingleNode("//*[local-name()='WebApplicationInfo']")
if ($info.Id -ne $Client.ToString() -or $info.Resource -ne "api://outlook.hgmann.local/$Client" -or
    $manifest.OfficeApp.Id -ne '4e49a598-7c58-4c36-ab62-a3fb92fd45e9' -or
    $manifest.OuterXml.Contains('localhost') -or
    !(Get-Content -Raw -LiteralPath (Join-Path $public 'addin\runtime.js')).Contains($origin)) {
    throw 'Build does not match the HAGEMANN pilot.'
}
& node.exe --import tsx "$PSScriptRoot\..\pilot-snapshot.ts" check
if ($LASTEXITCODE -ne 0) { throw 'Check pilot database.' }
$session = New-PSSession -ComputerName WIN-ABRA -Authentication Kerberos
try {
    Invoke-Command -Session $session -ArgumentList $root,$Thumbprint -ScriptBlock {
        param($dir,$pin)
        $ErrorActionPreference = 'Stop'
        if ($env:COMPUTERNAME -ne 'WIN-ABRA' -or (Test-Path $dir) -or
            (Get-Service HagemannOutlookPilot -ErrorAction SilentlyContinue) -or
            (Get-NetTCPConnection -LocalPort 3187 -State Listen -ErrorAction SilentlyContinue) -or
            (Get-NetFirewallRule -Name 'HagemannOutlookPilot-IIS' -ErrorAction SilentlyContinue)) {
            throw 'Unexpected host or pilot already present.'
        }
        $cert = Get-Item -LiteralPath "Cert:\LocalMachine\My\$pin"
        if (!$cert.HasPrivateKey -or 'win-abra.hgmann.local' -notin $cert.DnsNameList.Unicode -or
            '1.3.6.1.5.5.7.3.1' -notin $cert.Extensions['2.5.29.37'].EnhancedKeyUsages.Value) {
            throw 'Wrong backend TLS certificate.'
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
        if (!(Test-Path 'C:\Program Files\nodejs\node.exe')) { throw 'Missing Node.js' }
        Write-Output 'WIN-ABRA preflight OK'
    }
    if (!$PSCmdlet.ShouldProcess('WIN-ABRA', 'Install read-only pilot with PF off, TLS 3187 from IIS only')) { return }
    $snapshot = & node.exe --import tsx "$PSScriptRoot\..\pilot-snapshot.ts" base
    if ($LASTEXITCODE -ne 0 -or !($snapshot -is [string])) { throw 'Pilot backup failed.' }
    $hash = (Get-FileHash -LiteralPath $snapshot).Hash
    Invoke-Command -Session $session -ArgumentList $root -ScriptBlock {
        param($dir)
        $ErrorActionPreference = 'Stop'
        $null = New-Item -ItemType Directory -Path $dir
        & icacls.exe $dir /inheritance:r /grant:r '*S-1-5-18:(OI)(CI)F' '*S-1-5-32-544:(OI)(CI)F'
        if ($LASTEXITCODE) { throw 'Cannot restrict pilot directory' }
        foreach ($path in 'app\service\apps\server\dist\public\addin','app\service\apps\server\dist\public\.well-known','data\Hagemann\OutlookSignatureManager') {
            $null = New-Item -ItemType Directory -Path (Join-Path $dir $path)
        }
    }
    $dest = "$root\app\service\apps\server\dist"
    foreach ($file in $files) {
        Copy-Item -LiteralPath (Join-Path $public $file) -ToSession $session -Destination "$dest\public\$file"
    }
    Copy-Item -LiteralPath "$assets\server.mjs" -ToSession $session -Destination "$dest\server.mjs"
    Copy-Item -LiteralPath "$PSScriptRoot\OutlookPilotService.cs" -ToSession $session -Destination "$root\OutlookPilotService.cs"
    Copy-Item -LiteralPath $snapshot -ToSession $session -Destination "$root\data\Hagemann\OutlookSignatureManager\pilot.sqlite"
    Invoke-Command -Session $session -ArgumentList $root,$Thumbprint,$Client,$Tenant,$Pilot,$hash -ScriptBlock {
        param($dir,$pin,$app,$tid,$oid,$expected)
        $ErrorActionPreference = 'Stop'
        $dbPath = "$dir\data\Hagemann\OutlookSignatureManager\pilot.sqlite"
        if ((Get-FileHash -LiteralPath $dbPath).Hash -ne $expected) { throw 'Database changed in transit' }
        $service = 'HagemannOutlookPilot'
        $exe = "$dir\app\$service.exe"
        @("ADDIN_CLIENT_ID=$app","ADDIN_TENANT_ID=$tid","ADDIN_PILOT_OID=$oid",'PF_EXCHANGE_CLEARED=false') |
            Set-Content -LiteralPath "$dir\app\pilot.env" -Encoding ASCII
        & "$env:WINDIR\Microsoft.NET\Framework64\v4.0.30319\csc.exe" /nologo /target:exe "/out:$exe" /reference:System.Net.Http.dll /reference:System.ServiceProcess.dll "$dir\OutlookPilotService.cs"
        if ($LASTEXITCODE) { throw 'Service compilation failed' }
        & sc.exe create $service binPath= $exe start= demand obj= 'NT AUTHORITY\LocalService'
        if ($LASTEXITCODE) { throw 'Could not create service' }
        & sc.exe sidtype $service unrestricted
        if ($LASTEXITCODE) { throw 'Could not set service SID' }
        & icacls.exe $dir /grant "NT SERVICE\HagemannOutlookPilot:(OI)(CI)RX"
        if ($LASTEXITCODE) { throw 'Could not grant read access' }
        & netsh.exe http add urlacl url=https://win-abra.hgmann.local:3187/ 'user=NT SERVICE\HagemannOutlookPilot'
        if ($LASTEXITCODE) { throw 'HTTP.sys URL reservation failed' }
        & netsh.exe http add urlacl url=https://outlook.hgmann.local:3187/ 'user=NT SERVICE\HagemannOutlookPilot'
        if ($LASTEXITCODE) { throw 'HTTP.sys proxy host reservation failed' }
        & netsh.exe http add sslcert hostnameport=win-abra.hgmann.local:3187 "certhash=$pin" 'appid={4e49a598-7c58-4c36-ab62-a3fb92fd45e9}' certstorename=MY
        if ($LASTEXITCODE) { throw 'TLS binding failed' }
        Start-Service $service
    }
    Invoke-Command -Session $session -FilePath "$PSScriptRoot\enable-backend.ps1" -ArgumentList $Client
} finally { Remove-PSSession $session }
