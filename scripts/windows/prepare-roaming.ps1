#requires -Version 5.1
# One-time bootstrap. Never copy client.pem outside WIN-ABRA.
$ErrorActionPreference = 'Stop'
$root = 'C:\ProgramData\HagemannOutlookRoaming'
if ($env:COMPUTERNAME -ne 'WIN-ABRA' -or (Test-Path -LiteralPath $root)) {
    throw 'Unexpected host or existing pilot archive.'
}
foreach ($service in 'HagemannOutlookPilot','HagemannOutlookAdmin') {
    if ((Get-Service $service).Status -ne 'Running' -or
        (Get-ItemProperty "HKLM:\SYSTEM\CurrentControlSet\Services\$service").ServiceSidType -ne 1) {
        throw 'Missing service SID or stopped service.'
    }
}
$null = New-Item -ItemType Directory -Path $root
& icacls.exe $root /inheritance:r /grant:r '*S-1-5-18:(OI)(CI)F' '*S-1-5-32-544:(OI)(CI)F' 'NT SERVICE\HagemannOutlookPilot:(RX)' 'NT SERVICE\HagemannOutlookAdmin:(RX)'
if ($LASTEXITCODE) { throw 'Cannot restrict directory' }
$null = New-Item -ItemType Directory -Path "$root\keys","$root\data"
& icacls.exe "$root\keys" /grant:r 'NT SERVICE\HagemannOutlookPilot:(OI)(CI)RX'
if ($LASTEXITCODE) { throw 'Cannot restrict signing keys' }
& icacls.exe "$root\data" /grant:r 'NT SERVICE\HagemannOutlookPilot:(OI)(CI)M' 'NT SERVICE\HagemannOutlookAdmin:(OI)(CI)RX'
if ($LASTEXITCODE) { throw 'Cannot restrict archive' }
$options = [Security.Cryptography.CngKeyCreationParameters]::new()
$options.ExportPolicy = [Security.Cryptography.CngExportPolicies]::AllowPlaintextExport
$options.Parameters.Add([Security.Cryptography.CngProperty]::new('Length',[BitConverter]::GetBytes([int]3072),'None'))
# PowerShell converts $null to the empty name. Use an actual null for an ephemeral key.
$key = [Security.Cryptography.CngKey]::Create([Security.Cryptography.CngAlgorithm]::Rsa,[System.Management.Automation.Language.NullString]::Value,$options)
try {
    $rsa = [Security.Cryptography.RSACng]::new($key)
    $req = [Security.Cryptography.X509Certificates.CertificateRequest]::new('CN=HAGEMANN Outlook Pilot OBO', $rsa, [Security.Cryptography.HashAlgorithmName]::SHA256,[Security.Cryptography.RSASignaturePadding]::Pkcs1)
    $now = [DateTimeOffset]::UtcNow
    $cert = $req.CreateSelfSigned($now.AddMinutes(-5),$now.AddMinutes(-5).AddDays(90))
    $der = $key.Export([Security.Cryptography.CngKeyBlobFormat]::Pkcs8PrivateBlob)
    @('-----BEGIN PRIVATE KEY-----', [Convert]::ToBase64String($der,'InsertLineBreaks'), '-----END PRIVATE KEY-----') |
        Set-Content -LiteralPath "$root\keys\client.pem" -Encoding ASCII
    [IO.File]::WriteAllBytes("$root\keys\client.cer",$cert.RawData)
    & 'C:\Program Files\nodejs\node.exe' -e "const c=require('node:crypto'),fs=require('node:fs'); if(!new c.X509Certificate(fs.readFileSync(process.argv[1])).checkPrivateKey(c.createPrivateKey(fs.readFileSync(process.argv[2]))))process.exit(1)" "$root\keys\client.cer" "$root\keys\client.pem"
    if ($LASTEXITCODE) { throw 'Key pair verification failed' }
    $cert.Thumbprint
    $cert.NotAfter.ToUniversalTime().ToString('o')
} finally {
    if ($der) { [Array]::Clear($der,0,$der.Length) }
    if ($cert) { $cert.Dispose() }
    if ($rsa) { $rsa.Dispose() }
    $key.Dispose()
}
