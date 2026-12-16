#requires -Version 5.1
# Run only on WIN-ABRA. Only the public DER file may be copied to the app registration.
$ErrorActionPreference = 'Stop'
$root = 'C:\ProgramData\HagemannOutlookAdmin'
if ($env:COMPUTERNAME -ne 'WIN-ABRA' -or (Test-Path $root) -or
    (Get-Service HagemannOutlookPilot).Status -ne 'Running') {
    throw 'Unexpected host, existing admin directory or missing pilot.'
}
$null = New-Item -ItemType Directory -Path $root
& icacls.exe $root /inheritance:r /grant:r '*S-1-5-18:(OI)(CI)F' '*S-1-5-32-544:(OI)(CI)F'
if ($LASTEXITCODE) { throw 'Cannot restrict directory' }
$null = New-Item -ItemType Directory -Path "$root\keys"
$options = [Security.Cryptography.CngKeyCreationParameters]::new()
$options.ExportPolicy = [Security.Cryptography.CngExportPolicies]::AllowPlaintextExport
$options.Parameters.Add([Security.Cryptography.CngProperty]::new('Length',[BitConverter]::GetBytes([int]3072),'None'))
$key = [Security.Cryptography.CngKey]::Create([Security.Cryptography.CngAlgorithm]::Rsa,$null,$options)
try {
    $rsa = [Security.Cryptography.RSACng]::new($key)
    $req = [Security.Cryptography.X509Certificates.CertificateRequest]::new('CN=HAGEMANN Outlook Admin', $rsa, [Security.Cryptography.HashAlgorithmName]::SHA256,[Security.Cryptography.RSASignaturePadding]::Pkcs1)
    $now = [DateTimeOffset]::UtcNow
    $cert = $req.CreateSelfSigned($now.AddMinutes(-5),$now.AddYears(1))
    $der = $key.Export([Security.Cryptography.CngKeyBlobFormat]::Pkcs8PrivateBlob)
    @('-----BEGIN PRIVATE KEY-----', [Convert]::ToBase64String($der,'InsertLineBreaks'), '-----END PRIVATE KEY-----') |
        Set-Content -LiteralPath "$root\keys\client.pem" -Encoding ASCII
    [IO.File]::WriteAllBytes("$root\keys\client.cer",$cert.RawData)
    & 'C:\Program Files\nodejs\node.exe' -e "const c=require('node:crypto'),fs=require('node:fs'); if(!new c.X509Certificate(fs.readFileSync(process.argv[1])).checkPrivateKey(c.createPrivateKey(fs.readFileSync(process.argv[2]))))process.exit(1)" "$root\keys\client.cer" "$root\keys\client.pem"
    if ($LASTEXITCODE) { throw 'Key pair verification failed' }
    $cert.Thumbprint
    $cert.NotAfter.ToString('yyyy-MM-dd')
} finally {
    if ($der) { [Array]::Clear($der,0,$der.Length) }
    if ($cert) { $cert.Dispose() }
    if ($rsa) { $rsa.Dispose() }
    $key.Dispose()
}
