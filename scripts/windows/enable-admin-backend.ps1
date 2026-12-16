#requires -Version 5.1
# Run on WIN-ABRA only after installing the service. No cookie, callback or redirect is logged.
[CmdletBinding(SupportsShouldProcess)]
param(
    [Parameter(Mandatory)][guid]$Client,
    [Parameter(Mandatory)][guid]$Tenant,
    [bool]$VerifyOnly = $false
)

$ErrorActionPreference = 'Stop'
$service = 'HagemannOutlookAdmin'
$ruleName = 'HagemannOutlookAdmin-IIS'
if ($env:COMPUTERNAME -ne 'WIN-ABRA' -or (Get-Service -Name $service).Status -ne 'Running') {
    throw 'The administration service must be running on WIN-ABRA.'
}
if (!$VerifyOnly -and (Get-NetFirewallRule -Name $ruleName -ErrorAction SilentlyContinue)) { throw 'Firewall rule already exists.' }

$probe = @'
const https = require('node:https');
const [client, tenant] = process.argv.slice(1);
let checking;
function verify(ok) {
    if (!ok) throw new Error('Verification failed');
}
async function check(path, expected) {
    checking = path;
    const reply = await new Promise((resolve, reject) => {
        const request = https.get({
            hostname: '192.168.1.112', port: 3189, path,
            servername: 'win-abra.hgmann.local',
            headers: { Host: 'win-abra.hgmann.local:3189', 'X-Signature-Admin': '1' },
            agent: false, rejectUnauthorized: true
        }, resolve);
        request.setTimeout(8000, () => request.destroy(new Error('Timeout')));
        request.on('error', reject);
    });
    const { headers } = reply;
    verify(reply.statusCode === expected && headers['cache-control'] === 'no-store');
    if (path === '/') {
        verify(headers['content-type'].startsWith('text/html'));
        verify(headers['content-security-policy'] && headers['x-frame-options'] === 'DENY');
    }
    const chunks = [];
    for await (const chunk of reply) chunks.push(chunk);
    if (path === '/auth/login') {
        verify(!headers.location && headers['content-type'].startsWith('text/html'));
        const link = Buffer.concat(chunks).toString().match(/0;url=([^\x22<>]+)/);
        const location = new URL(link[1].replaceAll('&amp;', '&'));
        verify(location.origin === 'https://login.microsoftonline.com');
        verify(location.pathname === '/' + tenant + '/oauth2/v2.0/authorize');
        verify(location.searchParams.get('client_id') === client);
        verify(location.searchParams.get('redirect_uri') === 'https://outlook.hgmann.local/auth/callback');
        verify(location.searchParams.get('code_challenge_method') === 'S256');
        const cookies = headers['set-cookie'];
        verify(cookies && cookies.some(c => c.startsWith('__Host-HagemannAdmin=') &&
            /; Secure/i.test(c) && /; HttpOnly/i.test(c) && /; SameSite=Lax/i.test(c)));
    }
    console.log(path, expected);
}
(async () => {
    await check('/', 200);
    await check('/auth/session', 401);
    await check('/api/v1/dashboard', 401);
    await check('/manifest.xml', 404);
    await check('/api/v1/signature', 404);
    await check('/auth/login', 200);
})().catch(() => { console.error('Admin probe failed', checking); process.exitCode = 1; });
'@
& 'C:\Program Files\nodejs\node.exe' --use-system-ca --input-type=commonjs -e $probe $Client.ToString() $Tenant.ToString()
if ($LASTEXITCODE) { throw 'Admin backend verification failed. Firewall unchanged.' }
if ($VerifyOnly) { return }
if (!$PSCmdlet.ShouldProcess('WIN-ABRA', 'Allow HTTPS 3189 from TERMINAL2016 only and start administration automatically')) { return }
$null = New-NetFirewallRule -Name $ruleName -DisplayName 'HAGEMANN Outlook administration from TERMINAL2016' -Protocol TCP -LocalPort 3189 -LocalAddress '192.168.1.112' -RemoteAddress '192.168.1.13' -Direction Inbound -Action Allow -Profile Domain
Set-Service -Name $service -StartupType Automatic
Get-Service -Name $service | Select-Object Name,Status,StartType
