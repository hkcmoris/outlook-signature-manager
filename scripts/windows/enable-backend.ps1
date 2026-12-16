#requires -Version 5.1
# Run only after service bootstrap. IPv4 matches the IIS route and the firewall rule.
[CmdletBinding(SupportsShouldProcess)]
param([Parameter(Mandatory)][guid]$Client)

$ErrorActionPreference = 'Stop'
if ($env:COMPUTERNAME -ne 'WIN-ABRA') { throw 'Wrong backend' }
$service = 'HagemannOutlookPilot'
if ((Get-Service $service).Status -ne 'Running') { throw 'Start the pilot service before testing' }
$probe = @'
const https = require('node:https');
const assert = require('node:assert/strict');
const client = process.argv[1];
const check = (path, status, marker) => new Promise((resolve, reject) => {
    const req = https.get('https://win-abra.hgmann.local:3187' + path, { family: 4 }, (res) => {
        assert.equal(res.socket.remoteAddress, '192.168.1.112');
        assert.equal(res.statusCode, status, path);
        assert.equal(res.headers['cache-control'], 'no-store');
        const chunks = [];
        res.on('data', x => chunks.push(x)).on('end', () => {
            if (marker) assert.ok(Buffer.concat(chunks).includes(marker), path);
            console.log(path.split('?')[0], status);
            resolve();
        });
    });
    req.setTimeout(5000, () => req.destroy(new Error('Timeout')));
    req.on('error', reject);
});
(async () => {
    await check('/manifest.xml', 200, 'api://outlook.hgmann.local/' + client);
    await check('/addin/runtime.html', 200, 'office.js');
    await check('/addin/runtime.js', 200, 'https://outlook.hgmann.local');
    await check('/addin/icon.bmp', 200, 'BM');
    await check('/.well-known/microsoft-officeaddins-allowed.json', 200, 'https://outlook.hgmann.local/addin/runtime.js');
    await check('/api/v1/signature?mode=new', 401);
    await check('/api/v1/dashboard', 404);
    await check('/server.mjs', 404);
})().catch(err => { console.error(err.message); process.exitCode = 1; });
'@
& 'C:\Program Files\nodejs\node.exe' --use-system-ca -e $probe $Client.ToString()
if ($LASTEXITCODE) { throw 'Backend verification failed' }
if (!$PSCmdlet.ShouldProcess('WIN-ABRA', 'Allow only the TERMINAL2016 IIS IPv4 and enable automatic startup')) { return }
if (Get-NetFirewallRule -Name 'HagemannOutlookPilot-IIS' -ErrorAction SilentlyContinue) { throw 'Rule already exists' }
$null = New-NetFirewallRule -Name 'HagemannOutlookPilot-IIS' -DisplayName 'HAGEMANN Outlook pilot from TERMINAL2016' -Protocol TCP -LocalPort 3187 -LocalAddress '192.168.1.112' -RemoteAddress '192.168.1.13' -Direction Inbound -Action Allow -Profile Domain
Set-Service $service -StartupType Automatic
Get-Service $service | Select-Object Name,Status,StartType
