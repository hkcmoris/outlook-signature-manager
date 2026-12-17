#requires -Version 5.1
# Read server-local counters without exercising any add-in routes or sending mail.
[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'
Invoke-Command -ComputerName WIN-ABRA -Authentication Kerberos -ScriptBlock {
    $ErrorActionPreference = 'Stop'
    if ($env:COMPUTERNAME -ne 'WIN-ABRA') { throw 'Unexpected host' }
    $service = Get-CimInstance Win32_Service -Filter "Name='HagemannOutlookPilot'"
    if ($service.State -ne 'Running') { throw 'Pilot service is not running.' }
    $uptime = (Get-Process -Id $service.ProcessId).StartTime.ToUniversalTime().ToString('o')
    Write-Output "Service started UTC $uptime"
    $probe = @'
const https = require('node:https');
const req = https.get('https://win-abra.hgmann.local:3187/pilot-counters', {family:4}, res => {
    if (res.statusCode !== 200 || res.socket.remoteAddress !== '192.168.1.112') throw Error('Wrong endpoint');
    let body = '';
    res.on('data', chunk => body += chunk);
    res.on('end', () => {
        // Accept both the original counters and the bounded diagnostic suffix.
        const counters = /^HTML=\d+ JS=\d+ Signature=\d+ Denied=\d+ Skipped=\d+ Failed=\d+(?: applied-new=\d+ applied-reply=\d+ event-unauthorized=\d+(?: (?:compose|format|type|sender|sso|fetch|response|changed|write|timeout|sso-130[0-9]{2}|write-[0-9]{1,5})=\d+){0,32})?$/;
        if (!counters.test(body)) {
            throw Error('Unexpected counters');
        }
        const auto = res.headers['x-hagemann-probe-auto'];
        const manual = res.headers['x-hagemann-probe-manual'];
        const hasProbes = auto !== undefined || manual !== undefined;
        if (hasProbes && ![auto, manual].every(value => typeof value === 'string' && /^\d{1,19}$/.test(value))) {
            throw Error('Unexpected probe counters');
        }
        console.log(body);
        if (hasProbes) console.log('probe-auto=' + auto + ' probe-manual=' + manual);
    });
});
req.setTimeout(5000, () => req.destroy(new Error('Timeout')));
'@
    & 'C:\Program Files\nodejs\node.exe' --use-system-ca -e $probe
    if ($LASTEXITCODE) { throw 'Status check failed' }
}
