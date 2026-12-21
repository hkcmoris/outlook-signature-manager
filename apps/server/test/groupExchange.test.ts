import { deepStrictEqual, strictEqual } from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { randomUUID } from 'node:crypto';
import { mkdirSync, mkdtempSync, readdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { test, type TestContext } from 'node:test';
import { fileURLToPath } from 'node:url';
import { PF_END, PILOT_EMAIL } from '@outlook-signature-manager/shared';
import { groupExchange } from '../src/roaming/groupExchange.js';

const start = Date.parse('2026-12-17T14:00:00Z');
const minute = 60_000;
const request = {
    id: randomUUID(),
    oid: randomUUID(),
    email: 'example@hagemann.cz',
    action: 'exclude' as const,
};
const revert = { ...request, action: 'revert' as const };

function setup(t: TestContext) {
    const folder = mkdtempSync(join(tmpdir(), 'pf-exchange-'));
    t.after(() => rmSync(folder, { recursive: true, force: true }));
    for (const directory of ['requests', 'receipts', 'state']) mkdirSync(join(folder, directory));
    const exchange = (time = start) => groupExchange(folder, () => time);
    const path = (kind: string, action = 'exclude') =>
        join(folder, kind, request.id + '.' + action + '.json');
    return { folder, exchange, path };
}

void test('Exchange commands are minimal, idempotent and bound to the exact mailbox and job', (t) => {
    const { folder, exchange, path } = setup(t);
    const send = exchange();
    strictEqual(send({ ...request, id: '../bad' }), 'error');
    strictEqual(send({ ...request, oid: '../bad' }), 'error');
    strictEqual(send({ ...request, email: 'example@hagemann.cz.example' }), 'error');
    strictEqual(exchange(Date.parse(PF_END))(request), 'error');
    deepStrictEqual(readdirSync(join(folder, 'requests')), []);
    const job = { ...request, html: 'private' };
    strictEqual(send(job), 'waiting');
    strictEqual(send(job), 'waiting');
    strictEqual(send({ ...request, oid: randomUUID() }), 'error');
    strictEqual(send({ ...revert, email: 'other@hagemann.cz' }), 'error');
    deepStrictEqual(JSON.parse(readFileSync(path('requests'), 'utf8')), request);
    strictEqual(send(revert), 'waiting');
    strictEqual(send(request), 'error');
    deepStrictEqual(JSON.parse(readFileSync(path('requests', 'revert'), 'utf8')), revert);
});

void test('Switching requires a fresh read-back after propagation, not just a local timer', (t) => {
    const { exchange, path } = setup(t);
    const now = start + 30 * minute;
    const send = exchange(now);
    strictEqual(send(request), 'waiting');
    const receipt = { ...request, status: 'ready', since: start, checked: now };
    function reply(values: Partial<typeof receipt>) {
        writeFileSync(path('receipts'), JSON.stringify({ ...receipt, ...values }));
    }
    reply({ checked: now - 1 });
    strictEqual(send(request), 'waiting');
    reply({ checked: now + 1 });
    strictEqual(send(request), 'error');
    reply({ email: 'other@hagemann.cz' });
    strictEqual(send(request), 'error');
    reply({ status: 'error' });
    strictEqual(send(request), 'error');
    reply({});
    strictEqual(send(request), 'ready');
    strictEqual(exchange(now + 10 * minute)(request), 'waiting');
    strictEqual(exchange(Date.parse(PF_END))(request), 'error');
    strictEqual(exchange(Date.parse(PF_END))(revert), 'waiting');
    writeFileSync(path('receipts', 'revert'), JSON.stringify(receipt));
    strictEqual(send(revert), 'error');
});

void test('An early cancellation takes precedence even if no add request was processed', (t) => {
    const { exchange, folder } = setup(t);
    strictEqual(exchange()(revert), 'waiting');
    strictEqual(exchange()(request), 'error');
    deepStrictEqual(readdirSync(join(folder, 'requests')), [request.id + '.revert.json']);
});

void test('the existing OM exception requires two matching Exchange reads and never writes a rule', (t) => {
    const { folder, exchange } = setup(t);
    const pilot = { ...request, email: PILOT_EMAIL };
    strictEqual(exchange()(pilot), 'waiting');
    const script = fileURLToPath(
        new URL('../../../scripts/windows/Sync-PfExceptions.ps1', import.meta.url),
    );
    const mock = `
$ErrorActionPreference = 'Stop'
$root = $env:PF_TEST_FOLDER
$now = [long]${start}
$source = [IO.File]::ReadAllText($env:PF_TEST_SCRIPT)
$worker = [scriptblock]::Create($source.Replace('[DateTimeOffset]::UtcNow.ToUnixTimeMilliseconds()', '$global:now'))
$mail = '${PILOT_EMAIL}'
$oid = '${pilot.oid}'
$rule = [pscustomobject]@{
    Name = 'HAGEMANN PF 2027 - temporary'; Guid = '${randomUUID()}'; State = 'Enabled'; Mode = 'Enforce'
    From = @($mail); FromScope = 'InOrganization'; ExceptIfFrom = @($mail)
    ExpiryDate = [datetimeoffset]::Parse('${PF_END}').UtcDateTime; ActivationDate = $null; SenderAddressLocation = 'Header'
    IsValid = $true; WhenChanged = [datetimeoffset]::FromUnixTimeMilliseconds($now).UtcDateTime
    Conditions = @('Microsoft.Exchange.MessagingPolicies.Rules.Tasks.FromPredicate','Microsoft.Exchange.MessagingPolicies.Rules.Tasks.FromScopePredicate')
    Actions = @('Disclaimer'); Exceptions = @('ExceptIfFrom')
    ApplyHtmlDisclaimerText = '<img src="https://hagemann.cz/pf/pf.gif">'; Priority = 39
    ApplyHtmlDisclaimerLocation = 'Append'; ApplyHtmlDisclaimerFallbackAction = 'Ignore'
    ExceptIfSubjectOrBodyMatchesPatterns = $null; StopRuleProcessing = $false
}
$reads = 0; $writes = 0; $drift = $false
function Get-TransportRule($Identity) {
    $global:reads++
    if ($global:drift -and $global:reads -eq 2) { $global:rule.WhenChanged = $global:rule.WhenChanged.AddSeconds(1) }
    $global:rule
}
function Set-TransportRule { $global:writes++; throw 'Unexpected write' }
function Get-EXOMailbox($PrimarySmtpAddress) {
    if ($PrimarySmtpAddress -ne $mail) { throw 'Unexpected mailbox' }
    [pscustomobject]@{ PrimarySmtpAddress = $mail; ExternalDirectoryObjectId = $oid }
}
$roster = Join-Path $root 'roster.json'
@{ syncedAt = '2026-12-17T14:00:00Z'; groupId = 'b89379eb-5b3f-48af-8ea9-369be44d83f6'
    members = @(@{ oid = $oid; email = $mail; inGroup = $true })
} | ConvertTo-Json -Depth 4 | Set-Content -LiteralPath $roster
$config = @{ Directory = $root; RosterPath = $roster; ExistingPilotJob = '${pilot.id}'; ApprovedFingerprint = (& $worker -Inspect).Fingerprint }
$receipt = Join-Path $root 'receipts/${pilot.id}.exclude.json'
$reads = 0
& $worker @config
if ($reads -ne 2 -or (Get-Content -Raw $receipt | ConvertFrom-Json).status -ne 'waiting') { throw 'Early approval' }
$now += 1801000
$reads = 0; $drift = $true
try { & $worker @config; throw 'Missed drift' } catch { if ($_.Exception.Message -notlike 'Failed requests*') { throw } }
$drift = $false; $reads = 0
& $worker @config
if ($reads -ne 2 -or (Get-Content -Raw $receipt | ConvertFrom-Json).status -ne 'ready') { throw 'No clearance' }
$rule.ExceptIfFrom = @('other@hagemann.cz')
try { & $worker @config; throw 'Missing exclusion' } catch { if ($_.Exception.Message -notlike 'Rule changed*') { throw } }
if ($writes) { throw 'Modified rule' }
if (!(Test-Path -LiteralPath (Join-Path $root 'receipts/suspended'))) { throw 'No suspension after drift' }
`;
    const result = spawnSync('pwsh', ['-NoProfile', '-NonInteractive', '-Command', mock], {
        env: { ...process.env, PF_TEST_FOLDER: folder, PF_TEST_SCRIPT: script },
        encoding: 'utf8',
        timeout: 15_000,
    });
    if (result.error && 'code' in result.error && result.error.code === 'ENOENT')
        return t.skip('PowerShell 7 required for the local Exchange mock');
    strictEqual(result.status, 0, result.stderr + result.stdout);
    strictEqual(exchange(start + 1_801_000)(pilot), 'error');
});

void test('a scoped exclusion binds the exact request and leaves other additions and cancellations untouched', (t) => {
    const { folder, exchange } = setup(t);
    const other = { ...request, id: randomUUID(), oid: randomUUID(), email: 'other@hagemann.cz' };
    const cancelled = { ...request, id: randomUUID(), oid: randomUUID(), email: 'old@hagemann.cz' };
    const send = exchange();
    for (const job of [request, other, cancelled]) strictEqual(send(job), 'waiting');
    strictEqual(send({ ...cancelled, action: 'revert' }), 'waiting');
    const script = fileURLToPath(
        new URL('../../../scripts/windows/Sync-PfExceptions.ps1', import.meta.url),
    );
    const mock = `
$ErrorActionPreference = 'Stop'
$root = $env:PF_TEST_FOLDER
$now = [long]${start}
$source = [IO.File]::ReadAllText($env:PF_TEST_SCRIPT)
$worker = [scriptblock]::Create($source.Replace('[DateTimeOffset]::UtcNow.ToUnixTimeMilliseconds()', '$global:now'))
$ruleMock = [pscustomobject]@{
    Name = 'HAGEMANN PF 2027 - temporary'; Guid = '${randomUUID()}'; State = 'Enabled'; Mode = 'Enforce'
    From = @('${request.email}', '${other.email}', '${cancelled.email}'); ExceptIfFrom = @('${cancelled.email}')
    ExpiryDate = '${PF_END}'; ActivationDate = $null; SenderAddressLocation = 'Header'
    Conditions = @('From'); Actions = @('Disclaimer'); Exceptions = @('ExceptIfFrom')
    ApplyHtmlDisclaimerText = '<img src="https://hagemann.cz/pf/pf.gif">'; Priority = 4
    ApplyHtmlDisclaimerLocation = 'Append'; ApplyHtmlDisclaimerFallbackAction = 'Wrap'
    ExceptIfSubjectOrBodyMatchesPatterns = $null; StopRuleProcessing = $false
}
$reads = 0; $writes = 0
function Get-TransportRule($Identity) {
    if ($Identity -ne $ruleMock.Name) { throw 'Wrong rule' }
    $global:reads++
    $ruleMock
}
function Set-TransportRule($Identity, $ExceptIfFrom, $Confirm) {
    $global:writes++
    if ($Identity -ne $ruleMock.Guid -or ($ExceptIfFrom -join ',') -ne '${request.email},${cancelled.email}') {
        throw 'Unexpected change to exceptions'
    }
    $ruleMock.ExceptIfFrom = @($ExceptIfFrom)
}
function Get-EXOMailbox($PrimarySmtpAddress) {
    if ($PrimarySmtpAddress -ne '${request.email}') { throw 'Unrelated mailbox' }
    [pscustomobject]@{ PrimarySmtpAddress = $PrimarySmtpAddress; ExternalDirectoryObjectId = '${request.oid}'; EmailAddresses = @("SMTP:$PrimarySmtpAddress") }
}
$roster = Join-Path $root 'roster.json'
@{ syncedAt = '2026-12-17T14:00:00Z'; groupId = 'b89379eb-5b3f-48af-8ea9-369be44d83f6'
    members = @(
        @{ oid = '${request.oid}'; email = '${request.email}'; inGroup = $true },
        @{ oid = '${other.oid}'; email = '${other.email}'; inGroup = $true },
        @{ oid = '${cancelled.oid}'; email = '${cancelled.email}'; inGroup = $true }
    )
} | ConvertTo-Json -Depth 4 | Set-Content -LiteralPath $roster
$config = @{
    Directory = $root; RosterPath = $roster; ApprovedFingerprint = (& $worker -Inspect).Fingerprint
    ExcludeJob = '${request.id}'; ExcludeEmail = '${request.email}'; ExcludeOid = '${request.oid}'
}
$reads = 0
foreach ($change in @(
    @{ ExcludeJob = '${other.id}' },
    @{ ExcludeEmail = '${other.email}' },
    @{ ExcludeOid = '${other.oid}' },
    @{ ExcludeJob = '${cancelled.id}'; ExcludeEmail = '${cancelled.email}'; ExcludeOid = '${cancelled.oid}' }
)) {
    $bad = $config.Clone()
    foreach ($key in $change.Keys) { $bad[$key] = $change[$key] }
    try { & $worker @bad; throw 'Accepted a mismatched or cancelled request' }
    catch { if ($_.Exception.Message -notlike 'Single exclusion changed or cancelled*') { throw } }
}
if ($reads -or $writes) { throw 'Unexpected Exchange access for a rejected request' }
try { & $worker @config -VerifyOutsideFrom; throw 'In-scope address passed read-only verification' }
catch { if ($_.Exception.Message -notlike 'Failed requests*') { throw } }
if ($writes) { throw 'Read-only verification modified a rule' }
$receipt = Join-Path $root 'receipts/${request.id}.exclude.json'
& $worker @config
$now += 1799999
& $worker @config
if ((Get-Content -Raw $receipt | ConvertFrom-Json).status -ne 'waiting') { throw 'Early approval' }
$now++; $reads = 0
& $worker @config
if ($writes -ne 1 -or $reads -lt 2) { throw 'Expected one write and a final read-back' }
$ledger = Get-Content -Raw (Join-Path $root 'state/ledger.json') | ConvertFrom-Json -AsHashtable
if ($ledger.jobs.Count -ne 1 -or !$ledger.jobs['${request.id}'].owned) { throw 'Unexpected ledger entries' }
`;
    const result = spawnSync('pwsh', ['-NoProfile', '-NonInteractive', '-Command', mock], {
        env: { ...process.env, PF_TEST_FOLDER: folder, PF_TEST_SCRIPT: script },
        encoding: 'utf8',
        timeout: 15_000,
    });
    if (result.error && 'code' in result.error && result.error.code === 'ENOENT')
        return t.skip('PowerShell 7 required for the local Exchange mock');
    strictEqual(result.status, 0, result.stderr + result.stdout);
    deepStrictEqual(readdirSync(join(folder, 'receipts')), [request.id + '.exclude.json']);
    strictEqual(exchange(start + 30 * minute)(request), 'ready');
});

void test('scoped outside-From verification checks all SMTP addresses and never writes to Exchange', (t) => {
    const { folder, exchange } = setup(t);
    const target = { ...request, email: 'example@hagemann.sk' };
    const other = { ...request, id: randomUUID(), oid: randomUUID() };
    for (const job of [target, other]) strictEqual(exchange()(job), 'waiting');
    const script = fileURLToPath(
        new URL('../../../scripts/windows/Sync-PfExceptions.ps1', import.meta.url),
    );
    const mock = `
$ErrorActionPreference = 'Stop'
$root = $env:PF_TEST_FOLDER
$now = [long]${start}
$source = [IO.File]::ReadAllText($env:PF_TEST_SCRIPT)
$worker = [scriptblock]::Create($source.Replace('[DateTimeOffset]::UtcNow.ToUnixTimeMilliseconds()', '$global:now'))
$ruleMock = [pscustomobject]@{
    Name = 'HAGEMANN PF 2027 - temporary'; Guid = '${randomUUID()}'; State = 'Enabled'; Mode = 'Enforce'
    From = @('${other.email}'); ExceptIfFrom = @('excluded@hagemann.cz')
    ExpiryDate = '${PF_END}'; ActivationDate = $null; SenderAddressLocation = 'Header'
    Conditions = @('From'); Actions = @('Disclaimer'); Exceptions = @('ExceptIfFrom')
    ApplyHtmlDisclaimerText = '<img src="https://hagemann.cz/pf/pf.gif">'; Priority = 4
    ApplyHtmlDisclaimerLocation = 'Append'; ApplyHtmlDisclaimerFallbackAction = 'Wrap'
    ExceptIfSubjectOrBodyMatchesPatterns = $null; StopRuleProcessing = $false
}
$reads = 0; $writes = 0; $lookups = 0
function Get-TransportRule($Identity) { $global:reads++; $ruleMock }
function Set-TransportRule { $global:writes++; throw 'Unexpected write' }
$box = [pscustomobject]@{
    PrimarySmtpAddress = '${target.email}'; ExternalDirectoryObjectId = '${target.oid}'
    EmailAddresses = @('SMTP:${target.email}', 'smtp:alias@hagemann.sk', 'X500:/o=Example')
}
function Get-EXOMailbox($PrimarySmtpAddress, $Properties) {
    if ($PrimarySmtpAddress -ne $box.PrimarySmtpAddress -or $Properties -ne 'EmailAddresses') { throw 'Wrong lookup' }
    $global:lookups++
    $box
}
$roster = Join-Path $root 'roster.json'
function Set-TestMember($active) {
    @{ syncedAt = '2026-12-17T14:00:00Z'; groupId = 'b89379eb-5b3f-48af-8ea9-369be44d83f6'
        members = @(@{ oid = '${target.oid}'; email = '${target.email}'; inGroup = $active })
    } | ConvertTo-Json -Depth 4 | Set-Content -LiteralPath $roster
}
$config = @{
    Directory = $root; RosterPath = $roster; ApprovedFingerprint = (& $worker -Inspect).Fingerprint
    ExcludeJob = '${target.id}'; ExcludeEmail = '${target.email}'; ExcludeOid = '${target.oid}'
}
$receipt = Join-Path $root 'receipts/${target.id}.exclude.json'
$journal = Join-Path $root 'state/ledger.json'
function Assert-Rejected {
    try { & $worker @config; throw 'Unsafe approval' }
    catch { if ($_.Exception.Message -notlike 'Failed requests*') { throw } }
    if ((Get-Content -Raw $receipt | ConvertFrom-Json).status -ne 'error') { throw 'Expected error' }
}
Set-TestMember $true
Assert-Rejected
$config.VerifyOutsideFrom = $true
Set-TestMember $false
Assert-Rejected
Set-TestMember $true
$proxies = $box.EmailAddresses
$box.EmailAddresses = @('smtp:alias@hagemann.sk')
Assert-Rejected
foreach ($alias in 'smtp:EXAMPLE@hagemann.cz', 'smtp:excluded@hagemann.cz') {
    $box.EmailAddresses = $proxies + $alias
    Assert-Rejected
}
$box.EmailAddresses = $proxies
$now += 1000
& $worker @config
$now += 1799999
& $worker @config
if ((Get-Content -Raw $receipt | ConvertFrom-Json).status -ne 'waiting') { throw 'Early approval' }
$now++
$box.EmailAddresses = $proxies + 'smtp:${other.email}'
Assert-Rejected
$box.EmailAddresses = $proxies
$ledger = Get-Content -Raw $journal | ConvertFrom-Json -AsHashtable
if ($ledger.jobs.Count -ne 1 -or $ledger.jobs['${target.id}'].owned) { throw 'Unexpected ownership' }
$ledger.jobs['${target.id}'].owned = $true
$ledger | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath $journal
Assert-Rejected
$ledger.jobs['${target.id}'].owned = $false
$ledger | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath $journal
$reads = 0; $lookups = 0
& $worker @config
if ($writes -or $reads -lt 2 -or !$lookups) { throw 'Expected mailbox and rule reads only' }
`;
    const result = spawnSync('pwsh', ['-NoProfile', '-NonInteractive', '-Command', mock], {
        env: { ...process.env, PF_TEST_FOLDER: folder, PF_TEST_SCRIPT: script },
        encoding: 'utf8',
        timeout: 15_000,
    });
    if (result.error && 'code' in result.error && result.error.code === 'ENOENT')
        return t.skip('PowerShell 7 required for the local Exchange mock');
    strictEqual(result.status, 0, result.stderr + result.stdout);
    deepStrictEqual(readdirSync(join(folder, 'receipts')), [target.id + '.exclude.json']);
    strictEqual(exchange(start + 30 * minute + 1000)(target), 'ready');
});

// Run the actual worker against local functions in a fresh process, with a fixed clock even after PF expires.
void test('PowerShell ledger survives a delayed read-back and preserves pre-existing exceptions', (t) => {
    const { folder, exchange } = setup(t);
    const existing = { ...request, id: randomUUID(), oid: randomUUID(), email: 'old@hagemann.cz' };
    strictEqual(exchange()(request), 'waiting');
    strictEqual(exchange()(existing), 'waiting');
    const script = fileURLToPath(
        new URL('../../../scripts/windows/Sync-PfExceptions.ps1', import.meta.url),
    );
    const mock = `
$ErrorActionPreference = 'Stop'
$root = $env:PF_TEST_FOLDER
$now = [long]${start}
$source = [IO.File]::ReadAllText($env:PF_TEST_SCRIPT)
$worker = [scriptblock]::Create($source.Replace('[DateTimeOffset]::UtcNow.ToUnixTimeMilliseconds()', '$global:now'))
$ruleMock = [pscustomobject]@{
    Name = 'HAGEMANN PF 2027 - temporary'; Guid = '${randomUUID()}'; State = 'Enabled'; Mode = 'Enforce'
    From = @('${request.email}', 'old@hagemann.cz'); ExceptIfFrom = @('old@hagemann.cz')
    ExpiryDate = '${PF_END}'; ActivationDate = $null; SenderAddressLocation = 'Header'
    Conditions = @('From'); Actions = @('Disclaimer'); Exceptions = @('ExceptIfFrom')
    ApplyHtmlDisclaimerText = '<img src="https://hagemann.cz/pf/pf.gif">'; Priority = 4
    ApplyHtmlDisclaimerLocation = 'Append'; ApplyHtmlDisclaimerFallbackAction = 'Wrap'
    ExceptIfSubjectOrBodyMatchesPatterns = $null; StopRuleProcessing = $false
}
$writes = 0
$delayReadBack = 1
function Get-TransportRule($Identity) {
    if ($Identity -ne $ruleMock.Name) { throw 'wrong rule' }
    if ($global:writes -eq $global:delayReadBack) {
        $global:delayReadBack = -1
        throw 'simulated read failure'
    }
    $ruleMock
}
function Set-TransportRule($Identity, $ExceptIfFrom, $Confirm) {
    if ($Identity -ne $ruleMock.Guid -or $ExceptIfFrom -notcontains 'old@hagemann.cz') { throw 'unsafe write' }
    $global:writes++
    $ruleMock.ExceptIfFrom = @($ExceptIfFrom)
}
function Get-EXOMailbox($PrimarySmtpAddress) {
    $oid = if ($PrimarySmtpAddress -eq 'old@hagemann.cz') { '${existing.oid}' } else { '${request.oid}' }
    [pscustomobject]@{ PrimarySmtpAddress = $PrimarySmtpAddress; ExternalDirectoryObjectId = $oid }
}
$roster = Join-Path $root 'roster.json'
@{ syncedAt = '2026-12-17T14:00:00Z'; groupId = 'b89379eb-5b3f-48af-8ea9-369be44d83f6'
    members = @(
        @{ oid = '${request.oid}'; email = '${request.email}'; inGroup = $true },
        @{ oid = '${existing.oid}'; email = '${existing.email}'; inGroup = $true }
    )
} | ConvertTo-Json -Depth 4 | Set-Content -LiteralPath $roster
$config = @{ Directory = $root; RosterPath = $roster; ApprovedFingerprint = (& $worker -Inspect).Fingerprint }
try { & $worker @config; throw 'missing failure' }
catch { if ($global:writes -ne 1 -or $global:delayReadBack -ne -1) { throw } }
& $worker @config
if ((Get-Content -Raw (Join-Path $root 'receipts/${request.id}.exclude.json') | ConvertFrom-Json).status -ne 'waiting') { throw 'early approval' }
$global:now += 1800000
& $worker @config
if ((Get-Content -Raw (Join-Path $root 'receipts/${request.id}.exclude.json') | ConvertFrom-Json).status -ne 'ready') { throw 'missing approval' }
if ($global:writes -ne 1 -or $ruleMock.ExceptIfFrom -notcontains '${request.email}') { throw 'lost original write' }
$path = Join-Path $root 'requests/${request.id}.revert.json'
[IO.File]::WriteAllText($path, '${JSON.stringify(revert)}')
[IO.File]::WriteAllText((Join-Path $root 'requests/${existing.id}.revert.json'), '${JSON.stringify({ ...existing, action: 'revert' })}')
$ruleMock.ExceptIfFrom += 'other@hagemann.cz'
try { & $worker @config; throw 'missed drift' }
catch { if ($_.Exception.Message -notlike 'Rule changed*') { throw } }
$ruleMock.ExceptIfFrom = @('old@hagemann.cz','${request.email}')
$global:now = [long]${Date.parse(PF_END)}
$global:delayReadBack = 2
try { & $worker @config; throw 'missing failure on revert' }
catch { if ($global:writes -ne 2 -or $global:delayReadBack -ne -1) { throw } }
& $worker @config
& $worker @config
if ($global:writes -ne 2 -or ($ruleMock.ExceptIfFrom -join ',') -ne 'old@hagemann.cz') { throw 'incorrect cleanup' }
`;
    const result = spawnSync('pwsh', ['-NoProfile', '-NonInteractive', '-Command', mock], {
        env: { ...process.env, PF_TEST_FOLDER: folder, PF_TEST_SCRIPT: script },
        encoding: 'utf8',
        timeout: 15_000,
    });
    if (result.error && 'code' in result.error && result.error.code === 'ENOENT')
        return t.skip('PowerShell 7 required for the local Exchange mock');
    strictEqual(result.status, 0, result.stderr + result.stdout);
    strictEqual(exchange(Date.parse(PF_END))(revert), 'ready');
    strictEqual(exchange(Date.parse(PF_END))({ ...existing, action: 'revert' }), 'ready');
});
