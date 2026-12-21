#requires -Version 7.2
# One pass in a pre-connected Exchange Online session. Never authenticates.
[CmdletBinding(DefaultParameterSetName='Inspect')]
param(
    [Parameter(Mandatory, ParameterSetName='Inspect')][switch]$Inspect,
    [Parameter(Mandatory, ParameterSetName='Single')]
    [Parameter(Mandatory, ParameterSetName='Sync')][string]$Directory,
    [Parameter(Mandatory, ParameterSetName='Single')]
    [Parameter(Mandatory, ParameterSetName='Sync')][string]$RosterPath,
    [Parameter(Mandatory, ParameterSetName='Single')]
    [Parameter(Mandatory, ParameterSetName='Sync')][ValidatePattern('^[0-9A-Fa-f]{64}$')][string]$ApprovedFingerprint,
    [Parameter(Mandatory, ParameterSetName='Single')][guid]$ExcludeJob,
    [Parameter(Mandatory, ParameterSetName='Single')][string]$ExcludeEmail,
    [Parameter(Mandatory, ParameterSetName='Single')][guid]$ExcludeOid,
    [Parameter(ParameterSetName='Single')][switch]$VerifyOutsideFrom,
    [Parameter(ParameterSetName='Sync')][ValidatePattern('^[a-f0-9]{8}(?:-[a-f0-9]{4}){3}-[a-f0-9]{12}$')][string]$ExistingPilotJob
)

$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest
$single = $PSCmdlet.ParameterSetName -eq 'Single'
if ($PSBoundParameters.ContainsKey('VerifyOutsideFrom') -and !$VerifyOutsideFrom) {
    throw 'Read-only verification must be explicitly enabled'
}
$ruleName = 'HAGEMANN PF 2027 - temporary'
$end = [DateTimeOffset]::Parse('2027-01-09T23:00:00Z').ToUnixTimeMilliseconds()
$uuid = '[a-f0-9]{8}(?:-[a-f0-9]{4}){3}-[a-f0-9]{12}'
function Get-NowMs { [DateTimeOffset]::UtcNow.ToUnixTimeMilliseconds() }

function Read-Record([string]$Path) {
    $item = Get-Item -LiteralPath $Path
    if ($item.Attributes -band [IO.FileAttributes]::ReparsePoint -or $item.Length -gt 1048576) {
        throw 'Invalid record'
    }
    [IO.File]::ReadAllText($item.FullName) | ConvertFrom-Json -AsHashtable
}

function Write-Record([string]$Path, $Value) {
    $temp = $Path + '.tmp'
    $bytes = [Text.Encoding]::UTF8.GetBytes((ConvertTo-Json -InputObject $Value -Depth 10 -Compress))
    $stream = [IO.File]::Open($temp, 'Create', 'Write', 'None')
    try { $stream.Write($bytes, 0, $bytes.Length); $stream.Flush($true) }
    finally { $stream.Dispose() }
    [IO.File]::Move($temp, $Path, $true)
}

function Get-Addresses($Values) {
    $seen = @{}
    foreach ($value in $Values) {
        $address = ([string]$value).ToLowerInvariant()
        if ($address -cnotmatch "^[a-z0-9._%+'-]{1,64}@[a-z0-9.-]+\.[a-z]{2,}\z" -or $seen.ContainsKey($address)) {
            throw 'Unexpected recipient format'
        }
        $seen[$address] = $true
    }
    $seen.Keys | Sort-Object
}

function Assert-OutsideFrom($Mailbox, $Rule) {
    $smtp = foreach ($proxy in $Mailbox.EmailAddresses) {
        $value = [string]$proxy
        if ($value -notmatch '^[a-z0-9._-]+:.+') { throw 'Invalid mailbox proxy' }
        if ($value -match '^smtp:') { $value.Substring(5) }
    }
    $addresses = @(Get-Addresses $smtp)
    if ($addresses -notcontains $Mailbox.PrimarySmtpAddress) { throw 'Incomplete SMTP address list' }
    foreach ($address in $addresses) {
        if ($Rule.from -contains $address -or $Rule.exceptions -contains $address) {
            throw 'Mailbox matches a sender or an exception'
        }
    }
}

function Get-PfRule {
    $rules = @(Get-TransportRule -Identity $ruleName)
    if ($rules.Count -ne 1) { throw 'Expected one rule' }
    $r = $rules[0]
    $senders = @(Get-Addresses $r.From)
    $exceptions = @(Get-Addresses $r.ExceptIfFrom)
    $internal = $r.Conditions.Count -eq 2 -and $r.FromScope -eq 'InOrganization' -and
        $r.Conditions -contains 'Microsoft.Exchange.MessagingPolicies.Rules.Tasks.FromPredicate' -and
        $r.Conditions -contains 'Microsoft.Exchange.MessagingPolicies.Rules.Tasks.FromScopePredicate'
    if ($r.Name -cne $ruleName -or [guid]$r.Guid -eq [guid]::Empty -or
        $r.State -ne 'Enabled' -or $r.Mode -ne 'Enforce' -or !$r.ExpiryDate -or
        $r.SenderAddressLocation -notin @('Header', 'Envelope', 'HeaderOrEnvelope') -or
        ($r.Conditions.Count -ne 1 -and !$internal) -or !$senders.Count -or $r.Actions.Count -ne 1 -or
        $r.ApplyHtmlDisclaimerText -cnotmatch 'https://hagemann\.cz/pf/pf\.gif["'']') {
        throw 'Unsupported PF rule'
    }
    # Allow either direct exceptions or the existing subject/body marker or both.
    $patterns = @($r.ExceptIfSubjectOrBodyMatchesPatterns | Where-Object { $_ } | ForEach-Object { [string]$_ })
    $count = [int]($exceptions.Count -gt 0) + [int]($patterns.Count -gt 0)
    if (@($r.Exceptions | Where-Object { $_ }).Count -ne $count) { throw 'Unexpected exception type' }
    $fixed = [ordered]@{
        guid = [string]$r.Guid; priority = $r.Priority; from = $senders
        start = $r.ActivationDate; end = $r.ExpiryDate; sender = [string]$r.SenderAddressLocation
        html = [string]$r.ApplyHtmlDisclaimerText; placement = [string]$r.ApplyHtmlDisclaimerLocation
        fallback = [string]$r.ApplyHtmlDisclaimerFallbackAction; patterns = $patterns
        stop = $r.StopRuleProcessing
    }
    if ($internal) { $fixed.fromScope = 'InOrganization' }
    $changed = $null
    if ($ExistingPilotJob) {
        if (!$internal -or !$r.IsValid -or $r.WhenChanged -isnot [datetime] -or
            $r.WhenChanged.Kind -eq 'Unspecified' -or $r.ExpiryDate -isnot [datetime] -or
            $r.ExpiryDate.Kind -eq 'Unspecified' -or ([DateTimeOffset]$r.ExpiryDate).ToUnixTimeMilliseconds() -ne $end) {
            throw 'Cannot establish pilot rule dates and scope'
        }
        $changed = ([DateTimeOffset]$r.WhenChanged).ToUnixTimeMilliseconds()
    }
    $bytes = [Text.Encoding]::UTF8.GetBytes(($fixed | ConvertTo-Json -Depth 5 -Compress))
    @{
        fingerprint = [Convert]::ToHexString([Security.Cryptography.SHA256]::HashData($bytes))
        guid = $fixed.guid; from = $senders; exceptions = $exceptions; changed = $changed
    }
}

function Assert-Rule($Rule, $Expected) {
    if ($Rule.fingerprint -ne $ApprovedFingerprint -or
        ($Rule.exceptions -join ',') -cne ($Expected -join ',')) {
        throw 'Rule changed, manual review required'
    }
}

function Assert-Member($Request) {
    $list = Read-Record $RosterPath
    $age = (Get-NowMs) - ([DateTimeOffset]$list.syncedAt).ToUnixTimeMilliseconds()
    $members = @($list.members | Where-Object { $_.email -eq $Request.email -or $_.oid -eq $Request.oid })
    if ($list.groupId -ne 'b89379eb-5b3f-48af-8ea9-369be44d83f6' -or $age -lt 0 -or $age -ge 5400000 -or
        $members.Count -ne 1 -or $members[0].inGroup -isnot [bool] -or !$members[0].inGroup -or
        $members[0].oid -cne $Request.oid -or $members[0].email -cne $Request.email) {
        throw 'Membership unavailable'
    }
}

function Read-Intent([string]$Id, [string]$Action) {
    $request = Read-Record (Join-Path $requests "$Id.$Action.json")
    if ($request.Count -ne 4 -or $request.id -isnot [string] -or $request.id -cne $Id -or
        $request.action -isnot [string] -or $request.action -cne $Action -or
        $request.oid -isnot [string] -or $request.oid -cnotmatch "^$uuid\z" -or [guid]$request.oid -eq [guid]::Empty -or
        $request.email -isnot [string] -or $request.email -cnotmatch "^[a-z0-9._%+'-]{1,64}@hagemann\.(cz|sk)\z") {
        throw 'Invalid request'
    }
    $request
}

function Confirm-Change {
    $pending = $ledger.pending
    if (!$pending.sent) { throw 'Uncertain Exchange write, review audit log' }
    Assert-Rule (Get-PfRule) $pending.next
    $ledger.exceptions = $pending.next
    $job = $ledger.jobs[$pending.id]
    $job.owned = $pending.add
    $job.reverted = !$pending.add
    $job.since = Get-NowMs
    $ledger.pending = $null
    Write-Record $journal $ledger
}

function Sync-Intent([string]$Id, [string]$Action) {
    $request = Read-Intent $Id $Action
    $email = $request.email
    $exclude = $Action -eq 'exclude'
    $job = $ledger.jobs[$Id]
    # Keep verifying aliases when a later full pass refreshes this receipt.
    $outside = $VerifyOutsideFrom -or ($job -and $job['outsideFrom'] -eq $true)
    if ($single -and (!$exclude -or $Id -cne $ExcludeJob.ToString() -or
        $email -cne $ExcludeEmail -or $request.oid -cne $ExcludeOid.ToString() -or
        (!$VerifyOutsideFrom -and $rule.from -notcontains $email) -or
        [IO.File]::Exists((Join-Path $requests "$Id.revert.json")))) {
        throw 'Single exclusion does not match the approved job, sender and mailbox'
    }
    if ($outside -and $job -and ($job.owned -isnot [bool] -or $job.owned)) {
        throw 'Read-only verification cannot own an exception'
    }
    if ($ExistingPilotJob -and ($Id -cne $ExistingPilotJob -or !$exclude -or
        $email -cne 'ondrej.moravec@hagemann.cz' -or $rule.from -notcontains $email -or
        $rule.exceptions -notcontains $email -or ($job -and $job.owned))) {
        throw 'Expected an existing direct pilot exception'
    }
    if ($job -and ($job.oid -cne $request.oid -or $job.email -cne $email -or ($exclude -and $job.reverted))) {
        throw 'Identity conflict'
    }
    if (!$exclude -and [IO.File]::Exists((Join-Path $requests "$Id.exclude.json"))) {
        $previous = Read-Intent $Id 'exclude'
        if ($previous.email -cne $email -or $previous.oid -cne $request.oid) { throw 'Cancellation mismatch' }
    }
    if ($exclude -and (Get-NowMs) -ge $end) { throw 'Campaign ended' }
    if ($exclude -or ($job -and $job.owned)) {
        $query = @{ PrimarySmtpAddress = $email }
        if ($outside) { $query.Properties = 'EmailAddresses' }
        $boxes = @(Get-EXOMailbox @query)
        if ($boxes.Count -ne 1 -or $boxes[0].PrimarySmtpAddress -ne $email -or
            $boxes[0].ExternalDirectoryObjectId -ne $request.oid) { throw 'Mailbox mismatch' }
        if ($outside) { Assert-OutsideFrom $boxes[0] $rule }
    }
    if ($exclude) { Assert-Member $request }
    if (!$job) {
        if ($exclude -and @($ledger.jobs.Values | Where-Object {
            !$_.reverted -and ($_.email -eq $email -or $_.oid -eq $request.oid)
        }).Count) { throw 'Another job owns this sender' }
        $job = @{ email = $email; oid = $request.oid; owned = $false; reverted = !$exclude; since = Get-NowMs }
        if ($outside) { $job.outsideFrom = $true }
        $ledger.jobs[$Id] = $job
        Write-Record $journal $ledger
    } elseif ($VerifyOutsideFrom -and !$job['outsideFrom']) {
        # A previous ordinary pass did not check aliases. Start a full interval now.
        $job.outsideFrom = $true
        $job.since = Get-NowMs
        Write-Record $journal $ledger
    }
    $add = $exclude -and $rule.from -contains $email -and $ledger.exceptions -notcontains $email
    if ($add -or (!$exclude -and $job.owned)) {
        if ($outside) { throw 'Outside-From verification is read-only in Exchange' }
        if ($ExistingPilotJob) { throw 'Pilot verification is read-only in Exchange' }
        $next = if ($add) { @($ledger.exceptions) + $email }
                else { $ledger.exceptions | Where-Object { $_ -ne $email } }
        $next = @($next | Sort-Object)
        # Set-TransportRule replaces the entire list. Require a single writer.
        Assert-Rule (Get-PfRule) $ledger.exceptions
        if ($add -and ((Get-NowMs) + 1800000 -ge $end -or [IO.File]::Exists((Join-Path $requests "$Id.revert.json")))) {
            throw 'Cancelled before write'
        }
        $ledger.pending = @{ id = $Id; next = $next; add = $add; sent = $false }
        Write-Record $journal $ledger
        $value = if ($next.Count) { $next } else { $null }
        $null = Set-TransportRule -Identity $rule.guid -ExceptIfFrom $value -Confirm:$false
        $ledger.pending.sent = $true
        Write-Record $journal $ledger
        Confirm-Change
    } elseif (!$exclude -and !$job.reverted) {
        $job.reverted = $true
        Write-Record $journal $ledger
    }
    # Do not let a long pass turn a pre-propagation observation into a clearance.
    if ($ExistingPilotJob) {
        # Already excluded before migration. Use the actual last Exchange change
        # only when both reads agree, never the age of an unrelated local file.
        $current = Get-PfRule
        Assert-Rule $current $ledger.exceptions
        if ($current.changed -ne $rule.changed -or $current.changed -le 0 -or
            $current.changed -gt (Get-NowMs) -or $current.exceptions -notcontains $email) {
            throw 'Pilot exception changed during inspection'
        }
        $job.since = $current.changed
        Write-Record $journal $ledger
    }
    $checked = Get-NowMs
    if (!$ExistingPilotJob -and $exclude -and $checked - $job.since -ge 1800000) {
        Assert-Rule (Get-PfRule) $ledger.exceptions
    }
    $status = if ($exclude -and $checked - $job.since -lt 1800000) { 'waiting' } else { 'ready' }
    Write-Record (Join-Path $receipts "$Id.$Action.json") ($request + @{
        status = $status; since = $job.since; checked = $checked
    })
}

if ($Inspect) {
    $current = Get-PfRule
    [pscustomobject]@{ Fingerprint = $current.fingerprint; Rule = $current.guid; Senders = $current.from.Count; Exceptions = $current.exceptions.Count }
    return
}
if (!$ApprovedFingerprint -or ![IO.Path]::IsPathFullyQualified($Directory) -or
    ![IO.Path]::IsPathFullyQualified($RosterPath)) { throw 'Absolute paths and approved configuration required' }
$requests = Join-Path $Directory 'requests'
$receipts = Join-Path $Directory 'receipts'
$state = Join-Path $Directory 'state'
$journal = Join-Path $state 'ledger.json'
$suspended = Join-Path $receipts 'suspended'
$checkingRule = !$single
$lock = [IO.File]::Open((Join-Path $state 'worker.lock'), 'OpenOrCreate', 'ReadWrite', 'None')
try {
    if ($single) {
        # A scoped run cannot resume other operations or lift a global suspension.
        if ($ExcludeJob -eq [guid]::Empty -or $ExcludeOid -eq [guid]::Empty -or
            [IO.File]::Exists($suspended) -or (Get-NowMs) -ge $end) {
            throw 'Single exclusion unavailable'
        }
        $ids = @($ExcludeJob.ToString())
        $intent = Read-Intent $ids[0] 'exclude'
        if ($intent.email -cne $ExcludeEmail -or $intent.oid -cne $ExcludeOid.ToString() -or
            [IO.File]::Exists((Join-Path $requests "$ExcludeJob.revert.json"))) {
            throw 'Single exclusion changed or cancelled'
        }
    } else {
        $ids = @(Get-ChildItem -LiteralPath $requests -File -Filter '*.json' | ForEach-Object {
            if ($_.Name -cmatch "^($uuid)\.(exclude|revert)\.json\z" -and [guid]$Matches[1] -ne [guid]::Empty) { $Matches[1] }
        } | Sort-Object -Unique)
    }
    if ($ExistingPilotJob -and ($ids.Count -ne 1 -or $ids[0] -cne $ExistingPilotJob -or
        [IO.File]::Exists((Join-Path $requests "$ExistingPilotJob.revert.json")))) {
        throw 'Expected only the pilot request'
    }
    $checkingRule = $true
    $rule = Get-PfRule
    if ($rule.fingerprint -ne $ApprovedFingerprint) { throw 'Unapproved rule' }
    if ([IO.File]::Exists($journal)) {
        $ledger = Read-Record $journal
        if ($ledger.fingerprint -ne $ApprovedFingerprint) { throw 'Ledger mismatch' }
        if ($single -and $ledger.pending) { throw 'Unfinished Exchange operation' }
        if ($ExistingPilotJob -and ($ledger.pending -or @($ledger.jobs.Keys | Where-Object { $_ -cne $ExistingPilotJob }).Count)) {
            throw 'Unexpected existing Exchange operations'
        }
        if ($ledger.pending) { Confirm-Change; $rule = Get-PfRule }
        Assert-Rule $rule $ledger.exceptions
    } else {
        if (Get-ChildItem -LiteralPath $receipts -File -Filter '*.json') { throw 'Missing ledger' }
        $ledger = @{ fingerprint = $rule.fingerprint; exceptions = $rule.exceptions; jobs = @{}; pending = $null }
        Write-Record $journal $ledger
    }
    $failed = 0
    foreach ($id in $ids) {
        $action = if ([IO.File]::Exists((Join-Path $requests "$id.revert.json"))) { 'revert' } else { 'exclude' }
        if ($action -eq 'exclude' -and (Get-NowMs) -ge $end) { continue }
        try {
            Sync-Intent $id $action
            if ($action -eq 'exclude' -and [IO.File]::Exists((Join-Path $requests "$id.revert.json"))) {
                if ($single) { throw 'Single exclusion cancelled during verification' }
                $action = 'revert'
                Sync-Intent $id $action
            }
        } catch {
            Write-Record (Join-Path $receipts "$id.$action.json") @{ status = 'error' }
            if ($ledger.pending) { throw 'Unconfirmed Exchange write, inspect journal' }
            $failed++
        }
    }
    if ($failed) { Assert-Rule (Get-PfRule) $ledger.exceptions }
    if (!$single) { [IO.File]::Delete($suspended) }
} catch {
    # Invalidate even recent receipts if the rule can no longer be trusted.
    if ($checkingRule) { Write-Record $suspended @{ status = 'error' } }
    throw
} finally {
    $lock.Dispose()
}
if ($failed) { throw "Failed requests: $failed" }

