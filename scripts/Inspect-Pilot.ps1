# Run in an existing Exchange Online session. Read only, no automatic clearance.
[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'
$pilot = 'ondrej.moravec@hagemann.cz'
$ruleName = 'HAGEMANN PF 2027 - temporary'
$report = [ordered]@{
    InspectedUtc = [DateTime]::UtcNow.ToString('o')
}

try {
    # A missing -Identity can return unrelated rules. Confirm the exact name
    # before requesting action details and check again after fetching them.
    $summary = @(Get-TransportRule -Identity $ruleName -ExcludeConditionActionDetails $true)
    if ($summary.Count -ne 1 -or $summary[0].Name -ne $ruleName) {
        throw 'No unique rule'
    }
    $rules = @(Get-TransportRule -Identity $ruleName)
    if ($rules.Count -ne 1 -or $rules[0].Name -ne $ruleName) {
        throw 'Rule changed'
    }
    $rule = $rules[0]
    if ([string]::IsNullOrWhiteSpace($rule.State) -or [string]::IsNullOrWhiteSpace($rule.Mode)) {
        throw 'Rule state unavailable'
    }
    $report.State = $rule.State
    $report.Mode = $rule.Mode
    $report.Priority = $rule.Priority
    $report.ActivationDate = $rule.ActivationDate
    $report.ExpiryDate = $rule.ExpiryDate
    $report.SenderAddressLocation = $rule.SenderAddressLocation
    $report.SentToScope = $rule.SentToScope
    $report.DirectPilotSmtpInFrom = $rule.From -contains $pilot
    $report.DirectPilotSmtpInExceptIfFrom = $rule.ExceptIfFrom -contains $pilot
    $report.PfUrlInDisclaimer = [string]$rule.ApplyHtmlDisclaimerText -match 'https://hagemann\.cz/pf/pf\.gif'
    $report.RuleRead = 'Read'
} catch {
    $report.RuleRead = 'Unknown'
}

try {
    $org = Get-OrganizationConfig
    if ($null -eq $org.PostponeRoamingSignaturesUntilLater) {
        throw 'Roaming setting unavailable'
    }
    $report.PostponeRoamingSignaturesUntilLater = $org.PostponeRoamingSignaturesUntilLater
    $report.RoamingRead = 'Read'
} catch {
    $report.RoamingRead = 'Unknown'
}

try {
    $mailboxes = @(Get-EXOMailbox -PrimarySmtpAddress $pilot)
    if ($mailboxes.Count -ne 1 -or $mailboxes[0].PrimarySmtpAddress -ne $pilot) {
        throw 'No unique pilot mailbox'
    }
    $settings = @(Get-MailboxMessageConfiguration -Identity $pilot -ResultSize 2)
    if ($settings.Count -ne 1) {
        throw 'No unique mailbox settings'
    }
    $report.AutoAddSignature = $settings[0].AutoAddSignature
    $report.AutoAddSignatureOnReply = $settings[0].AutoAddSignatureOnReply
    $report.LegacySettingsRead = 'Read'
} catch {
    $report.LegacySettingsRead = 'Unknown'
}

[pscustomobject]$report
if (@($report.RuleRead, $report.RoamingRead, $report.LegacySettingsRead) -contains 'Unknown') {
    throw 'Incomplete inspection. Check Exchange Online connection, permissions and exact identities. Keep PF_EXCHANGE_CLEARED=false.'
}
