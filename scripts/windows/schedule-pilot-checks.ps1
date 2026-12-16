#requires -Version 5.1
# Three one-time observations after the 16 December update. No credentials,
# Outlook interaction, synthetic events or Exchange changes.
[CmdletBinding(SupportsShouldProcess)]
param()

$ErrorActionPreference = 'Stop'
$file = Join-Path $PSScriptRoot '..\pilot-report.ts'
$expected = (Get-FileHash -LiteralPath $file).Hash
$source = [IO.File]::ReadAllBytes((Resolve-Path -LiteralPath $file).ProviderPath)
if (!$PSCmdlet.ShouldProcess('WIN-ABRA','Schedule pilot status checks for December 17, 18, 19 at 11:15 Prague time')) { return }

Invoke-Command -ComputerName WIN-ABRA -Authentication Kerberos -ArgumentList $source,$expected -ScriptBlock {
    param([byte[]]$bytes,$hash)
    $ErrorActionPreference = 'Stop'
    $task = 'HagemannOutlookPilot-Checks-202612'
    $dir = 'C:\ProgramData\HagemannOutlookChecks202612'
    $node = 'C:\Program Files\nodejs\node.exe'
    $manifest = '12384C9F040D851F123CEFA88BD43C706D694B855E09F17311E3033AFB3CFE01'
    $hosted = 'C:\ProgramData\HagemannOutlookPilot\app\service\apps\server\dist\public\manifest.xml'
    if ($env:COMPUTERNAME -ne 'WIN-ABRA' -or (Get-TimeZone).Id -ne 'Central Europe Standard Time' -or
        (Get-Date) -ge [datetime]::new(2026,12,17,11,15,0) -or
        (Get-Service Schedule).Status -ne 'Running' -or (Get-FileHash -LiteralPath $hosted).Hash -ne $manifest -or
        (Get-Item -LiteralPath $node).VersionInfo.FileMajorPart -lt 24 -or
        (Get-ScheduledTask -TaskName $task -ErrorAction SilentlyContinue) -or (Test-Path -LiteralPath $dir)) {
        throw 'Unexpected host, date, service, manifest or previous installation.'
    }

    $local = [Security.Principal.SecurityIdentifier]::new('S-1-5-19')
    $acl = [Security.AccessControl.DirectorySecurity]::new()
    $acl.SetAccessRuleProtection($true,$false)
    foreach ($sid in 'S-1-5-32-544','S-1-5-18','S-1-5-19') {
        $identity = [Security.Principal.SecurityIdentifier]::new($sid)
        $rights = if ($sid -eq $local.Value) { 'ReadAndExecute' } else { 'FullControl' }
        $acl.AddAccessRule([Security.AccessControl.FileSystemAccessRule]::new(
            $identity,$rights,'ContainerInherit,ObjectInherit','None','Allow'))
    }
    $null = [IO.Directory]::CreateDirectory($dir,$acl)
    $script = Join-Path $dir 'pilot-report.mts'
    $report = Join-Path $dir 'kontroly.txt'
    [IO.File]::WriteAllBytes($script,$bytes)
    if ((Get-FileHash -LiteralPath $script).Hash -ne $hash) { throw 'Report script hash mismatch.' }
    & $node --check $script
    if ($LASTEXITCODE) { throw 'Invalid report script.' }
    [IO.File]::WriteAllText($report,'',[Text.UTF8Encoding]::new($true))
    $access = Get-Acl -LiteralPath $report
    $access.AddAccessRule([Security.AccessControl.FileSystemAccessRule]::new($local,'Write','Allow'))
    Set-Acl -LiteralPath $report -AclObject $access
    $action = New-ScheduledTaskAction -Execute $node -WorkingDirectory $dir -Argument "--use-system-ca $script $manifest"
    $principal = New-ScheduledTaskPrincipal -UserId 'LOCALSERVICE' -LogonType ServiceAccount -RunLevel Limited
    $settings = New-ScheduledTaskSettingsSet -ExecutionTimeLimit (New-TimeSpan -Minutes 1) -MultipleInstances IgnoreNew
    $triggers = foreach ($day in 17,18,19) {
        New-ScheduledTaskTrigger -Once -At ([datetime]::new(2026,12,$day,11,15,0))
    }
    Register-ScheduledTask -TaskName $task -Action $action -Trigger $triggers -Principal $principal -Settings $settings |
        Select-Object TaskName,State
}
