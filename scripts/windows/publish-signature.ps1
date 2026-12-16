#requires -Version 5.1
# A manual release is separate from Assign in the local UI. Default = original only.
[CmdletBinding(SupportsShouldProcess)]
param([switch]$ExchangeCleared)
$ErrorActionPreference = 'Stop'
$action = if ($ExchangeCleared) { 'campaign' } else { 'base' }
if (!$PSCmdlet.ShouldProcess('WIN-ABRA', "Publish checked pilot snapshot ($action) and restart HagemannOutlookPilot")) { return }
$local = & node.exe --import tsx "$PSScriptRoot\..\pilot-snapshot.ts" $action
if ($LASTEXITCODE -ne 0 -or !($local -is [string]) -or !(Test-Path -LiteralPath $local -PathType Leaf)) { throw 'Snapshot failed' }
$hash = (Get-FileHash -LiteralPath $local).Hash
$base = 'C:\ProgramData\HagemannOutlookPilot'
$name = Split-Path -Leaf $local
if ($name -notmatch '^pilot-backend-[0-9a-f-]{36}\.sqlite$') { throw 'Unexpected snapshot name' }
$session = New-PSSession -ComputerName WIN-ABRA -Authentication Kerberos
try {
    Invoke-Command -Session $session -ErrorAction Stop -ScriptBlock {
        if (Test-Path 'C:\ProgramData\HagemannOutlookAdmin') {
            throw 'The hosted administrator owns pilot.sqlite. Do not publish local snapshots.'
        }
    }
    Copy-Item -LiteralPath $local -ToSession $session -Destination "$base\data\$name"
    Invoke-Command -Session $session -ArgumentList $base,$name,$hash,$action -ScriptBlock {
        param($dir,$snapshot,$expected,$release)
        $ErrorActionPreference = 'Stop'
        $svc = 'HagemannOutlookPilot'
        $old = "$dir\data\Hagemann\OutlookSignatureManager\pilot.sqlite"
        $new = "$dir\data\$snapshot"
        $backup = "$dir\data\before-$snapshot"
        $cfg = "$dir\app\pilot.env"
        $prior = [IO.File]::ReadAllText($cfg)
        $flag = if ($release -eq 'campaign') { 'true' } else { 'false' }
        if ($env:COMPUTERNAME -ne 'WIN-ABRA' -or (Get-FileHash $new).Hash -ne $expected -or
            (Get-Service $svc).Status -ne 'Running' -or !(Test-Path $old) -or
            [regex]::Matches($prior, '(?m)^PF_EXCHANGE_CLEARED=(true|false)\r?$').Count -ne 1) {
            throw 'Unexpected target configuration or snapshot'
        }
        $mutex = [Threading.Mutex]::new($false, 'Global\HagemannOutlookPilotPublish')
        if (!$mutex.WaitOne(0)) { $mutex.Dispose(); throw 'Another publication is running' }
        try {
            if ($prior -cne [IO.File]::ReadAllText($cfg)) { throw 'Configuration has changed' }
            Stop-Service $svc
            try {
                [IO.File]::Replace($new, $old, $backup)
                [IO.File]::WriteAllText($cfg, ($prior -replace '(?m)^PF_EXCHANGE_CLEARED=(true|false)',"PF_EXCHANGE_CLEARED=$flag"),[Text.Encoding]::ASCII)
                Start-Service $svc
                Get-Service $svc | Select-Object Name, Status
            } catch {
                if ((Get-Service $svc).Status -ne 'Stopped') { Stop-Service $svc }
                if (Test-Path -LiteralPath $backup) { [IO.File]::Replace($backup, $old, $new) }
                [IO.File]::WriteAllText($cfg, $prior, [Text.Encoding]::ASCII)
                Start-Service $svc
                throw
            }
        } finally { $mutex.ReleaseMutex(); $mutex.Dispose() }
    }
} finally { Remove-PSSession $session }
