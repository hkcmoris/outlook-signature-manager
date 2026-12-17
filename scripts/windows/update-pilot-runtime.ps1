#requires -Version 5.1
# Runtime only by default. -UpgradeManifest permits the reviewed 1.0.0.0 -> 1.0.1.0 XML once.
[CmdletBinding(SupportsShouldProcess)]
param(
    [Parameter(Mandatory)][string]$Stage,
    [Parameter(Mandatory)][guid]$Client,
    [switch]$UpgradeManifest,
    [switch]$EnableFormsProbe,
    [switch]$RefreshFormsProbe
)

$ErrorActionPreference = 'Stop'
$dist = (Resolve-Path -LiteralPath (Join-Path $Stage 'service\apps\server\dist')).ProviderPath
$public = "$dist\public"
[xml]$manifest = [IO.File]::ReadAllText("$public\manifest.xml")
$info = $manifest.SelectSingleNode("//*[local-name()='WebApplicationInfo']")
if ($Client -eq [guid]::Empty -or $info.Id -ne $Client.ToString() -or
    $info.Resource -ne "api://outlook.hgmann.local/$Client" -or
    $manifest.OfficeApp.Id -ne '4e49a598-7c58-4c36-ab62-a3fb92fd45e9' -or
    $manifest.OfficeApp.Version -notin '1.0.0.0','1.0.1.0' -or $manifest.OuterXml.Contains('localhost') -or
    ![IO.File]::ReadAllText("$public\addin\runtime.js").Contains('https://outlook.hgmann.local') -or
    ![IO.File]::ReadAllText("$dist\server.mjs").Contains("process.env.ADDIN_ONLY = 'true'")) {
    throw 'Build does not match the HAGEMANN pilot.'
}
$locked = @{}
foreach ($file in 'manifest.xml','addin\icon.bmp','.well-known\microsoft-officeaddins-allowed.json') {
    $locked[$file] = (Get-FileHash -LiteralPath "$public\$file").Hash
}
$sources = @{
    'runtime.js' = "$public\addin\runtime.js"
    'runtime.html' = "$public\addin\runtime.html"
    'server.mjs' = "$dist\server.mjs"
    'OutlookPilotService.cs' = "$PSScriptRoot\OutlookPilotService.cs"
}
$action = 'Back up and restart the pilot with updated runtime and PF disabled'
$probeId = ''
if ($EnableFormsProbe -or $RefreshFormsProbe) {
    if (($EnableFormsProbe -and $RefreshFormsProbe) -or $UpgradeManifest -or $manifest.OfficeApp.Version -ne '1.0.1.0' -or
        $locked['manifest.xml'] -ne '12384C9F040D851F123CEFA88BD43C706D694B855E09F17311E3033AFB3CFE01') {
        throw 'Observation requires the unchanged 1.0.1.0 pilot manifest.'
    }
    $form = 'formulare@hagemann.cz'
    $mailbox = @(Get-EXOMailbox -PrimarySmtpAddress $form -Properties ExternalDirectoryObjectId)
    if ($mailbox.Count -ne 1 -or $mailbox[0].PrimarySmtpAddress -ne $form -or
        $mailbox[0].RecipientTypeDetails -ne 'UserMailbox' -or !$mailbox[0].ExternalDirectoryObjectId) {
        throw 'Expected the forms user mailbox.'
    }
    $probeId = ([guid]$mailbox[0].ExternalDirectoryObjectId).ToString()
    if ($probeId -eq [guid]::Empty.ToString()) { throw 'Empty forms object ID.' }
    $action = 'Add a non-signing forms probe, backing up the active pilot and preserving its PF setting'
    if ($RefreshFormsProbe) { $action = 'Update existing forms probe code with no configuration or manifest changes' }
}
if ($UpgradeManifest) {
    # Pin the deployed pilot. Only the version and task pane UI may change.
    $locked['manifest.xml'] = 'F321A3906760483BA3B97A654B458148D1D185503A6C854448E376660BF95D68'
    $sources['manifest.xml'] = "$public\manifest.xml"
    $action += ', upgrading the hosted manifest to 1.0.1.0'
}
$payload = @{}
$hashes = @{}
foreach ($file in $sources.Keys) {
    $hashes[$file] = (Get-FileHash -LiteralPath $sources[$file]).Hash
    $payload[$file] = [IO.File]::ReadAllBytes($sources[$file])
}
if ($UpgradeManifest) {
    $template = [IO.File]::ReadAllText("$PSScriptRoot\..\..\apps\server\src\addin\manifest.xml")
    $rendered = $template.Replace('{{origin}}','https://outlook.hgmann.local').Replace('{{host}}','outlook.hgmann.local').Replace('{{clientId}}',$Client.ToString())
    $staged = [Text.Encoding]::UTF8.GetString($payload['manifest.xml'])
    if ($manifest.OfficeApp.Version -ne '1.0.1.0' -or
        $staged.Replace("`r`n","`n") -cne $rendered.Replace("`r`n","`n")) {
        throw 'Only the HAGEMANN pilot manifest 1.0.1.0 from the project template can be installed.'
    }
}
if (!$PSCmdlet.ShouldProcess('WIN-ABRA', $action)) { return }

# One remote operation keeps the publication mutex through preparation, restart and recovery.
Invoke-Command -ComputerName WIN-ABRA -Authentication Kerberos -ArgumentList $Client.ToString(),$locked,$payload,$hashes,$probeId,$RefreshFormsProbe.IsPresent -ScriptBlock {
    param($appId,$fixedFiles,$bytes,$expected,$formsId,$refresh)
    $ErrorActionPreference = 'Stop'
    if ($env:COMPUTERNAME -ne 'WIN-ABRA') { throw 'Unexpected backend' }
    $root = 'C:\ProgramData\HagemannOutlookPilot'
    $service = 'HagemannOutlookPilot'
    $currentPath = (Get-CimInstance Win32_Service -Filter "Name='$service'").PathName.Trim('"')
    $suffix = if ($currentPath -eq "$root\app\$service-v3.exe") { '-v3' } else { '' }
    $exe = "$service$suffix.exe"
    $dist = "$root\app\service\apps\server\dist"
    $targets = @{
        'runtime.js' = "$dist\public\addin\runtime.js"
        'runtime.html' = "$dist\public\addin\runtime.html"
        'server.mjs' = "$dist\server.mjs"
        'OutlookPilotService.cs' = "$root\OutlookPilotService$suffix.cs"
        $exe = "$root\app\$exe"
    }
    $nextManifest = $fixedFiles['manifest.xml']
    $pf = 'false'
    if ($formsId) { $pf = 'true' }
    if ($formsId -and !$refresh) {
        $targets['pilot.env'] = "$root\app\pilot.env"
        $previousConfig = (Get-FileHash -LiteralPath $targets['pilot.env']).Hash
        $lines = [IO.File]::ReadAllLines($targets['pilot.env'])
        if (($lines -match '^\s*(export\s+)?ADDIN_PROBE_OID\s*=') -or
            ($lines -contains "ADDIN_PILOT_OID=$formsId")) { throw 'Unexpected existing probe or pilot identity.' }
        # Prepare the single configuration addition on WIN-ABRA. Do not copy
        # settings to the deployment workstation or change any other bytes.
        $bytes['pilot.env'] = [byte[]]([IO.File]::ReadAllBytes($targets['pilot.env']) +
            [Text.Encoding]::ASCII.GetBytes("`r`nADDIN_PROBE_OID=$formsId`r`n"))
        $stream = [IO.MemoryStream]::new($bytes['pilot.env'])
        try { $expected['pilot.env'] = (Get-FileHash -InputStream $stream).Hash }
        finally { $stream.Dispose() }
    }
    if ($expected.ContainsKey('manifest.xml')) {
        $targets['manifest.xml'] = "$dist\public\manifest.xml"
        $nextManifest = $expected['manifest.xml']
    }
    function Assert-PilotConfiguration($manifestHash = $fixedFiles['manifest.xml'], $installed = $false) {
        $svc = Get-CimInstance Win32_Service -Filter "Name='$service'"
        if ($svc.State -ne 'Running' -or $svc.PathName.Trim('"') -ne $targets[$exe] -or
            $svc.StartName -ne 'NT AUTHORITY\LocalService') { throw 'Unexpected pilot service' }
        $lines = [IO.File]::ReadAllLines("$root\app\pilot.env")
        if ($formsId -and !$refresh -and !$installed -and (Get-FileHash -LiteralPath $targets['pilot.env']).Hash -ne $previousConfig) {
            throw 'Pilot configuration changed concurrently.'
        }
        if ($formsId -and ($lines -match '^\s*(export\s+)?PF_FORMS_EXCHANGE_CLEARED\s*=' | Where-Object { $_ -cne 'PF_FORMS_EXCHANGE_CLEARED=false' })) {
            throw 'Forms PF must still be disabled during observation.'
        }
        $entries = @("ADDIN_CLIENT_ID=$appId","PF_EXCHANGE_CLEARED=$pf")
        if ($formsId -and ($installed -or $refresh)) { $entries += "ADDIN_PROBE_OID=$formsId" }
        foreach ($entry in $entries) {
            $key = $entry.Split('=')[0]
            $matchesForKey = @($lines -match "^\s*(export\s+)?$key\s*=")
            if ($matchesForKey.Count -ne 1 -or $matchesForKey[0] -cne $entry) { throw 'Unexpected pilot configuration' }
        }
        if ((Get-FileHash -LiteralPath "$dist\public\manifest.xml").Hash -ne $manifestHash) {
            throw 'Unexpected deployed manifest. Check the version and upgrade switch.'
        }
        foreach ($item in 'addin\icon.bmp','.well-known\microsoft-officeaddins-allowed.json') {
            if ((Get-FileHash -LiteralPath "$dist\public\$item").Hash -ne $fixedFiles[$item]) {
                throw "Pilot artifact differs: $item"
            }
        }
        $sid = [Security.Principal.NTAccount]::new('NT SERVICE',$service).Translate([Security.Principal.SecurityIdentifier])
        $rx = [Security.AccessControl.FileSystemRights]::ReadAndExecute
        $rules = (Get-Acl -LiteralPath $targets[$exe]).GetAccessRules($true,$true,[Security.Principal.SecurityIdentifier])
        if (!($rules | Where-Object { $_.IdentityReference -eq $sid -and $_.AccessControlType -eq 'Allow' -and
                    ($_.FileSystemRights -band $rx) -eq $rx })) { throw 'Missing pilot service RX on executable' }
    }
    function Set-PilotFiles($folder,$checksums) {
        if ((Get-Service $service).Status -ne 'Stopped') { throw 'Service is not stopped' }
        foreach ($file in $targets.Keys) {
            $target = $targets[$file]
            $source = "$folder\$file"
            if ((Get-FileHash -LiteralPath $source).Hash -ne $checksums[$file]) { throw "Invalid source: $file" }
            # Truncate the existing file in place, retaining its security descriptor.
            [IO.File]::WriteAllBytes($target,[IO.File]::ReadAllBytes($source))
            if ((Get-FileHash -LiteralPath $target).Hash -ne $checksums[$file] -or
                (Get-Acl -LiteralPath $target).Sddl -ne $acls[$file]) { throw "Hash or ACL mismatch: $file" }
        }
    }
    $mutex = [Threading.Mutex]::new($false, 'Global\HagemannOutlookPilotPublish')
    if (!$mutex.WaitOne(0)) { $mutex.Dispose(); throw 'Another publication is running' }
    try {
        Assert-PilotConfiguration
        $tag = [DateTime]::UtcNow.ToString('yyyyMMddTHHmmssZ') + '-' + [guid]::NewGuid().ToString('N')
        $release = "$root\runtime-$tag"
        $backup = "$release\before"
        $incoming = "$release\after"
        $null = New-Item -ItemType Directory -Path $release,$backup,$incoming
        $original = @{}
        $acls = @{}
        foreach ($file in $targets.Keys) {
            $current = $targets[$file]
            if ((Get-Item -LiteralPath $current).Attributes -band [IO.FileAttributes]::ReparsePoint) {
                throw "Unexpected link: $file"
            }
            $acls[$file] = (Get-Acl -LiteralPath $current).Sddl
            $original[$file] = (Get-FileHash -LiteralPath $current).Hash
            [IO.File]::Copy($current,"$backup\$file")
            if ((Get-FileHash -LiteralPath "$backup\$file").Hash -ne $original[$file]) { throw "Invalid backup: $file" }
            if ($file -ne $exe) {
                [IO.File]::WriteAllBytes("$incoming\$file",$bytes[$file])
                if ((Get-FileHash -LiteralPath "$incoming\$file").Hash -ne $expected[$file]) { throw "Transfer failed: $file" }
            }
        }
        if ($expected.ContainsKey('manifest.xml')) {
            # Compare the rest of the XML against the pinned original, including SSO,
            # permissions, launch events and runtime URLs, even if the template evolves.
            [xml]$before = [IO.File]::ReadAllText("$backup\manifest.xml")
            [xml]$after = [IO.File]::ReadAllText("$incoming\manifest.xml")
            $after.OfficeApp.Version = '1.0.0.0'
            $ui = '//*[local-name()="ExtensionPoint" and @*="MessageComposeCommandSurface"] | //bt:Images | //bt:ShortStrings | //bt:LongStrings'
            $ns = [Xml.XmlNamespaceManager]::new($after.NameTable)
            $ns.AddNamespace('bt','http://schemas.microsoft.com/office/officeappbasictypes/1.0')
            foreach ($node in @($after.SelectNodes($ui,$ns))) { $null = $node.ParentNode.RemoveChild($node) }
            if ($after.OuterXml -cne $before.OuterXml) { throw 'Unexpected changes outside the task pane UI' }
        }
        $candidate = "$root\app\$service-$tag.exe"
        & "$env:WINDIR\Microsoft.NET\Framework64\v4.0.30319\csc.exe" /nologo /target:exe "/out:$candidate" /reference:System.Net.Http.dll /reference:System.ServiceProcess.dll "$incoming\OutlookPilotService.cs"
        if ($LASTEXITCODE) { throw 'Pilot service compilation failed' }
        $expected[$exe] = (Get-FileHash -LiteralPath $candidate).Hash
        [IO.File]::Move($candidate,"$incoming\$exe")
        & 'C:\Program Files\nodejs\node.exe' --check "$incoming\server.mjs"
        if ($LASTEXITCODE) { throw 'Invalid server bundle' }
        Assert-PilotConfiguration
        Write-Output "Pilot runtime backup: $backup"
        Stop-Service $service -Confirm:$false
        try {
            Set-PilotFiles $incoming $expected
            Start-Service $service
            Assert-PilotConfiguration $nextManifest $true
            $probe = @'
const https = require('node:https');
const req = https.get('https://win-abra.hgmann.local:3187/pilot-counters', {family:4}, res => {
    if (res.statusCode !== 200 || res.socket.remoteAddress !== '192.168.1.112') throw Error('Wrong endpoint');
    if (process.argv[1] === 'probe' && ['auto','manual'].some(name =>
        !/^\d+$/.test(res.headers['x-hagemann-probe-' + name] ?? ''))) throw Error('Probe counters unavailable');
    let text = '';
    res.on('data', chunk => text += chunk);
    res.on('end', () => {
        if (!/ applied-new=\d+ applied-reply=\d+ event-unauthorized=\d+/.test(text)) throw Error('Unexpected adapter');
    });
});
req.setTimeout(5000, () => req.destroy(new Error('Timeout')));
'@
            $check = if ($formsId) { 'probe' } else { 'pilot' }
            & 'C:\Program Files\nodejs\node.exe' --use-system-ca -e $probe $check
            if ($LASTEXITCODE) { throw 'Pilot readiness check failed' }
        } catch {
            $reason = $_
            if ((Get-Service $service).Status -ne 'Stopped') { Stop-Service $service -Confirm:$false }
            Set-PilotFiles $backup $original
            Start-Service $service
            Assert-PilotConfiguration
            Write-Warning 'Previous pilot runtime restored and started.'
            throw $reason
        }
        Get-Service $service | Select-Object Name,Status
    } finally { $mutex.ReleaseMutex(); $mutex.Dispose() }
}
