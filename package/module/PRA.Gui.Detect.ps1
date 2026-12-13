# What this computer can do: the lights of the Setup page (PowerShell, cloud modules, Microsoft 365, sign-in, snapshot, journal, protection, Exchange) and the role
# that follows (Collect, cloud actions, both or nothing). Nothing is imported, connected or changed here. Dot-sourced by PRA.Gui.psm1.

$script:GuiM365Hosts = @('login.microsoftonline.com', 'outlook.office365.com')
$script:GuiNetLight = 'Microsoft 365 reachable'
$script:GuiExchangeLight = 'Exchange reachable'
$script:GuiNetHttp = $null
$script:GuiModuleCache = $null

function Get-PcmGuiInstalledModule {
    <# The installed cloud modules as objects with a Name and a Version, without importing them. The list is kept until -Refresh. #>
    param([switch]$Refresh)
    if (-not $Refresh -and $null -ne $script:GuiModuleCache) { return $script:GuiModuleCache }
    $names = @('Microsoft.Graph.Authentication', 'ExchangeOnlineManagement')
    $found = [Collections.Generic.List[object]]::new()
    foreach ($module in @(Get-Module -ListAvailable -Name $names -SkipEditionCheck -ErrorAction SilentlyContinue)) { $found.Add([pscustomobject]@{ Name = [string]$module.Name; Version = [version]$module.Version; ModuleBase = [string]$module.ModuleBase }) }
    $script:GuiModuleCache = $found.ToArray()
    return $script:GuiModuleCache
}

function Find-PcmGuiCertificate {
    <# The certificate of a thumbprint in the stores of the account and of the computer (any letter case): Certificate and Store, or $null. #>
    param([string]$Thumbprint)
    $wanted = ([string]$Thumbprint -replace '[^0-9A-Za-z]', '')
    if (-not $wanted) { return $null }
    foreach ($location in @('CurrentUser', 'LocalMachine')) {
        foreach ($certificate in @(Get-ChildItem -LiteralPath ('Cert:\{0}\My' -f $location) -ErrorAction SilentlyContinue)) {
            if ([string]::Equals([string]$certificate.Thumbprint, $wanted, [StringComparison]::OrdinalIgnoreCase)) { return [pscustomobject]@{ Certificate = $certificate; Store = $location } }
        }
    }
    return $null
}

function Get-PcmGuiSignInLight {
    <# The light of the sign-in: the certificate (store, expiry, private key, host topology) or the interactive sign-in. Returns Status, Name, Detail and Ok. #>
    param([string]$SignIn = 'Certificate', [string]$Thumbprint = '', [string]$AppId = '', [string]$Tenant = '', [object]$Find, [AllowNull()][object]$PartOfDomain = $null, [bool]$AcceptedHostTopology = $false, [bool]$DisableWam = $false, [bool]$DisableWamInvalid = $false, [bool]$UseSubprocess = $false)
    if ([string]::Equals($SignIn, 'Interactive', [StringComparison]::OrdinalIgnoreCase)) {
        if ($UseSubprocess -and -not (Test-PcmExoChildInteractiveSupported)) { $refusal = Get-PcmExoChildInteractiveRefusal; return @{ Name = 'Sign-in: interactive'; Status = 'Fail'; Ok = $false; Detail = ($refusal.Message + ' ' + ($refusal.NextSteps -join ' ')) } }
        $build = [Environment]::OSVersion.Version.Build
        if ($build -lt 17763) { return @{ Name = 'Sign-in: interactive'; Status = 'Fail'; Ok = $false; Detail = 'The Windows account broker needs Windows 10 version 1809 or later.' } }
        if (-not $Tenant) { return @{ Name = 'Sign-in: interactive'; Status = 'Fail'; Ok = $false; Detail = 'An interactive sign-in needs the Tenant ID (Settings for this run, or Cloud.TenantId in the configuration).' } }
        if ($DisableWamInvalid) { return @{ Name = 'Sign-in: interactive'; Status = 'Fail'; Ok = $false; Detail = 'Exo.DisableWAM in the configuration must be $true or $false: the interactive sign-in stops with this value. Correct it in the configuration file.' } }
        if ($DisableWam) { return @{ Name = 'Sign-in: interactive'; Status = 'Warn'; Ok = $true; Detail = 'The configuration disables the Windows account broker (Exo.DisableWAM) for Exchange Online and Microsoft Graph: the sign-in opens in your browser when the run starts. Sign in with an administrator account; the run waits for you.' } }
        return @{ Name = 'Sign-in: interactive'; Status = 'Ok'; Ok = $true; Detail = 'A Microsoft sign-in window opens when the run starts. Sign in with an administrator account; the run waits for you.' }
    }
    $name = 'Sign-in: certificate'
    if (-not $Thumbprint -or -not $AppId) { return @{ Name = $name; Status = 'Fail'; Ok = $false; Detail = 'The application ID and the certificate thumbprint are not both set (Settings for this run, or Cloud in the configuration).' } }
    $short = if ($Thumbprint.Length -gt 12) { $Thumbprint.Substring(0, 6) + '...' + $Thumbprint.Substring($Thumbprint.Length - 4) } else { $Thumbprint }
    $result = if ($null -ne $Find) { $Find } else { Find-PcmGuiCertificate -Thumbprint $Thumbprint }
    if (-not $result) { return @{ Name = $name; Status = 'Fail'; Ok = $false; Detail = ('The certificate {0} is not installed on this computer (Cert:\CurrentUser\My or Cert:\LocalMachine\My).' -f $short) } }
    $certificate = $result.Certificate
    $subject = [string]$certificate.Subject
    if ($certificate.NotAfter -lt [datetime]::Now) { return @{ Name = $name; Status = 'Fail'; Ok = $false; Detail = ('The certificate {0} ({1}) expired on {2}.' -f $short, $subject, $certificate.NotAfter.ToString('yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture)) } }
    if (-not $certificate.HasPrivateKey) { return @{ Name = $name; Status = 'Fail'; Ok = $false; Detail = ('The certificate {0} has no private key on this computer.' -f $short) } }
    $days = [int][Math]::Floor(($certificate.NotAfter - [datetime]::Now).TotalDays)
    $status = if ($days -le 30) { 'Warn' } else { 'Ok' }
    $detail = 'Certificate found ({0}), expires {1} ({2} days left), private key readable.' -f $subject, $certificate.NotAfter.ToString('yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture), $days
    $joined = if ($null -ne $PartOfDomain) {
        [bool]$PartOfDomain
    } elseif ($null -ne $Find) {
        $false
    } else {
        try { [bool](Get-CimInstance -ClassName Win32_ComputerSystem -ErrorAction Stop).PartOfDomain } catch { $false }
    }
    if ($joined -and -not $AcceptedHostTopology) {
        $status = 'Warn'
        $detail += ' This computer is domain-joined while holding the cloud application certificate: two separate hosts (domain-joined Collect host and non-domain-joined cloud admin server) are recommended (set Security.AcceptedHostTopology = $true to silence).'
    }
    return @{ Name = $name; Status = $status; Ok = $true; Detail = $detail }
}

$script:GuiExposureCache = $null
$script:GuiProtectionGuide = 'Read more in the Administrator guide, section 7 (Collect), "Protect the snapshot", and in the user guide, "Protect the snapshot".'

function Get-PcmGuiFolderExposure {
    <# The folder exposure that the engine computes (Get-PcmFolderExposure), read only. The answer is kept for a minute, or until -Refresh. #>
    param([Parameter(Mandatory)][string]$Root, [Parameter(Mandatory)][hashtable]$Config, [switch]$Refresh)
    $key = '{0}|{1}' -f $Root, [string](Get-PcmValue $Config '_Path' '')
    $cache = $script:GuiExposureCache
    if (-not $Refresh -and $cache -and [string]::Equals([string]$cache.Key, $key, [StringComparison]::OrdinalIgnoreCase) -and ([datetime]::UtcNow - $cache.At).TotalSeconds -lt 60) { return $cache.Answer }
    $answer = Get-PcmFolderExposure -Root $Root -Config $Config
    $script:GuiExposureCache = @{ Key = $key; At = [datetime]::UtcNow; Answer = $answer }
    return $answer
}

function Format-PcmGuiExposureFinding {
    <# One exposed location as text: its role and path, then the accounts by SID, with the display name when there is one. #>
    param([Parameter(Mandatory)]$Finding)
    $who = @(for ($i = 0; $i -lt @($Finding.Sids).Count; $i++) { '*' + $Finding.Sids[$i] + $(if (@($Finding.Names).Count -gt $i -and $Finding.Names[$i]) { ' (' + $Finding.Names[$i] + ')' } else { '' }) }) -join ', '
    return ('{0} {1}: {2}' -f $Finding.Role, $Finding.Path, $who)
}

function Get-PcmGuiProtectionLight {
    <#
        The light of the optional protections of the configuration in use, read only: encryption at rest (Storage.Protect), snapshot authentication (Snapshot.Authenticate), journal seal
        (Journal.Seal), Security.RequireProtectedFolders and the folder permissions the engine computes. Only the presence of a key file or of a certificate is looked at, never its content.
        Ok when what is on is usable, Info when everything optional is off, Warn when a protection is on without its key or certificate (or folders are exposed while the protection is not
        required, or the detection failed), Fail only when RequireProtectedFolders is on and the folders are exposed. Returns Name, Status, Ok and Detail; never throws.
        -Exposure, -FindCertificate (thumbprint to Certificate and Store) are for tests and pictures.
    #>
    param([AllowNull()][object]$Config, [string]$Root = '', [AllowNull()][object]$Exposure = $null, [scriptblock]$FindCertificate, [switch]$Refresh)
    $name = 'Protection'
    try {
        $lines = [Collections.Generic.List[string]]::new()
        $problems = 0
        $on = 0
        $find = $FindCertificate
        $short = { param([string]$Thumbprint) $clean = ($Thumbprint -replace '\s', '').ToUpperInvariant(); if ($clean.Length -gt 12) { $clean.Substring(0, 6) + '...' + $clean.Substring($clean.Length - 4) } else { $clean } }
        $checkFile = {
            param([string]$Label, [string]$Path)
            if (-not $Path) { return @{ Ok = $false; Text = ('{0} is not set' -f $Label) } }
            $exists = $false
            try { $exists = [IO.File]::Exists($Path) } catch { $null = $_ }
            if ($exists) { return @{ Ok = $true; Text = ('{0} found ({1})' -f $Label, $Path) } }
            return @{ Ok = $false; Text = ('{0} not found ({1})' -f $Label, $Path) }
        }
        $checkCertificate = {
            param([string]$Label, [string]$Thumbprint, [bool]$NeedKey)
            if (-not $Thumbprint) { return @{ Ok = $false; Text = ('{0} is not set' -f $Label) } }
            $found = if ($find) { & $find $Thumbprint } else { Find-PcmGuiCertificate -Thumbprint $Thumbprint }
            if (-not $found) { return @{ Ok = $false; Text = ('{0} {1} not found in Cert:\CurrentUser\My or Cert:\LocalMachine\My' -f $Label, (& $short $Thumbprint)) } }
            if ($NeedKey) {
                if (-not [bool]$found.Certificate.HasPrivateKey) { return @{ Ok = $false; Text = ('{0} {1} found without its private key' -f $Label, (& $short $Thumbprint)) } }
                return @{ Ok = $true; Text = ('{0} {1} found with its private key' -f $Label, (& $short $Thumbprint)) }
            }
            return @{ Ok = $true; Text = ('{0} {1} found (its private key stays offline)' -f $Label, (& $short $Thumbprint)) }
        }

        $storage = Get-PcmValue $Config 'Storage' @{}
        $mode = ([string](Get-PcmValue $storage 'Protect' 'Off')).Trim()
        if (-not $mode -or [string]::Equals($mode, 'Off', [StringComparison]::OrdinalIgnoreCase)) {
            $lines.Add('Encryption at rest (Storage.Protect): off.')
        } elseif ([string]::Equals($mode, 'KeyFile', [StringComparison]::OrdinalIgnoreCase)) {
            $on++
            $primary = & $checkFile 'primary key file' ([string](Get-PcmValue $storage 'KeyFile' ''))
            $recovery = & $checkFile 'recovery key file' ([string](Get-PcmValue $storage 'RecoveryKeyFile' ''))
            $bad = -not ($primary.Ok -and $recovery.Ok)
            if ($bad) { $problems++ }
            $lines.Add(('Encryption at rest (Storage.Protect = KeyFile): {0}; {1}.{2}' -f $primary.Text, $recovery.Text, $(if ($bad) { ' Needs attention.' } else { '' })))
        } elseif ([string]::Equals($mode, 'Certificate', [StringComparison]::OrdinalIgnoreCase)) {
            $on++
            $primary = & $checkCertificate 'primary certificate' ([string](Get-PcmValue $storage 'CertificateThumbprint' '')) $true
            $recovery = & $checkCertificate 'recovery certificate' ([string](Get-PcmValue $storage 'RecoveryCertificateThumbprint' '')) $false
            $bad = -not ($primary.Ok -and $recovery.Ok)
            if ($bad) { $problems++ }
            $lines.Add(('Encryption at rest (Storage.Protect = Certificate): {0}; {1}.{2}' -f $primary.Text, $recovery.Text, $(if ($bad) { ' Needs attention.' } else { '' })))
        } else {
            $on++; $problems++
            $lines.Add(('Encryption at rest (Storage.Protect): the value "{0}" is not Off, KeyFile or Certificate. Needs attention.' -f $mode))
        }

        $snapshot = Get-PcmValue $Config 'Snapshot' @{}
        $authenticate = [bool](Get-PcmValue $snapshot 'Authenticate' $false)
        $authRequired = [bool](Get-PcmValue $snapshot 'RequireAuthentication' $false)
        if ($authenticate -or $authRequired) {
            $on++
            $key = & $checkFile 'key file' ([string](Get-PcmValue $snapshot 'KeyFile' ''))
            if (-not $key.Ok) { $problems++ }
            $lines.Add(('Snapshot authentication (Snapshot.Authenticate): on{0}; {1}.{2}' -f $(if ($authRequired) { ', required' } else { '' }), $key.Text, $(if (-not $key.Ok) { ' Needs attention.' } else { '' })))
        } else { $lines.Add('Snapshot authentication (Snapshot.Authenticate): off.') }

        $journal = Get-PcmValue $Config 'Journal' @{}
        $seal = [bool](Get-PcmValue $journal 'Seal' $false)
        $sealRequired = [bool](Get-PcmValue $journal 'RequireSeal' $false)
        if ($seal -or $sealRequired) {
            $on++
            $key = & $checkFile 'key file' ([string](Get-PcmValue $journal 'KeyFile' ''))
            if (-not $key.Ok) { $problems++ }
            $lines.Add(('Journal seal (Journal.Seal): on{0}; {1}.{2}' -f $(if ($sealRequired) { ', required' } else { '' }), $key.Text, $(if (-not $key.Ok) { ' Needs attention.' } else { '' })))
        } else { $lines.Add('Journal seal (Journal.Seal): off.') }

        $require = [bool](Get-PcmValue (Get-PcmValue $Config 'Security' @{}) 'RequireProtectedFolders' $false)
        if ($require) { $on++ }
        $requireText = if ($require) { 'on' } else { 'off' }
        $exposureError = ''
        if ($null -eq $Exposure) {
            try {
                if (-not $Root) { throw 'the tool folder is not known' }
                $Exposure = Get-PcmGuiFolderExposure -Root $Root -Config $Config -Refresh:$Refresh
            } catch { $exposureError = $_.Exception.Message }
        }
        $blocking = 0; $fix = ''
        if ($exposureError) {
            $problems++
            $lines.Add(('Folder permissions (Security.RequireProtectedFolders: {0}): could not be read ({1}). Needs attention.' -f $requireText, $exposureError))
        } else {
            $blockingFindings = @($Exposure.Blocking)
            $blocking = $blockingFindings.Count
            $others = @($Exposure.Findings).Count - $blocking
            $notAssessed = @($Exposure.NotAssessed).Count
            $extra = ''
            if ($others -gt 0) { $extra += (' {0} PowerShell or module location(s) are warned about in the log of a run only.' -f $others) }
            if ($notAssessed -gt 0) { $extra += (' {0} location(s) cannot be assessed from here (network share or unreadable permissions).' -f $notAssessed) }
            if ($blocking -eq 0) {
                $lines.Add(('Folder permissions (Security.RequireProtectedFolders: {0}): no location of the tool or of its data is exposed.{1}' -f $requireText, $extra))
            } else {
                $shown = @($blockingFindings | Select-Object -First 3 | ForEach-Object { Format-PcmGuiExposureFinding $_ }) -join '; '
                if ($blocking -gt 3) { $shown += ('; and {0} more' -f ($blocking - 3)) }
                $fix = [string]$blockingFindings[0].Fix
                if (-not $require) { $problems++ }
                $lines.Add(('Folder permissions (Security.RequireProtectedFolders: {0}): {1} location(s) of the tool or of its data are exposed: {2}.{3}{4}' -f $requireText, $blocking, $shown, $extra, $(if ($require) { ' An Apply would stop.' } else { ' Needs attention.' })))
                if ($fix) { $lines.Add(('To remove these rights, for example: {0}' -f $fix)) }
            }
        }

        if ($require -and $blocking -gt 0) { $status = 'Fail'; $headline = 'Security.RequireProtectedFolders is on and the folders are exposed: an Apply would stop.' }
        elseif ($problems -gt 0) { $status = 'Warn'; $headline = 'A protection needs attention.' }
        elseif ($on -gt 0) { $status = 'Ok'; $headline = 'The protections that are on are usable.' }
        else { $status = 'Info'; $headline = 'Optional protections are off.' }
        return @{ Name = $name; Status = $status; Ok = ($status -ne 'Fail'); Detail = ($headline + "`n" + ($lines -join "`n") + "`n" + $script:GuiProtectionGuide) }
    } catch {
        return @{ Name = $name; Status = 'Warn'; Ok = $true; Detail = ('The protections could not be read: {0}' -f $_.Exception.Message) + "`n" + $script:GuiProtectionGuide }
    }
}

function Get-PcmGuiPrerequisite {
    <#
    .SYNOPSIS
        What this computer can do, from what is installed here: the lights of the Setup page and the capabilities behind them. Microsoft 365 and Exchange are not tested here (the window
        does it in the background, with Add-PcmGuiProbeLight).
    .PARAMETER Request
        MinExoVersion, AcceptedModuleHash, DisableWam, DisableWamInvalid, SignIn, Thumbprint, AppId, Tenant, ExchangeServer, Snapshot (Path, Exists, Id, Taken, AgeHours, MaxAgeDays, Error), Journal (Path, Exists, Batches, Error), Protection (Config, Root, and for the tests Exposure, FindCertificate),
        Refresh, and for the tests Edition, Version, Pwsh (the engine of the actions: Ok, Path, Version), Certificate, Modules, Task.
    .OUTPUTS
        Lights (Name, Status Ok/Warn/Fail/NA/Info, Detail), CanCollect (PowerShell 7.6 and Exchange.Server set), CanCloudBase (everything but Microsoft 365).
    #>
    [CmdletBinding()]
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSReviewUnusedParameter', 'Request', Justification = 'Read by the scriptblock that follows.')]
    param([hashtable]$Request = @{})
    $get = { param($Name, $Default) if ($Request.ContainsKey($Name) -and $null -ne $Request[$Name]) { $Request[$Name] } else { $Default } }
    $edition = [string](& $get 'Edition' $PSVersionTable.PSEdition)
    $version = [version](& $get 'Version' $PSVersionTable.PSVersion)
    $lights = [Collections.Generic.List[object]]::new()
    $light = { param($Name, $Status, $Detail) $lights.Add([ordered]@{ Name = $Name; Status = $Status; Detail = $Detail }) }
    $exchangeServer = ([string](& $get 'ExchangeServer' '')).Trim()
    $coreOk = ($edition -eq 'Core') -and ($version -ge [version]'7.6')
    $snapshot = & $get 'Snapshot' $null
    $journal = & $get 'Journal' $null
    $refresh = [bool](& $get 'Refresh' $false)

    if ($coreOk) { & $light 'PowerShell 7.6' 'Ok' ('PowerShell {0}. Every action and this console need 7.6 or later.' -f $version) }
    else { & $light 'PowerShell 7.6' 'Fail' ('PowerShell {0} found; every action needs PowerShell 7.6 or later (winget install Microsoft.PowerShell).' -f $version) }

    $modules = & $get 'Modules' $null
    if ($null -eq $modules) { $modules = Get-PcmGuiInstalledModule -Refresh:$refresh }
    $minExo = [string](& $get 'MinExoVersion' '3.10.1')
    $report = Get-PcmCloudModuleReport -MinExo $minExo -Available @($modules) -Loaded @() -AcceptedHash @(& $get 'AcceptedModuleHash' @())
    $modulesOk = [bool]$report.Graph.Ok -and [bool]$report.Exo.Ok
    if ($modulesOk) { & $light 'Cloud modules' 'Ok' ('Microsoft.Graph.Authentication {0}, ExchangeOnlineManagement {1}.' -f $report.Graph.Version, $report.Exo.Version) }
    else { & $light 'Cloud modules' 'Fail' (@($report.Messages) -join ' ') }
    $signLight = Get-PcmGuiSignInLight -SignIn ([string](& $get 'SignIn' 'Certificate')) -Thumbprint ([string](& $get 'Thumbprint' '')) -AppId ([string](& $get 'AppId' '')) -Tenant ([string](& $get 'Tenant' '')) -Find (& $get 'Certificate' $null) -PartOfDomain (& $get 'PartOfDomain' $null) -AcceptedHostTopology ([bool](& $get 'AcceptedHostTopology' $false)) -DisableWam ([bool](& $get 'DisableWam' $false)) -DisableWamInvalid ([bool](& $get 'DisableWamInvalid' $false)) -UseSubprocess ([bool](& $get 'UseSubprocess' $false))
    & $light $signLight.Name $signLight.Status $signLight.Detail
    $cloudBase = $coreOk -and $modulesOk -and [bool]$signLight.Ok

    if ($snapshot) {
        if ($snapshot.Error) { & $light 'Snapshot' 'Fail' ('{0} cannot be read: {1}' -f $snapshot.Path, $snapshot.Error) }
        elseif (-not $snapshot.Exists) { & $light 'Snapshot' 'Fail' ('{0} not found. Run Collect, or copy the database written by a Collect here.' -f $snapshot.Path) }
        elseif (-not $snapshot.Id) { & $light 'Snapshot' 'Fail' ('{0} found, but it holds no complete snapshot: run a Collect.' -f $snapshot.Path) }
        else {
            $age = [double]$snapshot.AgeHours
            $ageText = if ($age -lt 48) { '{0:0} h ago' -f $age } else { '{0:0} days ago' -f [Math]::Floor($age / 24) }
            $limit = [int]$snapshot.MaxAgeDays
            $tooOld = ($age / 24) -gt $limit
            $detail = '{0} found. Latest complete snapshot #{1}, taken {2} ({3}, the maximum age is {4} day{5}).' -f $snapshot.Path, $snapshot.Id, $snapshot.Taken, $ageText, $limit, $(if ($limit -eq 1) { '' } else { 's' })
            $integrity = [string](Get-PcmValue $snapshot 'Integrity' '')
            $status = if ($tooOld) { 'Warn' } else { 'Ok' }
            switch ($integrity) {
                'Verified' { $detail += ' Verified: it matches its .sha256 written by Collect.' }
                'Not verifiable' { $detail += ' It has no .sha256 beside it: the tool cannot prove it is the file written by Collect.'; $status = 'Warn' }
                'Changed' { $detail = ('{0} was changed after its last Collect: it does not match the .sha256 written by Collect (or that file is unreadable). Restore the snapshot file from your external backup; the copy in the backup folder has its own .sha256.' -f $snapshot.Path); $status = 'Fail' }
            }
            & $light 'Snapshot' $status $detail
        }
    }
    if ($journal) {
        if ($journal.Error) { & $light 'Journal' 'Fail' ('{0} cannot be read: {1}' -f $journal.Path, $journal.Error) }
        elseif (-not $journal.Exists) { & $light 'Journal' 'Ok' ('{0} does not exist yet: the first Convert creates it.' -f $journal.Path) }
        else { & $light 'Journal' 'Ok' ('{0} found. {1}.' -f $journal.Path, $(if ([int]$journal.Batches -eq 1) { '1 batch recorded' } else { '{0} batches recorded' -f [int]$journal.Batches })) }
    }
    $protection = & $get 'Protection' $null
    if ($protection) {
        $protectionLight = Get-PcmGuiProtectionLight -Config (Get-PcmValue $protection 'Config' $null) -Root ([string](Get-PcmValue $protection 'Root' '')) -Exposure (Get-PcmValue $protection 'Exposure' $null) -FindCertificate (Get-PcmValue $protection 'FindCertificate' $null) -Refresh:$refresh
        & $light $protectionLight.Name $protectionLight.Status $protectionLight.Detail
    }
    $task = & $get 'Task' $null
    if ($null -eq $task) { $task = Get-PcmGuiCollectTask -Refresh:$refresh }
    if ($task -and $task.Found) {
        $taskStatus = 'Ok'
        $taskDetail = [string]$task.Text
        $taskVer = Get-PcmValue $task 'EngineVersion' $null
        if ($taskVer) {
            try {
                if ([version]$taskVer -lt [version]'7.6') {
                    $taskStatus = 'Fail'
                    $taskDetail += (' Task engine is PowerShell {0} (below 7.6): re-register the task on PowerShell 7.6+ or upgrade that pwsh.exe in place.' -f $taskVer)
                }
            } catch { $null = $_ }
        }
        $taskCode = Get-PcmValue $task 'LastTaskResult' $null
        if ($taskStatus -eq 'Ok' -and $null -ne $taskCode -and [int]$taskCode -ne 0) {
            $taskStatus = 'Warn'
        }
        & $light 'Daily Collect' $taskStatus $taskDetail
    }
    else { & $light 'Daily Collect' 'Info' 'No scheduled task of Collect found on this computer. Run Collect often (every day is best): after the disaster nothing on-premises can be read.' }
    return [pscustomobject]@{ Lights = $lights.ToArray(); CanCollect = ($coreOk -and [bool]$exchangeServer); CanCloudEngine = $coreOk; CanCloudBase = $cloudBase; ExchangeServer = $exchangeServer; Net = ''; Role = 'None' }
}

$script:GuiTaskCache = $null

function Get-PcmGuiCollectTask {
    <# The scheduled task that runs Collect (best effort): Found, Text, EngineVersion and LastTaskResult. Listing the tasks of the computer takes a while: the answer is kept for a minute, or until -Refresh. #>
    param([switch]$Refresh)
    if (-not $Refresh -and $script:GuiTaskCache -and ([datetime]::UtcNow - $script:GuiTaskCache.At).TotalSeconds -lt 60) { return $script:GuiTaskCache.Answer }
    $answer = Find-PcmGuiCollectTask
    $script:GuiTaskCache = @{ At = [datetime]::UtcNow; Answer = $answer }
    return $answer
}

function Find-PcmGuiCollectTask {
    $none = [pscustomobject]@{ Found = $false; Text = ''; Execute = ''; EngineVersion = $null; LastTaskResult = $null }
    if (-not (Get-Command Get-ScheduledTask -ErrorAction SilentlyContinue)) { return $none }
    try {
        $tasks = @(Get-ScheduledTask -ErrorAction Stop | Where-Object { @($_.Actions | Where-Object { ([string]$_.Arguments).IndexOf('Invoke-PraCloudMailbox', [StringComparison]::OrdinalIgnoreCase) -ge 0 }).Count })
        if (-not $tasks.Count) { return $none }
        $firstAction = @($tasks[0].Actions) | Select-Object -First 1
        $execute = if ($firstAction) { ([string]$firstAction.Execute).Trim().Trim('"') } else { '' }
        $engineVersion = $null
        if ($execute -and [IO.File]::Exists($execute)) {
            try {
                $vi = [Diagnostics.FileVersionInfo]::GetVersionInfo($execute)
                foreach ($cand in @([string]$vi.ProductVersion, [string]$vi.FileVersion)) {
                    if ($cand -match '^(\d+\.\d+(?:\.\d+)?)') { $engineVersion = [version]$Matches[1]; break }
                }
            } catch { $null = $_ }
        }
        $info = Get-ScheduledTaskInfo -TaskName $tasks[0].TaskName -TaskPath $tasks[0].TaskPath -ErrorAction SilentlyContinue
        $lastCode = $null
        $last = ''
        if ($info -and $info.LastRunTime -and $info.LastRunTime.Year -gt 2000) {
            $lastCode = [int]$info.LastTaskResult
            $last = ' Last run {0}: {1}.' -f $info.LastRunTime.ToString('yyyy-MM-dd HH:mm', [Globalization.CultureInfo]::InvariantCulture), $(if ($lastCode -eq 0) { 'succeeded' } else { 'result code ' + $lastCode })
        }
        $engText = if ($engineVersion) { ' Engine PowerShell {0}.' -f $engineVersion } else { '' }
        return [pscustomobject]@{ Found = $true; Text = ('Scheduled task "{0}" found.{1}{2}' -f $tasks[0].TaskName, $engText, $last); Execute = $execute; EngineVersion = $engineVersion; LastTaskResult = $lastCode }
    } catch { return $none }
}

function Get-PcmGuiRole {
    <#
        The role of this computer from the detection and the state of the Microsoft 365 test (Checking, Ok, Partial, Fail or empty) and of the Exchange test (Checking, Ok, Fail or empty):
        Collect, Cloud, Both, Checking or None. A test that is not finished does not take a role away.
    #>
    param([Parameter(Mandatory)]$Detect, [string]$Net = '', [string]$Exchange = '')
    $cloud = [bool]$Detect.CanCloudBase -and [string]::Equals($Net, 'Ok', [StringComparison]::OrdinalIgnoreCase)
    $checking = [bool]$Detect.CanCloudBase -and [string]::Equals($Net, 'Checking', [StringComparison]::OrdinalIgnoreCase)
    $collect = [bool]$Detect.CanCollect -and -not [string]::Equals($Exchange, 'Fail', [StringComparison]::OrdinalIgnoreCase)
    if ($collect -and $cloud) { return 'Both' }
    if ($cloud) { return 'Cloud' }
    if ($collect) { return 'Collect' }
    if ($checking) { return 'Checking' }
    return 'None'
}

#region Microsoft 365 reachability
# The programs alone do not make a computer able to run the cloud actions: it must also reach Microsoft 365. The test is an HTTPS request (HEAD, port 443) to the sign-in endpoint and to the
# Exchange Online endpoint, through the default proxy of the system, which is what the Exchange Online and Graph modules use too. Any HTTP answer counts as reachable (the question is the road to
# Microsoft 365, not the answer). It is asynchronous: the window timer polls the tasks, so the window never waits. A test or a picture passes its own probe and no network is used.

function Start-PcmGuiHttpsProbe {
    <# The default probe: one HTTPS HEAD to the host through the default system proxy, as a task (nothing is awaited here). #>
    param([string]$HostName, [double]$Seconds = 3)
    if (-not $script:GuiNetHttp) {
        $handler = New-Object Net.Http.HttpClientHandler
        $handler.AllowAutoRedirect = $false
        $script:GuiNetHttp = New-Object Net.Http.HttpClient($handler, $true)
        $script:GuiNetHttp.Timeout = [timespan]::FromSeconds($Seconds)
    }
    $request = New-Object Net.Http.HttpRequestMessage([Net.Http.HttpMethod]::Head, ('https://{0}/' -f $HostName))
    return $script:GuiNetHttp.SendAsync($request, [Net.Http.HttpCompletionOption]::ResponseHeadersRead)
}

function Get-PcmGuiNetworkWhy {
    <# Why a request failed, in plain words when the cause is known (a blocked or refused connection, a name that is not found), then the technical message. #>
    param([Exception]$Exception)
    $raw = [string]$Exception.GetBaseException().Message
    $socket = $null; $cursor = $Exception
    while ($cursor -and -not $socket) { if ($cursor -is [Net.Sockets.SocketException]) { $socket = $cursor } else { $cursor = $cursor.InnerException } }
    if ($socket) {
        $code = [int]$socket.SocketErrorCode
        $plain = ''
        if ($code -eq 10013) { $plain = 'blocked on this computer (firewall, proxy or security software)' }
        elseif ($code -eq 10061) { $plain = 'refused by the network (firewall or proxy)' }
        elseif ($code -eq 11001 -or $code -eq 11004) { $plain = 'the name cannot be resolved (DNS)' }
        elseif ($code -eq 10060) { $plain = 'no answer from the network (firewall or proxy)' }
        if ($plain) { return ('{0}: {1}' -f $plain, $raw) }
    }
    return $raw
}

function Get-PcmGuiNetworkVerdict {
    <# Ok (every endpoint answered), Partial (some did) or Fail (none did), from the answers (Host, Ok, Why). #>
    param([object[]]$Answers)
    $good = @($Answers | Where-Object { $_.Ok }).Count
    if ($good -ge @($Answers).Count -and $good -gt 0) { return 'Ok' }
    if ($good -gt 0) { return 'Partial' }
    return 'Fail'
}

function ConvertTo-PcmGuiNetworkAnswer {
    <# The answers of the two probes (a task, or the reason it could not start) as Host, Ok and Why; a task still running counts as no answer. #>
    param([object[]]$Targets, [double]$Seconds)
    return @(foreach ($target in $Targets) {
            $ok = $false; $why = ''
            if (-not $target.Task) { $why = [string]$target.Failure }
            elseif (-not $target.Task.IsCompleted) { $why = ('no answer within {0} seconds' -f $Seconds) }
            elseif ($target.Task.IsCanceled) { $why = ('no answer within {0} seconds' -f $Seconds) }
            elseif ($target.Task.IsFaulted) { $why = Get-PcmGuiNetworkWhy $target.Task.Exception }
            else {
                $ok = $true
                $response = $target.Task.Result
                if ($response -is [IDisposable]) { $response.Dispose() }
            }
            [pscustomobject]@{ Host = [string]$target.Host; Ok = $ok; Why = $why }
        })
}

function Get-PcmGuiNetworkLight {
    <# The light of the Microsoft 365 test: Status and Detail from its state (Checking, Ok, Partial, Fail) and the answers. #>
    param([string]$State, [object[]]$Answers = @())
    $Answers = @($Answers | Where-Object { $null -ne $_ })
    $unreached = @($Answers | Where-Object { -not $_.Ok } | ForEach-Object { $_.Host })
    if ([string]::Equals($State, 'Checking', [StringComparison]::OrdinalIgnoreCase)) { return @{ Status = 'Info'; Detail = 'Checking that Microsoft 365 can be reached from this computer (a few seconds)...' } }
    if ([string]::Equals($State, 'Ok', [StringComparison]::OrdinalIgnoreCase)) { return @{ Status = 'Ok'; Detail = ('Reachable from this computer ({0}).' -f ($script:GuiM365Hosts -join ' and ')) } }
    $which = if ([string]::Equals($State, 'Partial', [StringComparison]::OrdinalIgnoreCase)) { ' ({0} does not answer)' -f ($unreached -join ', ') } else { '' }
    $reasons = @($Answers | Where-Object { -not $_.Ok -and $_.Why } | ForEach-Object { '{0}: {1}' -f $_.Host, $_.Why })
    $detail = 'Microsoft 365 is not reachable from this computer{0}: the cloud actions cannot run here. Check the Internet access (or the proxy), or use a computer that reaches the Internet.' -f $which
    if ($reasons.Count) { $detail += ' ' + ($reasons -join '; ') + '.' }
    return @{ Status = 'Fail'; Detail = $detail }
}
#endregion

#region Exchange reachability
# Collect reads Exchange through a remote session (Kerberos). The test opens such a session and closes it at once: nothing is read or changed. It runs in a runspace of its own and the window
# timer polls it, so the window never waits. It is only meaningful before the disaster: after it, Exchange is gone and only Check, Convert and Recover are used.

function Start-PcmGuiExchangeProbe {
    <# The default probe: a remote session to the Exchange server in a runspace of its own. Returns an object with IsCompleted and Result (Ok, Why). #>
    param([string]$Server, [double]$Seconds = 15)
    $shell = [powershell]::Create()
    $null = $shell.AddScript({
            param($Server, $Milliseconds)
            $session = $null
            try {
                $options = New-PSSessionOption -OpenTimeout $Milliseconds -OperationTimeout $Milliseconds
                $session = New-PSSession -ConfigurationName Microsoft.Exchange -ConnectionUri ('http://{0}/PowerShell/' -f $Server) -Authentication Kerberos -SessionOption $options -ErrorAction Stop
                [pscustomobject]@{ Ok = $true; Why = '' }
            } catch { [pscustomobject]@{ Ok = $false; Why = ([string]$_.Exception.Message).Trim() } }
            finally { if ($session) { Remove-PSSession -Session $session -ErrorAction SilentlyContinue } }
        }).AddArgument($Server).AddArgument([int]([Math]::Max(1, $Seconds) * 1000))
    $handle = $shell.BeginInvoke()
    $probe = [pscustomobject]@{ Shell = $shell; Handle = $handle; Answer = $null }
    Add-Member -InputObject $probe -MemberType ScriptProperty -Name IsCompleted -Value { $this.Handle.IsCompleted }
    Add-Member -InputObject $probe -MemberType ScriptProperty -Name Result -Value {
        if (-not $this.Answer) {
            try { $this.Answer = $this.Shell.EndInvoke($this.Handle) | Select-Object -First 1 } catch { $this.Answer = [pscustomobject]@{ Ok = $false; Why = [string]$_.Exception.Message } }
            $this.Shell.Dispose()
        }
        $this.Answer
    }
    return $probe
}

function ConvertTo-PcmGuiExchangeAnswer {
    <# The answer of the Exchange probe (a task-like object, or the reason it could not start) as Server, Ok and Why; a probe still running counts as no answer. #>
    param($Target, [double]$Seconds)
    $ok = $false; $why = ''
    if (-not $Target.Task) { $why = [string]$Target.Failure }
    elseif (-not $Target.Task.IsCompleted) { $why = ('no answer within {0} seconds' -f $Seconds) }
    else {
        $result = $Target.Task.Result
        $ok = [bool]$result.Ok
        $why = [string]$result.Why
    }
    return [pscustomobject]@{ Host = [string]$Target.Host; Ok = $ok; Why = $why }
}

function Get-PcmGuiExchangeLight {
    <# The light of the Exchange test: Status and Detail from its state ('' when no server is set, Checking, Ok, Fail) and the answer. A red light never stops the cloud actions, so it is amber. #>
    param([string]$State, $Answer = $null, [string]$Server = '')
    if (-not $Server) { return @{ Status = 'NA'; Detail = 'Exchange.Server is not set in the configuration file: Collect cannot run from this computer. Only Collect needs it, before the disaster.' } }
    if ([string]::Equals($State, 'Checking', [StringComparison]::OrdinalIgnoreCase)) { return @{ Status = 'Info'; Detail = ('Checking that a remote session to {0} can be opened (a few seconds)...' -f $Server) } }
    if ([string]::Equals($State, 'Ok', [StringComparison]::OrdinalIgnoreCase)) { return @{ Status = 'Ok'; Detail = ('Exchange answers on {0} (remote session with Kerberos). Exchange is only read, never changed.' -f $Server) } }
    $why = if ($Answer -and $Answer.Why) { ' ' + $Answer.Why.TrimEnd('.') + '.' } else { '' }
    return @{ Status = 'Warn'; Detail = ('A remote session to {0} cannot be opened from this computer, so Collect cannot run here.{1} It needs a domain-joined computer and an account allowed to use Exchange remote PowerShell. Only Collect uses it, before the disaster.' -f $Server, $why) }
}
#endregion

# SIG # Begin signature block
# MIImKgYJKoZIhvcNAQcCoIImGzCCJhcCAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCAlHjp8nLX8m56W
# IEfDfhPEbyV9VSpCqr+BIgA3U64ADaCCDW8wggZyMIIEWqADAgECAghkM1HTxzif
# CDANBgkqhkiG9w0BAQsFADB8MQswCQYDVQQGEwJVUzEOMAwGA1UECAwFVGV4YXMx
# EDAOBgNVBAcMB0hvdXN0b24xGDAWBgNVBAoMD1NTTCBDb3Jwb3JhdGlvbjExMC8G
# A1UEAwwoU1NMLmNvbSBSb290IENlcnRpZmljYXRpb24gQXV0aG9yaXR5IFJTQTAe
# Fw0xNjA2MjQyMDQ0MzBaFw0zMTA2MjQyMDQ0MzBaMHgxCzAJBgNVBAYTAlVTMQ4w
# DAYDVQQIDAVUZXhhczEQMA4GA1UEBwwHSG91c3RvbjERMA8GA1UECgwIU1NMIENv
# cnAxNDAyBgNVBAMMK1NTTC5jb20gQ29kZSBTaWduaW5nIEludGVybWVkaWF0ZSBD
# QSBSU0EgUjEwggIiMA0GCSqGSIb3DQEBAQUAA4ICDwAwggIKAoICAQCfgxNzqrDG
# bSHL24t6h3TQcdyOl3Ka5LuINLTdgAPGL0WkdJq/Hg9Q6p5tePOf+lEmqT2d0bKU
# Vz77OYkbkStW72fL5gvjDjmMxjX0jD3dJekBrBdCfVgWQNz51ShEHZVkMGE6ZPKX
# 13NMfXsjAm3zdetVPW+qLcSvvnSsXf5qtvzqXHnpD0OctVIFD+8+sbGP0EmtpuNC
# GVQ/8y8Ooct8/hP5IznaJRy4PgBKOm8yMDdkHseudQfYVdIYyQ6KvKNc8HwKp4WB
# wg6vj5lc02AlvINaaRwlE81y9eucgJvcLGfE3ckJmNVz68Qho+Uyjj4vUpjGYDdk
# jLJvSlRyGMwnh/rNdaJjIUy1PWT9K6abVa8mTGC0uVz+q0O9rdATZlAfC9KJpv/X
# gAbxwxECMzNhF/dWH44vO2jnFfF3VkopngPawismYTJboFblSSmNNqf1x1KiVgMg
# Lzh4gL32Bq5BNMuURb2bx4kYHwu6/6muakCZE93vUN8BuvIE1tAx3zQ4XldbyDge
# VtSsSKbt//m4wTvtwiS+RGCnd83VPZhZtEPqqmB9zcLlL/Hr9dQg1Zc0bl0EawUR
# 0tOSjAknRO1PNTFGfnQZBWLsiePqI3CY5NEv1IoTGEaTZeVYc9NMPSd6Ij/D+KNV
# t/nmh4LsRR7Fbjp8sU65q2j3m2PVkUG8qQIDAQABo4H7MIH4MA8GA1UdEwEB/wQF
# MAMBAf8wHwYDVR0jBBgwFoAU3QQJB6L1en1SUxKSle44gCUNplkwMAYIKwYBBQUH
# AQEEJDAiMCAGCCsGAQUFBzABhhRodHRwOi8vb2NzcHMuc3NsLmNvbTARBgNVHSAE
# CjAIMAYGBFUdIAAwEwYDVR0lBAwwCgYIKwYBBQUHAwMwOwYDVR0fBDQwMjAwoC6g
# LIYqaHR0cDovL2NybHMuc3NsLmNvbS9zc2wuY29tLXJzYS1Sb290Q0EuY3JsMB0G
# A1UdDgQWBBRUwv4QlQCTzWr158DX2bJLuI8M4zAOBgNVHQ8BAf8EBAMCAYYwDQYJ
# KoZIhvcNAQELBQADggIBAPUPJodwr5miyvXWyfCNZj05gtOII9iCv49UhCe204MH
# 154niU2EjlTRIO5gQ9tXQjzHsJX2vszqoz2OTwbGK1mGf+tzG8rlQCbgPW/M9r1x
# xs19DiBAOdYF0q+UCL9/wlG3K7V7gyHwY9rlnOFpLnUdTsthHvWlM98CnRXZ7WmT
# V7pGRS6AvGW+5xI+3kf/kJwQrfZWsqTU+tb8LryXIbN2g9KR+gZQ0bGAKID+260P
# Z+34fdzZcFt6umi1s0pmF4/n8OdX3Wn+vF7h1YyfE7uVmhX7eSuF1W0+Z0duGwdc
# +1RFDxYRLhHDsLy1bhwzV5Qe/kI0Ro4xUE7bM1eV+jjk5hLbq1guRbfZIsr0WkdJ
# LCjoT4xCPGRo6eZDrBmRqccTgl/8cQo3t51Qezxd96JSgjXktefTCm9r/o35pNfV
# HUvnfWII+NnXrJlJ27WEQRQu9i5gl1NLmv7xiHp0up516eDap8nMLDt7TAp4z5T3
# NmC2gzyKVMtODWgqlBF1JhTqIDfM63kXdlV4cW3iSTgzN9vkbFnHI2LmvM4uVEv9
# XgMqyN0eS3FE0HU+MWJliymm7STheh2ENH+kF3y0rH0/NVjLw78a3Z9UVm1F5VPz
# iIorMaPKPlDRADTsJwjDZ8Zc6Gi/zy4WZbg8Zv87spWrmo2dzJTw7XhQf+xkR6Od
# MIIG9TCCBN2gAwIBAgIQBof4ljXihJpmCqqt2mhAWzANBgkqhkiG9w0BAQsFADB4
# MQswCQYDVQQGEwJVUzEOMAwGA1UECAwFVGV4YXMxEDAOBgNVBAcMB0hvdXN0b24x
# ETAPBgNVBAoMCFNTTCBDb3JwMTQwMgYDVQQDDCtTU0wuY29tIENvZGUgU2lnbmlu
# ZyBJbnRlcm1lZGlhdGUgQ0EgUlNBIFIxMB4XDTI2MTAxMzAyNDgwMloXDTI3MTAx
# MzAyNDgwMlowXDELMAkGA1UEBhMCRlIxGzAZBgNVBAcMEkNoYW50ZWxvdXAtRW4t
# QnJpZTEXMBUGA1UECgwOTmljb2xhcyBGYWJlcnQxFzAVBgNVBAMMDk5pY29sYXMg
# RmFiZXJ0MIICIjANBgkqhkiG9w0BAQEFAAOCAg8AMIICCgKCAgEAsg6CT0mFQ4jB
# V2plIS4uWFSoVqRHd82Y7XYZ4CUTe/7nPBRUlXXdKTZMMHzGgiG8dEXNE8K1Xe90
# Dgl/FnorzAFlrNWSwf6t27UAUw9xkqtRDVVpVgpixpWkAwjcQeLG+YMqBkGbFi35
# TGvS23lPFWvLp4DxARrv15MtZ/NjNTCAAGUlMP2hFVBknEmrnYjEGyeJ93sl20RS
# WXQQLNqlenBdkGCrQW4XjHtRjJAEqAC68hN6nWevopSQ8CLUV7A1RFfHFarDrzrL
# zr0/NjIdSyIfM9hShln31NDrktB6Ups2XIyrtPDNB7fjkW4jpLlOqQGfYKsU9ErE
# 4SnFsh0yOOjitegyh1RvZ9wH++3DF4CmJfTli5l/gEIm8xCCryxI+K5EogW3wu1y
# u8NT2hcvHjdh7OpRyPyFAuLZ8MfX7kPAJpnuCeOuktzY/20eVD8bDglj+4zgqzsn
# cR/t6T/7w1/HxpRyrVoKvEyRx+mphYh5jMdEa0BjxOL0vAJpdGZSfXGmPm/yPqRn
# 5STTkMtzkVQXPbcvgKM0luzFcQKPHk3qdHLEXa8gf93ktYDbLE5Wd2UHrXz3SZxN
# URHPdIXCr1qgrqQve7041kMpzrkDI5DnG2lvRG4108gp02bHG0muKyZlDdCOra7h
# Zonu2nO79sFallruzzNi0o994PoWksUCAwEAAaOCAZUwggGRMAwGA1UdEwEB/wQC
# MAAwHwYDVR0jBBgwFoAUVML+EJUAk81q9efA19myS7iPDOMwegYIKwYBBQUHAQEE
# bjBsMEgGCCsGAQUFBzAChjxodHRwOi8vY2VydC5zc2wuY29tL1NTTGNvbS1TdWJD
# QS1Db2RlU2lnbmluZy1SU0EtNDA5Ni1SMS5jZXIwIAYIKwYBBQUHMAGGFGh0dHA6
# Ly9vY3Nwcy5zc2wuY29tMFEGA1UdIARKMEgwCAYGZ4EMAQQBMDwGDCsGAQQBgqkw
# AQMDATAsMCoGCCsGAQUFBwIBFh5odHRwczovL3d3dy5zc2wuY29tL3JlcG9zaXRv
# cnkwEwYDVR0lBAwwCgYIKwYBBQUHAwMwTQYDVR0fBEYwRDBCoECgPoY8aHR0cDov
# L2NybHMuc3NsLmNvbS9TU0xjb20tU3ViQ0EtQ29kZVNpZ25pbmctUlNBLTQwOTYt
# UjEuY3JsMB0GA1UdDgQWBBRoUx3630l9wA1fUpkKkw2GUIxl/jAOBgNVHQ8BAf8E
# BAMCB4AwDQYJKoZIhvcNAQELBQADggIBAE3oj6cNuwlDToi1BwjgsA5djfRN4DIi
# BYDFZIRYaIRe/rEdnItz3aqQQdFuwXnJA/MQEmi2WAGek8GeZF+R41s8FbcDxBUE
# BoSt98TuBE+0xgxQWDiPhhXaX1Aw9V0GF4ZnlfCSw1eu2KiASaKn7Bo0PLbEAXff
# vftRXof/kyqtw8iID6I4Rhrf5DI3WVZQodakUUmWnbnziWvEZOWbNOfzwP+7BwEt
# 7jQANfbmEfb4p75rfy5dQVwniTDSvdo6xkrbe1Cr93GS7cJta18IG5CoIVUmdK+s
# W38B1sLuy8Mi0MstMXV3004yaRuzLdNaAM0f9WAFerxemiQC0kdmA44/lWV3lVkM
# WJSwkHBkkSg8Eh0hxcGzTH2xmtDhLJHNNLRwkI9u2Ur+HbLCt50oBgSV8BcCs/1i
# qi884iC/yuX+HIv9YgTUNZ8c4lLaq4VuliJpXLu2buHIsTkO0v0+5oCM91zjTVZm
# ULeH38N0Vr83psiJVuBSxQyt5nRVrpYz7FACq5gtXELkyViq/rGOlJKaRrgQ6WWq
# eoIXqKhVFAdP/jAEm2M8ezoVYsUgPyKY2OcuecV9coulAcxUIUydx6qYiOfsGj5u
# Dy7l4aYjvB771wkUMzUQwxzcDYXJtMMTaWRe6n9EemR67jc73u5CJyFg3PfA5WR1
# wZislcdCZuS6MYIYETCCGA0CAQEwgYwweDELMAkGA1UEBhMCVVMxDjAMBgNVBAgM
# BVRleGFzMRAwDgYDVQQHDAdIb3VzdG9uMREwDwYDVQQKDAhTU0wgQ29ycDE0MDIG
# A1UEAwwrU1NMLmNvbSBDb2RlIFNpZ25pbmcgSW50ZXJtZWRpYXRlIENBIFJTQSBS
# MQIQBof4ljXihJpmCqqt2mhAWzANBglghkgBZQMEAgEFAKCBhDAYBgorBgEEAYI3
# AgEMMQowCKACgAChAoAAMBkGCSqGSIb3DQEJAzEMBgorBgEEAYI3AgEEMBwGCisG
# AQQBgjcCAQsxDjAMBgorBgEEAYI3AgEVMC8GCSqGSIb3DQEJBDEiBCC2jIOLFdwq
# zPCtaxREWjH+VnLtBkXkIqmWikJ8iItHoTANBgkqhkiG9w0BAQEFAASCAgAj3QF3
# vzlz4N77KXIgHe+JALJ7hI4P6dEH9qoVB087OIm9WfrnarR+Bqj/xMiqis9vfznM
# qYo9djFSj7Id844qS9u4ioysUY1x/BYNZLWfHw8OkHyENMqhG6hGnqHfEdClJrjE
# JSbSf7YFJk6f7zTMkYqvdE8MVnFviKuAUEu1ZLeIMRb0zHRunNWahi3J9cd+/WT6
# GUcUS6xk2huhtvdUmIUhs4a4QWgNxuMC8s9kHMQWgqta0dzdVH/1XcRmiSBV5Zdn
# TJA4THWdwdMYUlHmBGmV1NnymWKzbpuTyxm5mPvEhwDxN+c3jAsjHEvmY+KhgflU
# Ac/02DTql/RbGu0l3QPr0vIBgSUsI33Al9XRP1Sp1QYJOJL0akOAynYNZx6HTm2G
# 8gd83Ky4Wi/z/gIMdN7HwSd+ugCsoB5zI0copFBIebo7cBbWBww6M1U9fAKXCh+S
# 4ccL/eIWNFFq4PnC4ZBRXZ7uvL9fmS8I9D9GXi95VZomSsZe975F+gTD9Mw7TUAQ
# oeo8IcVLFIiRFS7FzBJaDoceCrvitMv6BN3aVpSfY8XdFsDvHAMHlz1JvkEpM4Q9
# xU9xwtmi59cd8xu5diB5cw0sm/5aaXxaVwyV29vLK8TyLvwRekHg8ij8Y9Vo/Cw+
# NrE+ZhKmhvJcaB+m7TEE8r1BxmFcnDIZ7aYOmaGCFM4wghTKBgorBgEEAYI3AwMB
# MYIUujCCFLYGCSqGSIb3DQEHAqCCFKcwghSjAgEDMQ0wCwYJYIZIAWUDBAIBMIGJ
# BgsqhkiG9w0BCRABBKB6BHgwdgIBAQYMKwYBBAGCqTABAwYBMDEwDQYJYIZIAWUD
# BAIBBQAEIJgHxJi84KfIlzxy+i/yLEOzHQekSKnih65b4qdGMjakAggkm6EYXCNp
# txgPMjAyNjEyMTMxMDA5MTBaMAMCAQECEG3CzNfu2zcLnTc6km3fJ3+gghGnMIIE
# 8zCCAtugAwIBAgIQVEP4N71a7hgBhHK4XNqO4zANBgkqhkiG9w0BAQsFADByMQsw
# CQYDVQQGEwJVUzEOMAwGA1UECAwFVGV4YXMxEDAOBgNVBAcMB0hvdXN0b24xETAP
# BgNVBAoMCFNTTCBDb3JwMS4wLAYDVQQDDCVTU0wuY29tIFRpbWVzdGFtcGluZyBJ
# c3N1aW5nIFJTQSBDQSAyMB4XDTI2MDYxMjE3MjI0NloXDTM2MDYwOTE3MjI0NVow
# bjELMAkGA1UEBhMCVVMxDjAMBgNVBAgMBVRleGFzMRAwDgYDVQQHDAdIb3VzdG9u
# MREwDwYDVQQKDAhTU0wgQ29ycDEqMCgGA1UEAwwhU1NMLmNvbSBUaW1lc3RhbXBp
# bmcgVW5pdCAyMDI2IEUxMFkwEwYHKoZIzj0CAQYIKoZIzj0DAQcDQgAE6CWLuGYT
# LkiSOPMLNskOBthXsIhRSA46feOQwvSLcDaNh6vxUzBKEx1KdFBRFs7OHrnH/K0V
# A6MbDQIFpUg0PaOCAVIwggFOMB8GA1UdIwQYMBaAFHCaZcFDgKP86bFkiW7xMJwJ
# Icl8ME0GCCsGAQUFBwEBBEEwPzA9BggrBgEFBQcwAoYxaHR0cDovL2NlcnQuc3Ns
# LmNvbS9TU0wuY29tLXRpbWVTdGFtcGluZy1JLVIyLmNlcjBRBgNVHSAESjBIMDwG
# DCsGAQQBgqkwAQMGATAsMCoGCCsGAQUFBwIBFh5odHRwczovL3d3dy5zc2wuY29t
# L3JlcG9zaXRvcnkwCAYGZ4EMAQQCMBYGA1UdJQEB/wQMMAoGCCsGAQUFBwMIMEIG
# A1UdHwQ7MDkwN6A1oDOGMWh0dHA6Ly9jcmxzLnNzbC5jb20vU1NMLmNvbS10aW1l
# U3RhbXBpbmctSS1SMi5jcmwwHQYDVR0OBBYEFCesA1a6KGq6FzuDPUB/eagk7MM8
# MA4GA1UdDwEB/wQEAwIHgDANBgkqhkiG9w0BAQsFAAOCAgEAT3ZuzvwDnsIZTXBn
# +hjmuBXgzB12fbYxT9uYe6ZvhvpbZWKcyDQgacETkPw8k6yeqnYCYyFZ063lMPEq
# AhAD2nMG614Zh7PtHW9DWqfsgivxbPYBeN+t7UxgkYT3expbWMdPEqBtWVyHOvLc
# KvMxgJWfJjANwVkwVDfky/j7cf28+iimN8PKc7S/u8/LenRRnV2W2YfncRnkz9Cf
# s5nRDzaZguiHrrp2GxwgnNQSH4GBjHOl3PzLsnVbGoZKi4ZEjgXups4mGGOK7+GB
# 2HAlQn+OS944cHqlkH0gElt2WezoCNRpELph9qaxuBnjSEqXWWfgE6yGBwO0uxKN
# qpWVTHmAwr6SvBPofxubXIuEn9ivR4CLOuAxUSrJ41ZBg/qqG0oJjF6GkRKbxq7c
# yWSkEZYJhmKCg2Hg5fXHagOxiwbmn5JPZ1vhWCrbk3v/dTx2gvTK5+erC5H9/rTc
# ljUI776yd2rfhjfkpvyAsbtXs4D7nrnw8i9wor5+fdtRSJBVxqzLmykFftoL0Up2
# Q++tyKCUdribdcnrB4HKS3s+t3AjdcbA06DCL8GifQi9fL0yRBRNlA4o6BP+Sr75
# 5MaCNjURYZDvDyxJHBBT7cqjZIwsiR8s+6860noFbBBtdge2Iw7CPC/1Q31I27hV
# olS7B0yao3v8X2MtWy3msZlXTcEwggXdMIIDxaADAgECAgh7LJvTFoAymTANBgkq
# hkiG9w0BAQsFADB8MQswCQYDVQQGEwJVUzEOMAwGA1UECAwFVGV4YXMxEDAOBgNV
# BAcMB0hvdXN0b24xGDAWBgNVBAoMD1NTTCBDb3Jwb3JhdGlvbjExMC8GA1UEAwwo
# U1NMLmNvbSBSb290IENlcnRpZmljYXRpb24gQXV0aG9yaXR5IFJTQTAeFw0xNjAy
# MTIxNzM5MzlaFw00MTAyMTIxNzM5MzlaMHwxCzAJBgNVBAYTAlVTMQ4wDAYDVQQI
# DAVUZXhhczEQMA4GA1UEBwwHSG91c3RvbjEYMBYGA1UECgwPU1NMIENvcnBvcmF0
# aW9uMTEwLwYDVQQDDChTU0wuY29tIFJvb3QgQ2VydGlmaWNhdGlvbiBBdXRob3Jp
# dHkgUlNBMIICIjANBgkqhkiG9w0BAQEFAAOCAg8AMIICCgKCAgEA+Q/doyt9y9Aq
# /uxnhabnLhu6d+Hj9a+k7PpKXZHEV0drGHdrdvL9k+Q9D8IWngtmw1aUnheDhc5W
# 7/IW/QBi9SIJVOhlF05BueBPRpeqG8i4bmJeabFf2yoCfvxsyvNB2O3Q6Pw/YUjt
# sAMUHRAOSxngu07shmX/NvNeZwILnYZVYf16OO3+4hkAt2+hUGJ1dDyg+sglkrRu
# eiLH+B6h47LdkTGrKx0E/6VKBDfphaQzK/3i1lU0fBmkSmjHsqjTt8qhk4jrwZe8
# jPkd2SKEJHTHBD1qqSmTzOu4W+H+XyWqNFjIwSNUnRuYEcM4nH49hmylD0CGfAL0
# XAJPKMuucZ8POsgz/hElNer8usVgPdl8GNWyqdN1eANyIso6wx/vLOUuqfqeLLZR
# Rv2vA9bqYGjqhRY2a4XpHsCz3cQk3IAqgUFtlD7I4MmBQQCeXr9/xQiYohgsQkCz
# +W84J0tOgPQ9gUfgiHzqHM61dVxRLhwrfxpyKOcAtdF0xtfkn60Hk7ZTNTX8N+TD
# 9l0WviFz3pIK+KBjaryWkmo++LxlVZve9Q2JJgT8JRqmJWnLwm3KfOJZX5es6+8u
# yLzXG1k8K8zyGciTaydjGc/86Sb4ynGbf5P+NGeETpnr/LN4CTNwumamdu0bc+sa
# pQ3EIhMglFYKTixsTrH9z5wJuqIz7YcCAwEAAaNjMGEwHQYDVR0OBBYEFN0ECQei
# 9Xp9UlMSkpXuOIAlDaZZMA8GA1UdEwEB/wQFMAMBAf8wHwYDVR0jBBgwFoAU3QQJ
# B6L1en1SUxKSle44gCUNplkwDgYDVR0PAQH/BAQDAgGGMA0GCSqGSIb3DQEBCwUA
# A4ICAQAgGBGUKfsmnRweHnBh8ZVyk3EkrWiTWI4yrxuzcAP8JSt0hZA9eGr0uYul
# lzu1GJG7Hqf5QFuR+VWZrx4R0Fwdp2bjsZQHDDI5puobsHnYHZxwROOK3cT5lR+K
# OEM/AYWlR6c9RrK85SJo93uc2Cw+CiHILTOsv8WBmTF0wXVxxb6x8CNF9J1r/Blj
# naO8BMYYCyW7U4kPs4BQ3kXuRH+rlHhkmNP2KN2H2HBldPsOuRPrpw9hqTKWzN67
# 7WNMGLupQPegVG4giHF1GOp6tDRy4CMnd1y2kOqGJUCr7zMPy5+CvqIg+/a1LRrm
# woWxdA/7yGUCpFIBR91JIsG/2OtrrH7e7GMzFbcjCI/GD41BWt2OxbmP5UU/eNu6
# 0htAsf5xTT/ggaK6XrTsFeCT3QgffuFVmQsh3pOeCvvmo0m9NjD+53eyoHWXtS2B
# iBdlIPfakACfyVLMMso1fPU9D9gr1/UmbMkGNJYW6nBZGjJ5eQu2iH8PUkg9v2zY
# okQu0U63cljTiROV/kSr+NeLG26cvCygW9VqAK9fN+HV+hALmJyG5yaPzvDsbopX
# C4DjTrLAoGNhkLpVaDd0araS25+hhiK2ZScO7LafQmDkZ8K12kELxNOLYRu8+h+R
# K9dEB166KazZxenvU0ha64DxKFghzbAGVfsnP1OQcKkEHlcnuTCCBsswggSzoAMC
# AQICEFKdu8K4iYf1g4DgsOuiBjYwDQYJKoZIhvcNAQELBQAwfDELMAkGA1UEBhMC
# VVMxDjAMBgNVBAgMBVRleGFzMRAwDgYDVQQHDAdIb3VzdG9uMRgwFgYDVQQKDA9T
# U0wgQ29ycG9yYXRpb24xMTAvBgNVBAMMKFNTTC5jb20gUm9vdCBDZXJ0aWZpY2F0
# aW9uIEF1dGhvcml0eSBSU0EwHhcNMjYwNjEyMTY0MjE1WhcNNDEwMjEyMTczOTM5
# WjByMQswCQYDVQQGEwJVUzEOMAwGA1UECAwFVGV4YXMxEDAOBgNVBAcMB0hvdXN0
# b24xETAPBgNVBAoMCFNTTCBDb3JwMS4wLAYDVQQDDCVTU0wuY29tIFRpbWVzdGFt
# cGluZyBJc3N1aW5nIFJTQSBDQSAyMIICIjANBgkqhkiG9w0BAQEFAAOCAg8AMIIC
# CgKCAgEAny+r5nNNkLwxRps2B3laUGNU9y7vWiJ5013yf0iXz65bQdwa9bjj8l/S
# keXqHGqfSh2Foae+80E8mDEf93oIwjsy2CX2cXmKxqtF8HJGYB4f6yRhKED50wkb
# OysL02IXf+/EZna44jffhhVz4OU/k52xQ/PnIg/uFhc2Wk+Sc/CHqAr+lYVkPz7L
# y5RqB9f1RKGr9JC37W1LgVdHC50dNIdsa3QXPhltYZubR3npE4Bbfi0joUW5n5O0
# ayweN45R/YVLxA0YGlp1OHVfVnsqXq8bhnw1Lc4kjJ6XOgXlOlw/a8ze57TvbduZ
# l3ehewTmvO0Aky/nqOWDS9IPPxdxdG6vprBbSuHlxNANBAbHTiFgkfZmf0dZYlT/
# AnZIoFxAq0HILPolf4OgWgET76SiWSlm2XYRIXwVjpeqG0plvXwRIQBzSiEJj7Qe
# QFnCvHx4gQMINvN3+yG/1rxhEbajGve0tTP3lX4PPOHVAE0QJp4ZzPI1YYJkhVRr
# iVVxVRU4Fsg4BPwP6I+YLmHb1tZ4RLwOFNLh/gJYDgPlChCoxOogFxXgwPZZrDyE
# RYB0aeOexW0OKacN4RRu9cqF2KKu/Ab5AL7eYDLVGUPrEEyYbIMApVKqpebc0/jD
# QniC+3rkauRAjgVc8m1ip/CQgG1Dw4Z9ulVRAY9VR6Za26LsTbUCAwEAAaOCAVEw
# ggFNMBIGA1UdEwEB/wQIMAYBAf8CAQAwHwYDVR0jBBgwFoAU3QQJB6L1en1SUxKS
# le44gCUNplkwTQYIKwYBBQUHAQEEQTA/MD0GCCsGAQUFBzAChjFodHRwOi8vY2Vy
# dC5zc2wuY29tL1NTTGNvbS1Sb290Q0EtUlNBLTQwOTYtUjEuY2VyMD8GA1UdIAQ4
# MDYwNAYEVR0gADAsMCoGCCsGAQUFBwIBFh5odHRwczovL3d3dy5zc2wuY29tL3Jl
# cG9zaXRvcnkwEwYDVR0lBAwwCgYIKwYBBQUHAwgwQgYDVR0fBDswOTA3oDWgM4Yx
# aHR0cDovL2NybHMuc3NsLmNvbS9TU0xjb20tUm9vdENBLVJTQS00MDk2LVIxLmNy
# bDAdBgNVHQ4EFgQUcJplwUOAo/zpsWSJbvEwnAkhyXwwDgYDVR0PAQH/BAQDAgGG
# MA0GCSqGSIb3DQEBCwUAA4ICAQBlFFvNMemA6iBiBYo56IKQjWhWuQaYKuo4qpf0
# KJNERAt1gz+HsA2SL3xA/V+EA8SRPNP9SvX0is+5mDsppYvpKyYGqYP36YFW0mbF
# 1F0ZtXxumCUUO/ZV5mBNKDf5Q4PY7Qb0eWAepUc0rNJr/Mvn5ZiXfJPxDb2xmcg8
# aRD652/nr+Ork2UBP0E43iJdI4LF7Vs29R3SGRLYZOxM15DI4QebsKRl0KDlf4Om
# YGCKc7umTxibkZtN1C1KWgnf9jadU/JwnySaYEBgx6/v+FVC6SGONziY7TcvI9MV
# +qYxHUPlOm6AaQP2dS4bjWXnm86ldCbUkxtOACumSfT97077JNiVa7PZ1IBkd/2P
# E1AC8gs7U+/Yk1BN9XRPIi15k/uA1xF9oeee5KGjyiGKkqIT7W8QkgUT5zeCinFK
# kcKafZMcROSVYpXtmtQqGGR2g4uPYqJ0K1hms6gJXrHt/34p8M9PrV8oNWe0Zl1E
# rDMtXndUg3qhJL4pA3ZUlo7w5lM5ml+A7ijr/3Gk2v4QRoDeE2ShmTXdHgtqo8L/
# fT119mYcETycE2NYGRXsBl3N0rzDsHRr8P3TrprqhRrX04iS0P7eQ+lDxgS3yhGn
# 3OzWGhDt9Gf2x1qe0/qdhFAVOkXxzMZz4Uat6xsAfzX0+/m8GEKW5Ojw/HY+kLvV
# wzSPOzGCAlYwggJSAgEBMIGGMHIxCzAJBgNVBAYTAlVTMQ4wDAYDVQQIDAVUZXhh
# czEQMA4GA1UEBwwHSG91c3RvbjERMA8GA1UECgwIU1NMIENvcnAxLjAsBgNVBAMM
# JVNTTC5jb20gVGltZXN0YW1waW5nIElzc3VpbmcgUlNBIENBIDICEFRD+De9Wu4Y
# AYRyuFzajuMwCwYJYIZIAWUDBAIBoIIBYDAaBgkqhkiG9w0BCQMxDQYLKoZIhvcN
# AQkQAQQwHAYJKoZIhvcNAQkFMQ8XDTI2MTIxMzEwMDkxMFowKAYJKoZIhvcNAQk0
# MRswGTALBglghkgBZQMEAgGhCgYIKoZIzj0EAwIwLwYJKoZIhvcNAQkEMSIEIKbL
# SBNyx3PJNdz8cQUoXIqkjkv2qCBl0Tz5eYfE5VsRMIHIBgsqhkiG9w0BCRACLzGB
# uDCBtTCBsjCBrwQgV0/qF6r6XnxqK5sIyZixc15FCzhzykTmokygkw5j87AwgYow
# dqR0MHIxCzAJBgNVBAYTAlVTMQ4wDAYDVQQIDAVUZXhhczEQMA4GA1UEBwwHSG91
# c3RvbjERMA8GA1UECgwIU1NMIENvcnAxLjAsBgNVBAMMJVNTTC5jb20gVGltZXN0
# YW1waW5nIElzc3VpbmcgUlNBIENBIDICEFRD+De9Wu4YAYRyuFzajuMwCgYIKoZI
# zj0EAwIERzBFAiAVSY4bjB/5gjyIHcZB+MhDSwaLjHDND8uoN6MN84jFiAIhALop
# hDzwRZT19sXqfiHXR+NUIdmSbpi0xSr4o181NltY
# SIG # End signature block
