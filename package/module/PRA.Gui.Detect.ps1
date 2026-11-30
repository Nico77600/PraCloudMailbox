# What this computer can do: the lights of the Setup page (PowerShell, cloud modules, Microsoft 365, sign-in, snapshot, journal, Exchange) and the role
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
    foreach ($module in @(Get-Module -ListAvailable -Name $names -SkipEditionCheck -ErrorAction SilentlyContinue)) { $found.Add([pscustomobject]@{ Name = [string]$module.Name; Version = [version]$module.Version }) }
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
    param([string]$SignIn = 'Certificate', [string]$Thumbprint = '', [string]$AppId = '', [string]$Tenant = '', [object]$Find, [AllowNull()][object]$PartOfDomain = $null, [bool]$AcceptedHostTopology = $false)
    if ([string]::Equals($SignIn, 'Interactive', [StringComparison]::OrdinalIgnoreCase)) {
        $build = [Environment]::OSVersion.Version.Build
        if ($build -lt 17763) { return @{ Name = 'Sign-in: interactive'; Status = 'Fail'; Ok = $false; Detail = 'The Windows account broker needs Windows 10 version 1809 or later.' } }
        if (-not $Tenant) { return @{ Name = 'Sign-in: interactive'; Status = 'Fail'; Ok = $false; Detail = 'An interactive sign-in needs the Tenant ID (Settings for this run, or Cloud.TenantId in the configuration).' } }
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

function Get-PcmGuiPrerequisite {
    <#
    .SYNOPSIS
        What this computer can do, from what is installed here: the lights of the Setup page and the capabilities behind them. Microsoft 365 and Exchange are not tested here (the window
        does it in the background, with Add-PcmGuiProbeLight).
    .PARAMETER Request
        MinExoVersion, SignIn, Thumbprint, AppId, Tenant, ExchangeServer, Snapshot (Path, Exists, Id, Taken, AgeHours, MaxAgeDays, Error), Journal (Path, Exists, Batches, Error),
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
    $report = Get-PcmCloudModuleReport -MinExo $minExo -Available @($modules) -Loaded @()
    $modulesOk = [bool]$report.Graph.Ok -and [bool]$report.Exo.Ok
    if ($modulesOk) { & $light 'Cloud modules' 'Ok' ('Microsoft.Graph.Authentication {0}, ExchangeOnlineManagement {1}.' -f $report.Graph.Version, $report.Exo.Version) }
    else { & $light 'Cloud modules' 'Fail' (@($report.Messages) -join ' ') }
    $signLight = Get-PcmGuiSignInLight -SignIn ([string](& $get 'SignIn' 'Certificate')) -Thumbprint ([string](& $get 'Thumbprint' '')) -AppId ([string](& $get 'AppId' '')) -Tenant ([string](& $get 'Tenant' '')) -Find (& $get 'Certificate' $null) -PartOfDomain (& $get 'PartOfDomain' $null) -AcceptedHostTopology ([bool](& $get 'AcceptedHostTopology' $false))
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
