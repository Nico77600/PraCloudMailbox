<#
.SYNOPSIS
    PRA Cloud Mailbox - HTML CSP hashes, IPC nonce/owner guard, built-in SID exclusion, Deny ACE warnings, UTC offset, operator SID and typed consents tests (Pester 5+, offline).
.NOTES
    Author  : Nicolas Fabert
#>
#Requires -Version 7.6

BeforeAll {
    . (Join-Path $PSScriptRoot 'GlobalState.ps1')
    $script:GlobalBefore = Save-PcmGlobalState
    $script:Repo = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '..'))
    . (Join-Path $PSScriptRoot 'IntegrityFixture.ps1')
    $script:Root = New-PcmTestPackage -Repository $script:Repo
    Import-Module (Join-Path $script:Root 'module\PRA.Common.psm1') -Force
    Import-Module (Join-Path $script:Root 'module\PRA.Collect.psm1') -Force
    $script:EntryScript = Join-Path $script:Root 'Invoke-PraCloudMailbox.ps1'
    $script:HostExe = (Get-Process -Id $PID).Path
    $script:FakeModules = Join-Path ([IO.Path]::GetTempPath()) ('PCM-HardMods-' + [guid]::NewGuid().ToString('N').Substring(0, 8))
    foreach ($spec in @(@{ Name = 'Microsoft.Graph.Authentication'; Version = '2.41.1' }, @{ Name = 'ExchangeOnlineManagement'; Version = '3.10.1' })) {
        $modDir = Join-Path $script:FakeModules "$($spec.Name)\$($spec.Version)"
        $null = New-Item -ItemType Directory -Path $modDir -Force
        [IO.File]::WriteAllText((Join-Path $modDir "$($spec.Name).psd1"), "@{ ModuleVersion = '$($spec.Version)'; RootModule = '$($spec.Name).psm1' }`n", [Text.UTF8Encoding]::new($false))
        [IO.File]::WriteAllText((Join-Path $modDir "$($spec.Name).psm1"), "# stub`n", [Text.UTF8Encoding]::new($false))
    }
}

AfterAll {
    if ($script:FakeModules -and (Test-Path -LiteralPath $script:FakeModules)) { Remove-Item -LiteralPath $script:FakeModules -Recurse -Force -ErrorAction SilentlyContinue }
    if ($script:Root -and (Test-Path -LiteralPath $script:Root)) { Remove-Item -LiteralPath $script:Root -Recurse -Force -ErrorAction SilentlyContinue }
    Restore-PcmGlobalState $script:GlobalBefore
}

Describe 'HTML report Content-Security-Policy meta and SHA-256 hashes' {
    It 'matches every inline script and style SHA-256 hash in <Template>' -ForEach @(
        @{ Template = 'package\templates\Report.template.html' }
        @{ Template = 'package\templates\GlobalReport.template.html' }
    ) {
        $raw = [IO.File]::ReadAllText((Join-Path $script:Repo $Template), [Text.Encoding]::UTF8)
        $meta = [regex]::Match($raw, '<meta\s+http-equiv="Content-Security-Policy"\s+content="([^"]+)">')
        $meta.Success | Should -BeTrue -Because $Template
        $csp = $meta.Groups[1].Value
        $csp | Should -Match "default-src 'none'"
        $csp | Should -Match "base-uri 'none'"
        $csp | Should -Match "form-action 'none'"
        $utf8 = New-Object Text.UTF8Encoding($false)
        foreach ($m in [regex]::Matches($raw, '<script(?![^>]*\btype=)[^>]*>([\s\S]*?)</script>')) {
            $lf = $m.Groups[1].Value -replace "`r`n", "`n"
            $h = [Convert]::ToBase64String([Security.Cryptography.SHA256]::HashData($utf8.GetBytes($lf)))
            $csp | Should -Match ([regex]::Escape("'sha256-$h'")) -Because "$Template inline script hash"
        }
        foreach ($m in [regex]::Matches($raw, '<style[^>]*>([\s\S]*?)</style>')) {
            $lf = $m.Groups[1].Value -replace "`r`n", "`n"
            $h = [Convert]::ToBase64String([Security.Cryptography.SHA256]::HashData($utf8.GetBytes($lf)))
            $csp | Should -Match ([regex]::Escape("'sha256-$h'")) -Because "$Template inline style hash"
        }
    }
}

Describe 'Operator identity SID and optional log UTC offset' {
    It 'formats operator identity with the Windows SID next to the account name' {
        $id = Get-PcmOperatorIdentity
        $id | Should -Match '\(S-1-\d+(?:-\d+)+\)\z'
    }

    It 'appends the local UTC offset to log timestamps only when Logging.TimestampOffset is true' {
        $dir = Join-Path $TestDrive 'log-offset'
        $null = New-Item -ItemType Directory -Path $dir -Force
        $logOff = Join-Path $dir 'off.log'
        $logOn = Join-Path $dir 'on.log'
        [IO.File]::WriteAllText($logOff, '')
        [IO.File]::WriteAllText($logOn, '')

        Write-PcmLog -Context @{ LogFile = $logOff; Config = @{ Logging = @{ TimestampOffset = $false } }; Warnings = 0; Issues = [Collections.Generic.List[object]]::new(); WarningList = [Collections.Generic.List[object]]::new() } -Message 'plain timestamp' -Level Detail
        Write-PcmLog -Context @{ LogFile = $logOn; Config = @{ Logging = @{ TimestampOffset = $true } }; Warnings = 0; Issues = [Collections.Generic.List[object]]::new(); WarningList = [Collections.Generic.List[object]]::new() } -Message 'offset timestamp' -Level Detail

        [IO.File]::ReadAllText($logOff) | Should -Match '^\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}\.\d{3} \[DETAIL\] plain timestamp'
        [IO.File]::ReadAllText($logOn) | Should -Match '^\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}\.\d{3} [+-]\d{2}:\d{2} \[DETAIL\] offset timestamp'
    }
}

Describe 'Console stop file nonce and owner verification' {
    It 'accepts a stop file owned by the current user with matching nonce and rejects wrong nonce' {
        $dir = Join-Path $TestDrive 'stop-nonce'
        $null = New-Item -ItemType Directory -Path $dir -Force
        $stopFile = Join-Path $dir 'run.stop'
        $prevStop = $env:PRA_STOP_FILE
        $prevNonce = $env:PRA_GUI_NONCE
        try {
            $env:PRA_STOP_FILE = $stopFile
            $env:PRA_GUI_NONCE = 'deadbeef12345678'
            [IO.File]::WriteAllText($stopFile, 'wrongnonce 2026-11-28T00:00:00Z')
            Test-PcmStopRequest | Should -BeFalse

            [IO.File]::WriteAllText($stopFile, 'deadbeef12345678 2026-11-28T00:00:00Z')
            Test-PcmStopRequest | Should -BeTrue
        } finally {
            $env:PRA_STOP_FILE = $prevStop
            $env:PRA_GUI_NONCE = $prevNonce
        }
    }
}

Describe 'Built-in trustee exclusion by SID and Deny ACE warnings' {
    It 'recognises well-known built-in and domain admin SIDs/RIDs and leaves normal user SIDs alone' {
        Test-PcmBuiltInSid -Sid 'S-1-5-18' | Should -BeTrue
        Test-PcmBuiltInSid -Sid 'S-1-5-10' | Should -BeTrue
        Test-PcmBuiltInSid -Sid 'S-1-5-32-544' | Should -BeTrue
        Test-PcmBuiltInSid -Sid 'S-1-5-21-1000-2000-3000-512' | Should -BeTrue
        Test-PcmBuiltInSid -Sid 'S-1-5-21-1000-2000-3000-519' | Should -BeTrue
        Test-PcmBuiltInSid -Sid 'S-1-5-21-1000-2000-3000-1105' | Should -BeFalse
    }

    It 'excludes built-in SIDs only when Collect.ExcludeBuiltInBySid is true' {
        $ctxOff = @{ Config = @{ Collect = @{ ExcludeTrustees = @(); ExcludeBuiltInBySid = $false } } }
        $ctxOn  = @{ Config = @{ Collect = @{ ExcludeTrustees = @(); ExcludeBuiltInBySid = $true } } }
        Test-PcmExcludedTrustee -Context $ctxOff -Trustee 'CONTOSO\CustomAdminAlias' -TrusteeSid 'S-1-5-21-1000-2000-3000-512' | Should -BeFalse
        Test-PcmExcludedTrustee -Context $ctxOn  -Trustee 'CONTOSO\CustomAdminAlias' -TrusteeSid 'S-1-5-21-1000-2000-3000-512' | Should -BeTrue
        Test-PcmExcludedTrustee -Context $ctxOn  -Trustee 'CONTOSO\Alice' -TrusteeSid 'S-1-5-21-1000-2000-3000-1105' | Should -BeFalse
    }
}

Describe 'Typed consents enforcement for -AcceptUnverifiedSnapshot' {
    It 'refuses -AcceptUnverifiedSnapshot in Apply mode when Security.TypedConsents is true and process is non-interactive' {
        $dir = Join-Path $TestDrive 'typed-consents'
        $storeDir = Join-Path $dir 'store'
        $null = New-Item -ItemType Directory -Path $storeDir, (Join-Path $storeDir 'backup'), (Join-Path $dir 'logs'), (Join-Path $dir 'reports') -Force
        $cfgPath = Join-Path $dir 'config.psd1'
        @"
@{
    Environment = 'PROD'
    Exchange = @{ Server = 'EX01.contoso.com' }
    Scope = @{ Mode = 'Auto' }
    Store = @{
        Path = '$((Join-Path $storeDir 'PraCloudMailbox.db').Replace("'","''"))'
        BackupFolder = '$((Join-Path $storeDir 'backup').Replace("'","''"))'
        JournalPath = '$((Join-Path $storeDir 'PraCloudMailbox-journal.db').Replace("'","''"))'
    }
    Cloud = @{ TenantId = '11111111-2222-3333-4444-555555555555'; Organization = 'contoso.onmicrosoft.com'; AppId = '22222222-2222-2222-2222-222222222222'; CertificateThumbprint = '0123456789ABCDEF0123456789ABCDEF01234567' }
    EntraConnect = @{ Mode = 'Manual' }
    Security = @{ TypedConsents = `$true }
    Logging = @{ Folder = '$((Join-Path $dir 'logs').Replace("'","''"))' }
    Report = @{ Enabled = `$true; Folder = '$((Join-Path $dir 'reports').Replace("'","''"))' }
}
"@ | Set-Content -LiteralPath $cfgPath -Encoding utf8

        $start = [Diagnostics.ProcessStartInfo]::new($script:HostExe)
        $start.UseShellExecute = $false; $start.RedirectStandardOutput = $true; $start.RedirectStandardError = $true; $start.CreateNoWindow = $true
        $start.Environment['PSModulePath'] = $script:FakeModules + [IO.Path]::PathSeparator + $env:PSModulePath
        $argsList = @('-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-File', $script:EntryScript, '-Action', 'Convert', '-Mode', 'Apply', '-AcceptUnverifiedSnapshot', '-Force', '-ConfigPath', $cfgPath)
        $start.Arguments = ($argsList | ForEach-Object { if ($_ -match '[\s"]') { '"' + ($_ -replace '"', '\"') + '"' } else { $_ } }) -join ' '
        $proc = [Diagnostics.Process]::Start($start)
        $out = $proc.StandardOutput.ReadToEndAsync(); $err = $proc.StandardError.ReadToEndAsync()
        $null = $proc.WaitForExit(60000)
        $text = $out.Result + "`n" + $err.Result
        $proc.ExitCode | Should -Be 1 -Because $text
        $text | Should -Match 'Security\.TypedConsents'
    }
}
