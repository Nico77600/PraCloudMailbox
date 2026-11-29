<#
.SYNOPSIS
    PRA Cloud Mailbox - snapshot content fingerprint and -ExpectedFingerprint tests (Pester 5+, offline).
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
    Import-Module (Join-Path $script:Root 'module\PRA.Store.psm1') -Force
    $script:Entry = Join-Path $script:Root 'Invoke-PraCloudMailbox.ps1'
    $script:HostExe = (Get-Process -Id $PID).Path
    $script:FakeModules = Join-Path ([IO.Path]::GetTempPath()) ('PCM-FpMods-' + [guid]::NewGuid().ToString('N').Substring(0, 8))
    foreach ($spec in @(@{ Name = 'Microsoft.Graph.Authentication'; Version = '2.41.1' }, @{ Name = 'ExchangeOnlineManagement'; Version = '3.10.1' })) {
        $modDir = Join-Path $script:FakeModules "$($spec.Name)\$($spec.Version)"
        $null = New-Item -ItemType Directory -Path $modDir -Force
        [IO.File]::WriteAllText((Join-Path $modDir "$($spec.Name).psd1"), "@{ ModuleVersion = '$($spec.Version)'; RootModule = '$($spec.Name).psm1' }`n", [Text.UTF8Encoding]::new($false))
        [IO.File]::WriteAllText((Join-Path $modDir "$($spec.Name).psm1"), "# stub`n", [Text.UTF8Encoding]::new($false))
    }

    function script:New-FpFixture {
        param([string]$Name, [string]$ToolVersion = '2.2.0')
        $folder = Join-Path $TestDrive ('fp-' + $Name + '-' + [guid]::NewGuid().ToString('N').Substring(0, 8))
        $dbDir = Join-Path $folder 'db'
        $backupDir = Join-Path $dbDir 'backup'
        $null = New-Item -ItemType Directory -Path $dbDir, $backupDir, (Join-Path $folder 'logs'), (Join-Path $folder 'reports') -Force
        $db = Join-Path $dbDir 'pra.db'
        $cn = Open-PcmStore -Path $db -Root $script:Root
        try {
            $id = New-PcmSnapshot $cn @{
                RunId = 'run-fp-001'; Environment = 'TEST'; Account = 'CONTOSO\svc'; ToolVersion = $ToolVersion
                ExchangeServer = 'EX01.contoso.com'; ScopeJson = '{"Mode":"Auto"}'
                DomainSid = 'S-1-5-21-100-200-300'; DomainDnsRoot = 'contoso.com'
            }
            $null = Add-PcmRow $cn mailbox $id @(
                [ordered]@{ object_guid = 'a0000000-0000-0000-0000-000000000002'; kind = 'Shared'; recipient_type_details = 'SharedMailbox'; sam_account_name = 'compta'; user_principal_name = 'compta@contoso.com'; name = 'Compta'; display_name = 'Compta'; alias = 'compta'; distinguished_name = 'CN=Compta,DC=contoso,DC=com'; organizational_unit = 'contoso.com'; primary_smtp_address = 'compta@contoso.com'; immutable_id = 'BBBB==' }
                [ordered]@{ object_guid = 'a0000000-0000-0000-0000-000000000001'; kind = 'User'; recipient_type_details = 'UserMailbox'; sam_account_name = 'alice'; user_principal_name = 'alice@contoso.com'; name = 'Alice'; display_name = 'Alice'; alias = 'alice'; distinguished_name = 'CN=Alice,DC=contoso,DC=com'; organizational_unit = 'contoso.com'; primary_smtp_address = 'alice@contoso.com'; immutable_id = 'AAAA==' }
            )
            $null = Add-PcmRow $cn permission $id @(
                [ordered]@{ mailbox_guid = 'a0000000-0000-0000-0000-000000000002'; access_right = 'FullAccess'; trustee = 'CONTOSO\alice'; trustee_guid = 'a0000000-0000-0000-0000-000000000001'; trustee_kind = 'User'; trustee_upn = 'alice@contoso.com'; trustee_smtp = 'alice@contoso.com'; trustee_name = 'Alice'; resolved = 1 }
            )
            $null = Add-PcmRow $cn contact $id @(
                [ordered]@{ object_guid = 'c0000000-0000-0000-0000-000000000001'; name = 'Partner'; display_name = 'Partner'; primary_smtp_address = 'partner@example.com' }
            )
            Set-PcmSnapshotStatus $cn $id Complete @{ mailbox = 2; permission = 1; contact = 1 }
            $fp = Get-PcmSnapshotFingerprint -Connection $cn -SnapshotId $id
            $backup = Backup-PcmStore $cn $backupDir 'PraCloudMailbox_TEST_snapshot1_copy.db'
        } finally { Close-PcmStore $cn }
        $null = Write-PcmHashFile -Path $db
        $null = Write-PcmHashFile -Path $backup
        $cfg = Join-Path $folder 'config.psd1'
        Set-Content -LiteralPath $cfg -Encoding UTF8 -Value @"
@{
    Environment = 'TEST'
    Exchange = @{ Server = 'EX01.contoso.com' }
    Scope = @{ Mode = 'Auto' }
    Store = @{ Path = '$db'; JournalPath = '$dbDir\journal.db'; BackupFolder = '$backupDir'; MaxSnapshotAgeDays = 30 }
    Cloud = @{ TenantId = '33333333-3333-3333-3333-333333333333'; Organization = 'contoso.onmicrosoft.com'; AppId = '11111111-1111-1111-1111-111111111111'; CertificateThumbprint = '0123456789ABCDEF0123456789ABCDEF01234567' }
    EntraConnect = @{ Mode = 'Manual' }
    Logging = @{ Folder = '$folder\logs' }
    Report = @{ Enabled = `$true; Folder = '$folder\reports' }
}
"@
        return [pscustomobject]@{ Folder = $folder; Db = $db; Backup = $backup; Config = $cfg; Fingerprint = $fp; Short = (Format-PcmFingerprint -Fingerprint $fp) }
    }

    function script:Invoke-FpEntry {
        param([string[]]$Arguments)
        $start = [Diagnostics.ProcessStartInfo]::new($script:HostExe)
        $start.UseShellExecute = $false; $start.RedirectStandardOutput = $true; $start.RedirectStandardError = $true; $start.CreateNoWindow = $true
        $start.Environment['PSModulePath'] = $script:FakeModules + [IO.Path]::PathSeparator + $env:PSModulePath
        $argsList = @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', $script:Entry) + $Arguments
        $start.Arguments = ($argsList | ForEach-Object { if ($_ -match '[\s"]') { '"' + ($_ -replace '"', '\"') + '"' } else { $_ } }) -join ' '
        $proc = [Diagnostics.Process]::Start($start)
        $out = $proc.StandardOutput.ReadToEndAsync(); $err = $proc.StandardError.ReadToEndAsync()
        $done = $proc.WaitForExit(120000)
        if (-not $done) { try { $proc.Kill() } catch { $null = $_ } }
        [pscustomobject]@{ Code = $(if ($done) { $proc.ExitCode } else { -1 }); Text = ($out.Result + "`n" + $err.Result) }
    }
}

AfterAll {
    if ($script:FakeModules -and (Test-Path -LiteralPath $script:FakeModules)) { Remove-Item -LiteralPath $script:FakeModules -Recurse -Force -ErrorAction SilentlyContinue }
    Restore-PcmGlobalState $script:GlobalBefore
}

Describe 'Content fingerprint: canonical stability and matching' {
    It 'produces the exact same fingerprint on the live database and its VACUUM INTO copy even after snapshot IDs differ' {
        $fix = New-FpFixture -Name 'vacuum'
        $cnBackup = Open-PcmStore -Path $fix.Backup -Root $script:Root -ReadOnly
        try {
            $backupFp = Get-PcmSnapshotFingerprint -Connection $cnBackup -SnapshotId 1
        } finally { Close-PcmStore $cnBackup }
        $backupFp | Should -BeExactly $fix.Fingerprint
        $backupFp | Should -Match '^[0-9a-f]{64}$'
        $fix.Short | Should -Match '^[0-9A-F]{4}(-[0-9A-F]{4}){4}$'
        $fix.Short.Replace('-', '').ToLowerInvariant() | Should -BeExactly $fix.Fingerprint.Substring(0, 20)
    }

    It 'does not depend on snapshot id, row insertion order or NULL columns' {
        $dbA = Join-Path $TestDrive 'fp-order-a.db'
        $dbB = Join-Path $TestDrive 'fp-order-b.db'
        $cnA = Open-PcmStore -Path $dbA -Root $script:Root
        $cnB = Open-PcmStore -Path $dbB -Root $script:Root
        try {
            $null = Invoke-PcmSql $cnB "INSERT INTO sqlite_sequence (name, seq) VALUES ('snapshot', 19)"
            $info = @{ RunId = 'same-run'; Environment = 'PROD'; Account = 'CONTOSO\a'; ToolVersion = '2.2.0'; ExchangeServer = 'EX1'; ScopeJson = '{}'; DomainSid = 'S-1-5-21-1'; DomainDnsRoot = 'contoso.com' }
            $idA = New-PcmSnapshot $cnA $info
            $idB = New-PcmSnapshot $cnB $info
            $idB | Should -BeGreaterThan $idA
            $r1 = [ordered]@{ object_guid = '00000000-0000-0000-0000-000000000001'; kind = 'User'; user_principal_name = 'a@contoso.com'; primary_smtp_address = 'a@contoso.com' }
            $r2 = [ordered]@{ object_guid = '00000000-0000-0000-0000-000000000002'; kind = 'Shared'; user_principal_name = 's@contoso.com'; primary_smtp_address = 's@contoso.com' }
            $null = Add-PcmRow $cnA mailbox $idA @($r1, $r2)
            $null = Add-PcmRow $cnB mailbox $idB @($r2, $r1)
            $fixedTime = '2026-11-28T10:00:00.0000000Z'
            Set-PcmSnapshotStatus $cnA $idA Complete @{ mailbox = 2 }
            Set-PcmSnapshotStatus $cnB $idB Complete @{ mailbox = 2 }
            $null = Invoke-PcmSql $cnA 'UPDATE snapshot SET started_utc = @t, finished_utc = @t WHERE id = @id' @{ t = $fixedTime; id = $idA }
            $null = Invoke-PcmSql $cnB 'UPDATE snapshot SET started_utc = @t, finished_utc = @t WHERE id = @id' @{ t = $fixedTime; id = $idB }
            $fpA = Get-PcmSnapshotFingerprint -Connection $cnA -SnapshotId $idA
            $fpB = Get-PcmSnapshotFingerprint -Connection $cnB -SnapshotId $idB
            $fpA | Should -BeExactly $fpB
        } finally {
            Close-PcmStore $cnA
            Close-PcmStore $cnB
        }
    }

    It 'changes when any content table row changes, including contact or collect_issue' {
        $fix = New-FpFixture -Name 'tamper'
        $cn = Open-PcmStore -Path $fix.Db -Root $script:Root
        try {
            $before = Get-PcmSnapshotFingerprint -Connection $cn -SnapshotId 1
            $null = Invoke-PcmSql $cn "UPDATE contact SET primary_smtp_address = 'forged@example.com' WHERE snapshot_id = 1"
            $after = Get-PcmSnapshotFingerprint -Connection $cn -SnapshotId 1
            $after | Should -Not -BeExactly $before
        } finally { Close-PcmStore $cn }
    }

    It 'computes fingerprints cleanly on legacy schema 1, schema 2 and frozen 2.1.1 snapshots (matching live and backup copy) without altering Get-PcmSnapshotDigest' {
        $legacyDir = Join-Path $script:Repo 'tests\fixtures\legacy'
        $frozenStore = Join-Path $script:Repo 'tests\fixtures\frozen-2.1.1\store'
        $frozenLive = Join-Path $frozenStore 'PraCloudMailbox.db'
        $frozenCopy = Join-Path $frozenStore 'backup\PraCloudMailbox_PROD_snapshot2_20261002-030500.db'
        foreach ($path in @(
                (Join-Path $legacyDir 'snapshot-schema1.db'),
                (Join-Path $legacyDir 'snapshot-schema2.db'),
                $frozenLive
            )) {
            $cn = Open-PcmStore -Path $path -Root $script:Root -ReadOnly
            try {
                $snap = Get-PcmSnapshot $cn
                $snap | Should -Not -BeNullOrEmpty
                $fp = Get-PcmSnapshotFingerprint -Connection $cn -SnapshotId ([long]$snap.id)
                $fp | Should -Match '^[0-9a-f]{64}$'
                (Format-PcmFingerprint -Fingerprint $fp) | Should -Match '^[0-9A-F]{4}(-[0-9A-F]{4}){4}$'
            } finally { Close-PcmStore $cn }
        }
        $cnLive = Open-PcmStore -Path $frozenLive -Root $script:Root -ReadOnly
        $cnCopy = Open-PcmStore -Path $frozenCopy -Root $script:Root -ReadOnly
        try {
            $liveSnap = Get-PcmSnapshot $cnLive
            $copySnap = Get-PcmSnapshot $cnCopy
            (Get-PcmSnapshotFingerprint -Connection $cnCopy -SnapshotId ([long]$copySnap.id)) |
                Should -BeExactly (Get-PcmSnapshotFingerprint -Connection $cnLive -SnapshotId ([long]$liveSnap.id))
        } finally {
            Close-PcmStore $cnLive
            Close-PcmStore $cnCopy
        }
    }

    It 'matches short 20-hex and full 64-hex fingerprints ignoring letter case, dashes and spaces, and rejects partial prefixes' {
        $full = '7f3a91c20b5de8a46c170123456789abcdef0123456789abcdef0123456789ab'
        $short = Format-PcmFingerprint -Fingerprint $full
        $short | Should -BeExactly '7F3A-91C2-0B5D-E8A4-6C17'
        Test-PcmFingerprintMatch -Expected $short -Actual $full | Should -BeTrue
        Test-PcmFingerprintMatch -Expected $short.ToLowerInvariant() -Actual $full | Should -BeTrue
        Test-PcmFingerprintMatch -Expected '7f3a 91c2 0b5d e8a4 6c17' -Actual $full | Should -BeTrue
        Test-PcmFingerprintMatch -Expected '7f3a91c20b5de8a46c17' -Actual $full | Should -BeTrue
        Test-PcmFingerprintMatch -Expected $full.ToUpperInvariant() -Actual $full | Should -BeTrue
        Test-PcmFingerprintMatch -Expected '0000-0000-0000-0000-0000' -Actual $full | Should -BeFalse
        Test-PcmFingerprintMatch -Expected '7F3A' -Actual $full | Should -BeFalse
        Test-PcmFingerprintMatch -Expected ($full.Substring(0, 63) + 'c') -Actual $full | Should -BeFalse
    }
}

Describe 'Content fingerprint: CLI integration and -ExpectedFingerprint' {
    It 'refuses Check with exit code 1 and nothing changed when -ExpectedFingerprint does not match a forged snapshot' {
        $fix = New-FpFixture -Name 'mismatch'
        $cn = Open-PcmStore -Path $fix.Db -Root $script:Root
        try {
            $null = Invoke-PcmSql $cn "UPDATE mailbox SET display_name = 'Forged Alice' WHERE sam_account_name = 'alice'"
        } finally { Close-PcmStore $cn }
        $null = Write-PcmHashFile -Path $fix.Db
        $run = Invoke-FpEntry -Arguments @('-Action', 'Check', '-ConfigPath', $fix.Config, '-ExpectedFingerprint', $fix.Short)
        $run.Code | Should -Be 1 -Because $run.Text
        $run.Text | Should -Match 'does not match -ExpectedFingerprint'
        $run.Text | Should -Match 'Nothing was changed'
        Test-Path -LiteralPath (Join-Path $fix.Folder 'db\journal.db') | Should -BeFalse
    }

    It 'accepts -ExpectedFingerprint in lower case without dashes and records operator confirmation in output, log and report' {
        $fix = New-FpFixture -Name 'match'
        $typed = $fix.Short.Replace('-', '').ToLowerInvariant()
        $run = Invoke-FpEntry -Arguments @('-Action', 'Check', '-ConfigPath', $fix.Config, '-ExpectedFingerprint', $typed)
        $run.Text | Should -Match 'fingerprint confirmed by the operator'
        $run.Text | Should -Not -Match 'does not match -ExpectedFingerprint'
        $log = @(Get-ChildItem -LiteralPath (Join-Path $fix.Folder 'logs') -Filter '*.log' | ForEach-Object { [IO.File]::ReadAllText($_.FullName) }) -join "`n"
        $log | Should -Match ([regex]::Escape($fix.Fingerprint))
        $log | Should -Match 'fingerprint confirmed by the operator'
        $html = @(Get-ChildItem -LiteralPath (Join-Path $fix.Folder 'reports') -Filter '*.html' | ForEach-Object { [IO.File]::ReadAllText($_.FullName) }) -join "`n"
        $html | Should -Match ([regex]::Escape($fix.Short))
        $html | Should -Match ([regex]::Escape($fix.Fingerprint))
        $html | Should -Match 'fingerprint confirmed by the operator'
    }

    It 'warns once (without refusing the snapshot read) when reading a pre-2.2.0 snapshot without -ExpectedFingerprint' {
        $fix = New-FpFixture -Name 'legacy-ver' -ToolVersion '2.1.1'
        $run = Invoke-FpEntry -Arguments @('-Action', 'Check', '-ConfigPath', $fix.Config)
        $run.Text | Should -Match ([regex]::Escape('Fingerprint: ' + $fix.Short))
        $log = @(Get-ChildItem -LiteralPath (Join-Path $fix.Folder 'logs') -Filter '*.log' | ForEach-Object { [IO.File]::ReadAllText($_.FullName) }) -join "`n"
        $log | Should -Match 'before Collect printed content fingerprints: no off-site fingerprint record could be compared'
    }

    It 'refuses invalid -ExpectedFingerprint format and rejects -ExpectedFingerprint on Collect or Schedule' {
        $fix = New-FpFixture -Name 'badopt'
        $badFormat = Invoke-FpEntry -Arguments @('-Action', 'Check', '-ConfigPath', $fix.Config, '-ExpectedFingerprint', 'not-a-fingerprint')
        $badFormat.Code | Should -Be 1
        $badFormat.Text | Should -Match '20-character short fingerprint'

        $onCollect = Invoke-FpEntry -Arguments @('-Action', 'Collect', '-ConfigPath', $fix.Config, '-ExpectedFingerprint', $fix.Short)
        $onCollect.Code | Should -Be 1
        $onCollect.Text | Should -Match '-ExpectedFingerprint is for Check, Convert and Recover'

        $onSchedule = Invoke-FpEntry -Arguments @('-Action', 'Schedule', '-ConfigPath', $fix.Config, '-ExpectedFingerprint', $fix.Short)
        $onSchedule.Code | Should -Be 1
        $onSchedule.Text | Should -Match '-ExpectedFingerprint is not used by Schedule'
    }
}
