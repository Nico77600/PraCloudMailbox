<#
.SYNOPSIS
    PRA Cloud Mailbox - snapshot .auth HMAC sidecars, journal batch seals and event hash chain tests (Pester 5+, offline).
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
    $script:EntryScript = Join-Path $script:Root 'Invoke-PraCloudMailbox.ps1'
    $script:Frozen = Join-Path $PSScriptRoot 'fixtures\frozen-2.1.1'
    $script:Expected = [IO.File]::ReadAllText((Join-Path $script:Frozen 'expected.json')) | ConvertFrom-Json
    function script:Copy-FrozenStore([string]$Relative, [string]$Folder) {
        $null = New-Item -ItemType Directory -Path $Folder -Force
        $target = Join-Path $Folder (Split-Path $Relative -Leaf)
        foreach ($suffix in '', '.sha256') {
            $source = Join-Path $script:Frozen ($Relative.Replace('/', '\') + $suffix)
            if (Test-Path -LiteralPath $source) { Copy-Item -LiteralPath $source -Destination ($target + $suffix) }
        }
        $target
    }
    $script:HostExe = (Get-Process -Id $PID).Path
    $script:FakeModules = Join-Path ([IO.Path]::GetTempPath()) ('PCM-AuthMods-' + [guid]::NewGuid().ToString('N').Substring(0, 8))
    foreach ($spec in @(@{ Name = 'Microsoft.Graph.Authentication'; Version = '2.41.1' }, @{ Name = 'ExchangeOnlineManagement'; Version = '3.10.1' })) {
        $modDir = Join-Path $script:FakeModules "$($spec.Name)\$($spec.Version)"
        $null = New-Item -ItemType Directory -Path $modDir -Force
        [IO.File]::WriteAllText((Join-Path $modDir "$($spec.Name).psd1"), "@{ ModuleVersion = '$($spec.Version)'; RootModule = '$($spec.Name).psm1' }`n", [Text.UTF8Encoding]::new($false))
        [IO.File]::WriteAllText((Join-Path $modDir "$($spec.Name).psm1"), "# stub`n", [Text.UTF8Encoding]::new($false))
    }

    function script:New-AuthTestSnapshot {
        param(
            [Parameter(Mandatory)][string]$Folder,
            [string]$Environment = 'PROD',
            [string]$RunId = '20261128-030000-auth1'
        )
        $dbPath = Join-Path $Folder 'PraCloudMailbox.db'
        $conn = Open-PcmStore -Path $dbPath -Kind Snapshot -Root $script:Root
        try {
            $id = New-PcmSnapshot $conn @{
                RunId = $RunId
                Environment = $Environment
                Account = 'CONTOSO\svc-pra'
                ToolVersion = '2.2.0'
                ExchangeServer = 'EX01.contoso.com'
                ScopeJson = '{"Mode":"Auto"}'
                DomainSid = 'S-1-5-21-1000-2000-3000'
                DomainDnsRoot = 'contoso.com'
            }
            $null = Add-PcmRow $conn mailbox $id @(
                [ordered]@{
                    object_guid = '11111111-1111-1111-1111-111111111111'
                    exchange_guid = '22222222-2222-2222-2222-222222222222'
                    kind = 'User'
                    recipient_type_details = 'UserMailbox'
                    sam_account_name = 'amartin'
                    user_principal_name = 'alice.martin@contoso.com'
                    name = 'Alice Martin'
                    display_name = 'Alice Martin'
                    alias = 'amartin'
                    distinguished_name = 'CN=Alice Martin,OU=Users,DC=contoso,DC=com'
                    organizational_unit = 'contoso.com/Users'
                    primary_smtp_address = 'alice.martin@contoso.com'
                    immutable_id = 'AAAA=='
                }
            )
            Set-PcmSnapshotStatus $conn $id Complete @{ mailbox = 1; permission = 0; group_member = 0 }
            $snap = Get-PcmSnapshot $conn -Id $id
            $fp = Get-PcmSnapshotFingerprint -Connection $conn -SnapshotId $id
        } finally {
            Close-PcmStore $conn
        }
        $null = Write-PcmHashFile -Path $dbPath
        return [pscustomobject]@{
            Path = $dbPath
            Snapshot = $snap
            Fingerprint = $fp
            RunId = $RunId
            Environment = $Environment
        }
    }

    function script:New-AuthTestJournal {
        param([Parameter(Mandatory)][string]$Folder, [string]$SnapshotRunId = '20261128-030000-auth1')
        $journalPath = Join-Path $Folder 'PraCloudMailbox-journal.db'
        $conn = Open-PcmStore -Path $journalPath -Kind Journal -Root $script:Root
        try {
            $batchId = New-PcmBatch $conn 'Convert' @{
                Environment = 'PROD'
                TenantId = '11111111-2222-3333-4444-555555555555'
                SnapshotId = 1
                SnapshotRunId = $SnapshotRunId
                SnapshotHash = ('a' * 64)
                Account = 'CONTOSO\adm-cloud'
                ToolVersion = '2.2.0'
                ScopeJson = '{"DomainSid":"S-1-5-21-1000-2000-3000","DomainDnsRoot":"contoso.com"}'
            }
            Set-PcmBatchItem $conn $batchId '11111111-1111-1111-1111-111111111111' @{
                kind = 'User'
                identity = 'alice.martin@contoso.com'
                entra_id = 'aaaaaaaa-aaaa-aaaa-aaaa-aaaaaaaaaaaa'
                status = 'Done'
                step = 'MailboxReady'
                original_json = '{"entraId":"aaaaaaaa-aaaa-aaaa-aaaa-aaaaaaaaaaaa","isCloudManaged":false,"exchangeGuid":"22222222-2222-2222-2222-222222222222","licences":[]}'
            }
            Set-PcmBatch $conn $batchId 'Complete' @{ done = 1; failed = 0; running = 0 }
        } finally {
            Close-PcmStore $conn
        }
        return [pscustomobject]@{ Path = $journalPath; BatchId = $batchId }
    }

    function script:Invoke-AuthEntry {
        param([string[]]$Arguments)
        $start = [Diagnostics.ProcessStartInfo]::new($script:HostExe)
        $start.UseShellExecute = $false; $start.RedirectStandardOutput = $true; $start.RedirectStandardError = $true; $start.CreateNoWindow = $true
        $start.Environment['PSModulePath'] = $script:FakeModules + [IO.Path]::PathSeparator + $env:PSModulePath
        $argsList = @('-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-File', $script:EntryScript) + $Arguments
        $start.Arguments = ($argsList | ForEach-Object { if ($_ -match '[\s"]') { '"' + ($_ -replace '"', '\"') + '"' } else { $_ } }) -join ' '
        $proc = [Diagnostics.Process]::Start($start)
        $out = $proc.StandardOutput.ReadToEndAsync(); $err = $proc.StandardError.ReadToEndAsync()
        $done = $proc.WaitForExit(60000)
        if (-not $done) { try { $proc.Kill() } catch { $null = $_ }; throw 'Entry script timed out.' }
        return [pscustomobject]@{ Code = $proc.ExitCode; Text = ($out.Result + "`n" + $err.Result) }
    }
}

AfterAll {
    if ($script:FakeModules -and (Test-Path -LiteralPath $script:FakeModules)) { Remove-Item -LiteralPath $script:FakeModules -Recurse -Force -ErrorAction SilentlyContinue }
    if ($script:Root -and (Test-Path -LiteralPath $script:Root)) { Remove-Item -LiteralPath $script:Root -Recurse -Force -ErrorAction SilentlyContinue }
    Restore-PcmGlobalState $script:GlobalBefore
}

Describe 'Key file generation and reading' {
    It 'creates a 32-byte hex key file with a private ACL and refuses overwrite without -Force' {
        $dir = Join-Path $TestDrive 'keyfile'
        $keyPath = Join-Path $dir 'snapshot.key'
        $created = New-PcmAuthKeyFile -Path $keyPath
        $created.Path | Should -Be ([IO.Path]::GetFullPath($keyPath))
        $created.KeyId | Should -Match '^[0-9a-f]{8}\z'
        $text = ([IO.File]::ReadAllText($keyPath)).Trim()
        $text | Should -Match '^[0-9a-f]{64}\z'

        $acl = Get-Acl -LiteralPath $keyPath
        $acl.AreAccessRulesProtected | Should -BeTrue

        $read = Read-PcmAuthKey -Path $keyPath
        $read.Bytes.Length | Should -Be 32
        $read.KeyId | Should -Be $created.KeyId

        { New-PcmAuthKeyFile -Path $keyPath } | Should -Throw '*already exists*'
        $overwritten = New-PcmAuthKeyFile -Path $keyPath -Force
        $overwritten.KeyId | Should -Match '^[0-9a-f]{8}\z'
    }

    It 'reads raw 32-byte key files and rejects malformed key files' {
        $dir = Join-Path $TestDrive 'rawkey'
        $null = New-Item -ItemType Directory -Path $dir -Force
        $rawPath = Join-Path $dir 'raw.key'
        $bytes = [byte[]](1..32)
        [IO.File]::WriteAllBytes($rawPath, $bytes)
        $read = Read-PcmAuthKey -Path $rawPath
        $read.Bytes.Length | Should -Be 32

        $badPath = Join-Path $dir 'bad.key'
        [IO.File]::WriteAllText($badPath, 'not-a-valid-key')
        { Read-PcmAuthKey -Path $badPath } | Should -Throw '*Invalid key file*'
    }
}

Describe 'Snapshot .auth HMAC sidecar' {
    It 'verifies an intact snapshot and detects file, metadata, content and key mismatches' {
        $dir = Join-Path $TestDrive 'snap-auth'
        $null = New-Item -ItemType Directory -Path $dir -Force
        $snapInfo = New-AuthTestSnapshot -Folder $dir
        $keyA = New-PcmAuthKeyFile -Path (Join-Path $dir 'keyA.key')
        $keyB = New-PcmAuthKeyFile -Path (Join-Path $dir 'keyB.key')

        $missing = Test-PcmAuthFile -Path $snapInfo.Path -KeyFile $keyA.Path -Environment $snapInfo.Environment -RunId $snapInfo.RunId -FinishedUtc ([string]$snapInfo.Snapshot.finished_utc) -ContentDigest $snapInfo.Fingerprint
        $missing.State | Should -Be 'Missing'

        $written = Write-PcmAuthFile -Path $snapInfo.Path -KeyFile $keyA.Path -Environment $snapInfo.Environment -RunId $snapInfo.RunId -FinishedUtc ([string]$snapInfo.Snapshot.finished_utc) -ContentDigest $snapInfo.Fingerprint
        Test-Path -LiteralPath $written.Path | Should -BeTrue
        $written.KeyId | Should -Be $keyA.KeyId

        $ok = Test-PcmAuthFile -Path $snapInfo.Path -KeyFile $keyA.Path -Environment $snapInfo.Environment -RunId $snapInfo.RunId -FinishedUtc ([string]$snapInfo.Snapshot.finished_utc) -ContentDigest $snapInfo.Fingerprint
        $ok.State | Should -Be 'Verified'
        $ok.KeyId | Should -Be $keyA.KeyId

        $noKey = Test-PcmAuthFile -Path $snapInfo.Path -KeyFile '' -Environment $snapInfo.Environment -RunId $snapInfo.RunId -FinishedUtc ([string]$snapInfo.Snapshot.finished_utc) -ContentDigest $snapInfo.Fingerprint
        $noKey.State | Should -Be 'NoKey'

        $wrongKey = Test-PcmAuthFile -Path $snapInfo.Path -KeyFile $keyB.Path -Environment $snapInfo.Environment -RunId $snapInfo.RunId -FinishedUtc ([string]$snapInfo.Snapshot.finished_utc) -ContentDigest $snapInfo.Fingerprint
        $wrongKey.State | Should -Be 'WrongKey'

        $wrongEnv = Test-PcmAuthFile -Path $snapInfo.Path -KeyFile $keyA.Path -Environment 'LAB' -RunId $snapInfo.RunId -FinishedUtc ([string]$snapInfo.Snapshot.finished_utc) -ContentDigest $snapInfo.Fingerprint
        $wrongEnv.State | Should -Be 'Invalid'

        $wrongDigest = Test-PcmAuthFile -Path $snapInfo.Path -KeyFile $keyA.Path -Environment $snapInfo.Environment -RunId $snapInfo.RunId -FinishedUtc ([string]$snapInfo.Snapshot.finished_utc) -ContentDigest ('f' * 64)
        $wrongDigest.State | Should -Be 'Invalid'

        $dbBytes = [IO.File]::ReadAllBytes($snapInfo.Path)
        $dbBytes[$dbBytes.Length - 1] = $dbBytes[$dbBytes.Length - 1] -bxor 0xFF
        [IO.File]::WriteAllBytes($snapInfo.Path, $dbBytes)
        $tampered = Test-PcmAuthFile -Path $snapInfo.Path -KeyFile $keyA.Path -Environment $snapInfo.Environment -RunId $snapInfo.RunId -FinishedUtc ([string]$snapInfo.Snapshot.finished_utc) -ContentDigest $snapInfo.Fingerprint
        $tampered.State | Should -Be 'Invalid'
    }

    It 'detects a forged snapshot whose .sha256 was rewritten when keyed .auth is checked' {
        $path = Copy-FrozenStore $script:Expected.snapshot.file (Join-Path $TestDrive 'forged-snapshot')
        $keyFile = Join-Path (Split-Path $path -Parent) 'auth.key'
        $null = New-PcmAuthKeyFile -Path $keyFile
        $cn = Open-PcmStore -Path $path -Root $script:Root -ReadOnly
        try { $fp = Get-PcmSnapshotFingerprint -Connection $cn -SnapshotId 2 } finally { Close-PcmStore $cn }
        $null = Write-PcmAuthFile -Path $path -KeyFile $keyFile -Environment 'PROD' -RunId 'run-0002' -FinishedUtc '2026-10-02T03:00:00Z' -ContentDigest $fp

        $cn = Open-PcmStore -Path $path -Root $script:Root
        try {
            $null = Invoke-PcmSql $cn "UPDATE mailbox SET kind = 'Shared' WHERE snapshot_id = 2 AND sam_account_name = 'alex.wilber'"
        } finally { Close-PcmStore $cn }
        $null = Write-PcmHashFile -Path $path
        (Test-PcmSnapshotHash -Path $path).State | Should -BeExactly 'Verified'
        $auth = Test-PcmAuthFile -Path $path -KeyFile $keyFile -Environment 'PROD' -RunId 'run-0002' -FinishedUtc '2026-10-02T03:00:00Z' -ContentDigest $fp
        $auth.State | Should -BeExactly 'Invalid'
    }
}

Describe 'Journal batch seal and event hash chain' {
    It 'detects a forged batch snapshot_hash when journal batch sealing is checked' {
        $journal = Copy-FrozenStore $script:Expected.journal.file (Join-Path $TestDrive 'forged-journal')
        $keyFile = Join-Path (Split-Path $journal -Parent) 'journal.key'
        $null = New-PcmAuthKeyFile -Path $keyFile
        $batchId = $script:Expected.journal.convertInFlight

        $jn = Open-PcmStore -Path $journal -Root $script:Root -Kind Journal
        try {
            $null = Set-PcmBatchSeal -Connection $jn -BatchId $batchId -KeyFile $keyFile
            (Test-PcmBatchSeal -Connection $jn -BatchId $batchId -KeyFile $keyFile).State | Should -BeExactly 'Verified'
            $null = Invoke-PcmSql $jn 'UPDATE batch SET snapshot_hash = @h WHERE id = @b' @{ h = ('f' * 64); b = $batchId }
            (Test-PcmBatchSeal -Connection $jn -BatchId $batchId -KeyFile $keyFile).State | Should -BeExactly 'Invalid'
        } finally { Close-PcmStore $jn }
    }

    It 'seals a batch, verifies it read-only without modifying bytes, and detects tampering' {
        $dir = Join-Path $TestDrive 'journal-seal'
        $null = New-Item -ItemType Directory -Path $dir -Force
        $jInfo = New-AuthTestJournal -Folder $dir
        $keyA = New-PcmAuthKeyFile -Path (Join-Path $dir 'sealA.key')
        $keyB = New-PcmAuthKeyFile -Path (Join-Path $dir 'sealB.key')

        $conn = Open-PcmStore -Path $jInfo.Path -Kind Journal -Root $script:Root
        try {
            $unsealed = Test-PcmBatchSeal -Connection $conn -BatchId $jInfo.BatchId -KeyFile $keyA.Path
            $unsealed.State | Should -Be 'Missing'

            $sealed = Set-PcmBatchSeal -Connection $conn -BatchId $jInfo.BatchId -KeyFile $keyA.Path
            $sealed.KeyId | Should -Be $keyA.KeyId
        } finally {
            Close-PcmStore $conn
        }

        $hashBefore = (Get-FileHash -LiteralPath $jInfo.Path -Algorithm SHA256).Hash
        $roConn = Open-PcmStore -Path $jInfo.Path -Kind Journal -Root $script:Root -ReadOnly
        try {
            (Test-PcmBatchSeal -Connection $roConn -BatchId $jInfo.BatchId -KeyFile $keyA.Path).State | Should -Be 'Verified'
            (Test-PcmBatchSeal -Connection $roConn -BatchId $jInfo.BatchId -KeyFile $keyB.Path).State | Should -Be 'WrongKey'
            (Test-PcmBatchSeal -Connection $roConn -BatchId $jInfo.BatchId -KeyFile '').State | Should -Be 'NoKey'
        } finally {
            Close-PcmStore $roConn
        }
        $hashAfter = (Get-FileHash -LiteralPath $jInfo.Path -Algorithm SHA256).Hash
        $hashAfter | Should -Be $hashBefore

        $rwConn = Open-PcmStore -Path $jInfo.Path -Kind Journal -Root $script:Root
        try {
            $null = Invoke-PcmSql $rwConn "UPDATE batch_item SET entra_id = 'bbbbbbbb-bbbb-bbbb-bbbb-bbbbbbbbbbbb' WHERE batch_id = @b" @{ b = $jInfo.BatchId }
            $tampered = Test-PcmBatchSeal -Connection $rwConn -BatchId $jInfo.BatchId -KeyFile $keyA.Path
            $tampered.State | Should -Be 'Invalid'
        } finally {
            Close-PcmStore $rwConn
        }
    }

    It 'chains batch_event rows and detects edits, deletions and partial chains' {
        $dir = Join-Path $TestDrive 'journal-chain'
        $null = New-Item -ItemType Directory -Path $dir -Force
        $jInfo = New-AuthTestJournal -Folder $dir

        $conn = Open-PcmStore -Path $jInfo.Path -Kind Journal -Root $script:Root
        try {
            (Test-PcmBatchEventChain -Connection $conn -BatchId $jInfo.BatchId).State | Should -Be 'Unchained'

            Add-PcmBatchEvent $conn $jInfo.BatchId '11111111-1111-1111-1111-111111111111' 'Step1' Ok 'first event' -Chain
            Add-PcmBatchEvent $conn $jInfo.BatchId '11111111-1111-1111-1111-111111111111' 'Step2' Ok 'second event' -Chain
            Add-PcmBatchEvent $conn $jInfo.BatchId '11111111-1111-1111-1111-111111111111' 'Step3' Ok 'third event' -Chain

            $verified = Test-PcmBatchEventChain -Connection $conn -BatchId $jInfo.BatchId
            $verified.State | Should -Be 'Verified'
            $verified.Count | Should -Be 3

            Add-PcmBatchEvent $conn $jInfo.BatchId '11111111-1111-1111-1111-111111111111' 'Step4' Info 'unchained tail'
            $partial = Test-PcmBatchEventChain -Connection $conn -BatchId $jInfo.BatchId
            $partial.State | Should -Be 'Partial'

            $null = Invoke-PcmSql $conn "DELETE FROM batch_event WHERE step = 'Step4'"
            $null = Invoke-PcmSql $conn "UPDATE batch_event SET detail = 'edited event' WHERE step = 'Step1'"
            $broken = Test-PcmBatchEventChain -Connection $conn -BatchId $jInfo.BatchId
            $broken.State | Should -Be 'Broken'
        } finally {
            Close-PcmStore $conn
        }
    }
}

Describe 'Configuration validation for Snapshot and Journal options' {
    It 'keeps all authenticity, seal and chaining options off by default' {
        $dir = Join-Path $TestDrive 'cfg-defaults'
        $null = New-Item -ItemType Directory -Path $dir -Force
        $cfgPath = Join-Path $dir 'config.psd1'
        @'
@{
    Environment = 'PROD'
    Scope = @{ Mode = 'Auto' }
    EntraConnect = @{ Mode = 'Manual' }
    Store = @{ Path = 'data\PraCloudMailbox.db'; BackupFolder = 'data\backup'; JournalPath = 'data\PraCloudMailbox-journal.db' }
}
'@ | Set-Content -LiteralPath $cfgPath -Encoding utf8
        $cfg = Import-PcmConfiguration -Path $cfgPath -Root $dir
        $cfg.Snapshot.Authenticate | Should -BeFalse
        $cfg.Snapshot.RequireAuthentication | Should -BeFalse
        $cfg.Journal.Seal | Should -BeFalse
        $cfg.Journal.RequireSeal | Should -BeFalse
        $cfg.Journal.ChainEvents | Should -BeFalse
    }

    It 'rejects Snapshot.Authenticate or Journal.Seal when their KeyFile is empty' {
        $dir = Join-Path $TestDrive 'cfg-invalid'
        $null = New-Item -ItemType Directory -Path $dir -Force
        $cfgSnap = Join-Path $dir 'bad-snap.psd1'
        @'
@{
    Environment = 'PROD'
    Scope = @{ Mode = 'Auto' }
    EntraConnect = @{ Mode = 'Manual' }
    Snapshot = @{ Authenticate = $true; KeyFile = '' }
}
'@ | Set-Content -LiteralPath $cfgSnap -Encoding utf8
        { Import-PcmConfiguration -Path $cfgSnap -Root $dir } | Should -Throw '*Snapshot.KeyFile*'

        $cfgJournal = Join-Path $dir 'bad-journal.psd1'
        @'
@{
    Environment = 'PROD'
    Scope = @{ Mode = 'Auto' }
    EntraConnect = @{ Mode = 'Manual' }
    Journal = @{ RequireSeal = $true; KeyFile = '' }
}
'@ | Set-Content -LiteralPath $cfgJournal -Encoding utf8
        { Import-PcmConfiguration -Path $cfgJournal -Root $dir } | Should -Throw '*Journal.KeyFile*'
    }
}

Describe 'Entry-script enforcement for .auth and journal seal' {
    It 'refuses Convert Apply when Snapshot.RequireAuthentication is true and .auth is tampered' {
        $dir = Join-Path $TestDrive 'e2e-auth-refuse'
        $storeDir = Join-Path $dir 'store'
        $null = New-Item -ItemType Directory -Path $storeDir, (Join-Path $storeDir 'backup'), (Join-Path $dir 'logs'), (Join-Path $dir 'reports') -Force
        $snapInfo = New-AuthTestSnapshot -Folder $storeDir
        $key = New-PcmAuthKeyFile -Path (Join-Path $dir 'snap.key')
        $auth = Write-PcmAuthFile -Path $snapInfo.Path -KeyFile $key.Path -Environment $snapInfo.Environment -RunId $snapInfo.RunId -FinishedUtc ([string]$snapInfo.Snapshot.finished_utc) -ContentDigest $snapInfo.Fingerprint
        $badContent = ([IO.File]::ReadAllText($auth.Path)) -replace 'hmac_sha256=[0-9a-f]{64}', ('hmac_sha256=' + ('0' * 64))
        [IO.File]::WriteAllText($auth.Path, $badContent)

        $cfgPath = Join-Path $dir 'config.psd1'
        @"
@{
    Environment = 'PROD'
    Exchange = @{ Server = 'EX01.contoso.com' }
    Scope = @{ Mode = 'Auto' }
    Store = @{
        Path = '$($snapInfo.Path.Replace("'","''"))'
        BackupFolder = '$((Join-Path $storeDir 'backup').Replace("'","''"))'
        JournalPath = '$((Join-Path $storeDir 'PraCloudMailbox-journal.db').Replace("'","''"))'
        MaxSnapshotAgeDays = 30
    }
    Cloud = @{ TenantId = '11111111-2222-3333-4444-555555555555'; Organization = 'contoso.onmicrosoft.com'; AppId = '22222222-2222-2222-2222-222222222222'; CertificateThumbprint = '0123456789ABCDEF0123456789ABCDEF01234567' }
    EntraConnect = @{ Mode = 'Manual' }
    Snapshot = @{ Authenticate = `$false; RequireAuthentication = `$true; KeyFile = '$($key.Path.Replace("'","''"))' }
    Logging = @{ Folder = '$((Join-Path $dir 'logs').Replace("'","''"))' }
    Report = @{ Enabled = `$true; Folder = '$((Join-Path $dir 'reports').Replace("'","''"))' }
}
"@ | Set-Content -LiteralPath $cfgPath -Encoding utf8

        $run = Invoke-AuthEntry -Arguments @('-Action', 'Convert', '-Mode', 'Apply', '-ConfigPath', $cfgPath, '-Force')
        $run.Code | Should -Be 1 -Because $run.Text
        $run.Text | Should -Match 'RequireAuthentication'
        Test-Path -LiteralPath (Join-Path $storeDir 'PraCloudMailbox-journal.db') | Should -BeFalse
    }

    It 'refuses Recover Apply when Journal.RequireSeal is true and batch seal is broken without touching the journal' {
        $dir = Join-Path $TestDrive 'e2e-seal-refuse'
        $storeDir = Join-Path $dir 'store'
        $null = New-Item -ItemType Directory -Path $storeDir, (Join-Path $storeDir 'backup'), (Join-Path $dir 'logs'), (Join-Path $dir 'reports') -Force
        $snapInfo = New-AuthTestSnapshot -Folder $storeDir
        $jInfo = New-AuthTestJournal -Folder $storeDir -SnapshotRunId $snapInfo.RunId
        $key = New-PcmAuthKeyFile -Path (Join-Path $dir 'journal.key')

        $conn = Open-PcmStore -Path $jInfo.Path -Kind Journal -Root $script:Root
        try {
            $null = Set-PcmBatchSeal -Connection $conn -BatchId $jInfo.BatchId -KeyFile $key.Path
            $null = Invoke-PcmSql $conn "UPDATE batch_item SET entra_id = 'cccccccc-cccc-cccc-cccc-cccccccccccc' WHERE batch_id = @b" @{ b = $jInfo.BatchId }
        } finally {
            Close-PcmStore $conn
        }
        $hashBefore = (Get-FileHash -LiteralPath $jInfo.Path -Algorithm SHA256).Hash

        $cfgPath = Join-Path $dir 'config.psd1'
        @"
@{
    Environment = 'PROD'
    Exchange = @{ Server = 'EX01.contoso.com' }
    Scope = @{ Mode = 'Auto' }
    Store = @{
        Path = '$($snapInfo.Path.Replace("'","''"))'
        BackupFolder = '$((Join-Path $storeDir 'backup').Replace("'","''"))'
        JournalPath = '$($jInfo.Path.Replace("'","''"))'
        MaxSnapshotAgeDays = 30
    }
    Cloud = @{ TenantId = '11111111-2222-3333-4444-555555555555'; Organization = 'contoso.onmicrosoft.com'; AppId = '22222222-2222-2222-2222-222222222222'; CertificateThumbprint = '0123456789ABCDEF0123456789ABCDEF01234567' }
    EntraConnect = @{ Mode = 'Manual' }
    Journal = @{ Seal = `$true; RequireSeal = `$true; KeyFile = '$($key.Path.Replace("'","''"))'; ChainEvents = `$true }
    Logging = @{ Folder = '$((Join-Path $dir 'logs').Replace("'","''"))' }
    Report = @{ Enabled = `$true; Folder = '$((Join-Path $dir 'reports').Replace("'","''"))' }
}
"@ | Set-Content -LiteralPath $cfgPath -Encoding utf8

        $run = Invoke-AuthEntry -Arguments @('-Action', 'Recover', '-Mode', 'Apply', '-Batch', $jInfo.BatchId, '-ConfigPath', $cfgPath, '-Force')
        $run.Code | Should -Be 1 -Because $run.Text
        $run.Text | Should -Match 'RequireSeal'
        (Get-FileHash -LiteralPath $jInfo.Path -Algorithm SHA256).Hash | Should -Be $hashBefore
    }
}
