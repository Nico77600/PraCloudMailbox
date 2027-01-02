<#
.SYNOPSIS
    PRA Cloud Mailbox - optional AES-256-GCM backup protection, -TestRestore and -Action Cleanup tests (Pester 5+, offline).
.NOTES
    Author  : Nicolas Fabert
#>
#Requires -Version 7.6

BeforeAll {
    . (Join-Path $PSScriptRoot 'GlobalState.ps1')
    $script:GlobalBefore = Save-PcmGlobalState
    $script:Repo = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '..'))
    . (Join-Path $PSScriptRoot 'IntegrityFixture.ps1')
    . (Join-Path $PSScriptRoot 'FileHolder.ps1')
    $script:Root = New-PcmTestPackage -Repository $script:Repo
    Import-Module (Join-Path $script:Root 'module\PRA.Common.psm1') -Force
    Import-Module (Join-Path $script:Root 'module\PRA.Store.psm1') -Force
    $script:EntryScript = Join-Path $script:Root 'Invoke-PraCloudMailbox.ps1'
    $script:HostExe = (Get-Process -Id $PID).Path
    $script:FakeModules = Join-Path ([IO.Path]::GetTempPath()) ('PCM-ProtMods-' + [guid]::NewGuid().ToString('N').Substring(0, 8))
    foreach ($spec in @(@{ Name = 'Microsoft.Graph.Authentication'; Version = '2.41.1' }, @{ Name = 'ExchangeOnlineManagement'; Version = '3.10.1' })) {
        $modDir = Join-Path $script:FakeModules "$($spec.Name)\$($spec.Version)"
        $null = New-Item -ItemType Directory -Path $modDir -Force
        [IO.File]::WriteAllText((Join-Path $modDir "$($spec.Name).psd1"), "@{ ModuleVersion = '$($spec.Version)'; RootModule = '$($spec.Name).psm1' }`n", [Text.UTF8Encoding]::new($false))
        [IO.File]::WriteAllText((Join-Path $modDir "$($spec.Name).psm1"), "# stub`n", [Text.UTF8Encoding]::new($false))
    }

    function script:New-ProtTestSnapshot {
        param([Parameter(Mandatory)][string]$DbPath, [string]$RunId = '20261128-030000-prot1')
        $folder = Split-Path -Parent $DbPath
        if ($folder -and -not (Test-Path -LiteralPath $folder)) { $null = New-Item -ItemType Directory -Path $folder -Force }
        $conn = Open-PcmStore -Path $DbPath -Kind Snapshot -Root $script:Root
        try {
            $id = New-PcmSnapshot $conn @{
                RunId = $RunId; Environment = 'PROD'; Account = 'CONTOSO\svc-pra'; ToolVersion = '2.2.0'
                ExchangeServer = 'EX01.contoso.com'; ScopeJson = '{"Mode":"Auto"}'
                DomainSid = 'S-1-5-21-1000-2000-3000'; DomainDnsRoot = 'contoso.com'
            }
            $null = Add-PcmRow $conn mailbox $id @(
                [ordered]@{
                    object_guid = '11111111-1111-1111-1111-111111111111'
                    exchange_guid = '22222222-2222-2222-2222-222222222222'
                    kind = 'User'; recipient_type_details = 'UserMailbox'; sam_account_name = 'amartin'
                    user_principal_name = 'alice.martin@contoso.com'; name = 'Alice Martin'; display_name = 'Alice Martin'
                    alias = 'amartin'; distinguished_name = 'CN=Alice Martin,OU=Users,DC=contoso,DC=com'
                    organizational_unit = 'contoso.com/Users'; primary_smtp_address = 'alice.martin@contoso.com'; immutable_id = 'AAAA=='
                }
            )
            Set-PcmSnapshotStatus $conn $id Complete @{ mailbox = 1; permission = 0; group_member = 0 }
            $records = @(Read-PcmTable $conn mailbox $id)
            $digest = Get-PcmSnapshotDigest -Mailbox $records -Permission @() -Member @()
            $fp = Get-PcmSnapshotFingerprint -Connection $conn -SnapshotId $id
        } finally { Close-PcmStore $conn }
        $null = Write-PcmHashFile -Path $DbPath
        return [pscustomobject]@{ Path = $DbPath; Digest = $digest; Fingerprint = $fp; Short = (Format-PcmFingerprint -Fingerprint $fp) }
    }

    function script:New-EphemeralRsaCert {
        param([string]$Subject = 'CN=PraCloudMailbox-Test')
        $rsa = [Security.Cryptography.RSA]::Create(2048)
        $req = [Security.Cryptography.X509Certificates.CertificateRequest]::new($Subject, $rsa, [Security.Cryptography.HashAlgorithmName]::SHA256, [Security.Cryptography.RSASignaturePadding]::Pkcs1)
        $cert = $req.CreateSelfSigned([datetimeoffset]::UtcNow.AddMinutes(-5), [datetimeoffset]::UtcNow.AddDays(30))
        $rsa.Dispose()
        return $cert
    }

    function script:Invoke-ProtEntry {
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

Describe 'Configuration validation for Storage and Cleanup' {
    It 'defaults to Storage.Protect Off and Cleanup floor 10 generations / 90 days' {
        $dir = Join-Path $TestDrive 'cfg-prot-default'
        $null = New-Item -ItemType Directory -Path $dir -Force
        $cfgPath = Join-Path $dir 'config.psd1'
        @'
@{
    Environment = 'PROD'
    Scope = @{ Mode = 'Auto' }
    EntraConnect = @{ Mode = 'Manual' }
}
'@ | Set-Content -LiteralPath $cfgPath -Encoding utf8
        $cfg = Import-PcmConfiguration -Path $cfgPath -Root $dir
        $cfg.Storage.Protect | Should -Be 'Off'
        $cfg.Cleanup.MinGenerations | Should -Be 10
        $cfg.Cleanup.MinDays | Should -Be 90
    }

    It 'enforces two distinct wrappers in KeyFile and Certificate modes' {
        $dir = Join-Path $TestDrive 'cfg-prot-invalid'
        $null = New-Item -ItemType Directory -Path $dir -Force
        $badKey1 = Join-Path $dir 'bad-key1.psd1'
        @'
@{
    Environment = 'PROD'; Scope = @{ Mode = 'Auto' }; EntraConnect = @{ Mode = 'Manual' }
    Storage = @{ Protect = 'KeyFile'; KeyFile = 'data\k1.key'; RecoveryKeyFile = '' }
}
'@ | Set-Content -LiteralPath $badKey1 -Encoding utf8
        { Import-PcmConfiguration -Path $badKey1 -Root $dir } | Should -Throw '*RecoveryKeyFile*'

        $badKey2 = Join-Path $dir 'bad-key2.psd1'
        @'
@{
    Environment = 'PROD'; Scope = @{ Mode = 'Auto' }; EntraConnect = @{ Mode = 'Manual' }
    Storage = @{ Protect = 'KeyFile'; KeyFile = 'data\k1.key'; RecoveryKeyFile = 'data\k1.key' }
}
'@ | Set-Content -LiteralPath $badKey2 -Encoding utf8
        { Import-PcmConfiguration -Path $badKey2 -Root $dir } | Should -Throw '*two distinct*'

        $badCert = Join-Path $dir 'bad-cert.psd1'
        @'
@{
    Environment = 'PROD'; Scope = @{ Mode = 'Auto' }; EntraConnect = @{ Mode = 'Manual' }
    Storage = @{ Protect = 'Certificate'; CertificateThumbprint = '0123456789ABCDEF0123456789ABCDEF01234567'; RecoveryCertificateThumbprint = '0123456789abcdef0123456789abcdef01234567' }
}
'@ | Set-Content -LiteralPath $badCert -Encoding utf8
        { Import-PcmConfiguration -Path $badCert -Root $dir } | Should -Throw '*two distinct*'
    }
}

Describe 'AES-256-GCM encrypted backup copies and key-loss recovery' {
    It 'encrypts in KeyFile mode, preserves digest/fingerprint, recovers with recovery key alone, and detects tampering' {
        $dir = Join-Path $TestDrive 'enc-keyfile'
        $null = New-Item -ItemType Directory -Path $dir -Force
        $snap = New-ProtTestSnapshot -DbPath (Join-Path $dir 'PraCloudMailbox_PROD_snapshot1_20261128-030000.db')
        $primaryKey = New-PcmAuthKeyFile -Path (Join-Path $dir 'primary.key')
        $recoveryKey = New-PcmAuthKeyFile -Path (Join-Path $dir 'recovery.key')
        $dupKeyPath = Join-Path $dir 'dup.key'
        Copy-Item -LiteralPath $primaryKey.Path -Destination $dupKeyPath

        { Protect-PcmBackupCopy -Path $snap.Path -Mode KeyFile -KeyFile $primaryKey.Path -RecoveryKeyFile $dupKeyPath } | Should -Throw '*same key material*'

        $enc = Protect-PcmBackupCopy -Path $snap.Path -Mode KeyFile -KeyFile $primaryKey.Path -RecoveryKeyFile $recoveryKey.Path
        Test-Path -LiteralPath $enc.Path | Should -BeTrue
        Test-Path -LiteralPath $snap.Path | Should -BeTrue
        $enc.PrimaryId | Should -Be $primaryKey.KeyId
        $enc.RecoveryId | Should -Be $recoveryKey.KeyId

        $outPrimary = Join-Path $dir 'restored-primary.db'
        $dec1 = Unprotect-PcmBackupCopy -Path $enc.Path -DestinationPath $outPrimary -KeyFile $primaryKey.Path
        $dec1.WrapperRole | Should -Be 'primary'

        $outRecovery = Join-Path $dir 'restored-recovery.db'
        $dec2 = Unprotect-PcmBackupCopy -Path $enc.Path -DestinationPath $outRecovery -KeyFile (Join-Path $dir 'missing.key') -RecoveryKeyFile $recoveryKey.Path
        $dec2.WrapperRole | Should -Be 'recovery'

        foreach ($restored in @($outPrimary, $outRecovery)) {
            $cn = Open-PcmStore -Path $restored -Root $script:Root -ReadOnly
            try {
                $s = Get-PcmSnapshot $cn
                $recs = @(Read-PcmTable $cn mailbox $s.id)
                (Get-PcmSnapshotDigest -Mailbox $recs -Permission @() -Member @()) | Should -Be $snap.Digest
                (Get-PcmSnapshotFingerprint -Connection $cn -SnapshotId ([long]$s.id)) | Should -Be $snap.Fingerprint
            } finally { Close-PcmStore $cn }
        }

        $tamperedPath = Join-Path $dir 'tampered.pcmenc'
        $bytes = [IO.File]::ReadAllBytes($enc.Path)
        $bytes[$bytes.Length - 1] = $bytes[$bytes.Length - 1] -bxor 0x5A
        [IO.File]::WriteAllBytes($tamperedPath, $bytes)
        $badOut = Join-Path $dir 'should-not-exist.db'
        { Unprotect-PcmBackupCopy -Path $tamperedPath -DestinationPath $badOut -KeyFile $primaryKey.Path } | Should -Throw '*AES-256-GCM authentication*'
        Test-Path -LiteralPath $badOut | Should -BeFalse
    }

    It 'encrypts and recovers in Certificate mode using two distinct RSA certificates' {
        $dir = Join-Path $TestDrive 'enc-cert'
        $null = New-Item -ItemType Directory -Path $dir -Force
        $snap = New-ProtTestSnapshot -DbPath (Join-Path $dir 'PraCloudMailbox_PROD_snapshot1_20261128-030001.db')
        $c1 = New-EphemeralRsaCert -Subject 'CN=PCM-Primary'
        $c2 = New-EphemeralRsaCert -Subject 'CN=PCM-Recovery'
        try {
            $enc = Protect-PcmBackupCopy -Path $snap.Path -Mode Certificate -Certificate $c1 -RecoveryCertificate $c2
            Test-Path -LiteralPath $enc.Path | Should -BeTrue
            $outRec = Join-Path $dir 'cert-recovery.db'
            $dec = Unprotect-PcmBackupCopy -Path $enc.Path -DestinationPath $outRec -RecoveryCertificate $c2
            $dec.WrapperRole | Should -Be 'recovery'
            (Get-FileHash -LiteralPath $outRec -Algorithm SHA256).Hash | Should -Be (Get-FileHash -LiteralPath $snap.Path -Algorithm SHA256).Hash
        } finally {
            $c1.Dispose(); $c2.Dispose()
        }
    }
}

Describe 'Entry-script -Action Check -TestRestore' {
    It 'decrypts the newest .pcmenc copy, matches clear sibling and -ExpectedFingerprint, records marker and cleans up temp folder' {
        $dir = Join-Path $TestDrive 'e2e-testrestore'
        $storeDir = Join-Path $dir 'store'
        $backupDir = Join-Path $storeDir 'backup'
        $null = New-Item -ItemType Directory -Path $storeDir, $backupDir, (Join-Path $dir 'logs'), (Join-Path $dir 'reports') -Force
        $backupDb = Join-Path $backupDir 'PraCloudMailbox_PROD_snapshot1_20261128-030000.db'
        $snap = New-ProtTestSnapshot -DbPath $backupDb
        $k1 = New-PcmAuthKeyFile -Path (Join-Path $dir 'p.key')
        $k2 = New-PcmAuthKeyFile -Path (Join-Path $dir 'r.key')
        $null = Protect-PcmBackupCopy -Path $backupDb -Mode KeyFile -KeyFile $k1.Path -RecoveryKeyFile $k2.Path

        $cfgPath = Join-Path $dir 'config.psd1'
        @"
@{
    Environment = 'PROD'
    Exchange = @{ Server = 'EX01.contoso.com' }
    Scope = @{ Mode = 'Auto' }
    Store = @{
        Path = '$((Join-Path $storeDir 'PraCloudMailbox.db').Replace("'","''"))'
        BackupFolder = '$($backupDir.Replace("'","''"))'
        JournalPath = '$((Join-Path $storeDir 'PraCloudMailbox-journal.db').Replace("'","''"))'
    }
    EntraConnect = @{ Mode = 'Manual' }
    Storage = @{ Protect = 'KeyFile'; KeyFile = '$($k1.Path.Replace("'","''"))'; RecoveryKeyFile = '$($k2.Path.Replace("'","''"))' }
    Logging = @{ Folder = '$((Join-Path $dir 'logs').Replace("'","''"))' }
    Report = @{ Enabled = `$true; Folder = '$((Join-Path $dir 'reports').Replace("'","''"))' }
}
"@ | Set-Content -LiteralPath $cfgPath -Encoding utf8

        $runOk = Invoke-ProtEntry -Arguments @('-Action', 'Check', '-TestRestore', '-ExpectedFingerprint', $snap.Short, '-ConfigPath', $cfgPath)
        $runOk.Code | Should -Be 0 -Because $runOk.Text
        $runOk.Text | Should -Match 'Matches clear sibling'
        $markerPath = Get-PcmRestoreTestMarkerPath -JournalPath (Join-Path $storeDir 'PraCloudMailbox-journal.db')
        Test-Path -LiteralPath $markerPath | Should -BeTrue
        $marker = Read-PcmRestoreTestMarker -Path $markerPath
        $marker.Fingerprint | Should -Be $snap.Fingerprint

        $runBad = Invoke-ProtEntry -Arguments @('-Action', 'Check', '-TestRestore', '-ExpectedFingerprint', 'AAAA-BBBB-CCCC-DDDD-EEEE', '-ConfigPath', $cfgPath)
        $runBad.Code | Should -Be 1 -Because $runBad.Text
        $runBad.Text | Should -Match 'does not match -ExpectedFingerprint'
    }
}

Describe 'Entry-script -Action Cleanup and minimum history floor' {
    It 'enforces the 10-generation / 90-day floor in Preview, explains every kept file, and refuses non-interactive Apply even with -Force' {
        $dir = Join-Path $TestDrive 'e2e-cleanup'
        $storeDir = Join-Path $dir 'store'
        $backupDir = Join-Path $storeDir 'backup'
        $logDir = Join-Path $dir 'logs'
        $repDir = Join-Path $dir 'reports'
        $null = New-Item -ItemType Directory -Path $storeDir, $backupDir, $logDir, $repDir -Force

        for ($i = 1; $i -le 12; $i++) {
            $bPath = Join-Path $backupDir ('PraCloudMailbox_PROD_snapshot{0}_202501{1:00}-020000.db' -f $i, $i)
            $null = New-ProtTestSnapshot -DbPath $bPath -RunId ("run-$i")
            $stamp = [datetime]::UtcNow.AddDays(-(130 - $i))
            [IO.File]::SetLastWriteTimeUtc($bPath, $stamp)
            [IO.File]::SetLastWriteTimeUtc($bPath + '.sha256', $stamp)
        }
        $k1 = New-PcmAuthKeyFile -Path (Join-Path $dir 'k1.key')
        $k2 = New-PcmAuthKeyFile -Path (Join-Path $dir 'k2.key')

        $cfgPath = Join-Path $dir 'config.psd1'
        @"
@{
    Environment = 'PROD'
    Exchange = @{ Server = 'EX01.contoso.com' }
    Scope = @{ Mode = 'Auto' }
    Store = @{
        Path = '$((Join-Path $storeDir 'PraCloudMailbox.db').Replace("'","''"))'
        BackupFolder = '$($backupDir.Replace("'","''"))'
        JournalPath = '$((Join-Path $storeDir 'PraCloudMailbox-journal.db').Replace("'","''"))'
    }
    EntraConnect = @{ Mode = 'Manual' }
    Storage = @{ Protect = 'KeyFile'; KeyFile = '$($k1.Path.Replace("'","''"))'; RecoveryKeyFile = '$($k2.Path.Replace("'","''"))' }
    Cleanup = @{ MinGenerations = 2; MinDays = 7 }
    Logging = @{ Folder = '$($logDir.Replace("'","''"))' }
    Report = @{ Enabled = `$true; Folder = '$($repDir.Replace("'","''"))' }
}
"@ | Set-Content -LiteralPath $cfgPath -Encoding utf8

        $prev = Invoke-ProtEntry -Arguments @('-Action', 'Cleanup', '-ConfigPath', $cfgPath)
        $prev.Code | Should -Be 0 -Because $prev.Text
        $prev.Text | Should -Match 'Cleanup floor enforced: keeping at least 10 generation\(s\) and 90 day\(s\)'
        $prev.Text | Should -Match 'kept: last verified copy'
        $prev.Text | Should -Match 'kept: last clear generation \(protection on\)'
        $prev.Text | Should -Match 'kept: among the newest 10'
        $prev.Text | Should -Match 'Preview only: 4 file\(s\) would be deleted'
        @(Get-ChildItem -LiteralPath $backupDir -Filter '*.db').Count | Should -Be 12

        $overridePrev = Invoke-ProtEntry -Arguments @('-Action', 'Cleanup', '-AllowBelowMinimumHistory', '-ConfigPath', $cfgPath)
        $overridePrev.Code | Should -Be 0 -Because $overridePrev.Text
        $overridePrev.Text | Should -Match 'Minimum history: at least 2 generation\(s\) and 7 day\(s\)'
        $overridePrev.Text | Should -Match 'Preview only: 20 file\(s\) would be deleted'

        $applyNonInt = Invoke-ProtEntry -Arguments @('-Action', 'Cleanup', '-Mode', 'Apply', '-Force', '-ConfigPath', $cfgPath)
        $applyNonInt.Code | Should -Be 1 -Because $applyNonInt.Text
        $applyNonInt.Text | Should -Match 'cannot run with -NonInteractive'
        @(Get-ChildItem -LiteralPath $backupDir -Filter '*.db').Count | Should -Be 12
    }
}

Describe 'Release 2.4.2 - the protected backup copy, when another program holds a file for a moment' {
    BeforeAll {
        function script:Set-MoveRetryTime([int]$Milliseconds) { & (Get-Module PRA.Store) { param($m) $script:PcmMoveRetry.TotalMilliseconds = $m } $Milliseconds }
        function script:New-ProtectWork {
            $folder = Join-Path $TestDrive ([guid]::NewGuid().ToString('N').Substring(0, 8))
            $null = New-Item -ItemType Directory -Path $folder
            $snap = New-ProtTestSnapshot -DbPath (Join-Path $folder 'PraCloudMailbox_PROD_snapshot1_20261128-030000.db')
            $primary = New-PcmAuthKeyFile -Path (Join-Path $folder 'primary.key')
            $recovery = New-PcmAuthKeyFile -Path (Join-Path $folder 'recovery.key')
            [pscustomobject]@{ Folder = $folder; Source = $snap.Path; Target = ($snap.Path + '.pcmenc'); Primary = $primary; Recovery = $recovery }
        }
        function script:Invoke-Protect { param($Work) Protect-PcmBackupCopy -Path $Work.Source -Mode KeyFile -KeyFile $Work.Primary.Path -RecoveryKeyFile $Work.Recovery.Path }
    }
    AfterEach { Set-MoveRetryTime 10000 }
    It 'writes the protected copy over an older one that is held for a moment, and the copy can be read' {
        $w = New-ProtectWork
        $null = Invoke-Protect $w
        Set-MoveRetryTime 8000
        $holder = [PcmTestFileHolder]::HoldFile($w.Target, 700)
        try { $enc = Invoke-Protect $w } finally { $holder.Dispose() }
        $holder.Total | Should -Be 1
        $out = Join-Path $w.Folder 'restored.db'
        $null = Unprotect-PcmBackupCopy -Path $enc.Path -DestinationPath $out -KeyFile $w.Primary.Path
        (Get-FileHash -LiteralPath $out -Algorithm SHA256).Hash | Should -BeExactly (Get-FileHash -LiteralPath $w.Source -Algorithm SHA256).Hash
        @(Get-ChildItem -LiteralPath $w.Folder -Filter '*.tmp.*').Count | Should -Be 0
    }
    It 'writes the protected copy when its temporary file is held for a moment' {
        $w = New-ProtectWork
        Set-MoveRetryTime 8000
        $caught = $false
        for ($try = 0; $try -lt 300 -and -not $caught; $try++) {
            $holder = [PcmTestFileHolder]::HoldNext($w.Folder, '*.pcmenc.tmp.*', 400)
            try { $enc = Invoke-Protect $w } finally { $caught = ($holder.Total -ge 1); $holder.Dispose() }
        }
        $caught | Should -BeTrue -Because 'the temporary file was held while the move was tried'
        $out = Join-Path $w.Folder 'restored.db'
        $null = Unprotect-PcmBackupCopy -Path $enc.Path -DestinationPath $out -KeyFile $w.Primary.Path
        (Get-FileHash -LiteralPath $out -Algorithm SHA256).Hash | Should -BeExactly (Get-FileHash -LiteralPath $w.Source -Algorithm SHA256).Hash
        @(Get-ChildItem -LiteralPath $w.Folder -Filter '*.tmp.*').Count | Should -Be 0
    }
    It 'says plainly that another program holds the file when it stays held, in a bounded time, and leaves the clear copy and the older protected copy as they are' {
        $w = New-ProtectWork
        $null = Invoke-Protect $w
        $olderHash = (Get-FileHash -LiteralPath $w.Target -Algorithm SHA256).Hash
        $clearHash = (Get-FileHash -LiteralPath $w.Source -Algorithm SHA256).Hash
        Set-MoveRetryTime 1500
        $holder = [PcmTestFileHolder]::HoldFile($w.Target, 0)
        $clock = [Diagnostics.Stopwatch]::StartNew()
        $failure = $null
        try { try { $null = Invoke-Protect $w } catch { $failure = $_.Exception.Message } } finally { $holder.Dispose() }
        $failure | Should -BeExactly ((('The file {0} could not be put in place: another program (often the antivirus) holds it or the temporary file beside it. Wait for that program to finish, or exclude the folder {1} from its scan, then run the same command again.') -f $w.Target, $w.Folder))
        $clock.Elapsed.TotalSeconds | Should -BeLessThan 12
        (Get-FileHash -LiteralPath $w.Target -Algorithm SHA256).Hash | Should -BeExactly $olderHash
        (Get-FileHash -LiteralPath $w.Source -Algorithm SHA256).Hash | Should -BeExactly $clearHash
        @(Get-ChildItem -LiteralPath $w.Folder -Filter '*.tmp.*').Count | Should -Be 0
    }
}