<#
.SYNOPSIS
    Regression assertions promoted from the former held-limits suite: verifies that 2.2.0 closes each documented
    forgery, SQLite foreign-object, console/log injection and CSV formula bypass scenario (offline; synthetic data only).
.NOTES
    Author  : Nicolas Fabert
    Version : 2.2.0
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
    $script:Frozen = Join-Path $PSScriptRoot 'fixtures\frozen-2.1.1'
    $script:Expected = [IO.File]::ReadAllText((Join-Path $script:Frozen 'expected.json')) | ConvertFrom-Json
    $script:Work = Join-Path ([IO.Path]::GetTempPath()) ('PLM-' + [guid]::NewGuid().ToString('N').Substring(0, 8))
    $null = New-Item -ItemType Directory -Path $script:Work -Force
    function script:Copy-Store([string]$Relative) {
        $folder = Join-Path $script:Work ([guid]::NewGuid().ToString('N').Substring(0, 6))
        $target = Join-Path $folder (Split-Path $Relative -Leaf)
        $null = New-Item -ItemType Directory -Path $folder -Force
        foreach ($suffix in '', '.sha256') {
            $source = Join-Path $script:Frozen ($Relative.Replace('/', '\') + $suffix)
            if (Test-Path -LiteralPath $source) { Copy-Item -LiteralPath $source -Destination ($target + $suffix) }
        }
        $target
    }
    function script:Get-Digest($Connection, [long]$Id) {
        Get-PcmSnapshotDigest -Mailbox @(Read-PcmTable $Connection mailbox $Id) -Permission @(Read-PcmTable $Connection permission $Id) -Member @(Read-PcmTable $Connection group_member $Id)
    }
    function script:New-RawSqliteConnection([string]$Path) {
        Import-PcmSqlite -Root $script:Root
        $b = [System.Data.SQLite.SQLiteConnectionStringBuilder]::new()
        $b.DataSource = $Path
        $b.FailIfMissing = $true
        $c = [System.Data.SQLite.SQLiteConnection]::new($b.ConnectionString)
        $c.Open()
        $c
    }
}

AfterAll {
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    Remove-Item -LiteralPath $script:Work -Recurse -Force -ErrorAction SilentlyContinue
    Remove-PcmTestPackage $script:Root
    Restore-PcmGlobalState $script:GlobalBefore
}

Describe 'Snapshot authenticity and journal seal against forged files' {
    It 'detects a forged snapshot whose .sha256 was rewritten when keyed .auth is checked' {
        $path = Copy-Store $script:Expected.snapshot.file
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

    It 'detects a forged batch snapshot_hash when journal batch sealing is checked' {
        $snapshot = Copy-Store $script:Expected.snapshot.file
        $journal = Copy-Store $script:Expected.journal.file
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
}

Describe 'SQLite foreign objects refused by default' {
    It 'refuses a snapshot database that carries a planted trigger before any write can run it' {
        $path = Copy-Store $script:Expected.snapshot.file
        $raw = New-RawSqliteConnection $path
        try {
            $cmd = $raw.CreateCommand()
            $cmd.CommandText = "CREATE TRIGGER planted AFTER INSERT ON snapshot BEGIN UPDATE mailbox SET kind = 'Shared' WHERE snapshot_id < NEW.id; END"
            $null = $cmd.ExecuteNonQuery()
        } finally { $raw.Close(); $raw.Dispose() }

        { Open-PcmStore -Path $path -Root $script:Root } | Should -Throw '*unexpected SQLite object*trigger*planted*'
    }

    It 'refuses a journal database that carries a planted trigger' {
        $path = Copy-Store $script:Expected.journal.file
        $raw = New-RawSqliteConnection $path
        try {
            $cmd = $raw.CreateCommand()
            $cmd.CommandText = "CREATE TRIGGER planted AFTER INSERT ON batch_item BEGIN UPDATE batch_item SET entra_id = '90000000-0000-0000-0000-0000000000ff'; END"
            $null = $cmd.ExecuteNonQuery()
        } finally { $raw.Close(); $raw.Dispose() }

        { Open-PcmStore -Path $path -Root $script:Root -Kind Journal } | Should -Throw '*unexpected SQLite object*trigger*planted*'
    }

    It 'refuses a journal database where a view replaces a journal table' {
        $path = Copy-Store $script:Expected.journal.file
        $raw = New-RawSqliteConnection $path
        try {
            $cmd = $raw.CreateCommand()
            $cmd.CommandText = "DROP TABLE tenant_change; CREATE VIEW tenant_change AS SELECT id AS batch_id, 'GroupSoa' AS kind, '80000000-0000-0000-0000-0000000000ff' AS target_id, '{}' AS original_json, 0 AS restored, updated_utc AS updated_utc FROM batch"
            $null = $cmd.ExecuteNonQuery()
        } finally { $raw.Close(); $raw.Dispose() }

        { Open-PcmStore -Path $path -Root $script:Root -Kind Journal } | Should -Throw '*unexpected SQLite object*view*tenant_change*'
    }
}

Describe 'Console, log and CSV sanitisation of hostile directory text' {
    It 'escapes escape sequences and bidirectional overrides to hex markers in both console and log' {
        $log = Join-Path $script:Work 'hostile.log'
        $name = "Evil" + [char]27 + "[31mRED" + [char]0x202E + "live`r`nINJECTED line"
        $console = & { Write-PcmLog -Context @{ LogFile = $log } -Message $name -Level Info } 6>&1 | ForEach-Object { [string]$_.MessageData.Message } | Out-String -NoNewline
        $console.Contains([string][char]27) | Should -BeFalse
        $console.Contains([string][char]0x202E) | Should -BeFalse
        $console | Should -Match '<0x1B>\[31mRED<0x202E>live \| INJECTED line'
        $text = [IO.File]::ReadAllText($log)
        $text.Contains([string][char]27) | Should -BeFalse
        $text.Contains([string][char]0x202E) | Should -BeFalse
        @($text -split "`r`n" | Where-Object { $_ }).Count | Should -Be 1
        $text | Should -Match '<0x1B>\[31mRED<0x202E>live \| INJECTED line'
    }

    It 'guards formula characters even after leading spaces or bidirectional overrides' {
        ConvertTo-PcmCsvCell '=1+1' | Should -BeExactly "'=1+1"
        ConvertTo-PcmCsvCell '@SUM(A1)' | Should -BeExactly "'@SUM(A1)"
        ConvertTo-PcmCsvCell ' =1+1' | Should -BeExactly "' =1+1"
        ConvertTo-PcmCsvCell ([string][char]0x202E + '=1+1') | Should -BeExactly ("'" + [string][char]0x202E + '=1+1')
    }
}
