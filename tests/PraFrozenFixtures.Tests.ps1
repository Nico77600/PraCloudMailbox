<#
.SYNOPSIS
    Frozen 2.1.1 stores: what the published 2.1.1 code wrote stays readable and keeps its digest (offline; synthetic data only).
.DESCRIPTION
    tests\fixtures\frozen-2.1.1 holds a snapshot database of schema 3 with two complete snapshots, its .sha256, the VACUUM INTO copy of the second snapshot with its .sha256, and a
    journal of schema 3 that holds a Convert batch in flight, a complete Convert batch and a Partial Recover of it. tools\New-FrozenFixtures.ps1 wrote them once with the tagged 2.1.1
    source on PowerShell 7.5. expected.json holds their SHA-256, the digest of every snapshot and the state of every batch. Every test works on a copy.
    The digest is built from values converted to text: it depends on the .NET runtime and on the SQLite library as on a column, so these tests must stay green after any change of either.
.NOTES
    Author  : Nicolas Fabert
    Version : 2.1.1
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
    $script:Gui = Import-Module (Join-Path $script:Root 'module\PRA.Gui.psm1') -Force -PassThru
    $script:Frozen = Join-Path $PSScriptRoot 'fixtures\frozen-2.1.1'
    $script:Expected = [IO.File]::ReadAllText((Join-Path $script:Frozen 'expected.json')) | ConvertFrom-Json
    $script:Work = Join-Path ([IO.Path]::GetTempPath()) ('PF-' + [guid]::NewGuid().ToString('N').Substring(0, 8))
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
    function script:Get-ColumnName($Connection, [string]$Table) { @(Invoke-PcmSql $Connection ('PRAGMA table_info({0})' -f $Table) -As Rows | ForEach-Object { [string]$_.name }) }
}

AfterAll {
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    Remove-Item -LiteralPath $script:Work -Recurse -Force -ErrorAction SilentlyContinue
    Remove-PcmTestPackage $script:Root
    Restore-PcmGlobalState $script:GlobalBefore
}

Describe 'Release 2.2.0 - the frozen 2.1.1 files' -Tag 'Release220Freeze' {
    It 'match the SHA-256 that was recorded when they were written' {
        foreach ($entry in @($script:Expected.snapshot, $script:Expected.backup, $script:Expected.journal)) {
            (Get-FileHash -LiteralPath (Join-Path $script:Frozen $entry.file.Replace('/', '\')) -Algorithm SHA256).Hash.ToLowerInvariant() | Should -BeExactly $entry.sha256 -Because $entry.file
        }
        foreach ($entry in @($script:Expected.snapshot, $script:Expected.backup)) {
            (Get-FileHash -LiteralPath (Join-Path $script:Frozen $entry.hashFile.Replace('/', '\')) -Algorithm SHA256).Hash.ToLowerInvariant() | Should -BeExactly $entry.hashFileSha256 -Because $entry.hashFile
        }
    }
    It 'say which release, which source, which PowerShell and which SQLite library wrote them' {
        $script:Expected.schema | Should -Be 1
        $script:Expected.writtenWith.release | Should -BeExactly '2.1.1'
        $script:Expected.writtenWith.sourceCommit | Should -Match '\A[0-9a-f]{40}\z'
        $script:Expected.writtenWith.powerShell | Should -Match '\A7\.5\.\d+\z'
        $script:Expected.writtenWith.systemDataSqlite | Should -BeExactly '1.0.119.0'
        $script:Expected.writtenWith.sqlite | Should -BeExactly '3.46.1'
    }
    It 'carry hash files that Collect would have written: the hash, two spaces, the file name' -ForEach @(
        @{ Name = 'snapshot' }, @{ Name = 'backup' }
    ) {
        $entry = $script:Expected.$Name
        $read = Read-PcmHashFile -Path (Join-Path $script:Frozen $entry.hashFile.Replace('/', '\'))
        $read.Valid | Should -BeTrue
        $read.Hash | Should -BeExactly $entry.sha256
        $read.FileName | Should -BeExactly (Split-Path $entry.file -Leaf)
        ([IO.File]::ReadAllText((Join-Path $script:Frozen $entry.hashFile.Replace('/', '\')))) | Should -BeExactly ('{0}  {1}{2}' -f $entry.sha256, (Split-Path $entry.file -Leaf), "`n")
    }
}

Describe 'Release 2.2.0 - the frozen snapshot database verifies against its .sha256' -Tag 'Release220Freeze' {
    It 'is Verified for the snapshot database and for the VACUUM INTO copy' -ForEach @(
        @{ Name = 'snapshot' }, @{ Name = 'backup' }
    ) {
        $path = Copy-Store $script:Expected.$Name.file
        $check = Test-PcmSnapshotHash -Path $path
        $check.State | Should -BeExactly 'Verified'
        $check.Actual | Should -BeExactly $script:Expected.$Name.sha256
        $check.Expected | Should -BeExactly $script:Expected.$Name.sha256
    }
    It 'is Changed after one byte differs, and NotVerifiable without its .sha256 file' {
        $path = Copy-Store $script:Expected.snapshot.file
        $bytes = [IO.File]::ReadAllBytes($path)
        $bytes[$bytes.Length - 1] = [byte]($bytes[$bytes.Length - 1] -bxor 0x01)
        [IO.File]::WriteAllBytes($path, $bytes)
        (Test-PcmSnapshotHash -Path $path).State | Should -BeExactly 'Changed'
        Remove-Item -LiteralPath ($path + '.sha256') -Force
        (Test-PcmSnapshotHash -Path $path).State | Should -BeExactly 'NotVerifiable'
    }
    It 'accepts the hash file in upper case and with a byte order mark, as 2.1.1 did' {
        $path = Copy-Store $script:Expected.snapshot.file
        [IO.File]::WriteAllText($path + '.sha256', $script:Expected.snapshot.sha256.ToUpperInvariant() + "`r`n", (New-Object Text.UTF8Encoding($true)))
        (Test-PcmSnapshotHash -Path $path).State | Should -BeExactly 'Verified'
    }
}

Describe 'Release 2.2.0 - the frozen snapshot digest' -Tag 'Release220Freeze' {
    It 'opens read-only as a schema 3 snapshot database with two complete snapshots, the last one is the second' {
        $path = Copy-Store $script:Expected.snapshot.file
        $cn = Open-PcmStore -Path $path -Root $script:Root -ReadOnly
        try {
            Invoke-PcmSql $cn "SELECT value FROM meta WHERE key = 'schema_version'" -As Scalar | Should -Be '3'
            Invoke-PcmSql $cn "SELECT value FROM meta WHERE key = 'kind'" -As Scalar | Should -Be 'Snapshot'
            $list = @(Get-PcmSnapshotList $cn)
            $list.Count | Should -Be 2
            @($list | Where-Object status -eq 'Complete').Count | Should -Be 2
            $last = Get-PcmSnapshot $cn
            [long]$last.id | Should -Be ([long]$script:Expected.snapshot.lastComplete)
            $last.run_id | Should -BeExactly 'run-frozen-0002'
            $last.exchange_server | Should -BeExactly 'SRV-EXCH01'
            $last.tool_version | Should -BeExactly '2.1.1'
        } finally { Close-PcmStore $cn }
    }
    It 'gives the digest that the published 2.1.1 code gave, for each snapshot, with the counts of rows that were written' {
        $path = Copy-Store $script:Expected.snapshot.file
        $cn = Open-PcmStore -Path $path -Root $script:Root -ReadOnly
        try {
            foreach ($snapshot in @($script:Expected.snapshot.snapshots)) {
                $id = [long]$snapshot.id
                @(Read-PcmTable $cn mailbox $id).Count | Should -Be ([int]$snapshot.mailbox)
                @(Read-PcmTable $cn permission $id).Count | Should -Be ([int]$snapshot.permission)
                @(Read-PcmTable $cn group_member $id).Count | Should -Be ([int]$snapshot.groupMember)
                Get-Digest $cn $id | Should -BeExactly $snapshot.digest -Because ('snapshot ' + $snapshot.id)
            }
        } finally { Close-PcmStore $cn }
    }
    It 'gives the same digest from the VACUUM INTO copy as from the snapshot it copies, and from the hash that the batch in flight holds' {
        $path = Copy-Store $script:Expected.backup.file
        $cn = Open-PcmStore -Path $path -Root $script:Root -ReadOnly
        try {
            $digest = Get-Digest $cn ([long]$script:Expected.backup.snapshotId)
            $digest | Should -BeExactly $script:Expected.backup.digest
            $digest | Should -BeExactly (@($script:Expected.snapshot.snapshots | Where-Object { [long]$_.id -eq [long]$script:Expected.backup.snapshotId })[0]).digest
            $flight = @($script:Expected.journal.batches | Where-Object id -eq $script:Expected.journal.convertInFlight)[0]
            $digest | Should -BeExactly $flight.snapshotHash
        } finally { Close-PcmStore $cn }
    }
    It 'does not change when the database is opened for writing: the open adds no column to a digested table' {
        $path = Copy-Store $script:Expected.snapshot.file
        $cn = Open-PcmStore -Path $path -Root $script:Root
        try {
            foreach ($snapshot in @($script:Expected.snapshot.snapshots)) { Get-Digest $cn ([long]$snapshot.id) | Should -BeExactly $snapshot.digest }
            foreach ($table in 'mailbox', 'permission', 'group_member') { (Get-ColumnName $cn $table) -join ',' | Should -BeExactly (@($script:Expected.snapshot.columns.$table) -join ',') }
        } finally { Close-PcmStore $cn }
    }
    It 'covers every column of the three digested tables and the order of the rows: a changed value or a swapped row changes it' {
        $path = Copy-Store $script:Expected.snapshot.file
        $cn = Open-PcmStore -Path $path -Root $script:Root
        try {
            $before = Get-Digest $cn 2
            $mailbox = @(Read-PcmTable $cn mailbox 2)
            $permission = @(Read-PcmTable $cn permission 2)
            $member = @(Read-PcmTable $cn group_member 2)
            $swapped = @($mailbox[1], $mailbox[0]) + @($mailbox | Select-Object -Skip 2)
            Get-PcmSnapshotDigest -Mailbox $swapped -Permission $permission -Member $member | Should -Not -BeExactly $before
            $null = Invoke-PcmSql $cn "UPDATE mailbox SET database = 'DB02' WHERE snapshot_id = 2 AND sam_account_name = 'adele.vance'"
            Get-Digest $cn 2 | Should -Not -BeExactly $before
            Get-Digest $cn 1 | Should -BeExactly (@($script:Expected.snapshot.snapshots | Where-Object { [long]$_.id -eq 1 })[0]).digest
        } finally { Close-PcmStore $cn }
    }
}

Describe 'Release 2.2.0 - the three digested tables keep the columns of 2.1.1 (schema contract)' -Tag 'Release220Freeze' {
    It 'holds, in the frozen database and in a database that the current code creates, the same columns in the same order' {
        $frozen = Open-PcmStore -Path (Copy-Store $script:Expected.snapshot.file) -Root $script:Root -ReadOnly
        $fresh = Open-PcmStore -Path (Join-Path $script:Work 'fresh-contract.db') -Root $script:Root
        try {
            foreach ($table in 'mailbox', 'permission', 'group_member') {
                $listed = @($script:Expected.snapshot.columns.$table)
                $listed.Count | Should -BeGreaterThan 8
                (Get-ColumnName $frozen $table) -join ',' | Should -BeExactly ($listed -join ',') -Because ('frozen ' + $table)
                (Get-ColumnName $fresh $table) -join ',' | Should -BeExactly ($listed -join ',') -Because ('current ' + $table)
            }
            $expectedTables = @($script:Expected.snapshot.tables | Where-Object { $_ -ne 'sqlite_sequence' })
            [Array]::Sort($expectedTables, [StringComparer]::Ordinal)
            $freshTables = @(Invoke-PcmSql $fresh "SELECT name FROM sqlite_master WHERE type = 'table' AND name <> 'sqlite_sequence' ORDER BY name" -As Rows | ForEach-Object { [string]$_.name })
            ($freshTables -join ',') | Should -BeExactly ($expectedTables -join ',')
        } finally { Close-PcmStore $frozen; Close-PcmStore $fresh }
    }
    It 'keeps SchemaVersion and JournalSchemaVersion at the values of 2.1.1: a new database and a new journal say 3' {
        $cn = Open-PcmStore -Path (Join-Path $script:Work 'fresh-version.db') -Root $script:Root
        try { Invoke-PcmSql $cn "SELECT value FROM meta WHERE key = 'schema_version'" -As Scalar | Should -Be '3' } finally { Close-PcmStore $cn }
        $cn = Open-PcmStore -Path (Join-Path $script:Work 'fresh-journal.db') -Root $script:Root -Kind Journal
        try { Invoke-PcmSql $cn "SELECT value FROM meta WHERE key = 'schema_version'" -As Scalar | Should -Be '3' } finally { Close-PcmStore $cn }
    }
}

Describe 'Release 2.2.0 - the frozen snapshot content is read as in 2.1.1' -Tag 'Release220Freeze' {
    It 'reads every kind of mailbox, the three rights, a group trustee and its members, and the captured lists' {
        $cn = Open-PcmStore -Path (Copy-Store $script:Expected.snapshot.file) -Root $script:Root -ReadOnly
        try {
            $mailboxes = @(Read-PcmTable $cn mailbox 2)
            @($mailboxes | ForEach-Object kind | Sort-Object -Unique) | Should -Be @('Equipment', 'Room', 'Shared', 'User')
            ($mailboxes | Where-Object sam_account_name -eq 'room-paris').resource_settings_json | Should -Match '"Capacity":8'
            ($mailboxes | Where-Object sam_account_name -eq 'accounting').grant_send_on_behalf_json | Should -BeExactly '["alex.wilber@contoso.com"]'
            ($mailboxes | Where-Object sam_account_name -eq 'adele.vance').immutable_id | Should -BeExactly ([Convert]::ToBase64String(([guid]'a0000000-0000-0000-0000-000000000001').ToByteArray()))
            $permissions = @(Read-PcmTable $cn permission 2)
            @($permissions | ForEach-Object access_right | Sort-Object -Unique) | Should -Be @('FullAccess', 'SendAs', 'SendOnBehalf')
            @($permissions | Where-Object trustee_kind -eq 'Group').Count | Should -Be 2
            @(Read-PcmTable $cn group_member 2).Count | Should -Be 2
            @(Read-PcmTable $cn contact 2).Count | Should -Be 2
            @(Read-PcmTable $cn distribution_group 2).Count | Should -Be 2
            @(Read-PcmTable $cn dl_member 2).Count | Should -Be 4
            @(Read-PcmTable $cn target_member 2).Count | Should -Be 2
            @(Read-PcmTable $cn collect_issue 2).Count | Should -Be 1
            @((Find-PcmTargetGroup $cn 2 'pra-WAVE1').Groups).Count | Should -Be 1
        } finally { Close-PcmStore $cn }
    }
    It 'shows the objects of the last snapshot in the window state, with the integrity of the file Verified' {
        $path = Copy-Store $script:Expected.snapshot.file
        $config = Join-Path $script:Work 'frozen.config.psd1'
        [IO.File]::WriteAllText($config, "@{ Environment = 'PROD'; Scope = @{ Mode = 'Auto' }; EntraConnect = @{ Mode = 'Manual' }; Store = @{ Path = '$($path.Replace("'", "''"))'; JournalPath = '$((Join-Path $script:Work 'none-journal.db').Replace("'", "''"))'; BackupFolder = '$((Join-Path $script:Work 'backup').Replace("'", "''"))' }; Logging = @{ Folder = '$((Join-Path $script:Work 'logs').Replace("'", "''"))' }; Report = @{ Folder = '$((Join-Path $script:Work 'reports').Replace("'", "''"))' } }", [Text.UTF8Encoding]::new($true))
        $state = Read-PcmGuiState -Root $script:Root -ConfigPath $config
        $state.ConfigError | Should -BeNullOrEmpty
        $state.SnapshotError | Should -BeNullOrEmpty
        @($state.Snapshots).Count | Should -Be 2
        @($state.Objects).Count | Should -Be 6
        [int]$state.Permissions | Should -Be 5
        $info = & $script:Gui { param($s) Get-PcmGuiSnapshotInfo -State $s } $state
        $info.Integrity | Should -BeExactly 'Verified'
        [long]$info.Id | Should -Be 2
    }
}

Describe 'Release 2.2.0 - the frozen journal is read as in 2.1.1' -Tag 'Release220Freeze' {
    It 'opens read-only as a journal of schema 3 and finds the batches that were written, by id in any letter case' {
        $cn = Open-PcmStore -Path (Copy-Store $script:Expected.journal.file) -Root $script:Root -Kind Journal -ReadOnly
        try {
            Invoke-PcmSql $cn "SELECT value FROM meta WHERE key = 'schema_version'" -As Scalar | Should -Be '3'
            Invoke-PcmSql $cn "SELECT value FROM meta WHERE key = 'kind'" -As Scalar | Should -Be 'Journal'
            @(Invoke-PcmSql $cn 'SELECT id FROM batch' -As Rows).Count | Should -Be 3
            foreach ($batch in @($script:Expected.journal.batches)) {
                $row = Get-PcmBatch $cn $batch.id.ToUpperInvariant()
                $row.id | Should -BeExactly $batch.id
                $row.action | Should -BeExactly $batch.action
                $row.status | Should -BeExactly $batch.status
                [string]$row.convert_batch | Should -BeExactly $batch.convertBatch
                [long]$row.snapshot_id | Should -Be ([long]$batch.snapshotId)
                $row.snapshot_run_id | Should -BeExactly $batch.snapshotRunId
                $row.snapshot_hash | Should -BeExactly $batch.snapshotHash
                $row.tenant_id | Should -BeExactly $batch.tenantId
                $items = @(Get-PcmBatchItem $cn $batch.id)
                $items.Count | Should -Be ([int]$batch.items)
                foreach ($state in 'Done', 'Running', 'Planned', 'Failed') { @($items | Where-Object status -eq $state).Count | Should -Be ([int]$batch.itemStatus.$state) -Because ($batch.id + ' ' + $state) }
                @(Invoke-PcmSql $cn 'SELECT 1 FROM batch_event WHERE batch_id = @b' @{ b = $batch.id } -As Rows).Count | Should -Be ([int]$batch.events)
                @(Get-PcmTenantChange $cn $batch.id).Count | Should -Be ([int]$batch.tenantChanges)
                @((Get-PcmBatchHistory $cn $batch.id).Runs | Where-Object { [string]$_.batch_id -eq $batch.id }).Count | Should -Be ([int]$batch.runs)
            }
        } finally { Close-PcmStore $cn }
    }
    It 'reads the Convert batch in flight as the last Convert batch, and the Partial Recover as the Recover batch of the complete Convert batch' {
        $cn = Open-PcmStore -Path (Copy-Store $script:Expected.journal.file) -Root $script:Root -Kind Journal -ReadOnly
        try {
            $last = Get-PcmBatch $cn -Action Convert
            $last.id | Should -BeExactly $script:Expected.journal.convertInFlight
            $last.status | Should -BeExactly 'Running'
            $recover = Get-PcmBatch $cn -Action Recover
            $recover.id | Should -BeExactly $script:Expected.journal.recoverPartial
            $recover.status | Should -BeExactly 'Partial'
            $recover.convert_batch | Should -BeExactly $script:Expected.journal.convertComplete
            @(Get-PcmBatchItem $cn $last.id | Where-Object { $_.entra_id }).Count | Should -Be 3
            (Get-PcmBatchItem $cn $last.id | Where-Object identity -eq 'accounting@contoso.com').step | Should -BeExactly 'Permissions'
            ((Get-PcmBatchItem $cn $last.id | Where-Object identity -eq 'adele.vance@contoso.com').original_json | ConvertFrom-Json).usageLocation | Should -BeExactly 'FR'
        } finally { Close-PcmStore $cn }
    }
    It 'names the snapshots that the batches still need, so that Collect keeps them' {
        $inUse = Get-PcmSnapshotInUse -JournalPath (Copy-Store $script:Expected.journal.file) -Root $script:Root
        $inUse.Readable | Should -BeTrue
        $found = @($inUse.Items | Sort-Object SnapshotId)
        $listed = @($script:Expected.journal.inUse)
        $found.Count | Should -Be $listed.Count
        for ($index = 0; $index -lt $listed.Count; $index++) {
            [long]$found[$index].SnapshotId | Should -Be ([long]$listed[$index].snapshotId)
            $found[$index].RunId | Should -BeExactly $listed[$index].runId
            $found[$index].Batch | Should -BeExactly $listed[$index].batch
        }
    }
    It 'opens for writing without changing the batches, and adds the run of a batch' {
        $path = Copy-Store $script:Expected.journal.file
        $cn = Open-PcmStore -Path $path -Root $script:Root -Kind Journal
        try {
            @(Invoke-PcmSql $cn 'SELECT id FROM batch' -As Rows).Count | Should -Be 3
            foreach ($column in 'snapshot_run_id', 'snapshot_hash', 'tenant_id') { (Get-ColumnName $cn 'batch') | Should -Contain $column }
            Add-PcmBatchRun $cn $script:Expected.journal.convertInFlight @{ RunId = 'run-journal-0004'; Action = 'Convert'; Mode = 'Apply'; Started = [datetime]::UtcNow; Account = 'CONTOSO\pra.operator'; ToolVersion = '2.1.1'; Status = 'Complete'; ExitCode = 0 }
            @((Get-PcmBatchHistory $cn $script:Expected.journal.convertInFlight).Runs).Count | Should -Be 2
        } finally { Close-PcmStore $cn }
    }
    It 'follows the batches in the window state: the Convert in flight can be continued, the Partial Recover leaves one object in the cloud' {
        $journal = Copy-Store $script:Expected.journal.file
        $snapshot = Copy-Store $script:Expected.snapshot.file
        $config = Join-Path $script:Work 'frozen-journal.config.psd1'
        [IO.File]::WriteAllText($config, "@{ Environment = 'PROD'; Scope = @{ Mode = 'Auto' }; EntraConnect = @{ Mode = 'Manual' }; Store = @{ Path = '$($snapshot.Replace("'", "''"))'; JournalPath = '$($journal.Replace("'", "''"))'; BackupFolder = '$((Join-Path $script:Work 'backup').Replace("'", "''"))' }; Logging = @{ Folder = '$((Join-Path $script:Work 'logs').Replace("'", "''"))' }; Report = @{ Folder = '$((Join-Path $script:Work 'reports').Replace("'", "''"))' } }", [Text.UTF8Encoding]::new($true))
        $state = Read-PcmGuiState -Root $script:Root -ConfigPath $config
        $state.JournalError | Should -BeNullOrEmpty
        @($state.Batches).Count | Should -Be 3
        @($state.Items).Count | Should -Be 10
        $summary = @(& $script:Gui { param($s) Get-PcmGuiBatchSummary -State $s } $state)
        $summary.Count | Should -Be 2
        $flight = @($summary | Where-Object Id -eq $script:Expected.journal.convertInFlight)[0]
        $flight.Status | Should -BeExactly 'Running'
        $flight.Objects | Should -Be 4
        $flight.Converted | Should -Be 2
        $flight.Left | Should -Be 3
        $complete = @($summary | Where-Object Id -eq $script:Expected.journal.convertComplete)[0]
        $complete.Status | Should -BeExactly 'Complete'
        $complete.Waiting | Should -Be 1
        $complete.Recover | Should -BeExactly 'Partial: 2 of 3 back'
        @($complete.OpenRecovers).Count | Should -Be 1
        @(Get-PcmGuiBatchEntry -State $state -Kind Follow).Count | Should -Be 3
        $continue = @(Get-PcmGuiBatchEntry -State $state -Kind ContinueConvert | Where-Object BatchId -eq $script:Expected.journal.convertInFlight)
        $continue.Count | Should -Be 1
        $continue[0].Selectable | Should -BeTrue
    }
}
