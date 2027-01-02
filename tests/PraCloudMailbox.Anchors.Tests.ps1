<#
.SYNOPSIS
    PRA Cloud Mailbox - cloud-anchored checks and keyless visibility: Recover anchors, first-seen ledger, trustees and changes in the Convert plan, journal values against the
    configuration, domain identity of the snapshot, journal opened read-only (offline; synthetic data only).
.DESCRIPTION
    The pure functions are tested on their own; the runs of Convert and Recover are tested against the in-memory tenant (tests\FakeTenant.ps1). Nothing reaches Microsoft 365,
    Active Directory or Entra Connect.
.NOTES
    Author  : Nicolas Fabert
#>
#Requires -Version 7.6

BeforeAll {
    . (Join-Path $PSScriptRoot 'GlobalState.ps1')
    $script:GlobalBefore = Save-PcmGlobalState
}

AfterAll {
    Restore-PcmGlobalState $script:GlobalBefore
}

Describe 'Release 2.2.0 - first-seen ledger of the snapshots read on a host' -Tag 'Release220Anchors' {
    BeforeAll {
        $script:Repo = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '..'))
        . (Join-Path $PSScriptRoot 'IntegrityFixture.ps1')
        $script:Package = New-PcmTestPackage -Repository $script:Repo
        Import-Module (Join-Path $script:Package 'module\PRA.Common.psm1') -Force
        Import-Module (Join-Path $script:Package 'module\PRA.Store.psm1') -Force
        $script:D1 = 'a' * 64
        $script:D2 = 'b' * 64
        function script:Read-Ledger([string]$Path) { @([IO.File]::ReadAllLines($Path) | Where-Object { $_ }) }
    }
    AfterAll { Remove-PcmTestPackage $script:Package }
    BeforeEach {
        $script:Folder = Join-Path $TestDrive ([guid]::NewGuid().ToString('N'))
        $null = New-Item -ItemType Directory -Path $script:Folder
        $script:Ledger = Get-PcmSeenLedgerPath -JournalPath (Join-Path $script:Folder 'journal.db')
        $script:Now = [datetime]::new(2026, 11, 20, 8, 0, 0, [DateTimeKind]::Utc)
    }

    It 'sits in the folder of the journal and holds one line per run, written once, with nothing to report the first time' {
        $script:Ledger | Should -Be (Join-Path $script:Folder 'PraCloudMailbox-seen.txt')
        $first = Update-PcmSeenLedger -Path $script:Ledger -RunId 'run-0001' -Digest $script:D1 -Environment 'PROD' -SnapshotId 4 -FileName 'PraCloudMailbox.db' -Account 'CONTOSO\admin' -Now $script:Now
        $first.Recorded | Should -BeTrue
        @($first.Findings).Count | Should -Be 0
        $first.Problem | Should -BeNullOrEmpty
        $again = Update-PcmSeenLedger -Path $script:Ledger -RunId 'run-0001' -Digest $script:D1 -Environment 'PROD' -SnapshotId 4 -FileName 'PraCloudMailbox.db' -Account 'CONTOSO\admin' -Now $script:Now.AddMinutes(5)
        $again.Recorded | Should -BeFalse
        @($again.Findings).Count | Should -Be 0
        $lines = @(Read-Ledger $script:Ledger)
        $lines.Count | Should -Be 1
        $parts = $lines[0].Split("`t")
        $parts[0] | Should -BeExactly 'PCMSEEN1'
        $parts[1] | Should -BeExactly 'run-0001'
        $parts[2] | Should -BeExactly $script:D1
        $parts[3] | Should -BeExactly '2026-11-20T08:00:00.0000000Z'
        $parts[6] | Should -BeExactly 'PROD'
    }

    It 'reports a known run id that comes back with another content, with both digests, and keeps the first line' {
        $null = Update-PcmSeenLedger -Path $script:Ledger -RunId 'run-0001' -Digest $script:D1 -Environment 'PROD' -Now $script:Now
        $second = Update-PcmSeenLedger -Path $script:Ledger -RunId 'RUN-0001' -Digest $script:D2 -Environment 'PROD' -Now $script:Now.AddHours(2)
        $second.Recorded | Should -BeFalse
        @($second.Findings).Count | Should -Be 1
        $second.Findings[0].Code | Should -BeExactly 'SNAPSHOT_REPLAYED_DIFFERENT'
        $second.Findings[0].OldDigest | Should -BeExactly $script:D1
        $second.Findings[0].NewDigest | Should -BeExactly $script:D2
        @(Read-Ledger $script:Ledger).Count | Should -Be 1
        $same = Update-PcmSeenLedger -Path $script:Ledger -RunId 'run-0001' -Digest $script:D1.ToUpperInvariant() -Environment 'PROD' -Now $script:Now.AddHours(3)
        @($same.Findings).Count | Should -Be 0
    }

    It 'reports a run id never seen, once, when the last one read is more than a day old or belongs to another Environment, and not for the daily rhythm' {
        $null = Update-PcmSeenLedger -Path $script:Ledger -RunId 'run-0001' -Digest $script:D1 -Environment 'PROD' -Now $script:Now
        $daily = Update-PcmSeenLedger -Path $script:Ledger -RunId 'run-0002' -Digest $script:D2 -Environment 'PROD' -Now $script:Now.AddHours(20)
        @($daily.Findings).Count | Should -Be 0
        $gap = Update-PcmSeenLedger -Path $script:Ledger -RunId 'run-0003' -Digest ('c' * 64) -Environment 'PROD' -Now $script:Now.AddDays(5)
        @($gap.Findings).Count | Should -Be 1
        $gap.Findings[0].Code | Should -BeExactly 'SNAPSHOT_FIRST_SEEN'
        $gap.Findings[0].LastRunId | Should -BeExactly 'run-0002'
        $gap.Findings[0].Reason | Should -BeExactly 'Gap'
        $once = Update-PcmSeenLedger -Path $script:Ledger -RunId 'run-0003' -Digest ('c' * 64) -Environment 'PROD' -Now $script:Now.AddDays(5).AddMinutes(1)
        @($once.Findings).Count | Should -Be 0
        $other = Update-PcmSeenLedger -Path $script:Ledger -RunId 'run-0004' -Digest ('d' * 64) -Environment 'TEST' -Now $script:Now.AddDays(5).AddMinutes(2)
        @($other.Findings).Count | Should -Be 1
        $other.Findings[0].Reason | Should -BeExactly 'Environment'
        @(Read-Ledger $script:Ledger).Count | Should -Be 4
    }

    It 'never stops a run on a ledger that is empty, truncated, binary or unreadable: the problem is described and the run goes on (<Case>)' -ForEach @(
        @{ Case = 'empty'; Content = [byte[]]@() }
        @{ Case = 'text that is no ledger'; Content = [Text.Encoding]::UTF8.GetBytes("this is not a ledger`nsecond line`n") }
        @{ Case = 'truncated line'; Content = [Text.Encoding]::UTF8.GetBytes("PCMSEEN1`trun-0000`t" + ('a' * 10)) }
        @{ Case = 'binary'; Content = [byte[]](0, 1, 2, 255, 254, 10, 200, 0, 0) }
    ) {
        [IO.File]::WriteAllBytes($script:Ledger, $Content)
        $result = Update-PcmSeenLedger -Path $script:Ledger -RunId 'run-0001' -Digest $script:D1 -Environment 'PROD' -Now $script:Now
        $result.Recorded | Should -BeTrue
        if ($Case -ne 'empty') { $result.Problem | Should -Match 'could not be read' }
        @(Read-Ledger $script:Ledger | Where-Object { $_ -like 'PCMSEEN1*run-0001*' }).Count | Should -Be 1
        $replay = Update-PcmSeenLedger -Path $script:Ledger -RunId 'run-0001' -Digest $script:D2 -Environment 'PROD' -Now $script:Now.AddMinutes(1)
        @($replay.Findings).Count | Should -Be 1
    }

    It 'describes a ledger that cannot be written instead of throwing, and creates nothing when the folder does not exist' {
        $null = New-Item -ItemType Directory -Path $script:Ledger
        $blocked = Update-PcmSeenLedger -Path $script:Ledger -RunId 'run-0001' -Digest $script:D1 -Environment 'PROD' -Now $script:Now
        $blocked.Recorded | Should -BeFalse
        $blocked.Problem | Should -Not -BeNullOrEmpty
        $missing = Join-Path $TestDrive 'no-such-folder\PraCloudMailbox-seen.txt'
        $skipped = Update-PcmSeenLedger -Path $missing -RunId 'run-0001' -Digest $script:D1 -Environment 'PROD' -Now $script:Now
        $skipped.Skipped | Should -BeTrue
        Test-Path -LiteralPath (Split-Path $missing -Parent) | Should -BeFalse
    }

    It 'writes control characters of the names as spaces so that a name cannot make a second line' {
        $null = Update-PcmSeenLedger -Path $script:Ledger -RunId "run`r`n0001" -Digest $script:D1 -Environment "PR`tOD" -FileName "a`nb.db" -Account "CON`e[31mTOSO" -Now $script:Now
        $lines = @(Read-Ledger $script:Ledger)
        $lines.Count | Should -Be 1
        $lines[0].Split("`t").Count | Should -Be 8
    }
}

Describe 'Release 2.2.0 - what changed since the previous snapshot' -Tag 'Release220Anchors' {
    BeforeAll {
        $script:Repo = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '..'))
        . (Join-Path $PSScriptRoot 'IntegrityFixture.ps1')
        $script:Package = New-PcmTestPackage -Repository $script:Repo
        Import-Module (Join-Path $script:Package 'module\PRA.Common.psm1') -Force
        Import-Module (Join-Path $script:Package 'module\PRA.Store.psm1') -Force
        function script:New-Box([string]$Guid, [string]$Kind, [string]$Upn) { [pscustomobject]@{ object_guid = $Guid; kind = $Kind; user_principal_name = $Upn; primary_smtp_address = $Upn } }
        function script:New-Right([string]$Mailbox, [string]$Right, [string]$Trustee, [string]$Guid = '') { [pscustomobject]@{ mailbox_guid = $Mailbox; access_right = $Right; trustee = "CONTOSO\$Trustee"; trustee_guid = $Guid; trustee_upn = "$Trustee@contoso.com"; trustee_smtp = $null; trustee_name = $Trustee } }
    }
    AfterAll { Remove-PcmTestPackage $script:Package }

    It 'finds a user that became a shared mailbox and a trustee that was added, and counts what did not change' {
        $before = @((New-Box 'g1' 'User' 'alice@contoso.com'), (New-Box 'g2' 'User' 'bob@contoso.com'), (New-Box 'g3' 'Shared' 'sales@contoso.com'), (New-Box 'g4' 'User' 'gone@contoso.com'))
        $now = @((New-Box 'g1' 'User' 'alice@contoso.com'), (New-Box 'G2' 'Shared' 'bob@contoso.com'), (New-Box 'g3' 'Shared' 'sales@contoso.com'), (New-Box 'g5' 'Shared' 'new@contoso.com'))
        $rightsBefore = @((New-Right 'g3' 'FullAccess' 'alice' 'u1'))
        $rightsNow = @((New-Right 'g3' 'FullAccess' 'alice' 'u1'), (New-Right 'g3' 'FullAccess' 'mallory' 'u9'), (New-Right 'g2' 'SendAs' 'mallory' 'u9'), (New-Right 'g5' 'FullAccess' 'mallory' 'u9'))
        $change = Get-PcmSnapshotChange -Record $now -Permission $rightsNow -PreviousRecord $before -PreviousPermission $rightsBefore
        @($change.KindChanged).Count | Should -Be 1
        $change.KindChanged[0].Identity | Should -Be 'bob@contoso.com'
        $change.KindChanged[0].From | Should -Be 'User'
        $change.KindChanged[0].To | Should -Be 'Shared'
        @($change.Added.Identity) | Should -Be @('new@contoso.com')
        @($change.Removed.Identity) | Should -Be @('gone@contoso.com')
        @($change.TrusteeAdded).Count | Should -Be 2
        @($change.TrusteeAdded | Where-Object { $_.Identity -eq 'sales@contoso.com' -and $_.Right -eq 'FullAccess' -and $_.Trustee -eq 'mallory@contoso.com' }).Count | Should -Be 1
        @($change.TrusteeAdded | Where-Object { $_.Identity -eq 'bob@contoso.com' -and $_.Right -eq 'SendAs' }).Count | Should -Be 1
        @($change.TrusteeRemoved).Count | Should -Be 0
        $change.Unchanged | Should -Be 2
    }

    It 'sees a removed trustee, and nothing when the two snapshots are the same' {
        $boxes = @((New-Box 'g3' 'Shared' 'sales@contoso.com'))
        $rights = @((New-Right 'g3' 'FullAccess' 'alice' 'u1'), (New-Right 'g3' 'SendAs' 'bob' 'u2'))
        $removed = Get-PcmSnapshotChange -Record $boxes -Permission @($rights[0]) -PreviousRecord $boxes -PreviousPermission $rights
        @($removed.TrusteeRemoved).Count | Should -Be 1
        $removed.TrusteeRemoved[0].Trustee | Should -Be 'bob@contoso.com'
        $same = Get-PcmSnapshotChange -Record $boxes -Permission $rights -PreviousRecord $boxes -PreviousPermission $rights
        @($same.KindChanged).Count + @($same.Added).Count + @($same.Removed).Count + @($same.TrusteeAdded).Count + @($same.TrusteeRemoved).Count | Should -Be 0
        $same.Unchanged | Should -Be 1
    }

    It 'neutralises control characters, terminal escapes and bidirectional marks of a stored name, and cuts a long one' {
        $hostile = "alice$([char]27)[31m$([char]0x202E)evil$([char]0x2066)@contoso.com`r`nSendAs"
        $safe = ConvertTo-PcmSafeText $hostile
        $safe | Should -Not -Match '[\x00-\x1f\x7f]'
        $safe.Contains([string][char]0x202E) | Should -BeFalse
        $safe.Contains([string][char]0x2066) | Should -BeFalse
        $safe | Should -Match '^alice<0x1B>\[31m<0x202E>evil<0x2066>@contoso\.com<0x0D><0x0A>SendAs$'
        (ConvertTo-PcmSafeText ('x' * 300) 50) | Should -Be (('x' * 50) + '...')
        ConvertTo-PcmSafeText $null | Should -BeExactly ''
    }
}

Describe 'Release 2.2.0 - anchors of one object at Recover' -Tag 'Release220Anchors' {
    BeforeAll {
        $script:Repo = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '..'))
        . (Join-Path $PSScriptRoot 'IntegrityFixture.ps1')
        $script:Package = New-PcmTestPackage -Repository $script:Repo
        Import-Module (Join-Path $script:Package 'module\PRA.Common.psm1') -Force
        Import-Module (Join-Path $script:Package 'module\PRA.Cloud.psm1') -Force
        $script:Guid = '0a1b2c3d-0000-4000-8000-000000000001'
        function script:Get-Finding {
            param([string]$Id = $script:Guid, [string]$Path = 'User', [string]$MatchedBy = '', $Cloud = $null, [string]$Tag = '', [string]$Immutable = 'AAAA')
            @(Get-PcmAnchorFinding -Item ([pscustomobject]@{ entra_id = $Id }) -Record ([pscustomobject]@{ immutable_id = $Immutable }) -Path $Path -MatchedBy $MatchedBy -Cloud $Cloud -Tag $Tag -TagAttribute 'CustomAttribute1' -TagValue 'Converted')
        }
        function script:New-Cloud([string]$Immutable, [bool]$Found = $true, [string]$ErrorText = '') { [pscustomobject]@{ Found = $Found; ImmutableId = $Immutable; Error = $ErrorText } }
    }
    AfterAll { Remove-PcmTestPackage $script:Package }

    It 'takes an Entra object id only in the form of a GUID' -ForEach @(
        @{ Text = '0a1b2c3d-0000-4000-8000-000000000001'; Expected = $true }
        @{ Text = '0A1B2C3D-0000-4000-8000-000000000001'; Expected = $true }
        @{ Text = 'alice@contoso.com'; Expected = $false }
        @{ Text = 'x/../..'; Expected = $false }
        @{ Text = ''; Expected = $false }
        @{ Text = '0a1b2c3d00004000800000000000000'; Expected = $false }
        @{ Text = "0a1b2c3d-0000-4000-8000-000000000001`n"; Expected = $false }
    ) {
        Test-PcmEntraGuid $Text | Should -Be $Expected
    }

    It 'lets an object through when its shape, its immutable id and its tag are right' {
        @(Get-Finding -Cloud (New-Cloud 'AAAA') -MatchedBy immutableId).Count | Should -Be 0
        @(Get-Finding -Path Shared -Cloud (New-Cloud 'AAAA') -MatchedBy immutableId -Tag 'converted').Count | Should -Be 0
        @(Get-Finding -Path Back -Cloud (New-Cloud 'AAAA') -MatchedBy immutableId).Count | Should -Be 0
    }

    It 'refuses an id that is not a GUID on any path, before anything else is looked at (<Case>)' -ForEach @(
        @{ Case = 'path'; Id = 'x/../..' }, @{ Case = 'UPN'; Id = 'alice@contoso.com' }, @{ Case = 'escape sequence'; Id = "id`e[31m" }
    ) {
        foreach ($path in 'User', 'Back', 'Shared', 'SharedDeleted') {
            $found = Get-Finding -Id $Id -Path $path -Cloud (New-Cloud 'AAAA')
            $found.Count | Should -Be 1
            $found[0].Level | Should -BeExactly 'Refuse'
            $found[0].Code | Should -BeExactly 'ANCHOR_SHAPE'
            $found[0].Message | Should -Not -Match '[\x00-\x1f]'
            $found[0].Message | Should -Match 'Recover\.RequireAnchors = \$false'
        }
    }

    It 'refuses a row that Convert matched by immutable id when the Entra object carries another one, or none, or is gone' -ForEach @(
        @{ Immutable = 'BBBB'; Found = $true }, @{ Immutable = ''; Found = $true }, @{ Immutable = ''; Found = $false }
    ) {
        $found = Get-Finding -Cloud (New-Cloud $Immutable $Found) -MatchedBy immutableId
        $found.Count | Should -Be 1
        $found[0].Level | Should -BeExactly 'Refuse'
        $found[0].Code | Should -BeExactly 'ANCHOR_IDENTITY'
        $found[0].Message | Should -Match 'Recover\.RequireAnchors = \$false'
    }

    It 'only warns for a row that Convert matched by UPN and for a row of a batch that records no match kind (<MatchedBy>)' -ForEach @(
        @{ MatchedBy = 'UPN' }, @{ MatchedBy = '' }
    ) {
        $found = Get-Finding -Cloud (New-Cloud 'BBBB') -MatchedBy $MatchedBy
        $found.Count | Should -Be 1
        $found[0].Level | Should -BeExactly 'Warn'
        $found[0].Code | Should -BeExactly 'ANCHOR_IDENTITY_UPN'
    }

    It 'compares the immutable id exactly (it is base64) and only warns when the object could not be read' {
        @(Get-Finding -Cloud (New-Cloud 'aaaa') -MatchedBy immutableId)[0].Code | Should -BeExactly 'ANCHOR_IDENTITY'
        $unread = Get-Finding -Cloud (New-Cloud '' $false '503: busy') -MatchedBy immutableId
        $unread.Count | Should -Be 1
        $unread[0].Level | Should -BeExactly 'Warn'
        $unread[0].Code | Should -BeExactly 'ANCHOR_UNREADABLE'
        @(Get-Finding -Cloud $null -MatchedBy immutableId).Count | Should -Be 0
    }

    It 'refuses a shared mailbox without the tag of the tool, ignores the letter case of the tag, and does not look for the tag on the user path' {
        $found = Get-Finding -Path Shared -Cloud (New-Cloud 'AAAA') -MatchedBy immutableId -Tag ''
        $found.Count | Should -Be 1
        $found[0].Code | Should -BeExactly 'ANCHOR_TAG'
        $found[0].Level | Should -BeExactly 'Refuse'
        @(Get-Finding -Path Shared -Cloud (New-Cloud 'AAAA') -MatchedBy immutableId -Tag 'CONVERTED').Count | Should -Be 0
        @(Get-Finding -Path User -Cloud (New-Cloud 'AAAA') -MatchedBy immutableId -Tag '').Count | Should -Be 0
        @(Get-Finding -Path Back -Cloud (New-Cloud 'AAAA') -MatchedBy immutableId -Tag '').Count | Should -Be 0
    }

    It 'checks only the shape of an object that an earlier run deleted' {
        @(Get-Finding -Path SharedDeleted -Cloud (New-Cloud 'BBBB') -MatchedBy immutableId -Tag '').Count | Should -Be 0
    }
}

Describe 'Release 2.2.0 - stores: domain identity of the snapshot stays out of the digested tables' -Tag 'Release220Anchors' {
    BeforeAll {
        $script:Repo = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '..'))
        . (Join-Path $PSScriptRoot 'IntegrityFixture.ps1')
        $script:Package = New-PcmTestPackage -Repository $script:Repo
        Import-Module (Join-Path $script:Package 'module\PRA.Common.psm1') -Force
        Import-Module (Join-Path $script:Package 'module\PRA.Store.psm1') -Force
        $script:Frozen = Join-Path $PSScriptRoot 'fixtures\frozen-2.1.1'
        $script:Expected = [IO.File]::ReadAllText((Join-Path $script:Frozen 'expected.json')) | ConvertFrom-Json
        function script:Get-Digest($Connection, [long]$Id) {
            Get-PcmSnapshotDigest -Mailbox @(Read-PcmTable $Connection mailbox $Id) -Permission @(Read-PcmTable $Connection permission $Id) -Member @(Read-PcmTable $Connection group_member $Id)
        }
        function script:New-Rows { @([ordered]@{ object_guid = 'g1'; kind = 'User'; user_principal_name = 'alice@contoso.com'; primary_smtp_address = 'alice@contoso.com'; immutable_id = 'AAAA' }) }
    }
    AfterAll { Remove-PcmTestPackage $script:Package }

    It 'is written in two nullable columns of the snapshot row, and the three digested tables give the same digest with and without it' {
        $path = Join-Path $TestDrive 'identity.db'
        $cn = Open-PcmStore -Path $path -Root $script:Package
        try {
            $plain = New-PcmSnapshot $cn @{ RunId = 'run-plain'; Environment = 'TEST'; ToolVersion = 'test'; ExchangeServer = 'EX1'; ScopeJson = '{}' }
            $named = New-PcmSnapshot $cn @{ RunId = 'run-named'; Environment = 'TEST'; ToolVersion = 'test'; ExchangeServer = 'EX1'; ScopeJson = '{}'; DomainSid = 'S-1-5-21-1-2-3'; DomainDnsRoot = 'contoso.com' }
            foreach ($id in $plain, $named) { $null = Add-PcmRow $cn mailbox $id (New-Rows); Set-PcmSnapshotStatus $cn $id Complete @{} }
            $first = Get-PcmSnapshot $cn $plain
            $second = Get-PcmSnapshot $cn $named
            $first.domain_sid | Should -BeNullOrEmpty
            $second.domain_sid | Should -BeExactly 'S-1-5-21-1-2-3'
            $second.domain_dns_root | Should -BeExactly 'contoso.com'
            Get-Digest $cn $plain | Should -BeExactly (Get-Digest $cn $named)
            foreach ($table in 'mailbox', 'permission', 'group_member') {
                @(Invoke-PcmSql $cn ('PRAGMA table_info({0})' -f $table) -As Rows | ForEach-Object { [string]$_.name }) -join ',' | Should -BeExactly (@($script:Expected.snapshot.columns.$table) -join ',')
            }
            [int](Invoke-PcmSql $cn "SELECT value FROM meta WHERE key = 'schema_version'" -As Scalar) | Should -Be 3
        } finally { Close-PcmStore $cn }
    }

    It 'is added to a snapshot database of 2.1.1 when it is opened for writing, which keeps its digests and its schema version' {
        $folder = Join-Path $TestDrive 'frozen'
        $null = New-Item -ItemType Directory -Path $folder
        $path = Join-Path $folder 'PraCloudMailbox.db'
        Copy-Item -LiteralPath (Join-Path $script:Frozen 'store\PraCloudMailbox.db') -Destination $path
        $read = Open-PcmStore -Path $path -Root $script:Package -ReadOnly
        try { @(Invoke-PcmSql $read 'PRAGMA table_info(snapshot)' -As Rows | ForEach-Object { [string]$_.name }) | Should -Not -Contain 'domain_sid' } finally { Close-PcmStore $read }
        $cn = Open-PcmStore -Path $path -Root $script:Package
        try {
            @(Invoke-PcmSql $cn 'PRAGMA table_info(snapshot)' -As Rows | ForEach-Object { [string]$_.name }) | Should -Contain 'domain_sid'
            @(Invoke-PcmSql $cn 'PRAGMA table_info(snapshot)' -As Rows | ForEach-Object { [string]$_.name }) | Should -Contain 'domain_dns_root'
            foreach ($snapshot in @($script:Expected.snapshot.snapshots)) { Get-Digest $cn ([long]$snapshot.id) | Should -BeExactly $snapshot.digest }
            (Get-PcmSnapshot $cn).domain_sid | Should -BeNullOrEmpty
            [int](Invoke-PcmSql $cn "SELECT value FROM meta WHERE key = 'schema_version'" -As Scalar) | Should -Be 3
            $previous = Get-PcmPreviousSnapshot $cn 2
            [long]$previous.id | Should -Be 1
            Get-PcmPreviousSnapshot $cn 1 | Should -BeNullOrEmpty
        } finally { Close-PcmStore $cn }
    }
}

Describe 'Release 2.2.0 - Convert and Recover against the anchors, the ledger and the journal (fake tenant)' -Tag 'Release220Anchors' -Skip:($PSVersionTable.PSEdition -ne 'Core') {
    BeforeAll {
        $repo = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '..'))
        . (Join-Path $PSScriptRoot 'IntegrityFixture.ps1')
        $root = New-PcmTestPackage -Repository $repo
        Import-Module (Join-Path $root 'module\PRA.Common.psm1') -Force
        Import-Module (Join-Path $root 'module\PRA.Store.psm1') -Force
        Import-Module (Join-Path $root 'module\PRA.Cloud.psm1') -Force
        . (Join-Path $PSScriptRoot 'FakeTenant.ps1')
        $global:PraFakeSetUser = (Get-Command Set-User).ScriptBlock
        $ast = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $root 'Invoke-PraCloudMailbox.ps1'), [ref]$null, [ref]$null)
        foreach ($function in @($ast.EndBlock.Statements | Where-Object { $_ -is [System.Management.Automation.Language.FunctionDefinitionAst] })) {
            . ([scriptblock]::Create($function.Extent.Text))
        }
        function Get-PcmWaitSeconds {
            param([string]$Name)
            return [int]$context.Config.Polling[$Name] * 60
        }
        $global:PraA = @{ Root = $root }
        $script:ConfigPathBound = $false
        $script:ConfirmBound = $false
        $script:ACaller = [pscustomobject]@{ Asked = [System.Collections.Generic.List[string]]::new() }
        $script:ACaller | Add-Member -MemberType ScriptMethod -Name ShouldProcess -Value { param($Target, $Operation) $this.Asked.Add("$Operation|$Target"); $true }

        function New-APermission {
            param([string]$MailboxGuid, [string]$Right, [string]$Upn, [string]$TrusteeGuid = [guid]::NewGuid().ToString())
            [ordered]@{ mailbox_guid = $MailboxGuid; access_right = $Right; trustee = "CONTOSO\$(($Upn -split '@')[0])"; trustee_kind = 'User'
                trustee_upn = $Upn; trustee_guid = $TrusteeGuid; trustee_name = ($Upn -split '@')[0]; resolved = 1; auto_mapping = $(if ($Right -eq 'FullAccess') { 1 } else { $null }) }
        }

        function Write-ASnapshot {
            <# A new complete snapshot of the objects in scope, as Collect would write it. #>
            param([string]$RunId = [guid]::NewGuid().ToString('N'), [hashtable]$Domain = $null)
            $fake = $global:PraFake
            $byUpn = @{}; foreach ($ad in $fake.Ad) { $byUpn[$ad.Upn] = $ad }
            $cn = Open-PcmStore -Path $global:PraA.Db -Root $global:PraA.Root
            try {
                $info = @{ RunId = $RunId; Environment = 'TEST'; ToolVersion = 'test'; ExchangeServer = 'EX1'; ScopeJson = '{}' }
                if ($Domain) { $info.DomainSid = $Domain.Sid; $info.DomainDnsRoot = $Domain.Root }
                $id = New-PcmSnapshot $cn $info
                $rows = @(foreach ($upn in $global:PraA.InScope) {
                        $ad = $byUpn[$upn]
                        [ordered]@{ object_guid = $ad.ObjectGuid; kind = $ad.Kind; user_principal_name = $upn; primary_smtp_address = $upn; sam_account_name = ($upn -split '@')[0]
                            exchange_guid = $ad.OnPremGuid; immutable_id = $ad.ImmutableId; recipient_type_details = "$($ad.Kind)Mailbox"
                            alias = ($upn -split '@')[0]; display_name = $upn; hidden_from_address_lists = 1; name = ($upn -split '@')[0]
                            distinguished_name = 'CN={0},OU={1},OU=Paris,DC=contoso,DC=com' -f ($upn -split '@')[0], $(if ($ad.Kind -eq 'User') { 'Staff' } else { 'Shared' })
                            organizational_unit = 'contoso.com/Paris/{0}' -f $(if ($ad.Kind -eq 'User') { 'Staff' } else { 'Shared' })
                            email_addresses_json = (ConvertTo-Json -InputObject @("SMTP:$upn", "smtp:proxy-$upn") -Compress)
                            legacy_exchange_dn = "/o=CONTOSO/ou=Old/cn=$upn"; resource_settings_json = $null }
                    })
                $null = Add-PcmRow $cn mailbox $id $rows
                $shared = $byUpn['compta@contoso.com']
                $permissions = @(
                    (New-APermission $shared.ObjectGuid 'FullAccess' 'alice@contoso.com' $byUpn['alice@contoso.com'].ObjectGuid)
                    [ordered]@{ mailbox_guid = $shared.ObjectGuid; access_right = 'FullAccess'; trustee = 'CONTOSO\grp-compta'; trustee_kind = 'Group'
                        trustee_upn = $null; trustee_guid = 'grp-compta'; trustee_name = 'grp-compta'; resolved = 1; auto_mapping = $null }
                    (New-APermission $shared.ObjectGuid 'SendAs' 'bob@contoso.com' $byUpn['bob@contoso.com'].ObjectGuid)
                    (New-APermission $shared.ObjectGuid 'SendOnBehalf' 'alice@contoso.com' $byUpn['alice@contoso.com'].ObjectGuid)) + @($global:PraA.ExtraPermissions | ForEach-Object { $_ })
                $null = Add-PcmRow $cn permission $id $permissions
                $members = @('alice@contoso.com', 'carol@contoso.com') | ForEach-Object { [ordered]@{ group_guid = 'grp-compta'; member_kind = 'User'; member_upn = $_; member_name = ($_ -split '@')[0]; depth = 1 } }
                $null = Add-PcmRow $cn group_member $id @($members)
                Set-PcmSnapshotStatus $cn $id Complete @{ mailbox = $rows.Count }
                return $id
            } finally { Close-PcmStore $cn }
        }

        function Start-A {
            <# Sets, in the test, the script-level variables that the functions of the entry script read. #>
            param([ValidateSet('Check', 'Convert', 'Recover')][string]$Action, [string]$Mode = 'Apply', [string]$Batch = '', [string]$Identity = '')
            Close-A
            Remove-Item -LiteralPath (Join-Path $global:PraA.Dir 'run.log') -Force -ErrorAction SilentlyContinue
            if (Test-Path -LiteralPath $global:PraA.Db -PathType Leaf) { $null = Write-PcmHashFile -Path $global:PraA.Db }
            $config = Import-PcmConfiguration -Path $global:PraA.Config -Root $global:PraA.Root
            $run = @{ Root = $global:PraA.Root; Version = 'test'; RunId = [guid]::NewGuid().ToString('N'); StartTime = Get-Date; Action = $Action; Mode = $Mode; Phase = ''
                CurrentPhase = 'Start'; CurrentOperation = ''; CurrentIdentity = ''; StepIndex = 0; StepTotal = 7; Warnings = 0
                Issues = [System.Collections.Generic.List[object]]::new(); Rows = [System.Collections.Generic.List[object]]::new()
                BackupFiles = [System.Collections.Generic.List[string]]::new(); StateFiles = [System.Collections.Generic.List[string]]::new(); Excluded = [System.Collections.Generic.List[string]]::new()
                LogFolder = $config.Logging.Folder; ReportFolder = $config.Report.Folder; LogFile = (Join-Path $global:PraA.Dir 'run.log'); TranscriptPath = ''; TranscriptStarted = $false
                NoReport = $true; Server = ''; CloudConnectFailed = $false; ExitCode = 0; ResultStatus = ''; Config = $config; VerboseEnabled = $false
                BatchId = ''; SnapshotLabel = ''; NextSteps = @(); Journal = $null
                SkippedMembers = [System.Collections.Generic.List[string]]::new(); ObjectsText = ''; ConfigOverrides = @(); GroupTarget = $null; LeftForLater = 0; CloudDescription = ''; GlobalReportPath = '' }
            $run.Approval = New-PcmApprovalCallback $script:ACaller $run
            $run.ConfirmPreference = 'None'
            $run.FallbackNext = @(); $run.NextOnFailure = $false; $run.NoChangeMade = $false; $run.Cancelled = $false
            Set-PcmWriteApproval -Approval $run.Approval
            $values = @{ context = $run; Action = $Action; Mode = $Mode; Batch = $Batch; Identity = $Identity; CsvPath = ''; SearchBase = ''; Group = ''; MaxObjects = 0
                Expect = ''; Once = $false; ResolveOnly = $false; BaseConfigPath = ''; Scope = 'All'; Snapshot = [long]0; Force = $true; PassThru = $false; toolVersion = 'test'; caller = $null
                effectiveMode = $Mode; ConfigPath = $global:PraA.Config }
            foreach ($name in $values.Keys) { Set-Variable -Name $name -Value $values[$name] -Scope 1 }
        }

        function Close-A {
            $runContext = Get-Variable context -ValueOnly -ErrorAction SilentlyContinue
            if ($runContext -and $runContext.Journal) { Close-PcmStore $runContext.Journal; $runContext.Journal = $null }
        }
        function Convert-All {
            Start-A -Action Convert
            Invoke-PcmConvert
            $batchId = $context.BatchId
            Close-A
            return $batchId
        }
        function Get-ARow { param([string]$Identity) @($context.Rows | Where-Object { $_.Identity -eq $Identity }) | Select-Object -First 1 }
        function Get-AWarning { if ($context.ContainsKey('WarningList')) { @($context.WarningList | ForEach-Object { [string]$_.Message }) } else { @() } }
        function Get-ALog { [IO.File]::ReadAllText($context.LogFile) }
        function Get-AFileHash { param([string]$Path) (Get-FileHash -LiteralPath $Path -Algorithm SHA256).Hash }
        function Open-AJournal {
            param([switch]$Write)
            if ($Write) { Open-PcmStore -Path $global:PraA.JournalPath -Root $global:PraA.Root -Kind Journal } else { Open-PcmStore -Path $global:PraA.JournalPath -Root $global:PraA.Root -Kind Journal -ReadOnly }
        }
        function Get-AJournal {
            param([string]$BatchId)
            $journal = Open-AJournal
            try {
                return [pscustomobject]@{ Batch = (Get-PcmBatch $journal -Id $BatchId); Items = @(Get-PcmBatchItem $journal $BatchId)
                    Events = @(Invoke-PcmSql $journal 'SELECT object_guid, step, outcome, detail FROM batch_event WHERE batch_id = @b' @{ b = $BatchId } -As Rows)
                    Runs = @(Invoke-PcmSql $journal 'SELECT * FROM batch_run WHERE batch_id = @b' @{ b = $BatchId } -As Rows) }
            } finally { Close-PcmStore $journal }
        }
        function Edit-AJournal {
            param([Parameter(Mandatory)][string]$Sql, [hashtable]$Parameters = @{})
            $journal = Open-AJournal -Write
            try { $null = Invoke-PcmSql $journal $Sql $Parameters } finally { Close-PcmStore $journal }
        }
        function Edit-AConfig {
            param([string]$Old, [string]$New)
            $text = [IO.File]::ReadAllText($global:PraA.Config)
            if (-not $text.Contains($Old)) { throw "Test configuration does not hold: $Old" }
            [IO.File]::WriteAllText($global:PraA.Config, $text.Replace($Old, $New), [Text.UTF8Encoding]::new($true))
        }
        function Get-ADeleteCall { param([string]$Id) @($global:PraFake.Calls | Where-Object { $_ -match ('Graph DELETE users/{0}$' -f [regex]::Escape($Id)) }) }

        Mock Connect-PcmCloud { 'Microsoft Graph and Exchange Online (fake tenant)' }
        Mock Connect-PcmCompliance { }
        Mock Get-PcmGraphRole { @('User.ReadWrite.All', 'User-OnPremisesSyncBehavior.ReadWrite.All', 'LicenseAssignment.ReadWrite.All', 'Organization.Read.All', 'GroupMember.ReadWrite.All', 'Group-OnPremisesSyncBehavior.ReadWrite.All') }
        Mock Invoke-PcmEntraConnect { Invoke-PraFakeEntraConnect -Operation $Operation }
        Mock Invoke-PcmEntraConnectObject { Invoke-PraFakeEntraConnectObject -ObjectDn $ObjectDn }
        Mock Wait-PcmCondition { Invoke-PraFakeWait -Test $Test -TimeoutSeconds $TimeoutSeconds -IntervalSeconds $IntervalSeconds }
        Mock Wait-PcmCondition -ModuleName PRA.Cloud { Invoke-PraFakeWait -Test $Test -TimeoutSeconds $TimeoutSeconds -IntervalSeconds $IntervalSeconds }
        Mock Start-Sleep { Step-PraFake }
        Mock Start-Sleep -ModuleName PRA.Cloud { Step-PraFake }
        Mock Write-Host -ModuleName PRA.Common { }
    }

    BeforeEach {
        Set-StrictMode -Version Latest
        $dir = Join-Path $TestDrive ([guid]::NewGuid().ToString('N'))
        $null = New-Item -ItemType Directory -Path $dir
        $global:PraA.Dir = $dir
        $global:PraA.Db = Join-Path $dir 'snapshot.db'
        $global:PraA.JournalPath = Join-Path $dir 'journal.db'
        $global:PraA.Config = Join-Path $dir 'config.psd1'
        Set-Content -LiteralPath $global:PraA.Config -Encoding UTF8 -Value @"
@{
    Environment = 'TEST'
    Scope = @{ Mode = 'Auto' }
    Store = @{ Path = '$dir\snapshot.db'; JournalPath = '$dir\journal.db'; BackupFolder = '$dir\backup' }
    Cloud = @{ TenantId = '33333333-3333-3333-3333-333333333333'; Organization = 'contoso.onmicrosoft.com'; AppId = 'app'; CertificateThumbprint = 'ABCDEF0123456789'; DefaultUsageLocation = 'FR' }
    Polling = @{ IntervalSeconds = 5; MailboxTimeoutMinutes = 1; SyncTimeoutMinutes = 1; HoldTimeoutMinutes = 1 }
    Licensing = @{ Users = @{ Mode = 'Group'; GroupId = '11111111-1111-1111-1111-111111111111' }; Shared = @{ SkuPartNumber = 'E5' } }
    Retention = @{ HoldPolicy = 'PRA-HOLD' }
    EntraConnect = @{ Mode = 'Manual'; Server = 'aadc' }
    Logging = @{ Folder = '$dir\logs' }
    Report = @{ Folder = '$dir\reports' }
}
"@
        New-PraFakeTenant
        $global:PraFake.Faults.RejectUnfilteredRecipientInventory = $true
        $script:alice = Add-PraFakeUser -Upn 'alice@contoso.com' -Component ([guid]::NewGuid().ToString())
        $script:bob = Add-PraFakeUser -Upn 'bob@contoso.com'
        $script:carol = Add-PraFakeUser -Upn 'carol@contoso.com'
        $script:compta = Add-PraFakeUser -Upn 'compta@contoso.com' -Kind Shared -UsageLocation ''
        $global:PraA.InScope = [System.Collections.Generic.List[string]]@('alice@contoso.com', 'bob@contoso.com', 'compta@contoso.com')
        $global:PraA.ExtraPermissions = [System.Collections.Generic.List[object]]::new()
        $null = Write-ASnapshot
    }

    AfterEach { Close-A }

    AfterAll {
        foreach ($name in $global:PraFakeCommands) { Remove-Item -Path "function:$name" -ErrorAction SilentlyContinue }
        Remove-Variable -Name PraFake, PraFakeCommands, PraFakeSetUser, PraA -Scope Global -ErrorAction SilentlyContinue
        Remove-PcmTestPackage $root
    }

    Context 'the journal is opened read-only until the checks have passed' {
        It 'creates neither the file nor the folder of the journal in a Recover Preview, and says that the batch is not there' {
            Edit-AConfig "JournalPath = '$($global:PraA.Dir)\journal.db'" "JournalPath = '$($global:PraA.Dir)\jf\journal.db'"
            Start-A -Action Recover -Mode Preview -Batch 'abcd1234'
            { Invoke-PcmRecover } | Should -Throw '*Convert batch abcd1234 not found*'
            Test-Path -LiteralPath (Join-Path $global:PraA.Dir 'jf') | Should -BeFalse
        }

        It 'creates neither the file nor the folder in a Convert Preview and a Check, and the first Convert Apply creates both where the batch is written' {
            Edit-AConfig "JournalPath = '$($global:PraA.Dir)\journal.db'" "JournalPath = '$($global:PraA.Dir)\jf\journal.db'"
            $global:PraA.JournalPath = Join-Path $global:PraA.Dir 'jf\journal.db'
            Start-A -Action Convert -Mode Preview
            Invoke-PcmConvert
            @($context.Rows | Where-Object FinalStatus -eq 'Planned').Count | Should -Be 3
            Test-Path -LiteralPath (Join-Path $global:PraA.Dir 'jf') | Should -BeFalse
            Start-A -Action Check -Mode Preview
            Invoke-PcmCheck
            Test-Path -LiteralPath (Join-Path $global:PraA.Dir 'jf') | Should -BeFalse
            Start-A -Action Convert
            Invoke-PcmConvert
            Test-Path -LiteralPath $global:PraA.JournalPath -PathType Leaf | Should -BeTrue
            @($context.Rows | Where-Object FinalStatus -eq 'Success').Count | Should -Be 3
            $ledger = Get-PcmSeenLedgerPath -JournalPath $global:PraA.JournalPath
            @([IO.File]::ReadAllLines($ledger) | Where-Object { $_ }).Count | Should -Be 1
        }

        It 'leaves the bytes of the journal as they are in a Preview, in a Preview of a batch, and in an Apply that the snapshot check refuses' {
            $convertId = Convert-All
            $before = Get-AFileHash $global:PraA.JournalPath
            Start-A -Action Convert -Mode Preview
            Invoke-PcmConvert
            Close-A
            Start-A -Action Convert -Mode Preview -Batch $convertId
            Invoke-PcmConvert
            Close-A
            Start-A -Action Recover -Mode Preview -Batch $convertId
            Invoke-PcmRecover
            Close-A
            Get-AFileHash $global:PraA.JournalPath | Should -BeExactly $before
            Start-A -Action Recover -Batch $convertId
            [IO.File]::WriteAllText($global:PraA.Db + '.sha256', ('0' * 64) + "  snapshot.db`n")
            { Invoke-PcmRecover } | Should -Throw '*snapshot*'
            Close-A
            Start-A -Action Convert -Batch $convertId
            [IO.File]::WriteAllText($global:PraA.Db + '.sha256', ('0' * 64) + "  snapshot.db`n")
            { Invoke-PcmConvert } | Should -Throw '*snapshot*'
            Close-A
            Get-AFileHash $global:PraA.JournalPath | Should -BeExactly $before
        }

        It 'still reads a journal of an earlier version in a Preview and does not bring it up to date' {
            $convertId = Convert-All
            Edit-AJournal 'DROP TABLE batch_run'
            $before = Get-AFileHash $global:PraA.JournalPath
            Start-A -Action Recover -Mode Preview -Batch $convertId
            Invoke-PcmRecover
            @($context.Rows | Where-Object FinalStatus -eq 'Planned').Count | Should -Be 3
            Close-A
            Get-AFileHash $global:PraA.JournalPath | Should -BeExactly $before
        }
    }

    Context 'Recover compares the cloud objects with the snapshot and the journal before it changes them' {
        It 'records in the journal how Convert found each Entra object and which settings the batch was made with' {
            $convertId = Convert-All
            $journal = Get-AJournal $convertId
            $matched = @($journal.Events | Where-Object step -eq 'EntraMatched')
            $matched.Count | Should -Be 3
            @($matched | Where-Object { $_.detail -eq 'immutableId' -and $_.outcome -eq 'Info' }).Count | Should -Be 3
            $scope = $journal.Batch.scope_json | ConvertFrom-Json
            $scope.UsersMode | Should -BeExactly 'Group'
            $scope.LicensingGroupId | Should -BeExactly '11111111-1111-1111-1111-111111111111'
            $scope.TagAttribute | Should -BeExactly 'CustomAttribute1'
            $scope.TagValue | Should -BeExactly 'Converted'
            $scope.HoldPolicy | Should -BeExactly 'PRA-HOLD'
        }

        It 'leaves an object untouched when it does not carry the immutable id of the row that Convert found it by, and goes on with the others' {
            $convertId = Convert-All
            $script:compta.ImmutableId = 'another-object-anchor'
            Start-A -Action Recover -Batch $convertId
            Invoke-PcmRecover
            (Get-ARow 'compta@contoso.com').FinalStatus | Should -Be 'Error'
            (Get-ARow 'compta@contoso.com').Detail | Should -Match 'ANCHOR_IDENTITY'
            (Get-ARow 'alice@contoso.com').FinalStatus | Should -Be 'Success'
            (Get-ARow 'bob@contoso.com').FinalStatus | Should -Be 'Success'
            @(Get-ADeleteCall $script:compta.Id).Count | Should -Be 0
            $global:PraFake.Users.Contains($script:compta.Id) | Should -BeTrue
            $script:compta.Type | Should -Be 'SharedMailbox'
            $journal = Get-AJournal $context.BatchId
            $item = @($journal.Items | Where-Object { $_.identity -eq 'compta@contoso.com' })[0]
            $item.status | Should -Be 'Failed'
            $item.step | Should -Be 'AnchorRefused'
            $journal.Batch.status | Should -Be 'Partial'
        }

        It 'shows the refusal in the Preview and writes nothing' {
            $convertId = Convert-All
            $script:compta.ImmutableId = 'another-object-anchor'
            $before = Get-AFileHash $global:PraA.JournalPath
            Start-A -Action Recover -Mode Preview -Batch $convertId
            Invoke-PcmRecover
            (Get-ARow 'compta@contoso.com').FinalStatus | Should -Be 'Error'
            (Get-ARow 'compta@contoso.com').Detail | Should -Match 'ANCHOR_IDENTITY.*Recover\.RequireAnchors = \$false'
            (Get-ARow 'alice@contoso.com').FinalStatus | Should -Be 'Planned'
            Close-A
            Get-AFileHash $global:PraA.JournalPath | Should -BeExactly $before
        }

        It 'leaves a shared mailbox untouched when it does not carry the tag of the tool, and does not look for the tag on a user' {
            $convertId = Convert-All
            $script:compta.Tag = ''
            $script:alice.Tag | Should -BeNullOrEmpty
            Start-A -Action Recover -Batch $convertId
            Invoke-PcmRecover
            (Get-ARow 'compta@contoso.com').FinalStatus | Should -Be 'Error'
            (Get-ARow 'compta@contoso.com').Detail | Should -Match 'ANCHOR_TAG'
            (Get-ARow 'alice@contoso.com').FinalStatus | Should -Be 'Success'
            (Get-ARow 'bob@contoso.com').FinalStatus | Should -Be 'Success'
            @(Get-ADeleteCall $script:compta.Id).Count | Should -Be 0
        }

        It 'builds no request for an identity id that is not a GUID (<Case>)' -ForEach @(
            @{ Case = 'a path'; Value = 'x/../..' }
            @{ Case = 'a UPN'; Value = 'bob@contoso.com' }
        ) {
            $convertId = Convert-All
            Edit-AJournal "UPDATE batch_item SET entra_id = @v WHERE batch_id = @b AND identity = 'compta@contoso.com'" @{ v = $Value; b = $convertId }
            $global:PraFake.Calls.Clear(); $global:PraFake.Reads.Clear(); $global:PraFake.RecipientQueries.Clear()
            Start-A -Action Recover -Batch $convertId
            Invoke-PcmRecover
            (Get-ARow 'compta@contoso.com').FinalStatus | Should -Be 'Error'
            (Get-ARow 'compta@contoso.com').Detail | Should -Match 'ANCHOR_SHAPE'
            (Get-ARow 'alice@contoso.com').FinalStatus | Should -Be 'Success'
            @($global:PraFake.Calls + $global:PraFake.Reads | Where-Object { $_ -match 'Graph' -and $_ -match [regex]::Escape($Value) }).Count | Should -Be 0
            ($global:PraFake.RecipientQueries | ConvertTo-Json -Depth 5 -Compress) | Should -Not -Match ([regex]::Escape($Value))
            @($global:PraFake.Calls | Where-Object { $_ -match 'DELETE' }).Count | Should -BeGreaterThan 0
            @(Get-ADeleteCall $script:compta.Id).Count | Should -Be 0
        }

        It 'turns the refusals into warnings and goes on when Recover.RequireAnchors is false' {
            $convertId = Convert-All
            $script:compta.ImmutableId = 'another-object-anchor'
            $script:compta.Tag = ''
            Edit-AConfig "Retention = @{ HoldPolicy = 'PRA-HOLD' }" "Retention = @{ HoldPolicy = 'PRA-HOLD' }`n    Recover = @{ RequireAnchors = `$false }"
            Start-A -Action Recover -Batch $convertId
            Invoke-PcmRecover
            @(Get-ADeleteCall $script:compta.Id).Count | Should -Be 1
            (Get-ARow 'compta@contoso.com').Warnings | Should -Match 'ANCHOR_IDENTITY.*the object goes on'
            (Get-ARow 'compta@contoso.com').Warnings | Should -Match 'ANCHOR_TAG.*the object goes on'
            @(Get-AWarning | Where-Object { $_ -match 'ANCHOR_TAG' }).Count | Should -Be 1
            (Get-ARow 'compta@contoso.com').FinalStatus | Should -Be 'Success'
        }

        It 'writes the overrides of the run in the journal with the run' {
            $convertId = Convert-All
            Edit-AConfig "Retention = @{ HoldPolicy = 'PRA-HOLD' }" "Retention = @{ HoldPolicy = 'PRA-HOLD' }`n    Recover = @{ RequireAnchors = `$false }"
            Start-A -Action Recover -Batch $convertId
            Invoke-PcmRecover
            $context.RunOverrides = @('Recover.RequireAnchors = false: test')
            Write-PcmBatchRecord
            $runs = @((Get-AJournal $context.BatchId).Runs)
            $runs.Count | Should -Be 1
            $runs[0].overrides_text | Should -Match 'Recover\.RequireAnchors = false'
        }

        It 'passes an object whose identity was deleted by an earlier run and recreated by Entra Connect after the next run' {
            $convertId = Convert-All
            $global:PraFake.Faults.NoRecreate = $true; $global:PraFake.Faults.ObjectSyncNoEffect = $true
            Start-A -Action Recover -Batch $convertId
            Invoke-PcmRecover
            (Get-ARow 'compta@contoso.com').FinalStatus | Should -Be 'Pending'
            Close-A
            $global:PraFake.Faults.NoRecreate = $false; $global:PraFake.Faults.ObjectSyncNoEffect = $false
            Start-A -Action Recover -Batch $convertId
            Invoke-PcmRecover
            (Get-ARow 'compta@contoso.com').FinalStatus | Should -Be 'Success'
            @(Get-AWarning | Where-Object { $_ -match 'ANCHOR_' }).Count | Should -Be 0
            (Resolve-PraFakeUser 'compta@contoso.com').Id | Should -Not -Be $script:compta.Id
        }

        It 'passes an object when the journal already holds the id of the recreated object' {
            $convertId = Convert-All
            $global:PraFake.Faults.NoRecreate = $true; $global:PraFake.Faults.ObjectSyncNoEffect = $true
            Start-A -Action Recover -Batch $convertId
            Invoke-PcmRecover
            Close-A
            $global:PraFake.Faults.NoRecreate = $false; $global:PraFake.Faults.ObjectSyncNoEffect = $false
            $null = Invoke-PraFakeEntraConnect -Operation Delta
            $recreated = Resolve-PraFakeUser 'compta@contoso.com'
            $recreated.Id | Should -Not -Be $script:compta.Id
            Edit-AJournal "UPDATE batch_item SET entra_id = @v WHERE identity = 'compta@contoso.com' AND batch_id = @b" @{ v = $recreated.Id; b = $convertId }
            Start-A -Action Recover -Batch $convertId
            Invoke-PcmRecover
            (Get-ARow 'compta@contoso.com').FinalStatus | Should -Be 'Success'
            @(Get-AWarning | Where-Object { $_ -match 'ANCHOR_' }).Count | Should -Be 0
        }

        It 'recovers a batch written without a match kind and without recorded settings, and only warns about the row it cannot anchor' {
            $convertId = Convert-All
            Edit-AJournal "DELETE FROM batch_event WHERE step = 'EntraMatched'"
            Edit-AJournal 'UPDATE batch SET scope_json = @s WHERE id = @b' @{ s = '{"UsersMode":"Group"}'; b = $convertId }
            $script:compta.ImmutableId = 'another-object-anchor'
            Start-A -Action Recover -Batch $convertId
            Invoke-PcmRecover
            @($context.Rows | Where-Object FinalStatus -eq 'Success').Count | Should -Be 3
            @(Get-AWarning | Where-Object { $_ -match 'ANCHOR_IDENTITY_UPN' }).Count | Should -Be 1
            @(Get-AWarning | Where-Object { $_ -match 'ANCHOR_(IDENTITY:|TAG|SHAPE)' }).Count | Should -Be 0
            @(Get-ADeleteCall $script:compta.Id).Count | Should -Be 1
        }

        It 'only warns about an object that Convert matched by UPN, whether Recover.RequireAnchors is set or not (<Require>)' -ForEach @(@{ Require = $true }, @{ Require = $false }) {
            $script:alice.ImmutableId = 'not-the-anchor-of-the-snapshot'
            if (-not $Require) { Edit-AConfig "Retention = @{ HoldPolicy = 'PRA-HOLD' }" "Retention = @{ HoldPolicy = 'PRA-HOLD' }`n    Recover = @{ RequireAnchors = `$false }" }
            $convertId = Convert-All
            $matched = @((Get-AJournal $convertId).Events | Where-Object step -eq 'EntraMatched')
            @($matched | Where-Object detail -eq 'UPN').Count | Should -Be 1
            Start-A -Action Recover -Batch $convertId
            Invoke-PcmRecover
            (Get-ARow 'alice@contoso.com').FinalStatus | Should -Be 'Success'
            @(Get-AWarning | Where-Object { $_ -match 'ANCHOR_IDENTITY_UPN' }).Count | Should -Be 1
            @($context.Rows | Where-Object FinalStatus -eq 'Success').Count | Should -Be 3
        }
    }

    Context 'the first-seen ledger on a host that reads snapshots' {
        BeforeEach { $script:LedgerPath = Get-PcmSeenLedgerPath -JournalPath $global:PraA.JournalPath }

        It 'notes the snapshot of a Check beside the journal and warns when the same Collect run comes back with another content' {
            Start-A -Action Check -Mode Preview
            Invoke-PcmCheck
            $lines = @([IO.File]::ReadAllLines($script:LedgerPath) | Where-Object { $_ })
            $lines.Count | Should -Be 1
            @(Get-AWarning | Where-Object { $_ -match 'another content' }).Count | Should -Be 0
            Close-A
            $cn = Open-PcmStore -Path $global:PraA.Db -Root $global:PraA.Root
            try { $null = Invoke-PcmSql $cn "UPDATE mailbox SET database = 'DB09'" } finally { Close-PcmStore $cn }
            Start-A -Action Check -Mode Preview
            Invoke-PcmCheck
            @(Get-AWarning | Where-Object { $_ -match 'another content' }).Count | Should -Be 1
            @($context.Rows | Where-Object FinalStatus -eq 'Success').Count | Should -Be 3
            @([IO.File]::ReadAllLines($script:LedgerPath) | Where-Object { $_ }).Count | Should -Be 1
        }

        It 'warns once about a Collect run that this host never read, long after the last one' {
            $null = Update-PcmSeenLedger -Path $script:LedgerPath -RunId 'run-long-ago' -Digest ('e' * 64) -Environment 'TEST' -Now ([datetime]::UtcNow.AddDays(-5))
            Start-A -Action Check -Mode Preview
            Invoke-PcmCheck
            @(Get-AWarning | Where-Object { $_ -match 'for the first time' }).Count | Should -Be 1
            Start-A -Action Check -Mode Preview
            Invoke-PcmCheck
            @(Get-AWarning | Where-Object { $_ -match 'for the first time' }).Count | Should -Be 0
        }

        It 'goes on when the ledger is corrupt and says so' {
            [IO.File]::WriteAllText($script:LedgerPath, "this is not a ledger`n")
            Start-A -Action Check -Mode Preview
            Invoke-PcmCheck
            @($context.Rows | Where-Object FinalStatus -eq 'Success').Count | Should -Be 3
            @(Get-AWarning | Where-Object { $_ -match 'first-seen ledger' -and $_ -match 'could not be read' }).Count | Should -Be 1
        }

        It 'writes the ledger in a Convert Preview, which is not the journal' {
            Start-A -Action Convert -Mode Preview
            Invoke-PcmConvert
            Test-Path -LiteralPath $global:PraA.JournalPath | Should -BeFalse
            @([IO.File]::ReadAllLines($script:LedgerPath) | Where-Object { $_ }).Count | Should -Be 1
        }
    }

    Context 'the Convert plan shows the trustees and what changed since the previous snapshot' {
        It 'lists the trustees of each shared mailbox by right, in the plan and in the row of the report' {
            Start-A -Action Convert -Mode Preview
            Invoke-PcmConvert
            $planned = @((Get-ALog) -split "\r?\n" | Where-Object { $_ -match 'Planned: compta@contoso\.com' })
            $planned.Count | Should -Be 1
            $planned[0] | Should -Match 'FullAccess 2 \(alice@contoso\.com, carol@contoso\.com \(group grp-compta\)\)'
            $planned[0] | Should -Match 'SendAs 1 \(bob@contoso\.com\)'
            $planned[0] | Should -Match 'SendOnBehalf 1 \(alice@contoso\.com\)'
            (Get-ARow 'compta@contoso.com').Permissions | Should -BeExactly 'FullAccess: alice@contoso.com, carol@contoso.com (group grp-compta) | SendAs: bob@contoso.com | SendOnBehalf: alice@contoso.com'
            (Get-ARow 'alice@contoso.com').Permissions | Should -BeNullOrEmpty
        }

        It 'caps the names of a right on the console and keeps the whole list in the row' {
            $comptaGuid = @($global:PraFake.Ad | Where-Object Upn -eq 'compta@contoso.com')[0].ObjectGuid
            foreach ($number in 1..8) { $global:PraA.ExtraPermissions.Add((New-APermission $comptaGuid 'FullAccess' "extra$number@contoso.com")) }
            $null = Write-ASnapshot
            Start-A -Action Convert -Mode Preview
            Invoke-PcmConvert
            $planned = @((Get-ALog) -split "\r?\n" | Where-Object { $_ -match 'Planned: compta@contoso\.com' })[0]
            $planned | Should -Match 'FullAccess 10 \(.*, \+5 more\)'
            $planned | Should -Not -Match 'extra8@contoso\.com'
            (Get-ARow 'compta@contoso.com').Permissions | Should -Match 'extra8@contoso\.com'
        }

        It 'shows a user that became a shared mailbox and a trustee that was added since the previous snapshot' {
            $comptaGuid = @($global:PraFake.Ad | Where-Object Upn -eq 'compta@contoso.com')[0].ObjectGuid
            $adBob = @($global:PraFake.Ad | Where-Object Upn -eq 'bob@contoso.com')[0]
            $adBob.Kind = 'Shared'
            $global:PraA.ExtraPermissions.Add((New-APermission $comptaGuid 'FullAccess' 'dave@contoso.com'))
            $null = Write-ASnapshot
            Start-A -Action Convert -Mode Preview
            Invoke-PcmConvert
            @(Get-AWarning | Where-Object { $_ -match 'bob@contoso\.com: was User, now Shared' }).Count | Should -Be 1
            (Get-ALog) | Should -Match 'compta@contoso\.com: trustee added since snapshot 1: FullAccess dave@contoso\.com'
            (Get-ARow 'bob@contoso.com').Detail | Should -Match 'kind changed from User to Shared since snapshot 1'
            (Get-ARow 'compta@contoso.com').Detail | Should -Match 'trustee added: FullAccess dave@contoso\.com'
            (Get-ALog) | Should -Match 'Changes since snapshot 1 .*1 object\(s\) changed kind, 0 new, 0 gone, 1 trustee\(s\) added, 0 removed'
        }

        It 'says that there is no previous snapshot to compare with when the database holds one only' {
            Start-A -Action Convert -Mode Preview
            Invoke-PcmConvert
            (Get-ALog) | Should -Match 'No previous snapshot in this database'
        }

        It 'says that nothing changed when the two snapshots are the same' {
            $null = Write-ASnapshot
            Start-A -Action Convert -Mode Preview
            Invoke-PcmConvert
            (Get-ALog) | Should -Match 'No change since snapshot 1'
        }

        It 'puts the changes in the question of the confirmation' {
            $comptaGuid = @($global:PraFake.Ad | Where-Object Upn -eq 'compta@contoso.com')[0].ObjectGuid
            $global:PraA.ExtraPermissions.Add((New-APermission $comptaGuid 'FullAccess' 'dave@contoso.com'))
            $null = Write-ASnapshot
            Mock Confirm-PcmApply { }
            Start-A -Action Convert
            Invoke-PcmConvert
            Should -Invoke Confirm-PcmApply -Times 1 -Exactly -ParameterFilter { $Question -match 'Changes since snapshot 1: 0 object\(s\) changed kind, 0 new, 0 gone, 1 trustee\(s\) added, 0 removed\.' }
        }
        It 'neutralises a hostile trustee name in the plan, in the row and in the readiness lines' {
            $comptaGuid = @($global:PraFake.Ad | Where-Object Upn -eq 'compta@contoso.com')[0].ObjectGuid
            $hostile = "eve$([char]27)[31m$([char]0x202E)@contoso.com"
            $global:PraA.ExtraPermissions.Add((New-APermission $comptaGuid 'FullAccess' $hostile))
            $null = Write-ASnapshot
            Start-A -Action Convert -Mode Preview
            Invoke-PcmConvert
            $planned = @((Get-ALog) -split "\r?\n" | Where-Object { $_ -match 'Planned: compta@contoso\.com' })[0]
            $planned | Should -Match 'eve<0x1B>\[31m<0x202E>@contoso\.com'
            (Get-ARow 'compta@contoso.com').Permissions | Should -Match 'eve<0x1B>\[31m<0x202E>@contoso\.com'
            $log = Get-ALog
            $log.Contains([string][char]27) | Should -BeFalse
            $log.Contains([string][char]0x202E) | Should -BeFalse
            (Get-ARow 'compta@contoso.com').Warnings.Contains([string][char]27) | Should -BeFalse
        }
    }

    Context 'the values of the batch against the configuration' {
        It 'warns about the licence group and the tag that the batch was made with, and stops nothing' {
            $convertId = Convert-All
            Edit-AConfig "GroupId = '11111111-1111-1111-1111-111111111111'" "GroupId = '22222222-2222-2222-2222-222222222222'"
            Edit-AConfig "Retention = @{ HoldPolicy = 'PRA-HOLD' }" "Retention = @{ HoldPolicy = 'PRA-HOLD'; TagValue = 'Other' }"
            Start-A -Action Recover -Mode Preview -Batch $convertId
            Invoke-PcmRecover
            @(Get-AWarning | Where-Object { $_ -match 'licence group 11111111-1111-1111-1111-111111111111 and Licensing\.Users\.GroupId is now 22222222-2222-2222-2222-222222222222' }).Count | Should -Be 1
            @(Get-AWarning | Where-Object { $_ -match 'wrote the tag value Converted on its shared mailboxes and Retention\.TagValue is now Other' }).Count | Should -Be 1
            @($context.Rows | Where-Object FinalStatus -eq 'Planned').Count | Should -Be 3
        }

        It 'compares the licence group that Convert switched to the cloud and the case hold policy with the configuration (<Case>)' -ForEach @(
            @{ Case = 'group switched'; Pattern = 'switched the licence group 11111111-1111-1111-1111-111111111111 to the cloud and Licensing\.Users\.GroupId is now 22222222' }
            @{ Case = 'hold policy'; Pattern = 'case hold policy PRA-HOLD and Retention\.HoldPolicy is now OTHER-HOLD' }
        ) {
            $convertId = Convert-All
            Start-A -Action Recover -Mode Preview -Batch $convertId
            $context.Journal = Open-AJournal -Write
            $context.JournalReadOnly = $false
            Set-PcmTenantChange $context.Journal $convertId 'GroupSoa' '11111111-1111-1111-1111-111111111111' -OriginalJson '{"isCloudManaged":false}'
            $context.Config.Licensing.Users.GroupId = '22222222-2222-2222-2222-222222222222'
            $context.Config.Retention.HoldPolicy = 'OTHER-HOLD'
            Write-PcmBatchConfigFinding -Batch (Get-PcmBatch $context.Journal -Id $convertId) -Operation Recover
            @(Get-AWarning | Where-Object { $_ -match $Pattern }).Count | Should -Be 1
        }

        It 'says nothing about a batch that did not record its settings, whatever the configuration says' {
            $convertId = Convert-All
            Edit-AJournal 'UPDATE batch SET scope_json = @s WHERE id = @b' @{ s = '{"UsersMode":"Group"}'; b = $convertId }
            Edit-AConfig "GroupId = '11111111-1111-1111-1111-111111111111'" "GroupId = '22222222-2222-2222-2222-222222222222'"
            Edit-AConfig "Retention = @{ HoldPolicy = 'PRA-HOLD' }" "Retention = @{ HoldPolicy = 'OTHER-HOLD'; TagValue = 'Other'; TagAttribute = 'CustomAttribute3' }"
            Start-A -Action Recover -Mode Preview -Batch $convertId
            Write-PcmBatchConfigFinding -Batch (Get-AJournal $convertId).Batch -Operation Recover
            @(Get-AWarning).Count | Should -Be 0
        }

        It 'compares the licence group and the tag when Convert resumes a batch' {
            $convertId = Convert-All
            Edit-AConfig "Retention = @{ HoldPolicy = 'PRA-HOLD' }" "Retention = @{ HoldPolicy = 'PRA-HOLD'; TagValue = 'Other' }"
            Start-A -Action Convert -Mode Preview -Batch $convertId
            Write-PcmBatchConfigFinding -Batch (Get-AJournal $convertId).Batch -Operation Convert
            @(Get-AWarning | Where-Object { $_ -match 'Convert uses the tag' -or $_ -match 'Convert looks for the tag' }).Count | Should -Be 1
            @(Get-AWarning | Where-Object { $_ -match 'case hold policy' }).Count | Should -Be 0
        }
    }

    Context 'the domain of the snapshot' {
        It 'warns, and never refuses, for a snapshot that holds no domain identity' {
            Start-A -Action Check -Mode Preview
            Invoke-PcmCheck
            @(Get-AWarning | Where-Object { $_ -match 'holds no domain identity' }).Count | Should -Be 1
            @($context.Rows | Where-Object FinalStatus -eq 'Success').Count | Should -Be 3
        }

        It 'says nothing about a snapshot that holds the identity, and warns when the snapshot before it comes from another domain' {
            $null = Write-ASnapshot -Domain @{ Sid = 'S-1-5-21-111-222-333'; Root = 'contoso.com' }
            Start-A -Action Check -Mode Preview
            Invoke-PcmCheck
            @(Get-AWarning | Where-Object { $_ -match 'domain identity|two domains' }).Count | Should -Be 0
            Close-A
            $null = Write-ASnapshot -Domain @{ Sid = 'S-1-5-21-999-888-777'; Root = 'fabrikam.com' }
            Start-A -Action Check -Mode Preview
            Invoke-PcmCheck
            @(Get-AWarning | Where-Object { $_ -match 'two domains' -and $_ -match 'fabrikam\.com \(S-1-5-21-999-888-777\)' -and $_ -match 'contoso\.com \(S-1-5-21-111-222-333\)' }).Count | Should -Be 1
            @($context.Rows | Where-Object FinalStatus -eq 'Success').Count | Should -Be 3
        }

        It 'compares the case-insensitive domain name and keeps quiet for the same domain' {
            $null = Write-ASnapshot -Domain @{ Sid = 'S-1-5-21-111-222-333'; Root = 'contoso.com' }
            $null = Write-ASnapshot -Domain @{ Sid = 'S-1-5-21-111-222-333'; Root = 'CONTOSO.COM' }
            Start-A -Action Check -Mode Preview
            Invoke-PcmCheck
            @(Get-AWarning | Where-Object { $_ -match 'two domains' }).Count | Should -Be 0
        }

        It 'says that two snapshots cannot be compared when one records only the SID and the other only the DNS name, and never refuses (Release 2.3.0)' {
            $null = Write-ASnapshot -Domain @{ Sid = 'S-1-5-21-111-222-333'; Root = '' }
            $null = Write-ASnapshot -Domain @{ Sid = ''; Root = 'Contoso.com' }
            Start-A -Action Check -Mode Preview
            Invoke-PcmCheck
            $found = @(Get-AWarning | Where-Object { $_ -match 'cannot be compared' })
            $found.Count | Should -Be 1
            $found[0] | Should -Match 'records only the DNS name of its domain \(Contoso\.com \(SID not recorded\)\) and the snapshot before it \(\d+\) only the SID \(domain name not recorded \(S-1-5-21-111-222-333\)\), so the two domains cannot be compared'
            $found[0] | Should -Match 'The next Collect records both'
            @(Get-AWarning | Where-Object { $_ -match 'holds snapshots of two domains' }).Count | Should -Be 0
            @($context.Rows | Where-Object FinalStatus -eq 'Success').Count | Should -Be 3
        }

        It 'keeps quiet when two snapshots share one half, even if each one lacks the other half (Release 2.3.0)' {
            $null = Write-ASnapshot -Domain @{ Sid = 'S-1-5-21-111-222-333'; Root = '' }
            $null = Write-ASnapshot -Domain @{ Sid = 's-1-5-21-111-222-333'; Root = 'contoso.com' }
            Start-A -Action Check -Mode Preview
            Invoke-PcmCheck
            @(Get-AWarning | Where-Object { $_ -match 'cannot be compared|two domains' }).Count | Should -Be 0
        }

        It 'says that the batch and the snapshot cannot be compared when they record different halves of the domain (Release 2.3.0)' {
            $null = Write-ASnapshot -Domain @{ Sid = 'S-1-5-21-111-222-333'; Root = '' }
            $convertId = Convert-All
            Edit-AJournal 'UPDATE batch SET scope_json = @s WHERE id = @b' @{ s = ((@{ UsersMode = 'Group'; DomainDnsRoot = 'Contoso.com' }) | ConvertTo-Json -Compress); b = $convertId }
            Start-A -Action Recover -Mode Preview -Batch $convertId
            Invoke-PcmRecover
            $found = @(Get-AWarning | Where-Object { $_ -match 'cannot be compared with the snapshot' })
            $found.Count | Should -Be 1
            $found[0] | Should -Match 'records only the DNS name of its domain'
            $found[0] | Should -Match 'restore the right database from Store\.BackupFolder'
            @(Get-AWarning | Where-Object { $_ -match 'was made for the domain' }).Count | Should -Be 0
        }

        It 'records the domain in the batch at Convert and warns at Recover when the snapshot is from another domain' {
            $null = Write-ASnapshot -Domain @{ Sid = 'S-1-5-21-111-222-333'; Root = 'contoso.com' }
            $convertId = Convert-All
            $scope = (Get-AJournal $convertId).Batch.scope_json | ConvertFrom-Json
            $scope.DomainSid | Should -BeExactly 'S-1-5-21-111-222-333'
            $scope.DomainDnsRoot | Should -BeExactly 'contoso.com'
            Edit-AJournal 'UPDATE batch SET scope_json = @s WHERE id = @b' @{ s = ((@{ UsersMode = 'Group'; DomainSid = 'S-1-5-21-5-5-5'; DomainDnsRoot = 'other.example' }) | ConvertTo-Json -Compress); b = $convertId }
            Start-A -Action Recover -Mode Preview -Batch $convertId
            Invoke-PcmRecover
            @(Get-AWarning | Where-Object { $_ -match 'was made for the domain other\.example \(S-1-5-21-5-5-5\)' }).Count | Should -Be 1
        }

        It 'compares the domain of the batch with the snapshot when Convert resumes the batch, and leaves the domain in the journal as Convert wrote it' {
            $null = Write-ASnapshot -Domain @{ Sid = 'S-1-5-21-111-222-333'; Root = 'contoso.com' }
            $convertId = Convert-All
            ((Get-AJournal $convertId).Batch.scope_json | ConvertFrom-Json).DomainSid | Should -BeExactly 'S-1-5-21-111-222-333'
            Edit-AJournal 'UPDATE batch SET scope_json = @s WHERE id = @b' @{ s = ((@{ UsersMode = 'Group'; DomainSid = 'S-1-5-21-5-5-5'; DomainDnsRoot = 'other.example' }) | ConvertTo-Json -Compress); b = $convertId }
            Start-A -Action Convert -Mode Preview -Batch $convertId
            Invoke-PcmConvert
            @(Get-AWarning | Where-Object { $_ -match 'was made for the domain other\.example \(S-1-5-21-5-5-5\)' }).Count | Should -Be 1
            Close-A
            ((Get-AJournal $convertId).Batch.scope_json | ConvertFrom-Json).DomainSid | Should -BeExactly 'S-1-5-21-5-5-5'
        }
    }
}

Describe 'Release 2.2.0 - Collect records the domain in the snapshot' -Tag 'Release220Anchors' {
    BeforeAll {
        $repo = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '..'))
        . (Join-Path $PSScriptRoot 'IntegrityFixture.ps1')
        $script:Package = New-PcmTestPackage -Repository $repo
        $root = $script:Package
        Import-Module (Join-Path $root 'module\PRA.Common.psm1') -Force
        Import-Module (Join-Path $root 'module\PRA.Store.psm1') -Force
        Import-Module (Join-Path $root 'module\PRA.Collect.psm1') -Force
        $ast = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $root 'Invoke-PraCloudMailbox.ps1'), [ref]$null, [ref]$null)
        foreach ($function in @($ast.EndBlock.Statements | Where-Object { $_ -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $_.Name -in @('Invoke-PcmCollect', 'Get-PcmCollectSizeProblem', 'Get-PcmCollectCoverageWarning', 'Skip-PcmStep', 'New-PcmRow', 'Get-PcmCommandLine', 'ConvertTo-PcmLiteral') })) {
            . ([scriptblock]::Create($function.Extent.Text))
        }
        function Start-CollectTest {
            $folder = Join-Path $TestDrive ([guid]::NewGuid().ToString('N'))
            $null = New-Item -ItemType Directory -Path $folder
            $config = @{ Environment = 'TEST'; Collect = @{ MailboxStatistics = $false; SharedPermissions = $false; Contacts = $false; DistributionGroups = $false; MaxDropPercent = 50; TargetGroups = @() }
                Scope = @{ ResourceMode = 'SynchronizedShared'; Mode = 'Auto'; SearchBase = ''; GroupDN = ''; CsvPath = ''; IncludeUsers = $true; IncludeShared = $true; IncludeRoom = $false; IncludeEquipment = $false }
                Exchange = @{ DomainController = '' }
                Store = @{ Path = (Join-Path $folder 'collect.db'); BackupFolder = (Join-Path $folder 'backup'); JournalPath = (Join-Path $folder 'journal.db'); KeepSnapshots = 10 } }
            $run = @{ Config = $config; Mode = 'Apply'; Action = 'Collect'; CurrentOperation = ''; CurrentIdentity = ''; Root = $script:Package; RunId = 'run-collect-0001'; Server = 'EX1'
                Excluded = [System.Collections.Generic.List[string]]::new(); Rows = [System.Collections.Generic.List[object]]::new(); NextSteps = @(); BackupFiles = [System.Collections.Generic.List[string]]::new() }
            $mailbox = [pscustomobject]@{ PrimarySmtpAddress = 'alice@contoso.com'; RecipientTypeDetails = 'UserMailbox'; Guid = 'source-guid' }
            $script:ConfigPathBound = $false; $script:ConfirmBound = $false
            foreach ($entry in @{ context = $run; Action = 'Collect'; Identity = ''; CsvPath = ''; SearchBase = ''; Group = ''; MaxObjects = 0; BaseConfigPath = ''; Scope = 'All'; Snapshot = [long]0; Force = $true; CollectTestMailbox = $mailbox; toolVersion = 'test'; Mode = 'Apply' }.GetEnumerator()) {
                Set-Variable -Name $entry.Key -Value $entry.Value -Scope 1
            }
        }
        Mock Connect-PcmExchange { 'offline' }
        Mock Get-PcmScopeMailbox { $CollectTestMailbox }
        Mock Find-PcmAdminCountGuid -ModuleName PRA.Collect { @() }
        Mock ConvertTo-PcmMailboxRecord {
            [ordered]@{ object_guid = [string]$Mailbox.Guid; kind = 'User'; primary_smtp_address = [string]$Mailbox.PrimarySmtpAddress; user_principal_name = [string]$Mailbox.PrimarySmtpAddress
                exchange_guid = 'source-exchange-guid'; immutable_id = 'AAAA'; legacy_exchange_dn = ''; email_addresses_json = '[]'; resource_settings_json = $null }
        }
        Mock Write-PcmStep { }
        Mock Write-PcmItem { }
        Mock Write-PcmLog { }
        Mock Skip-PcmStep { }
    }
    AfterAll { Remove-PcmTestPackage $script:Package }

    It 'writes the domain SID and DNS root read by the directory in the snapshot row' {
        Mock Get-PcmDomainIdentity { [pscustomobject]@{ Sid = 'S-1-5-21-111-222-333'; DnsRoot = 'contoso.com'; Problem = '' } }
        Start-CollectTest
        Invoke-PcmCollect
        $cn = Open-PcmStore -Path $context.Config.Store.Path -Root $script:Package -ReadOnly
        try {
            $snapshot = Get-PcmSnapshot $cn
            $snapshot.domain_sid | Should -BeExactly 'S-1-5-21-111-222-333'
            $snapshot.domain_dns_root | Should -BeExactly 'contoso.com'
            @(Read-PcmTable $cn mailbox $snapshot.id).Count | Should -Be 1
        } finally { Close-PcmStore $cn }
        Should -Invoke Write-PcmLog -Times 0 -Exactly -ParameterFilter { $Level -eq 'Warning' }
    }

    It 'keeps the mailbox of an account with adminCount = 1 and warns once, with its address, and once more for the directory objects that could not be read' {
        Mock Get-PcmDomainIdentity { [pscustomobject]@{ Sid = 'S-1-5-21-111-222-333'; DnsRoot = 'contoso.com'; Problem = '' } }
        Mock Find-PcmAdminCountGuid -ModuleName PRA.Collect { @('SOURCE-GUID') }
        Start-CollectTest
        $context['UnreadableObjects'] = [System.Collections.Generic.List[string]]::new()
        $context['UnreadableObjects'].Add('CN=a,OU=Protected,DC=contoso,DC=com')
        $context['UnreadableObjects'].Add('CN=b,OU=Protected,DC=contoso,DC=com')
        Invoke-PcmCollect
        $cn = Open-PcmStore -Path $context.Config.Store.Path -Root $script:Package -ReadOnly
        try { @(Read-PcmTable $cn mailbox (Get-PcmSnapshot $cn).id).Count | Should -Be 1 } finally { Close-PcmStore $cn }
        Should -Invoke Write-PcmLog -Times 1 -Exactly -ParameterFilter { $Level -eq 'Warning' -and $Message -match '^1 mailbox\(es\) belongs to an account with adminCount = 1, which is or was a member of a protected group.*alice@contoso\.com.*It stays in the snapshot' }
        Should -Invoke Write-PcmLog -Times 1 -Exactly -ParameterFilter { $Level -eq 'Warning' -and $Message -match '^2 Active Directory object\(s\) could not be read.*CN=a,OU=Protected' }
        Should -Invoke Write-PcmLog -Times 2 -Exactly -ParameterFilter { $Level -eq 'Warning' }
    }

    It 'writes the snapshot without it and warns, with what to do, when the directory cannot be read' {
        Mock Get-PcmDomainIdentity { [pscustomobject]@{ Sid = ''; DnsRoot = ''; Problem = 'the server is not operational' } }
        Start-CollectTest
        Invoke-PcmCollect
        $cn = Open-PcmStore -Path $context.Config.Store.Path -Root $script:Package -ReadOnly
        try {
            $snapshot = Get-PcmSnapshot $cn
            $snapshot.status | Should -BeExactly 'Complete'
            $snapshot.domain_sid | Should -BeNullOrEmpty
            $snapshot.domain_dns_root | Should -BeNullOrEmpty
        } finally { Close-PcmStore $cn }
        Should -Invoke Write-PcmLog -Times 1 -Exactly -ParameterFilter { $Level -eq 'Warning' -and $Message -match 'domain SID and DNS root could not be read \(the server is not operational\).*Exchange\.DomainController' }
    }

    It 'proposes the Apply command of a Preview without any object selector of its own' {
        Mock Get-PcmDomainIdentity { [pscustomobject]@{ Sid = 'S-1-5-21-111-222-333'; DnsRoot = 'contoso.com'; Problem = '' } }
        Start-CollectTest
        $context.Mode = 'Preview'
        Invoke-PcmCollect
        @($context.NextSteps).Count | Should -Be 1
        $context.NextSteps[0] | Should -BeExactly '.\Invoke-PraCloudMailbox.ps1 -Action Collect -Mode Apply'
    }
}
