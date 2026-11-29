#Requires -Version 7.6
<#
.SYNOPSIS
    Writes the frozen stores of tests\fixtures\frozen-2.1.1 with the published 2.1.1 store module (repository tool, not in the package).

.DESCRIPTION
    A store written by the published 2.1.1 code must stay readable and must keep the digest it had when it was written. The digest is built from values converted to text, so it depends
    on the .NET runtime and on the SQLite library as on a column. The stores are made here, once, on PowerShell 7.5, by the modules of the tagged 2.1.1 source (read from git, the
    working tree is never used), with synthetic data only (contoso.com, SYNTHETIC), and committed byte-exact:
        store\PraCloudMailbox.db                       schema 3, two complete snapshots (mailboxes of every kind, FullAccess, SendAs and SendOnBehalf rows, a group trustee and its members,
                                                       contacts, distribution groups, target groups, a collect issue)
        store\PraCloudMailbox.db.sha256                the hash file that Collect writes beside it
        store\backup\PraCloudMailbox_PROD_snapshot2_20261002-030500.db   the VACUUM INTO copy of the second snapshot, and its .sha256
        store\PraCloudMailbox-journal.db               journal schema 3: a Convert batch in flight, a complete Convert batch and a Partial Recover of it
        expected.json                                  the digests, the file hashes, the columns of the digested tables and the state of the batches
    The only substitution is the signature check of the package integrity bootstrap (tests\IntegrityFixture.ps1); every function that writes the stores is the published code.
    The generator never runs against Active Directory, Exchange or Microsoft Graph, and not on a customer host.

.PARAMETER OutputFolder
    Default: tests\fixtures\frozen-2.1.1. An existing expected.json is never overwritten without -Force.

.PARAMETER Reference
    The tag or commit of the source that wrote the stores. Default: v2.1.1.

.PARAMETER ComputerName
    The computer name that the stores record. Default: PRA-HOST, so that the files never carry the name of the computer that makes them.

.PARAMETER AllowOtherEngine
    Writes the stores on a PowerShell other than 7.5. The digest is then not the one of a 2.1.1 host: use it for a trial only.

.PARAMETER Force
    Replaces the files of an existing output folder.

.EXAMPLE
    pwsh-7.5 -NoProfile -File .\tools\New-FrozenFixtures.ps1

.NOTES
    Author  : Nicolas Fabert
    Version : 2.1.1
    Part of : PRA Cloud Mailbox (repository tool, not in the package)
#>
[CmdletBinding()]
param(
    [string]$OutputFolder,
    [string]$Reference = 'v2.1.1',
    [ValidatePattern('^[A-Za-z0-9-]{1,15}$')][string]$ComputerName = 'PRA-HOST',
    [switch]$AllowOtherEngine,
    [switch]$Force
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression.FileSystem
$root = Split-Path $PSScriptRoot -Parent
if (-not $OutputFolder) { $OutputFolder = Join-Path $root 'tests\fixtures\frozen-2.1.1' }
$OutputFolder = [IO.Path]::GetFullPath($OutputFolder)
if ($Reference -notmatch '\A[A-Za-z0-9][A-Za-z0-9._/\-]{0,99}\z') { throw 'The reference must be a tag, a branch name or a commit id.' }
if (-not $AllowOtherEngine -and -not ($PSVersionTable.PSVersion.Major -eq 7 -and $PSVersionTable.PSVersion.Minor -eq 5)) {
    throw "The frozen stores are written on PowerShell 7.5 (this is $($PSVersionTable.PSVersion)). Run the tool with a 7.5 pwsh, or add -AllowOtherEngine for a trial."
}
$expectedPath = Join-Path $OutputFolder 'expected.json'
if ((Test-Path -LiteralPath $expectedPath) -and -not $Force) { throw "The frozen stores already exist: $OutputFolder. They are never rewritten without -Force." }

$work = Join-Path ([IO.Path]::GetTempPath()) ('frozen-' + [guid]::NewGuid().ToString('N').Substring(0, 8))
$null = New-Item -ItemType Directory -Path $work -Force
$pwsh = Join-Path $PSHOME 'pwsh.exe'
$previousComputerName = $env:COMPUTERNAME
try {
    $commit = (& git -C $root rev-parse --verify --end-of-options ($Reference + '^{commit}')).Trim()
    if ($LASTEXITCODE -ne 0 -or $commit -notmatch '\A[0-9a-f]{40}\z') { throw "Cannot resolve $Reference in the repository." }
    $archive = Join-Path $work 'source.zip'
    & git -C $root archive --format=zip --output=$archive $commit package CHANGELOG.md
    if ($LASTEXITCODE -ne 0) { throw "git archive of $Reference failed." }
    $source = Join-Path $work 'source'
    [IO.Compression.ZipFile]::ExtractToDirectory($archive, $source)

    . (Join-Path $root 'tests\IntegrityFixture.ps1')
    $package = Join-Path $work 'fixture\package'
    New-PcmIntegrityFixture -SourcePackage (Join-Path $source 'package') -Destination $package -Changelog (Join-Path $source 'CHANGELOG.md')

    $staging = Join-Path $work 'out'
    $null = New-Item -ItemType Directory -Path (Join-Path $staging 'store\backup') -Force
    $childScript = Join-Path $work 'write-stores.ps1'
    [IO.File]::WriteAllText($childScript, @'
param([Parameter(Mandatory)][string]$Package, [Parameter(Mandatory)][string]$Store, [Parameter(Mandatory)][string]$Result)
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
trap { Write-Output ($_ | Out-String); Write-Output $_.ScriptStackTrace; exit 1 }
Import-Module (Join-Path $Package 'module\PRA.Common.psm1') -Force
Import-Module (Join-Path $Package 'module\PRA.Store.psm1') -Force

$db = Join-Path $Store 'PraCloudMailbox.db'
$journal = Join-Path $Store 'PraCloudMailbox-journal.db'
$backupFolder = Join-Path $Store 'backup'
$tenant = '00000000-0000-0000-0000-0000000000a1'
$account = 'CONTOSO\pra.operator'
$release = '2.1.1'

function Get-Utc([string]$Text) { [datetime]::SpecifyKind([datetime]::Parse($Text, [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::RoundtripKind), [DateTimeKind]::Utc) }

function New-MailboxRow([string]$Guid, [string]$Kind, [string]$Type, [string]$Sam, [string]$Name, [string]$Ou, [hashtable]$Extra = @{}) {
    $upn = '{0}@contoso.com' -f $Sam
    $row = [ordered]@{
        object_guid = $Guid; kind = $Kind; recipient_type_details = $Type; sam_account_name = $Sam; user_principal_name = $upn; name = $Name; display_name = $Name; alias = $Sam
        distinguished_name = ('CN={0},OU={1},DC=contoso,DC=com' -f $Name, $Ou); organizational_unit = ('contoso.com/{0}' -f $Ou); primary_smtp_address = $upn; windows_email_address = $upn
        legacy_exchange_dn = ('/o=CONTOSO/ou=Exchange Administrative Group/cn=Recipients/cn={0}' -f $Sam); exchange_guid = ('2' + $Guid.Substring(1)); archive_guid = $null; archive_status = $null
        hidden_from_address_lists = $false; immutable_id = [Convert]::ToBase64String(([guid]$Guid).ToByteArray()); database = 'DB01'
        email_addresses_json = ('["SMTP:{0}","smtp:{1}@contoso.local"]' -f $upn, $Sam); custom_attributes_json = '{}'; grant_send_on_behalf_json = '[]'
        item_count = [long]1200; total_item_size_bytes = [long]734003200; resource_settings_json = $null
    }
    foreach ($key in $Extra.Keys) { $row[$key] = $Extra[$key] }
    $row
}

$adele = 'a0000000-0000-0000-0000-000000000001'
$alex = 'a0000000-0000-0000-0000-000000000002'
$accounting = 'a0000000-0000-0000-0000-000000000003'
$room = 'a0000000-0000-0000-0000-000000000004'
$projector = 'a0000000-0000-0000-0000-000000000005'
$megan = 'a0000000-0000-0000-0000-000000000006'
$team = 'c0000000-0000-0000-0000-000000000001'

function Get-MailboxSet([bool]$Second) {
    $rows = @(
        New-MailboxRow $adele 'User' 'UserMailbox' 'adele.vance' 'Adele Vance' 'Paris'
        New-MailboxRow $alex 'User' 'UserMailbox' 'alex.wilber' 'Alex Wilber' 'Paris' @{ archive_guid = '3a000000-0000-0000-0000-000000000002'; archive_status = 'Active'; custom_attributes_json = '{"CustomAttribute1":"SYNTHETIC"}' }
        New-MailboxRow $accounting 'Shared' 'SharedMailbox' 'accounting' 'Accounting' 'Shared' @{ grant_send_on_behalf_json = '["alex.wilber@contoso.com"]'; total_item_size_bytes = [long]4294967296 }
        New-MailboxRow $room 'Room' 'RoomMailbox' 'room-paris' 'Room Paris' 'Resources' @{ resource_settings_json = '{"SchemaVersion":2,"Capacity":8,"ResourceCustom":[],"Calendar":{"AutomateProcessing":"AutoAccept"}}'; item_count = [long]40; total_item_size_bytes = [long]1048576 }
        New-MailboxRow $projector 'Equipment' 'EquipmentMailbox' 'projector-1' 'Projector 1' 'Resources' @{ item_count = $null; total_item_size_bytes = $null }
    )
    if ($Second) { $rows += New-MailboxRow $megan 'User' 'UserMailbox' 'megan.bowen' 'Megan Bowen' 'Lyon' @{ hidden_from_address_lists = $true } }
    $rows
}

function Get-PermissionSet([bool]$Second) {
    $rows = @(
        [ordered]@{ mailbox_guid = $accounting; access_right = 'FullAccess'; trustee = 'CONTOSO\adele.vance'; trustee_guid = $adele; trustee_kind = 'User'; trustee_upn = 'adele.vance@contoso.com'
            trustee_smtp = 'adele.vance@contoso.com'; trustee_name = 'Adele Vance'; trustee_dn = 'CN=Adele Vance,OU=Paris,DC=contoso,DC=com'; auto_mapping = $true; resolved = $true; note = '' }
        [ordered]@{ mailbox_guid = $accounting; access_right = 'FullAccess'; trustee = 'CONTOSO\Accounting-Team'; trustee_guid = $team; trustee_kind = 'Group'; trustee_upn = $null
            trustee_smtp = 'accounting-team@contoso.com'; trustee_name = 'Accounting-Team'; trustee_dn = 'CN=Accounting-Team,OU=Groups,DC=contoso,DC=com'; auto_mapping = $false; resolved = $true; note = '' }
        [ordered]@{ mailbox_guid = $accounting; access_right = 'SendAs'; trustee = 'CONTOSO\adele.vance'; trustee_guid = $adele; trustee_kind = 'User'; trustee_upn = 'adele.vance@contoso.com'
            trustee_smtp = 'adele.vance@contoso.com'; trustee_name = 'Adele Vance'; trustee_dn = 'CN=Adele Vance,OU=Paris,DC=contoso,DC=com'; auto_mapping = $null; resolved = $true; note = '' }
        [ordered]@{ mailbox_guid = $accounting; access_right = 'SendOnBehalf'; trustee = 'alex.wilber@contoso.com'; trustee_guid = $alex; trustee_kind = 'User'; trustee_upn = 'alex.wilber@contoso.com'
            trustee_smtp = 'alex.wilber@contoso.com'; trustee_name = 'Alex Wilber'; trustee_dn = 'CN=Alex Wilber,OU=Paris,DC=contoso,DC=com'; auto_mapping = $null; resolved = $true; note = '' }
    )
    if ($Second) {
        $rows += [ordered]@{ mailbox_guid = $accounting; access_right = 'SendAs'; trustee = 'CONTOSO\Accounting-Team'; trustee_guid = $team; trustee_kind = 'Group'; trustee_upn = $null
            trustee_smtp = 'accounting-team@contoso.com'; trustee_name = 'Accounting-Team'; trustee_dn = 'CN=Accounting-Team,OU=Groups,DC=contoso,DC=com'; auto_mapping = $null; resolved = $true; note = '' }
    }
    $rows
}

function Get-MemberSet {
    @(
        [ordered]@{ group_guid = $team; member_guid = $adele; member_kind = 'User'; member_upn = 'adele.vance@contoso.com'; member_smtp = 'adele.vance@contoso.com'; member_name = 'Adele Vance'; via_group_guid = $team; depth = 1 }
        [ordered]@{ group_guid = $team; member_guid = $alex; member_kind = 'User'; member_upn = 'alex.wilber@contoso.com'; member_smtp = 'alex.wilber@contoso.com'; member_name = 'Alex Wilber'; via_group_guid = $team; depth = 1 }
    )
}

function Get-ContactSet {
    @(
        [ordered]@{ object_guid = 'd0000000-0000-0000-0000-000000000001'; name = 'Partner Contact'; display_name = 'Partner Contact (Fabrikam)'; alias = 'partner.contact'; external_email_address = 'SMTP:partner@fabrikam.invalid'
            primary_smtp_address = 'partner.contact@contoso.com'; legacy_exchange_dn = '/o=CONTOSO/cn=Recipients/cn=partner.contact'; hidden_from_address_lists = $false; organizational_unit = 'contoso.com/Contacts'
            email_addresses_json = '["SMTP:partner.contact@contoso.com"]'; custom_attributes_json = '{}' }
        [ordered]@{ object_guid = 'd0000000-0000-0000-0000-000000000002'; name = 'Supplier Contact'; display_name = 'Supplier Contact'; alias = 'supplier.contact'; external_email_address = 'SMTP:supplier@fabrikam.invalid'
            primary_smtp_address = 'supplier.contact@contoso.com'; legacy_exchange_dn = '/o=CONTOSO/cn=Recipients/cn=supplier.contact'; hidden_from_address_lists = $true; organizational_unit = 'contoso.com/Contacts'
            email_addresses_json = '["SMTP:supplier.contact@contoso.com"]'; custom_attributes_json = '{"CustomAttribute2":"SYNTHETIC"}' }
    )
}

function Get-GroupSet {
    @(
        [ordered]@{ object_guid = 'e0000000-0000-0000-0000-000000000001'; kind = 'Distribution'; name = 'All Staff'; display_name = 'All Staff'; alias = 'all-staff'; primary_smtp_address = 'all-staff@contoso.com'
            legacy_exchange_dn = '/o=CONTOSO/cn=Recipients/cn=all-staff'; hidden_from_address_lists = $false; organizational_unit = 'contoso.com/Groups'; email_addresses_json = '["SMTP:all-staff@contoso.com"]'
            managed_by_json = '["CONTOSO/Users/Adele Vance"]'; settings_json = '{"RequireSenderAuthenticationEnabled":"True","MemberJoinRestriction":"Closed"}'; recipient_filter = $null; member_count = 2 }
        [ordered]@{ object_guid = 'e0000000-0000-0000-0000-000000000002'; kind = 'Security'; name = 'Accounting-Team'; display_name = 'Accounting-Team'; alias = 'accounting-team'; primary_smtp_address = 'accounting-team@contoso.com'
            legacy_exchange_dn = '/o=CONTOSO/cn=Recipients/cn=accounting-team'; hidden_from_address_lists = $false; organizational_unit = 'contoso.com/Groups'; email_addresses_json = '["SMTP:accounting-team@contoso.com"]'
            managed_by_json = '[]'; settings_json = '{}'; recipient_filter = $null; member_count = 2 }
    )
}

function Get-DlMemberSet {
    @(
        [ordered]@{ group_guid = 'e0000000-0000-0000-0000-000000000001'; member_guid = $adele; member_kind = 'UserMailbox'; member_name = 'Adele Vance'; member_smtp = 'adele.vance@contoso.com'; member_upn = $null }
        [ordered]@{ group_guid = 'e0000000-0000-0000-0000-000000000001'; member_guid = $alex; member_kind = 'UserMailbox'; member_name = 'Alex Wilber'; member_smtp = 'alex.wilber@contoso.com'; member_upn = $null }
        [ordered]@{ group_guid = 'e0000000-0000-0000-0000-000000000002'; member_guid = $adele; member_kind = 'UserMailbox'; member_name = 'Adele Vance'; member_smtp = 'adele.vance@contoso.com'; member_upn = $null }
        [ordered]@{ group_guid = 'e0000000-0000-0000-0000-000000000002'; member_guid = $alex; member_kind = 'UserMailbox'; member_name = 'Alex Wilber'; member_smtp = 'alex.wilber@contoso.com'; member_upn = $null }
    )
}

function Get-TargetGroupSet {
    @([ordered]@{ group_guid = 'f0000000-0000-0000-0000-000000000001'; name = 'PRA-Wave1'; sam_account_name = 'PRA-Wave1'; distinguished_name = 'CN=PRA-Wave1,OU=Groups,DC=contoso,DC=com'
            primary_smtp_address = $null; display_name = 'PRA-Wave1'; member_count = 2 })
}

function Get-TargetMemberSet {
    @(
        [ordered]@{ group_guid = 'f0000000-0000-0000-0000-000000000001'; member_guid = $adele; member_class = 'User'; member_name = 'Adele Vance'; member_upn = 'adele.vance@contoso.com'
            member_smtp = 'adele.vance@contoso.com'; member_dn = 'CN=Adele Vance,OU=Paris,DC=contoso,DC=com'; via_group_guid = 'f0000000-0000-0000-0000-000000000001'; depth = 1 }
        [ordered]@{ group_guid = 'f0000000-0000-0000-0000-000000000001'; member_guid = $alex; member_class = 'User'; member_name = 'Alex Wilber'; member_upn = 'alex.wilber@contoso.com'
            member_smtp = 'alex.wilber@contoso.com'; member_dn = 'CN=Alex Wilber,OU=Paris,DC=contoso,DC=com'; via_group_guid = 'f0000000-0000-0000-0000-000000000001'; depth = 1 }
    )
}

function Write-Snapshot($Connection, [string]$RunId, [string]$Started, [string]$Finished, [bool]$Second) {
    $id = New-PcmSnapshot $Connection @{ RunId = $RunId; Environment = 'PROD'; Account = $account; ToolVersion = $release; ExchangeServer = 'SRV-EXCH01'; ScopeJson = '{"Mode":"Auto"}' }
    $mailboxes = @(Get-MailboxSet $Second)
    $permissions = @(Get-PermissionSet $Second)
    $members = @(Get-MemberSet)
    $null = Add-PcmRow $Connection mailbox $id $mailboxes
    $null = Add-PcmRow $Connection permission $id $permissions
    $null = Add-PcmRow $Connection group_member $id $members
    $null = Add-PcmRow $Connection contact $id @(Get-ContactSet)
    $null = Add-PcmRow $Connection distribution_group $id @(Get-GroupSet)
    $null = Add-PcmRow $Connection dl_member $id @(Get-DlMemberSet)
    $null = Add-PcmRow $Connection target_group $id @(Get-TargetGroupSet)
    $null = Add-PcmRow $Connection target_member $id @(Get-TargetMemberSet)
    $null = Add-PcmRow $Connection collect_issue $id @([ordered]@{ level = 'Warning'; object = ''; operation = 'Permissions'; message = 'SYNTHETIC: a trustee of accounting@contoso.com could not be resolved.' })
    Set-PcmSnapshotStatus $Connection $id Complete @{ mailbox = $mailboxes.Count; permission = $permissions.Count; group_member = $members.Count; contact = 2; distribution_group = 2; target_group = 1 }
    $null = Invoke-PcmSql $Connection 'UPDATE snapshot SET started_utc = @s, finished_utc = @f WHERE id = @id' @{ s = (Get-Utc $Started); f = (Get-Utc $Finished); id = $id }
    $id
}

function Get-Digest($Connection, [long]$Id) {
    Get-PcmSnapshotDigest -Mailbox @(Read-PcmTable $Connection mailbox $Id) -Permission @(Read-PcmTable $Connection permission $Id) -Member @(Read-PcmTable $Connection group_member $Id)
}

$report = [ordered]@{}
$backup = ''
$connection = Open-PcmStore -Path $db -Root $Package
try {
    $first = Write-Snapshot $connection 'run-frozen-0001' '2026-10-01T03:00:00.0000000Z' '2026-10-01T03:04:12.0000000Z' $false
    $second = Write-Snapshot $connection 'run-frozen-0002' '2026-10-02T03:00:00.0000000Z' '2026-10-02T03:04:31.0000000Z' $true
    $backup = Backup-PcmStore $connection $backupFolder 'PraCloudMailbox_PROD_snapshot2_20261002-030500.db'
    $report.SqliteVersion = [string](Invoke-PcmSql $connection 'SELECT sqlite_version()' -As Scalar)
    $report.Columns = [ordered]@{}
    foreach ($table in 'mailbox', 'permission', 'group_member') {
        $report.Columns[$table] = @(Invoke-PcmSql $connection ('PRAGMA table_info({0})' -f $table) -As Rows | ForEach-Object { [string]$_.name })
    }
    $report.Tables = @(Invoke-PcmSql $connection "SELECT name FROM sqlite_master WHERE type = 'table' ORDER BY name" -As Rows | ForEach-Object { [string]$_.name })
} finally { Close-PcmStore $connection }
$null = Write-PcmHashFile -Path $backup
$null = Write-PcmHashFile -Path $db

$connection = Open-PcmStore -Path $db -Root $Package -ReadOnly
try {
    $report.Snapshots = @(foreach ($id in $first, $second) {
            $row = Get-PcmSnapshot $connection $id
            [ordered]@{ id = [long]$id; runId = [string]$row.run_id; status = [string]$row.status; mailbox = @(Read-PcmTable $connection mailbox $id).Count
                permission = @(Read-PcmTable $connection permission $id).Count; groupMember = @(Read-PcmTable $connection group_member $id).Count; digest = (Get-Digest $connection $id) }
        })
} finally { Close-PcmStore $connection }
$connection = Open-PcmStore -Path $backup -Root $Package -ReadOnly
try { $report.BackupDigest = Get-Digest $connection $second } finally { Close-PcmStore $connection }
$report.BackupFile = [IO.Path]::GetFileName($backup)
$report.SecondSnapshot = [long]$second

function Set-ItemRow($Connection, [string]$Batch, [string]$Object, [hashtable]$Values) { Set-PcmBatchItem $Connection $Batch $Object $Values }
function New-Original([string]$EntraId, [string]$ExchangeGuid, [string]$Type) {
    @{ entraId = $EntraId; isCloudManaged = $false; exchangeGuid = $ExchangeGuid; usageLocation = 'FR'; recipientType = $Type; tag = ''; holds = @(); licences = @() } | ConvertTo-Json -Compress -Depth 6
}
$entra = @{ $adele = '90000000-0000-0000-0000-000000000001'; $alex = '90000000-0000-0000-0000-000000000002'; $accounting = '90000000-0000-0000-0000-000000000003' }
$digests = @{}; foreach ($item in $report.Snapshots) { $digests[[long]$item.id] = [string]$item.digest }

$cn = Open-PcmStore -Path $journal -Root $Package -Kind Journal
try {
    $oldConvert = New-PcmBatch $cn Convert @{ SnapshotId = $first; SnapshotRunId = 'run-frozen-0001'; SnapshotHash = $digests[[long]$first]; Environment = 'PROD'; TenantId = $tenant; Account = $account; ToolVersion = $release; ScopeJson = '{"Scope":"All","UsersMode":"Group"}' }
    foreach ($guid in $adele, $alex, $accounting) {
        $kind = if ($guid -eq $accounting) { 'Shared' } else { 'User' }
        Set-ItemRow $cn $oldConvert $guid @{ kind = $kind; identity = ('{0}@contoso.com' -f $(if ($guid -eq $adele) { 'adele.vance' } elseif ($guid -eq $alex) { 'alex.wilber' } else { 'accounting' })); entra_id = $entra[$guid]
            step = 'Done'; status = 'Done'; original_json = (New-Original $entra[$guid] ('2' + $guid.Substring(1)) 'UserMailbox'); result_json = '{"mailbox":"Ready"}'; message = '' }
    }
    Add-PcmBatchEvent $cn $oldConvert $adele 'Licence' 'Ok' 'Exchange plan assigned'
    Add-PcmBatchEvent $cn $oldConvert $accounting 'Permissions' 'Ok' 'FullAccess granted'
    Set-PcmTenantChange $cn $oldConvert 'GroupSoa' '80000000-0000-0000-0000-000000000001' -OriginalJson '{"isCloudManaged":false}'
    Add-PcmBatchRun $cn $oldConvert @{ RunId = 'run-journal-0001'; Action = 'Convert'; Mode = 'Apply'; Started = (Get-Utc '2026-10-01T04:00:00.0000000Z'); Account = $account; ToolVersion = $release; Source = 'Snapshot 1'; Overrides = ''
        Status = 'Complete'; ExitCode = 0; Done = 3; Pending = 0; Errors = 0; Skipped = 0; LogFile = 'logs\Convert-PROD-20261001-040000.log' }
    Set-PcmBatch $cn $oldConvert Complete @{ done = 3; error = 0 } 'SYNTHETIC complete batch'

    $partial = New-PcmBatch $cn Recover @{ ConvertBatch = $oldConvert; SnapshotId = $first; SnapshotRunId = 'run-frozen-0001'; SnapshotHash = $digests[[long]$first]; Environment = 'PROD'; TenantId = $tenant; Account = $account; ToolVersion = $release; ScopeJson = '{}' }
    Set-ItemRow $cn $partial $adele @{ kind = 'User'; identity = 'adele.vance@contoso.com'; entra_id = $entra[$adele]; step = 'Done'; status = 'Done'; message = '' }
    Set-ItemRow $cn $partial $accounting @{ kind = 'Shared'; identity = 'accounting@contoso.com'; entra_id = $entra[$accounting]; step = 'Done'; status = 'Done'; message = '' }
    Set-ItemRow $cn $partial $alex @{ kind = 'User'; identity = 'alex.wilber@contoso.com'; entra_id = $entra[$alex]; step = 'Mailbox'; status = 'Failed'; message = 'SYNTHETIC: the Entra object was not found.' }
    Add-PcmBatchEvent $cn $partial $alex 'Mailbox' 'Fail' 'SYNTHETIC: the Entra object was not found.'
    Add-PcmBatchRun $cn $partial @{ RunId = 'run-journal-0002'; Action = 'Recover'; Mode = 'Apply'; Started = (Get-Utc '2026-10-01T09:00:00.0000000Z'); Account = $account; ToolVersion = $release; Source = 'Convert batch'; Overrides = ''
        Status = 'Partial'; ExitCode = 2; Done = 2; Pending = 0; Errors = 1; Skipped = 0; LogFile = 'logs\Recover-PROD-20261001-090000.log' }
    Set-PcmBatch $cn $partial Partial @{ done = 2; error = 1 } 'SYNTHETIC partial recover'

    $flight = New-PcmBatch $cn Convert @{ SnapshotId = $second; SnapshotRunId = 'run-frozen-0002'; SnapshotHash = $digests[[long]$second]; Environment = 'PROD'; TenantId = $tenant; Account = $account; ToolVersion = $release; ScopeJson = '{"Scope":"All","UsersMode":"Group"}' }
    Set-ItemRow $cn $flight $adele @{ kind = 'User'; identity = 'adele.vance@contoso.com'; entra_id = $entra[$adele]; step = 'Done'; status = 'Done'; original_json = (New-Original $entra[$adele] ('2' + $adele.Substring(1)) 'UserMailbox'); result_json = '{"mailbox":"Ready"}'; message = '' }
    Set-ItemRow $cn $flight $accounting @{ kind = 'Shared'; identity = 'accounting@contoso.com'; entra_id = $entra[$accounting]; step = 'Permissions'; status = 'Running'; original_json = (New-Original $entra[$accounting] ('2' + $accounting.Substring(1)) 'SharedMailbox'); message = '' }
    Set-ItemRow $cn $flight $alex @{ kind = 'User'; identity = 'alex.wilber@contoso.com'; entra_id = $entra[$alex]; status = 'Planned'; original_json = (New-Original $entra[$alex] ('2' + $alex.Substring(1)) 'UserMailbox') }
    Set-ItemRow $cn $flight $megan @{ kind = 'User'; identity = 'megan.bowen@contoso.com'; status = 'Planned' }
    Add-PcmBatchEvent $cn $flight $adele 'Licence' 'Ok' 'Exchange plan assigned'
    Add-PcmBatchEvent $cn $flight $accounting 'Permissions' 'Info' 'FullAccess granted to 1 of 2 trustees'
    Set-PcmTenantChange $cn $flight 'GroupSoa' '80000000-0000-0000-0000-000000000001' -OriginalJson '{"isCloudManaged":false}'
    Add-PcmBatchRun $cn $flight @{ RunId = 'run-journal-0003'; Action = 'Convert'; Mode = 'Apply'; Started = (Get-Utc '2026-10-02T04:00:00.0000000Z'); Account = $account; ToolVersion = $release; Source = 'Snapshot 2'; Overrides = ''
        Status = 'Interrupted'; ExitCode = 1; Done = 1; Pending = 3; Errors = 0; Skipped = 0; LogFile = 'logs\Convert-PROD-20261002-040000.log' }

    $stamp = @(
        @('batch', 'created_utc', 'id', $oldConvert, '2026-10-01T04:00:00.0000000Z'), @('batch', 'created_utc', 'id', $partial, '2026-10-01T09:00:00.0000000Z'), @('batch', 'created_utc', 'id', $flight, '2026-10-02T04:00:00.0000000Z')
    )
    foreach ($row in $stamp) { $null = Invoke-PcmSql $cn ('UPDATE {0} SET {1} = @t, updated_utc = @t WHERE {2} = @id' -f $row[0], $row[1], $row[2]) @{ t = (Get-Utc $row[4]); id = $row[3] } }
    $null = Invoke-PcmSql $cn 'UPDATE batch_item SET updated_utc = (SELECT updated_utc FROM batch WHERE batch.id = batch_item.batch_id)'
    $null = Invoke-PcmSql $cn 'UPDATE batch_event SET time_utc = (SELECT updated_utc FROM batch WHERE batch.id = batch_event.batch_id)'
    $null = Invoke-PcmSql $cn 'UPDATE tenant_change SET updated_utc = (SELECT updated_utc FROM batch WHERE batch.id = tenant_change.batch_id)'
    $null = Invoke-PcmSql $cn 'UPDATE batch_run SET ended_utc = started_utc'
    $report.Batches = @(foreach ($id in $oldConvert, $partial, $flight) {
            $batch = Get-PcmBatch $cn $id
            $items = @(Get-PcmBatchItem $cn $id)
            [ordered]@{ id = [string]$batch.id; action = [string]$batch.action; status = [string]$batch.status; convertBatch = [string]$batch.convert_batch; snapshotId = [long]$batch.snapshot_id
                snapshotRunId = [string]$batch.snapshot_run_id; snapshotHash = [string]$batch.snapshot_hash; tenantId = [string]$batch.tenant_id; items = $items.Count
                itemStatus = [ordered]@{ Done = @($items | Where-Object status -eq 'Done').Count; Running = @($items | Where-Object status -eq 'Running').Count; Planned = @($items | Where-Object status -eq 'Planned').Count; Failed = @($items | Where-Object status -eq 'Failed').Count }
                events = @(Invoke-PcmSql $cn 'SELECT 1 FROM batch_event WHERE batch_id = @b' @{ b = $id } -As Rows).Count; tenantChanges = @(Get-PcmTenantChange $cn $id).Count
                runs = @(Invoke-PcmSql $cn 'SELECT 1 FROM batch_run WHERE batch_id = @b' @{ b = $id } -As Rows).Count }
        })
    $report.ConvertInFlight = [string]$flight
    $report.ConvertComplete = [string]$oldConvert
    $report.RecoverPartial = [string]$partial
} finally { Close-PcmStore $cn }
$inUse = Get-PcmSnapshotInUse -JournalPath $journal -Root $Package
$report.InUse = @($inUse.Items | Sort-Object SnapshotId | ForEach-Object { [ordered]@{ snapshotId = [long]$_.SnapshotId; runId = [string]$_.RunId; batch = [string]$_.Batch } })
$report.InUseReadable = [bool]$inUse.Readable
[IO.File]::WriteAllText($Result, ($report | ConvertTo-Json -Depth 8), [Text.UTF8Encoding]::new($false))
'@, [Text.UTF8Encoding]::new($true))

    $env:COMPUTERNAME = $ComputerName
    $partFile = Join-Path $work 'report.json'
    $output = & $pwsh -NoProfile -NonInteractive -File $childScript -Package $package -Store (Join-Path $staging 'store') -Result $partFile 2>&1 | Out-String
    if ($LASTEXITCODE -ne 0) { throw "The frozen stores could not be written:`n$output" }
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    $part = [IO.File]::ReadAllText($partFile) | ConvertFrom-Json -AsHashtable -DateKind String

    $dotNet = (& $pwsh -NoProfile -NonInteractive -Command '[string][Environment]::Version')
    $libraryVersion = (Get-Item -LiteralPath (Join-Path $package 'lib\sqlite\netstandard2.0\System.Data.SQLite.dll')).VersionInfo.FileVersion
    function Get-FileEntry([string]$Relative) {
        $path = Join-Path $staging $Relative
        $hashFile = $path + '.sha256'
        $text = [IO.File]::ReadAllText($hashFile).Trim()
        $digest = (Get-FileHash -LiteralPath $path -Algorithm SHA256).Hash.ToLowerInvariant()
        if (-not $text.StartsWith($digest, [StringComparison]::Ordinal)) { throw "The hash file of $Relative does not hold the SHA-256 of the file." }
        [ordered]@{ file = $Relative.Replace('\', '/'); sha256 = $digest; hashFile = ($Relative.Replace('\', '/') + '.sha256'); hashFileSha256 = (Get-FileHash -LiteralPath $hashFile -Algorithm SHA256).Hash.ToLowerInvariant() }
    }
    $snapshotEntry = Get-FileEntry 'store\PraCloudMailbox.db'
    $snapshotEntry.snapshots = $part.Snapshots
    $snapshotEntry.lastComplete = $part.SecondSnapshot
    $snapshotEntry.columns = $part.Columns
    $snapshotEntry.tables = $part.Tables
    $backupEntry = Get-FileEntry ('store\backup\' + $part.BackupFile)
    $backupEntry.snapshotId = $part.SecondSnapshot
    $backupEntry.digest = $part.BackupDigest
    $journalPath = Join-Path $staging 'store\PraCloudMailbox-journal.db'
    $journalEntry = [ordered]@{ file = 'store/PraCloudMailbox-journal.db'; sha256 = (Get-FileHash -LiteralPath $journalPath -Algorithm SHA256).Hash.ToLowerInvariant()
        convertInFlight = $part.ConvertInFlight; convertComplete = $part.ConvertComplete; recoverPartial = $part.RecoverPartial; batches = $part.Batches; inUse = $part.InUse; inUseReadable = $part.InUseReadable }
    $expected = [ordered]@{
        schema = 1
        writtenWith = [ordered]@{ release = '2.1.1'; sourceCommit = $commit; powerShell = [string]$PSVersionTable.PSVersion; dotNet = [string]$dotNet; systemDataSqlite = [string]$libraryVersion; sqlite = $part.SqliteVersion }
        snapshot = $snapshotEntry
        backup = $backupEntry
        journal = $journalEntry
    }
    [IO.File]::WriteAllText((Join-Path $staging 'expected.json'), ((ConvertTo-Json -InputObject $expected -Depth 10) -replace "`r`n", "`n") + "`n", [Text.UTF8Encoding]::new($false))

    if (Test-Path -LiteralPath $OutputFolder) { Remove-Item -LiteralPath $OutputFolder -Recurse -Force }
    $null = New-Item -ItemType Directory -Path (Split-Path $OutputFolder -Parent) -Force
    Copy-Item -LiteralPath $staging -Destination $OutputFolder -Recurse
    Write-Host ('Frozen stores written to {0}' -f $OutputFolder)
    Write-Host ('  written with PowerShell {0} on .NET {1}, System.Data.SQLite {2} (SQLite {3}), from {4}' -f $PSVersionTable.PSVersion, $dotNet, $libraryVersion, $part.SqliteVersion, $commit)
}
finally {
    $env:COMPUTERNAME = $previousComputerName
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    Remove-Item -LiteralPath $work -Recurse -Force -ErrorAction SilentlyContinue
}
