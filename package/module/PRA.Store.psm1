<#
.SYNOPSIS
    PRA Cloud Mailbox - storage module: the SQLite database that keeps the Collect snapshots.

.DESCRIPTION
    Collect (Exchange on-premises) writes one snapshot per run: the mailboxes in scope, the shared mailbox
    permissions, and optionally the contacts and distribution groups. The cloud actions read the last
    complete snapshot, when Exchange and Active Directory are gone.

    One file, one engine: System.Data.SQLite 2.0.4 (public domain), netstandard2.0 build for PowerShell 7,
    with the official SQLite 3.54.1 x64 library (lib\sqlite\netstandard2.0\x64\e_sqlite3.dll).

    A snapshot is written inside its own rows with the status Running, then marked Complete at the end:
    an interrupted Collect never replaces the last good snapshot. Old snapshots are pruned (Store.KeepSnapshots)
    and every Apply writes a consistent copy of the database (VACUUM INTO) to Store.BackupFolder.

.NOTES
    Author  : Nicolas Fabert
    Version : 2.2.1
#>
#Requires -Version 7.6
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
# >>> PRA package integrity bootstrap: identical in every runtime PowerShell file (checked by the tests).
# It authenticates module\Test-PackageIntegrity.ps1 before running it; there is no unsigned or bypass path.
& {
    param([Parameter(Mandatory)][string]$PackageRoot)
    # A reparse point is judged by its tag, not by the attribute. Accepted: the cloud files of OneDrive, data deduplication and WOF (they do not redirect); refused: every tag that
    # redirects (name-surrogate bit 0x20000000: symbolic links, junctions, mount points), every unknown tag and a tag that cannot be read. The tag is read with FindFirstFileW
    # (dwReserved0), declared with Reflection.Emit because this runs before the engine exists; a cloud placeholder is not downloaded.
    function Get-PcmPathReparseTag {
        param([Parameter(Mandatory)][string]$Path)
        $api = [AppDomain]::CurrentDomain.GetData('PRA.FindFileApi')
        if ($null -eq $api) {
            $module = [Reflection.Emit.AssemblyBuilder]::DefineDynamicAssembly([Reflection.AssemblyName]::new('PraReparseTag'), [Reflection.Emit.AssemblyBuilderAccess]::Run).DefineDynamicModule('PraReparseTag')
            $native = $module.DefineType('Native', 'Public, Abstract, Sealed')
            foreach ($call in @(@('FindFirstFileW', [IntPtr], @([string], [IntPtr])), @('FindClose', [bool], @([IntPtr])))) {
                $method = $native.DefinePInvokeMethod($call[0], 'kernel32.dll', $call[0], 'Public, Static, PinvokeImpl', 'Standard', $call[1], [type[]]$call[2], 'Winapi', 'Unicode')
                $method.SetImplementationFlags('PreserveSig')
            }
            $api = $native.CreateType()
            [AppDomain]::CurrentDomain.SetData('PRA.FindFileApi', $api)
        }
        $full = [IO.Path]::GetFullPath($Path)
        $full = if ($full.StartsWith('\\?\', [StringComparison]::Ordinal)) { $full } elseif ($full.StartsWith('\\', [StringComparison]::Ordinal)) { '\\?\UNC\' + $full.Substring(2) } else { '\\?\' + $full }
        $data = [Runtime.InteropServices.Marshal]::AllocHGlobal(592)
        try {
            $handle = $api::FindFirstFileW($full, $data)
            if ($handle -eq [IntPtr]::new(-1)) { throw "the reparse tag cannot be read (Windows error $([Runtime.InteropServices.Marshal]::GetLastSystemError()))" }
            [void]$api::FindClose($handle)
            if (([Runtime.InteropServices.Marshal]::ReadInt32($data, 0) -band 0x400) -eq 0) { return $null }
            return [uint32]([long][Runtime.InteropServices.Marshal]::ReadInt32($data, 36) -band 0xFFFFFFFFL)
        }
        finally { [Runtime.InteropServices.Marshal]::FreeHGlobal($data) }
    }
    function Get-PcmRefusedReparseTag {
        param([Parameter(Mandatory)]$Item)
        if (-not ($Item.Attributes -band [IO.FileAttributes]::ReparsePoint)) { return $null }
        try { $tag = [long](Get-PcmPathReparseTag $Item.FullName) } catch { return 'UNREADABLE' }
        if (-not ($tag -band 0x20000000L) -and ((($tag -band 0xFFFF0FFFL) -eq 0x9000001AL) -or $tag -eq 0x80000013L -or $tag -eq 0x80000017L)) { return $null }
        return $tag.ToString('X8')
    }
    # The publisher is accepted on the pinned thumbprint when only the certificate chain of the signature cannot be built here (an isolated server: no root, no revocation list). The
    # signature value, the signed digest of the text, the signer and the timestamp token are checked without the chain; the chain, evaluated at the time of the timestamp, may only report an
    # untrusted root, a partial chain or an unknown revocation status. The timestamp token must verify, cover the signature value and lie within the validity of the signer certificate, which must also be valid now. A changed
    # text, a changed signature value, another signer, text outside the signature block, a missing or invalid timestamp or any other chain error is refused.
    function Test-PcmChainOnlySignature {
        param([Parameter(Mandatory)]$Signature, [Parameter(Mandatory)][string]$Path, [Parameter(Mandatory)][string]$Thumbprint)
        $status = [string]$Signature.Status
        if (-not [string]::Equals($status, 'UnknownError', [StringComparison]::Ordinal)) { return $false }
        if ($null -eq $Signature.SignerCertificate -or -not [string]::Equals([string]$Signature.SignerCertificate.Thumbprint, $Thumbprint, [StringComparison]::Ordinal) -or $null -eq $Signature.TimeStamperCertificate) { return $false }
        $chain = $null
        try {
            $source = [IO.File]::OpenRead($Path); try { $copy = New-Object IO.MemoryStream; $source.CopyTo($copy); $bytes = $copy.ToArray() } finally { $source.Dispose() }
            if ($bytes.Length -lt 3 -or $bytes[0] -ne 0xEF -or $bytes[1] -ne 0xBB -or $bytes[2] -ne 0xBF) { return $false }
            $text = [Text.Encoding]::UTF8.GetString($bytes)
            $marker = '# SIG # Begin signature block'
            $endMarker = '# SIG # End signature block'
            $begin = $text.LastIndexOf($marker, [StringComparison]::Ordinal)
            $end = $text.LastIndexOf($endMarker, [StringComparison]::Ordinal)
            if ($begin -lt 2 -or $end -lt $begin) { return $false }
            $tail = $text.Substring($end)
            if (-not ([string]::Equals($tail, $endMarker, [StringComparison]::Ordinal) -or [string]::Equals($tail, $endMarker + "`r`n", [StringComparison]::Ordinal))) { return $false }
            $head = $text.Substring(0, $begin)
            $lineEnd = if ($head.EndsWith("`r`n", [StringComparison]::Ordinal)) { 2 } elseif ($head.EndsWith("`n", [StringComparison]::Ordinal)) { 1 } else { return $false }
            $digest = [Security.Cryptography.SHA256]::HashData([Text.Encoding]::Unicode.GetBytes($head.Substring(0, $head.Length - $lineEnd)))
            $lines = [string[]]($text.Substring($begin + $marker.Length, $end - $begin - $marker.Length) -split "`r?`n")
            if ($lines.Count -lt 3 -or $lines[0].Length -ne 0 -or $lines[$lines.Count - 1].Length -ne 0) { return $false }
            $base64 = [Text.StringBuilder]::new()
            for ($i = 1; $i -lt $lines.Count - 1; $i++) {
                if (-not $lines[$i].StartsWith('# ', [StringComparison]::Ordinal) -or -not [regex]::IsMatch($lines[$i].Substring(2), '^[A-Za-z0-9+/=]+$')) { return $false }
                [void]$base64.Append($lines[$i].Substring(2))
            }
            $cms = [Security.Cryptography.Pkcs.SignedCms]::new()
            $cms.Decode([Convert]::FromBase64String($base64.ToString()))
            $cms.CheckSignature($true)
            if ($cms.SignerInfos.Count -ne 1 -or -not [string]::Equals($cms.ContentInfo.ContentType.Value, '1.3.6.1.4.1.311.2.1.4', [StringComparison]::Ordinal)) { return $false }
            $signer = $cms.SignerInfos[0]
            if (-not [string]::Equals($signer.DigestAlgorithm.Value, '2.16.840.1.101.3.4.2.1', [StringComparison]::Ordinal) -or -not [string]::Equals([string]$signer.Certificate.Thumbprint, $Thumbprint, [StringComparison]::Ordinal)) { return $false }
            $content = $cms.ContentInfo.Content
            if ($content.Length -lt 34 -or $content[$content.Length - 34] -ne 0x04 -or $content[$content.Length - 33] -ne 0x20) { return $false }
            if (-not [Security.Cryptography.CryptographicOperations]::FixedTimeEquals([byte[]]$digest, [byte[]]$content[($content.Length - 32)..($content.Length - 1)])) { return $false }
            $signatureValue = [byte[]]$signer.GetSignature()
            $stamp = $null
            foreach ($attribute in $signer.UnsignedAttributes) {
                if ($null -ne $stamp -or -not [string]::Equals($attribute.Oid.Value, '1.3.6.1.4.1.311.3.3.1', [StringComparison]::Ordinal)) { continue }
                foreach ($value in $attribute.Values) {
                    $token = [Security.Cryptography.Pkcs.SignedCms]::new()
                    $token.Decode([byte[]]$value.RawData)
                    $token.CheckSignature($true)
                    if (-not [string]::Equals($token.ContentInfo.ContentType.Value, '1.2.840.113549.1.9.16.1.4', [StringComparison]::Ordinal)) { return $false }
                    $info = [System.Formats.Asn1.AsnReader]::new([byte[]]$token.ContentInfo.Content, [System.Formats.Asn1.AsnEncodingRules]::DER).ReadSequence()
                    [void]$info.ReadInteger()
                    [void]$info.ReadObjectIdentifier()
                    $imprint = $info.ReadSequence()
                    $imprintAlgorithm = $imprint.ReadSequence().ReadObjectIdentifier()
                    $imprintHash = [byte[]]$imprint.ReadOctetString()
                    [void]$info.ReadInteger()
                    $genTime = $info.ReadGeneralizedTime()
                    if ([string]::Equals($imprintAlgorithm, '2.16.840.1.101.3.4.2.1', [StringComparison]::Ordinal) -and [Security.Cryptography.CryptographicOperations]::FixedTimeEquals($imprintHash, [byte[]][Security.Cryptography.SHA256]::HashData($signatureValue))) { $stamp = $genTime.UtcDateTime; break }
                }
            }
            if ($null -eq $stamp) {
                foreach ($counter in $signer.CounterSignerInfos) {
                    $counter.CheckSignature($true)
                    $counterHash = $null
                    if ([string]::Equals($counter.DigestAlgorithm.Value, '2.16.840.1.101.3.4.2.1', [StringComparison]::Ordinal)) { $counterHash = [byte[]][Security.Cryptography.SHA256]::HashData($signatureValue) }
                    elseif ([string]::Equals($counter.DigestAlgorithm.Value, '1.3.14.3.2.26', [StringComparison]::Ordinal)) { $counterHash = [byte[]][Security.Cryptography.SHA1]::HashData($signatureValue) }
                    if ($null -eq $counterHash) { continue }
                    $counterDigest = $null
                    $counterTime = $null
                    foreach ($attribute in $counter.SignedAttributes) {
                        if ([string]::Equals($attribute.Oid.Value, '1.2.840.113549.1.9.4', [StringComparison]::Ordinal)) { $counterDigest = [byte[]][System.Formats.Asn1.AsnReader]::new([byte[]]$attribute.Values[0].RawData, [System.Formats.Asn1.AsnEncodingRules]::DER).ReadOctetString() }
                        elseif ([string]::Equals($attribute.Oid.Value, '1.2.840.113549.1.9.5', [StringComparison]::Ordinal)) { $counterTime = [Security.Cryptography.Pkcs.Pkcs9SigningTime]::new([byte[]]$attribute.Values[0].RawData).SigningTime.ToUniversalTime() }
                    }
                    if ($null -ne $counterDigest -and $null -ne $counterTime -and [Security.Cryptography.CryptographicOperations]::FixedTimeEquals($counterDigest, $counterHash)) { $stamp = $counterTime; break }
                }
            }
            if ($null -eq $stamp) { return $false }
            $stamp = [DateTime]::SpecifyKind([DateTime]$stamp, [DateTimeKind]::Utc)
            if ($stamp -lt $signer.Certificate.NotBefore.ToUniversalTime() -or $stamp -gt $signer.Certificate.NotAfter.ToUniversalTime()) { return $false }
            if ([DateTime]::UtcNow -lt $signer.Certificate.NotBefore.ToUniversalTime() -or [DateTime]::UtcNow -gt $signer.Certificate.NotAfter.ToUniversalTime()) { return $false }
            $chain = [Security.Cryptography.X509Certificates.X509Chain]::new()
            $chain.ChainPolicy.RevocationMode = [Security.Cryptography.X509Certificates.X509RevocationMode]::Offline
            $chain.ChainPolicy.VerificationTime = $stamp
            $chain.ChainPolicy.ExtraStore.AddRange($cms.Certificates)
            [void]$chain.Build($signer.Certificate)
            $allowed = [Security.Cryptography.X509Certificates.X509ChainStatusFlags]::UntrustedRoot -bor [Security.Cryptography.X509Certificates.X509ChainStatusFlags]::PartialChain -bor [Security.Cryptography.X509Certificates.X509ChainStatusFlags]::OfflineRevocation -bor [Security.Cryptography.X509Certificates.X509ChainStatusFlags]::RevocationStatusUnknown
            foreach ($element in $chain.ChainStatus) { if (([int]$element.Status -band (-bnot [int]$allowed)) -ne 0) { return $false } }
            return $true
        }
        catch { return $false }
        finally { if ($null -ne $chain) { $chain.Dispose() } }
    }
    $verifier = [IO.Path]::GetFullPath([IO.Path]::Combine($PackageRoot, 'module', 'Test-PackageIntegrity.ps1'))
    $cursor = $verifier
    while ($cursor) {
        $item = Microsoft.PowerShell.Management\Get-Item -LiteralPath $cursor -Force -ErrorAction Stop
        $refused = Get-PcmRefusedReparseTag $item
        if ($refused) { throw "Package integrity: reparse point that is not accepted (tag 0x$refused): $cursor" }
        $cursor = [IO.Path]::GetDirectoryName($cursor)
    }
    $signature = Microsoft.PowerShell.Security\Get-AuthenticodeSignature -LiteralPath $verifier -ErrorAction Stop
    if (-not [string]::Equals([string]$signature.Status, 'Valid', [StringComparison]::Ordinal) -or $null -eq $signature.SignerCertificate -or
        -not [string]::Equals([string]$signature.SignerCertificate.Thumbprint, '0F28E442889F17B5F4D251E8F96E7CC6E2C9C6D6', [StringComparison]::Ordinal) -or
        $null -eq $signature.TimeStamperCertificate) {
        if (-not (Test-PcmChainOnlySignature -Signature $signature -Path $verifier -Thumbprint '0F28E442889F17B5F4D251E8F96E7CC6E2C9C6D6')) { throw 'Package integrity: verifier must have the trusted, timestamped owner signature.' }
        if ($null -eq [AppDomain]::CurrentDomain.GetData('PRA.ChainOnlyWarned')) {
            [AppDomain]::CurrentDomain.SetData('PRA.ChainOnlyWarned', $true)
            Microsoft.PowerShell.Utility\Write-Warning 'Package integrity: the certificate chain of the publisher cannot be built on this computer (no trusted root certificate or no revocation list, as on an isolated server). The signature is valid, the publisher is the expected one, the file is intact and the signature is timestamped, so the package starts. Install the publisher root certificate on this computer to remove this warning.'
        }
    }
    & $verifier -Root $PackageRoot
} ([IO.Path]::GetDirectoryName($PSScriptRoot))
# <<< PRA package integrity bootstrap
Import-Module (Join-Path $PSScriptRoot 'PRA.Common.psm1') -ErrorAction Stop
$script:SchemaVersion = 3
$script:SqliteLoaded = $false
$script:SqliteWrapperVersion = [version]'2.0.4.0'
$script:SqliteHashCache = [hashtable]::new([StringComparer]::OrdinalIgnoreCase)

# Snapshot schema 2 adds optional resource settings and schema 3 the groups captured as run targets (target_group, target_member); older snapshots remain readable.
$script:Schema = @(
    'CREATE TABLE IF NOT EXISTS meta (key TEXT PRIMARY KEY, value TEXT)'
    @'
CREATE TABLE IF NOT EXISTS snapshot (
    id INTEGER PRIMARY KEY AUTOINCREMENT, run_id TEXT NOT NULL,
    status TEXT NOT NULL CHECK (status IN ('Running','Complete','Failed')),
    started_utc TEXT NOT NULL, finished_utc TEXT, environment TEXT, computer TEXT, account TEXT, tool_version TEXT,
    exchange_server TEXT, scope_json TEXT, counts_json TEXT, note TEXT, domain_sid TEXT, domain_dns_root TEXT)
'@
    @'
CREATE TABLE IF NOT EXISTS mailbox (
    snapshot_id INTEGER NOT NULL REFERENCES snapshot(id) ON DELETE CASCADE, object_guid TEXT NOT NULL,
    kind TEXT NOT NULL CHECK (kind IN ('User','Shared','Room','Equipment')), recipient_type_details TEXT,
    sam_account_name TEXT, user_principal_name TEXT, name TEXT, display_name TEXT, alias TEXT, distinguished_name TEXT,
    organizational_unit TEXT, primary_smtp_address TEXT, windows_email_address TEXT, legacy_exchange_dn TEXT,
    exchange_guid TEXT, archive_guid TEXT, archive_status TEXT, hidden_from_address_lists INTEGER, immutable_id TEXT,
    database TEXT, email_addresses_json TEXT, custom_attributes_json TEXT, grant_send_on_behalf_json TEXT,
    item_count INTEGER, total_item_size_bytes INTEGER, resource_settings_json TEXT,
    PRIMARY KEY (snapshot_id, object_guid))
'@
    @'
CREATE TABLE IF NOT EXISTS permission (
    snapshot_id INTEGER NOT NULL REFERENCES snapshot(id) ON DELETE CASCADE, mailbox_guid TEXT NOT NULL,
    access_right TEXT NOT NULL CHECK (access_right IN ('FullAccess','SendAs','SendOnBehalf')),
    trustee TEXT NOT NULL, trustee_guid TEXT, trustee_kind TEXT, trustee_upn TEXT, trustee_smtp TEXT, trustee_name TEXT,
    trustee_dn TEXT, auto_mapping INTEGER, resolved INTEGER NOT NULL DEFAULT 0, note TEXT)
'@
    @'
CREATE TABLE IF NOT EXISTS group_member (
    snapshot_id INTEGER NOT NULL REFERENCES snapshot(id) ON DELETE CASCADE, group_guid TEXT NOT NULL,
    member_guid TEXT, member_kind TEXT, member_upn TEXT, member_smtp TEXT, member_name TEXT, via_group_guid TEXT, depth INTEGER)
'@
    @'
CREATE TABLE IF NOT EXISTS contact (
    snapshot_id INTEGER NOT NULL REFERENCES snapshot(id) ON DELETE CASCADE, object_guid TEXT NOT NULL,
    name TEXT, display_name TEXT, alias TEXT, external_email_address TEXT, primary_smtp_address TEXT, legacy_exchange_dn TEXT,
    hidden_from_address_lists INTEGER, organizational_unit TEXT, email_addresses_json TEXT, custom_attributes_json TEXT,
    PRIMARY KEY (snapshot_id, object_guid))
'@
    @'
CREATE TABLE IF NOT EXISTS distribution_group (
    snapshot_id INTEGER NOT NULL REFERENCES snapshot(id) ON DELETE CASCADE, object_guid TEXT NOT NULL,
    kind TEXT NOT NULL CHECK (kind IN ('Distribution','Security','Dynamic')), name TEXT, display_name TEXT, alias TEXT,
    primary_smtp_address TEXT, legacy_exchange_dn TEXT, hidden_from_address_lists INTEGER, organizational_unit TEXT,
    email_addresses_json TEXT, managed_by_json TEXT, settings_json TEXT, recipient_filter TEXT, member_count INTEGER,
    PRIMARY KEY (snapshot_id, object_guid))
'@
    @'
CREATE TABLE IF NOT EXISTS dl_member (
    snapshot_id INTEGER NOT NULL REFERENCES snapshot(id) ON DELETE CASCADE, group_guid TEXT NOT NULL,
    member_guid TEXT, member_kind TEXT, member_name TEXT, member_smtp TEXT, member_upn TEXT)
'@
    @'
CREATE TABLE IF NOT EXISTS collect_issue (
    snapshot_id INTEGER NOT NULL REFERENCES snapshot(id) ON DELETE CASCADE, level TEXT NOT NULL, object TEXT,
    operation TEXT, message TEXT)
'@
    @'
CREATE TABLE IF NOT EXISTS target_group (
    snapshot_id INTEGER NOT NULL REFERENCES snapshot(id) ON DELETE CASCADE, group_guid TEXT NOT NULL,
    name TEXT, sam_account_name TEXT, distinguished_name TEXT, primary_smtp_address TEXT, display_name TEXT, member_count INTEGER,
    PRIMARY KEY (snapshot_id, group_guid))
'@
    @'
CREATE TABLE IF NOT EXISTS target_member (
    snapshot_id INTEGER NOT NULL REFERENCES snapshot(id) ON DELETE CASCADE, group_guid TEXT NOT NULL,
    member_guid TEXT, member_class TEXT, member_name TEXT, member_upn TEXT, member_smtp TEXT, member_dn TEXT, via_group_guid TEXT, depth INTEGER)
'@
    'CREATE INDEX IF NOT EXISTS ix_permission ON permission (snapshot_id, mailbox_guid)'
    'CREATE INDEX IF NOT EXISTS ix_group_member ON group_member (snapshot_id, group_guid)'
    'CREATE INDEX IF NOT EXISTS ix_dl_member ON dl_member (snapshot_id, group_guid)'
    'CREATE INDEX IF NOT EXISTS ix_target_member ON target_member (snapshot_id, group_guid)'
)
$script:Tables = @('mailbox','permission','group_member','contact','distribution_group','dl_member','collect_issue','target_group','target_member')

# Journal of the cloud actions (Convert, Recover): a separate file on the cloud admin server, so that a new
# Collect copied over the snapshot database never erases a batch. Every step of every object is recorded:
# a run interrupted (session cut, reboot) is resumed with the same -Batch.
$script:JournalSchemaVersion = 3
# Journal schema 3 adds snapshot_run_id and snapshot_hash to batch (the snapshot a batch was made from, by its run and by its content) and an index on batch_item (object_guid); older journals stay readable.
# The column tenant_id of batch (the tenant a batch was made in) is added to a journal that lacks it, without a change of the schema version: a journal without it is read as a batch of no known tenant.
$script:JournalSchema = @(
    'CREATE TABLE IF NOT EXISTS meta (key TEXT PRIMARY KEY, value TEXT)'
    @'
CREATE TABLE IF NOT EXISTS batch (
    id TEXT PRIMARY KEY, action TEXT NOT NULL CHECK (action IN ('Convert','Recover')), convert_batch TEXT,
    status TEXT NOT NULL CHECK (status IN ('Running','Complete','Partial','Failed')),
    created_utc TEXT NOT NULL, updated_utc TEXT, snapshot_id INTEGER, environment TEXT, computer TEXT, account TEXT,
    tool_version TEXT, scope_json TEXT, counts_json TEXT, note TEXT, snapshot_run_id TEXT, snapshot_hash TEXT, tenant_id TEXT)
'@
    @'
CREATE TABLE IF NOT EXISTS batch_item (
    batch_id TEXT NOT NULL REFERENCES batch(id) ON DELETE CASCADE, object_guid TEXT NOT NULL,
    kind TEXT NOT NULL, identity TEXT, entra_id TEXT, step TEXT,
    status TEXT NOT NULL CHECK (status IN ('Planned','Running','Done','Failed','Skipped')),
    original_json TEXT, result_json TEXT, message TEXT, updated_utc TEXT,
    PRIMARY KEY (batch_id, object_guid))
'@
    @'
CREATE TABLE IF NOT EXISTS batch_event (
    batch_id TEXT NOT NULL REFERENCES batch(id) ON DELETE CASCADE, object_guid TEXT, time_utc TEXT NOT NULL,
    step TEXT NOT NULL, outcome TEXT NOT NULL CHECK (outcome IN ('Ok','Fail','Info')), detail TEXT)
'@
    @'
CREATE TABLE IF NOT EXISTS tenant_change (
    batch_id TEXT NOT NULL REFERENCES batch(id) ON DELETE CASCADE, kind TEXT NOT NULL, target_id TEXT NOT NULL,
    original_json TEXT, restored INTEGER NOT NULL DEFAULT 0, updated_utc TEXT, PRIMARY KEY (batch_id, kind, target_id))
'@
    @'
CREATE TABLE IF NOT EXISTS batch_run (
    run_id TEXT PRIMARY KEY, batch_id TEXT NOT NULL REFERENCES batch(id) ON DELETE CASCADE, action TEXT NOT NULL, mode TEXT,
    started_utc TEXT NOT NULL, ended_utc TEXT, account TEXT, computer TEXT, tool_version TEXT, source_text TEXT, overrides_text TEXT,
    status TEXT, exit_code INTEGER, done_count INTEGER, pending_count INTEGER, error_count INTEGER, skipped_count INTEGER, log_file TEXT)
'@
    'CREATE INDEX IF NOT EXISTS ix_batch_event ON batch_event (batch_id, object_guid)'
    'CREATE INDEX IF NOT EXISTS ix_batch_item_object ON batch_item (object_guid)'
)

function Get-PcmProcessArchitecture {
    <# .SYNOPSIS Architecture of the current process (X64, Arm64, X86). #>
    [CmdletBinding()]
    param()
    [Runtime.InteropServices.RuntimeInformation]::ProcessArchitecture.ToString()
}

function Get-PcmSqliteFileHash {
    <# .SYNOPSIS SHA-256 of a library file, computed once per process and path; $null when the file cannot be read. #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path)
    if (-not $Path) { return $null }
    $key = [IO.Path]::GetFullPath($Path)
    if ($script:SqliteHashCache.ContainsKey($key)) { return $script:SqliteHashCache[$key] }
    $hash = $null
    try {
        $stream = [IO.File]::Open($key, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::ReadWrite -bor [IO.FileShare]::Delete)
        try { $hash = [Convert]::ToHexString([Security.Cryptography.SHA256]::HashData($stream)) } finally { $stream.Dispose() }
    } catch { $hash = $null }
    if ($hash) { $script:SqliteHashCache[$key] = $hash }
    $hash
}

function Test-PcmSqliteSameFile {
    <# .SYNOPSIS True when a loaded library file is the file of the tool or has the same SHA-256 as it. #>
    [CmdletBinding()]
    param([string]$LoadedPath, [Parameter(Mandatory)][string]$ToolPath)
    if (-not $LoadedPath) { return $false }
    if ([string]::Equals($LoadedPath, $ToolPath, [StringComparison]::OrdinalIgnoreCase)) { return $true }
    $toolHash = Get-PcmSqliteFileHash -Path $ToolPath
    $loadedHash = Get-PcmSqliteFileHash -Path $LoadedPath
    [bool]($toolHash -and $loadedHash -and $toolHash -eq $loadedHash)
}

function Import-PcmSqlite {
    <#
    .SYNOPSIS
        Loads System.Data.SQLite and its native engine (once per process).
    .DESCRIPTION
        The native engine (x64\e_sqlite3.dll beside the managed library) is loaded by its full path before the managed library is used, so that the
        engine of the tool is the one in use whatever the PATH or the current folder holds. A System.Data.SQLite or an engine that the process already
        holds is accepted when it is the file of the tool or a file with the same SHA-256 (another copy of the same release); another version, a copy
        with other content and another SQLite engine are refused.
    .PARAMETER Root
        Tool folder (holds lib\sqlite).
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Root)
    if ($script:SqliteLoaded) { return }
    if (-not [Environment]::Is64BitProcess) { throw 'The SQLite engine of the tool is 64-bit: run a 64-bit PowerShell.' }
    if ((Get-PcmProcessArchitecture) -ne 'X64') { throw 'The SQLite engine of the tool is x64: run the x64 PowerShell (an ARM64 PowerShell cannot load it).' }
    $dll = Join-Path $Root 'lib\sqlite\netstandard2.0\System.Data.SQLite.dll'
    $native = Join-Path $Root 'lib\sqlite\netstandard2.0\x64\e_sqlite3.dll'
    foreach ($file in $dll, $native) {
        if (-not (Test-Path -LiteralPath $file -PathType Leaf)) { throw "SQLite library missing: $file (copy the whole lib folder of the tool)." }
    }
    $dllFull = [IO.Path]::GetFullPath($dll)
    $nativeFull = [IO.Path]::GetFullPath($native)
    $already = [AppDomain]::CurrentDomain.GetAssemblies() | Where-Object { $_.GetName().Name -eq 'System.Data.SQLite' } | Select-Object -First 1
    if ($already) {
        $loadedVersion = $already.GetName().Version
        $where = if ($already.Location) { $already.Location } else { 'unknown location' }
        if ($loadedVersion -ne $script:SqliteWrapperVersion) {
            throw "Another System.Data.SQLite ($loadedVersion, $where) is already loaded in this PowerShell session; the tool needs $($script:SqliteWrapperVersion). Close this PowerShell window and start the tool in a new one."
        }
        if (-not (Test-PcmSqliteSameFile -LoadedPath $already.Location -ToolPath $dllFull)) {
            throw "Another copy of System.Data.SQLite ($where) is already loaded in this PowerShell session; the tool needs its own copy ($dllFull). Close this PowerShell window and start the tool in a new one."
        }
    }
    $process = [Diagnostics.Process]::GetCurrentProcess()
    try {
        try { $modules = @($process.Modules) }
        catch { throw "The libraries loaded in this PowerShell process cannot be listed ($($_.Exception.Message)). Close this PowerShell window, start the tool in a new one, and run it as the same account that owns the window." }
        $engines = @($modules | Where-Object { $_.ModuleName -eq 'e_sqlite3.dll' } | ForEach-Object { $_.FileName })
    } finally { $process.Dispose() }
    foreach ($engine in $engines) {
        if (-not (Test-PcmSqliteSameFile -LoadedPath $engine -ToolPath $nativeFull)) {
            throw "Another SQLite engine ($engine) is already loaded in this PowerShell session; the tool needs its own engine ($nativeFull). Close this PowerShell window and start the tool in a new one."
        }
    }
    if ($engines.Count -eq 0) {
        try { $null = [Runtime.InteropServices.NativeLibrary]::Load($nativeFull) }
        catch { throw "The SQLite engine cannot be loaded: $nativeFull ($($_.Exception.Message)). Copy the whole lib folder of the tool again, or run the x64 PowerShell." }
    }
    if (-not $already) { Add-Type -LiteralPath $dllFull }
    $script:SqliteLoaded = $true
}
function Get-PcmSqliteEnvironmentWarning {
    <#
    .SYNOPSIS
        Reports process environment variables that System.Data.SQLite reads at load time to redirect native library lookup or plugins.
    .OUTPUTS
        Objects with Name and Message (empty when none are set).
    #>
    [CmdletBinding()]
    param([AllowNull()][hashtable]$Environment = $null)
    $exact = @('SQLite_ConfigureDirectory', 'SQLite_NoConfigure', 'SQLite_NoPlugins', 'SQLite_PluginsDirectory', 'SQLite_NoThrowConfigure', 'No_PreLoadSQLite')
    $source = if ($null -ne $Environment) {
        $Environment
    } else {
        $map = @{}
        foreach ($entry in [Environment]::GetEnvironmentVariables().GetEnumerator()) { $map[[string]$entry.Key] = [string]$entry.Value }
        $map
    }
    $found = [System.Collections.Generic.List[object]]::new()
    foreach ($name in @($source.Keys | Sort-Object)) {
        $value = [string]$source[$name]
        if ([string]::IsNullOrWhiteSpace($value)) { continue }
        $isExact = $name -in $exact
        $isPreload = $name.StartsWith('PreLoadSQLite_', [StringComparison]::OrdinalIgnoreCase)
        if ($isExact -or $isPreload) {
            [void]$found.Add([pscustomobject]@{
                Name    = $name
                Message = ("Environment variable '{0}' is set in this PowerShell process: System.Data.SQLite reads this variable at library load time. Unset it and start a fresh PowerShell window before continuing." -f $name)
            })
        }
    }
    return $found.ToArray()
}

function Set-PcmSqliteHardening {
    <# Disables triggers, views, trusted schema and loadable extensions, and enables defensive mode on a SQLite connection. #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][object]$Connection)
    $ops = [System.Data.SQLite.SQLiteConfigDbOpsEnum]
    $Connection.SetConfigurationOption($ops::SQLITE_DBCONFIG_ENABLE_TRIGGER, $false)
    $Connection.SetConfigurationOption($ops::SQLITE_DBCONFIG_ENABLE_VIEW, $false)
    $Connection.SetConfigurationOption($ops::SQLITE_DBCONFIG_TRUSTED_SCHEMA, $false)
    $Connection.SetConfigurationOption($ops::SQLITE_DBCONFIG_DEFENSIVE, $true)
    $Connection.SetConfigurationOption($ops::SQLITE_DBCONFIG_ENABLE_LOAD_EXTENSION, $false)
    $null = Invoke-PcmSql $Connection 'PRAGMA trusted_schema = OFF'
}

function Get-PcmStoreSchemaFinding {
    <#
    .SYNOPSIS
        Inspects sqlite_master against the known tables and indexes of a Snapshot or Journal store.
    .DESCRIPTION
        Triggers, views and virtual tables are reported with Level = 'Refuse' (no version of the tool creates them).
        Unknown regular tables and indexes are reported with Level = 'Warn'. Schema 1, 2 and 3 stores, sqlite_sequence,
        sqlite_stat* and automatic indexes are accepted without finding.
    .OUTPUTS
        Objects with Level ('Refuse' or 'Warn'), Code, Type, Name, Message.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][object]$Connection,
        [ValidateSet('Snapshot','Journal')][string]$Kind = 'Snapshot'
    )
    $knownTables = if ($Kind -eq 'Journal') {
        @('meta', 'batch', 'batch_item', 'batch_event', 'tenant_change', 'batch_run', 'sqlite_sequence', 'sqlite_stat1', 'sqlite_stat4')
    } else {
        @('meta', 'snapshot', 'mailbox', 'permission', 'group_member', 'contact', 'distribution_group', 'dl_member', 'collect_issue', 'target_group', 'target_member', 'sqlite_sequence', 'sqlite_stat1', 'sqlite_stat4')
    }
    $knownIndexes = if ($Kind -eq 'Journal') {
        @('ix_batch_event', 'ix_batch_item_object')
    } else {
        @('ix_permission', 'ix_group_member', 'ix_dl_member', 'ix_target_member')
    }
    $rows = @(Invoke-PcmSql $Connection 'SELECT type, name, tbl_name, sql FROM sqlite_master ORDER BY type, name' -As Rows)
    $findings = [System.Collections.Generic.List[object]]::new()
    foreach ($row in $rows) {
        $type = [string]$row.type
        $name = [string]$row.name
        $sql = if ($null -ne $row.sql) { [string]$row.sql } else { '' }
        if ($type -eq 'trigger') {
            [void]$findings.Add([pscustomobject]@{ Level = 'Refuse'; Code = 'FOREIGN_TRIGGER'; Type = 'trigger'; Name = $name
                Message = ("Unexpected SQLite trigger '{0}' in the {1} database (this tool never creates triggers)." -f (ConvertTo-PcmSafeText $name 80), $Kind.ToLowerInvariant()) })
            continue
        }
        if ($type -eq 'view') {
            [void]$findings.Add([pscustomobject]@{ Level = 'Refuse'; Code = 'FOREIGN_VIEW'; Type = 'view'; Name = $name
                Message = ("Unexpected SQLite view '{0}' in the {1} database (this tool never creates views)." -f (ConvertTo-PcmSafeText $name 80), $Kind.ToLowerInvariant()) })
            continue
        }
        if ($type -eq 'table') {
            if ($sql -match '^\s*CREATE\s+VIRTUAL\s+TABLE\b') {
                [void]$findings.Add([pscustomobject]@{ Level = 'Refuse'; Code = 'FOREIGN_VIRTUAL_TABLE'; Type = 'virtual table'; Name = $name
                    Message = ("Unexpected SQLite virtual table '{0}' in the {1} database (this tool never creates virtual tables)." -f (ConvertTo-PcmSafeText $name 80), $Kind.ToLowerInvariant()) })
                continue
            }
            if ($name -notin $knownTables) {
                [void]$findings.Add([pscustomobject]@{ Level = 'Warn'; Code = 'UNKNOWN_TABLE'; Type = 'table'; Name = $name
                    Message = ("Unknown SQLite table '{0}' in the {1} database: this tool did not create it." -f (ConvertTo-PcmSafeText $name 80), $Kind.ToLowerInvariant()) })
            }
            continue
        }
        if ($type -eq 'index') {
            if ($name.StartsWith('sqlite_autoindex_', [StringComparison]::OrdinalIgnoreCase)) { continue }
            if ($name -notin $knownIndexes) {
                [void]$findings.Add([pscustomobject]@{ Level = 'Warn'; Code = 'UNKNOWN_INDEX'; Type = 'index'; Name = $name
                    Message = ("Unknown SQLite index '{0}' in the {1} database: this tool did not create it." -f (ConvertTo-PcmSafeText $name 80), $Kind.ToLowerInvariant()) })
            }
            continue
        }
        [void]$findings.Add([pscustomobject]@{ Level = 'Warn'; Code = 'UNKNOWN_OBJECT'; Type = $type; Name = $name
            Message = ("Unknown SQLite object ({0}) '{1}' in the {2} database." -f (ConvertTo-PcmSafeText $type 40), (ConvertTo-PcmSafeText $name 80), $Kind.ToLowerInvariant()) })
    }
    return $findings.ToArray()
}

function Open-PcmStore {
    <#
    .SYNOPSIS
        Opens (and creates, unless -ReadOnly) the SQLite database with hardened connection settings, inspects sqlite_master, and checks or creates the schema.
    .OUTPUTS
        System.Data.SQLite.SQLiteConnection (open). Close it with Close-PcmStore.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Path,
        [Parameter(Mandatory)][string]$Root,
        [switch]$ReadOnly,
        [ValidateSet('Snapshot','Journal')][string]$Kind = 'Snapshot',
        [bool]$RefuseForeignObjects = $true,
        [ref]$Findings,
        [switch]$QuickCheck
    )
    $null = Import-PcmSqlite -Root $Root
    if ($ReadOnly -and -not (Test-Path -LiteralPath $Path -PathType Leaf)) {
        throw $(if ($Kind -eq 'Journal') { "Journal not found: $Path (it is written by Convert)." } else { "Database not found: $Path. Run -Action Collect -Mode Apply first (it writes the database), or copy the database file of the last snapshot here." })
    }
    $schema = if ($Kind -eq 'Journal') { $script:JournalSchema } else { $script:Schema }
    $expected = if ($Kind -eq 'Journal') { $script:JournalSchemaVersion } else { $script:SchemaVersion }
    $folder = Split-Path -Parent $Path
    if (-not $ReadOnly -and $folder) { Initialize-PcmPrivateFolder -Path $folder }
    $builder = New-Object System.Data.SQLite.SQLiteConnectionStringBuilder
    $builder.DataSource = $Path
    $builder.FailIfMissing = [bool]$ReadOnly
    $builder.ReadOnly = [bool]$ReadOnly
    $connection = New-Object System.Data.SQLite.SQLiteConnection($builder.ToString())
    $connection.Open()
    try {
        Set-PcmSqliteHardening -Connection $connection
        $null = Invoke-PcmSql $connection 'PRAGMA foreign_keys = ON'
        if ([int64](Invoke-PcmSql $connection 'PRAGMA foreign_keys' -As Scalar) -ne 1) { throw 'The SQLite engine did not enable foreign keys: the database is not opened.' }
        $schemaFindings = @(Get-PcmStoreSchemaFinding -Connection $connection -Kind $Kind)
        $foreign = @($schemaFindings | Where-Object { $_.Level -eq 'Refuse' })
        if ($RefuseForeignObjects -and $foreign.Count -gt 0) {
            $names = ($foreign | ForEach-Object { "{0} '{1}'" -f $_.Type, (ConvertTo-PcmSafeText $_.Name 80) }) -join ', '
            throw ("Database {0} holds unexpected SQLite object(s) that this tool never creates ({1}): nothing was written. Restore the database from a clean backup, or set Store.RefuseForeignObjects = `$false in the configuration file if you know why they are there." -f $Path, $names)
        }
        $version = $null; $storedKind = $null
        $hasMeta = Invoke-PcmSql $connection "SELECT count(*) FROM sqlite_master WHERE type = 'table' AND name = 'meta' AND (sql IS NULL OR sql NOT LIKE 'CREATE VIRTUAL%')" -As Scalar
        if ([int]$hasMeta -gt 0) {
            $version = Invoke-PcmSql $connection "SELECT value FROM meta WHERE key = 'schema_version'" -As Scalar
            $storedKind = Invoke-PcmSql $connection "SELECT value FROM meta WHERE key = 'kind'" -As Scalar
        }
        $hasVersion = $null -ne $version -and $version -isnot [DBNull]
        $actualKind = if ($null -ne $storedKind -and $storedKind -isnot [DBNull]) { [string]$storedKind } elseif ($hasVersion) { 'Snapshot' } else { '' }
        if ($actualKind -and $actualKind -ne $Kind) { throw "$Path is a $($actualKind.ToLowerInvariant()) database, not a $($Kind.ToLowerInvariant()) database." }
        if ($hasVersion -and [int]$version -gt $expected) {
            throw "Database schema version $version is newer than this tool (version $expected): use the same tool version as the Collect."
        }
        $allFindings = [System.Collections.Generic.List[object]]::new()
        foreach ($item in $schemaFindings) { [void]$allFindings.Add($item) }
        if ($QuickCheck) {
            $checkRows = @(Invoke-PcmSql $connection 'PRAGMA quick_check' -As Rows)
            $first = if ($checkRows.Count -gt 0) { [string]$checkRows[0].quick_check } else { '' }
            if ($checkRows.Count -ne 1 -or $first -ne 'ok') {
                $detail = if ($first) { ConvertTo-PcmSafeText $first 200 } else { 'no result returned' }
                [void]$allFindings.Add([pscustomobject]@{
                    Level   = 'Warn'; Code = 'QUICK_CHECK_FAILED'; Type = 'database'; Name = [IO.Path]::GetFileName($Path)
                    Message = ("SQLite quick_check reported a problem on {0}: {1}. Restore the database from a clean backup before continuing." -f $Path, $detail)
                })
            }
        }
        if ($PSBoundParameters.ContainsKey('Findings') -and $null -ne $Findings) { $Findings.Value = $allFindings.ToArray() }
        if (-not $ReadOnly) {
            foreach ($statement in $schema) { $null = Invoke-PcmSql $connection $statement }
            if ($Kind -eq 'Snapshot') {
                $columns = @(Invoke-PcmSql $connection 'PRAGMA table_info(mailbox)' -As Rows)
                if ('resource_settings_json' -notin @($columns | ForEach-Object { $_.name })) {
                    $null = Invoke-PcmSql $connection 'ALTER TABLE mailbox ADD COLUMN resource_settings_json TEXT'
                }
                $snapshotColumns = @(Invoke-PcmSql $connection 'PRAGMA table_info(snapshot)' -As Rows | ForEach-Object { [string]$_.name })
                foreach ($column in @('domain_sid', 'domain_dns_root')) {
                    if ($column -notin $snapshotColumns) { $null = Invoke-PcmSql $connection ('ALTER TABLE snapshot ADD COLUMN {0} TEXT' -f $column) }
                }
            } else {
                $columns = @(Invoke-PcmSql $connection 'PRAGMA table_info(batch)' -As Rows | ForEach-Object { [string]$_.name })
                foreach ($column in @('snapshot_run_id', 'snapshot_hash', 'tenant_id')) {
                    if ($column -notin $columns) { $null = Invoke-PcmSql $connection ('ALTER TABLE batch ADD COLUMN {0} TEXT' -f $column) }
                }
                $eventColumns = @(Invoke-PcmSql $connection 'PRAGMA table_info(batch_event)' -As Rows | ForEach-Object { [string]$_.name })
                if ('prev' -notin $eventColumns) { $null = Invoke-PcmSql $connection 'ALTER TABLE batch_event ADD COLUMN prev TEXT' }
            }
            $null = Invoke-PcmSql $connection "INSERT OR REPLACE INTO meta (key, value) VALUES ('schema_version', @v)" @{ v = [string]$expected }
            $null = Invoke-PcmSql $connection "INSERT OR REPLACE INTO meta (key, value) VALUES ('kind', @k)" @{ k = $Kind }
        } elseif ($null -eq $version -or $version -is [DBNull]) {
            throw "Not a PRA Cloud Mailbox database (no schema version): $Path"
        }
    } catch { $connection.Dispose(); throw }
    return $connection
}

function Close-PcmStore {
    [CmdletBinding()]
    param([AllowNull()][object]$Connection)
    if ($null -ne $Connection) { try { $Connection.Close() } finally { $Connection.Dispose() } }
}

function ConvertTo-PcmDbValue {
    <# PowerShell value -> SQLite parameter value (null, booleans as 0/1, dates in ISO 8601 UTC). #>
    param([AllowNull()][object]$Value)
    if ($null -eq $Value) { return [DBNull]::Value }
    if ($Value -is [bool]) { return [int]$Value }
    if ($Value -is [datetime]) { return $Value.ToUniversalTime().ToString('o') }
    if ($Value -is [guid]) { return $Value.ToString() }
    return $Value
}

function Invoke-PcmSql {
    <#
    .SYNOPSIS
        Runs one SQL statement with named parameters (@name). Values are always bound, never concatenated.
    .PARAMETER As
        NonQuery (rows changed), Scalar (first value) or Rows (PSCustomObject per row).
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][object]$Connection, [Parameter(Mandatory)][string]$Sql, [hashtable]$Parameters = @{},
        [ValidateSet('NonQuery','Scalar','Rows')][string]$As = 'NonQuery', [object]$Transaction)
    $command = $Connection.CreateCommand()
    try {
        $command.CommandText = $Sql
        if ($Transaction) { $command.Transaction = $Transaction }
        foreach ($key in $Parameters.Keys) { [void]$command.Parameters.AddWithValue('@' + $key, (ConvertTo-PcmDbValue $Parameters[$key])) }
        switch ($As) {
            'NonQuery' { return $command.ExecuteNonQuery() }
            'Scalar' { return $command.ExecuteScalar() }
            'Rows' {
                $reader = $command.ExecuteReader()
                try {
                    $rows = [System.Collections.Generic.List[object]]::new()
                    while ($reader.Read()) {
                        $row = [ordered]@{}
                        for ($i = 0; $i -lt $reader.FieldCount; $i++) {
                            $value = $reader.GetValue($i)
                            $row[$reader.GetName($i)] = if ($value -is [DBNull]) { $null } else { $value }
                        }
                        [void]$rows.Add([pscustomobject]$row)
                    }
                    return $rows.ToArray()
                } finally { $reader.Dispose() }
            }
        }
    } finally { $command.Dispose() }
}

function New-PcmSnapshot {
    <#
    .SYNOPSIS
        Creates a snapshot row with the status Running and returns its ID.
    #>
    [CmdletBinding(SupportsShouldProcess = $true)]
    param([Parameter(Mandatory)][object]$Connection, [Parameter(Mandatory)][hashtable]$Info)
    if (-not $PSCmdlet.ShouldProcess('database', 'New snapshot')) { return 0 }
    $values = @{
        run_id = [string]$Info['RunId']; started = [datetime]::UtcNow; environment = [string]$Info['Environment']; computer = $env:COMPUTERNAME
        account = [string]$Info['Account']; tool_version = [string]$Info['ToolVersion']; exchange_server = [string]$Info['ExchangeServer']
        scope_json = [string]$Info['ScopeJson']
        domain_sid = $(if ([string]$Info['DomainSid']) { [string]$Info['DomainSid'] } else { $null }); domain_dns_root = $(if ([string]$Info['DomainDnsRoot']) { [string]$Info['DomainDnsRoot'] } else { $null })
    }
    $null = Invoke-PcmSql $Connection @'
INSERT INTO snapshot (run_id, status, started_utc, environment, computer, account, tool_version, exchange_server, scope_json, domain_sid, domain_dns_root)
VALUES (@run_id, 'Running', @started, @environment, @computer, @account, @tool_version, @exchange_server, @scope_json, @domain_sid, @domain_dns_root)
'@ $values
    return [long](Invoke-PcmSql $Connection 'SELECT last_insert_rowid()' -As Scalar)
}

function Set-PcmSnapshotStatus {
    <# Marks a snapshot Complete or Failed, with its counters (JSON). #>
    [CmdletBinding(SupportsShouldProcess = $true)]
    param([Parameter(Mandatory)][object]$Connection, [Parameter(Mandatory)][long]$Id,
        [Parameter(Mandatory)][ValidateSet('Complete','Failed')][string]$Status, [hashtable]$Counts = @{}, [string]$Note = '')
    if (-not $PSCmdlet.ShouldProcess("snapshot $Id", "Set status $Status")) { return }
    $changed = Invoke-PcmSql $Connection 'UPDATE snapshot SET status = @s, finished_utc = @f, counts_json = @c, note = @n WHERE id = @id' @{
        s = $Status; f = [datetime]::UtcNow; c = ($Counts | ConvertTo-Json -Compress); n = $Note; id = $Id }
    if ($changed -ne 1) { throw "Snapshot $Id not found." }
}

function Add-PcmRow {
    <#
    .SYNOPSIS
        Inserts rows of one table in a single transaction. Every row gets snapshot_id = SnapshotId.
    .PARAMETER Rows
        Dictionaries whose keys are column names (all rows must have the same keys).
    #>
    [CmdletBinding(SupportsShouldProcess = $true)]
    param([Parameter(Mandatory)][object]$Connection, [Parameter(Mandatory)][ValidateScript({ $_ -in $script:Tables })][string]$Table,
        [Parameter(Mandatory)][long]$SnapshotId, [AllowEmptyCollection()][object[]]$Rows)
    $list = @($Rows | Where-Object { $null -ne $_ })
    if (-not $list.Count) { return 0 }
    if (-not $PSCmdlet.ShouldProcess($Table, "Insert $($list.Count) row(s)")) { return 0 }
    $columns = @($list[0].Keys | ForEach-Object { [string]$_ })
    foreach ($column in $columns) { if ($column -notmatch '^[a-z_]+$' -or $column -eq 'snapshot_id') { throw "Invalid column name for $Table : $column" } }
    $sql = 'INSERT INTO {0} (snapshot_id, {1}) VALUES (@snapshot_id, {2})' -f $Table, ($columns -join ', '), (($columns | ForEach-Object { '@' + $_ }) -join ', ')
    $transaction = $Connection.BeginTransaction()
    $command = $Connection.CreateCommand()
    try {
        $command.Transaction = $transaction
        $command.CommandText = $sql
        [void]$command.Parameters.AddWithValue('@snapshot_id', $SnapshotId)
        $parameters = @{}
        foreach ($column in $columns) { $parameters[$column] = $command.Parameters.AddWithValue('@' + $column, [DBNull]::Value) }
        foreach ($row in $list) {
            if (@($row.Keys).Count -ne $columns.Count) { throw "Row with a different set of columns for $Table." }
            foreach ($column in $columns) { $parameters[$column].Value = ConvertTo-PcmDbValue $row[$column] }
            [void]$command.ExecuteNonQuery()
        }
        $transaction.Commit()
    } catch { $transaction.Rollback(); throw }
    finally { $command.Dispose(); $transaction.Dispose() }
    return $list.Count
}

function Get-PcmSnapshot {
    <#
    .SYNOPSIS
        One snapshot: by run (the run that wrote it, letter case ignored), by ID, or the last Complete one. Returns $null when there is none.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][object]$Connection, [long]$Id = 0, [string]$RunId = '')
    $rows = if ($RunId) { Invoke-PcmSql $Connection 'SELECT * FROM snapshot WHERE run_id = @r COLLATE NOCASE ORDER BY id DESC LIMIT 1' @{ r = $RunId } -As Rows }
        elseif ($Id -gt 0) { Invoke-PcmSql $Connection 'SELECT * FROM snapshot WHERE id = @id' @{ id = $Id } -As Rows }
        else { Invoke-PcmSql $Connection "SELECT * FROM snapshot WHERE status = 'Complete' ORDER BY id DESC LIMIT 1" -As Rows }
    $row = $rows | Select-Object -First 1
    if ($row) { return $row }
    return $null
}

function Get-PcmSnapshotList {
    [CmdletBinding()]
    param([Parameter(Mandatory)][object]$Connection)
    return Invoke-PcmSql $Connection 'SELECT id, status, started_utc, finished_utc, environment, computer, exchange_server, counts_json FROM snapshot ORDER BY id DESC' -As Rows
}

function Get-PcmPreviousSnapshot {
    <# The complete snapshot that comes before the given one in the same database, or $null when there is none. #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][object]$Connection, [Parameter(Mandatory)][long]$Id)
    $row = @(Invoke-PcmSql $Connection "SELECT * FROM snapshot WHERE status = 'Complete' AND id < @id ORDER BY id DESC LIMIT 1" @{ id = $Id } -As Rows) | Select-Object -First 1
    if ($row) { return $row }
    return $null
}

function Get-PcmSeenLedgerPath {
    <# The first-seen ledger of the snapshots read on this host: a text file in the folder of the journal. #>
    [CmdletBinding()]
    [OutputType([string])]
    param([Parameter(Mandatory)][string]$JournalPath)
    return Join-Path (Split-Path -Parent $JournalPath) 'PraCloudMailbox-seen.txt'
}

function Update-PcmSeenLedger {
    <#
    .SYNOPSIS
        Notes a snapshot in the first-seen ledger and reports what the ledger already knew about it.
    .DESCRIPTION
        One text line per Collect run read on this host: run id, content digest, first-seen time, snapshot number, file name, Environment, account. A run id that is already known is
        never written again. Findings: SNAPSHOT_REPLAYED_DIFFERENT (a known run id comes back with another digest) and SNAPSHOT_FIRST_SEEN (a run id never seen, more than a day after the
        last one the ledger holds, or for another Environment). The ledger is never one of the tables of the snapshot and nothing here stops a run: an absent, empty, unreadable or
        corrupt ledger is described in Problem. When the folder does not exist nothing is created (Skipped).
    .OUTPUTS
        Findings, Recorded, Skipped, Problem.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path, [Parameter(Mandatory)][string]$RunId, [Parameter(Mandatory)][string]$Digest, [string]$Environment = '', [long]$SnapshotId = 0,
        [string]$FileName = '', [string]$Account = '', [datetime]$Now = [datetime]::UtcNow)
    $result = [pscustomobject]@{ Findings = @(); Recorded = $false; Skipped = $false; Problem = '' }
    $invariant = [Globalization.CultureInfo]::InvariantCulture
    $clean = { param($text) ([regex]::Replace([string]$text, '[\x00-\x1f\x7f]', ' ')).Trim() }
    try {
        $folder = Split-Path -Parent $Path
        if (-not $folder -or -not [IO.Directory]::Exists($folder)) { $result.Skipped = $true; return $result }
        $entries = [System.Collections.Generic.List[object]]::new()
        $unreadable = 0
        $endsClean = $true
        if ([IO.File]::Exists($Path)) {
            $bytes = [IO.File]::ReadAllBytes($Path)
            $endsClean = $bytes.Length -eq 0 -or $bytes[$bytes.Length - 1] -eq 10
            foreach ($line in @([Text.Encoding]::UTF8.GetString($bytes) -split '\r?\n')) {
                if (-not $line.Trim()) { continue }
                $part = $line.Split("`t")
                $when = [datetime]::MinValue
                if ($part.Count -ge 7 -and $part[0] -ceq 'PCMSEEN1' -and $part[1] -and $part[2] -match '^[0-9a-fA-F]{64}\z' -and [datetime]::TryParse($part[3], $invariant, [Globalization.DateTimeStyles]::RoundtripKind, [ref]$when)) {
                    $entries.Add([pscustomobject]@{ RunId = $part[1]; Digest = $part[2]; Seen = $when.ToUniversalTime(); SnapshotId = $part[4]; File = $part[5]; Environment = $part[6]; Account = $(if ($part.Count -ge 8) { $part[7] } else { '' }) })
                } else { $unreadable++ }
            }
        }
        if ($unreadable) { $result.Problem = ('{0} line(s) of the ledger could not be read and were ignored' -f $unreadable) }
        $findings = [System.Collections.Generic.List[object]]::new()
        $same = @($entries | Where-Object { [string]::Equals($_.RunId, $RunId, [StringComparison]::OrdinalIgnoreCase) })
        if ($same.Count) {
            if (-not @($same | Where-Object { [string]::Equals($_.Digest, $Digest, [StringComparison]::OrdinalIgnoreCase) }).Count) {
                $findings.Add([pscustomobject]@{ Code = 'SNAPSHOT_REPLAYED_DIFFERENT'; RunId = $RunId; OldDigest = [string]$same[0].Digest; NewDigest = $Digest; FirstSeen = $same[0].Seen })
            }
        } else {
            $last = @($entries | Sort-Object Seen) | Select-Object -Last 1
            if ($last) {
                $gap = ($Now.ToUniversalTime() - $last.Seen).TotalDays -gt 1
                $other = -not [string]::Equals([string]$last.Environment, $Environment, [StringComparison]::OrdinalIgnoreCase)
                if ($gap -or $other) { $findings.Add([pscustomobject]@{ Code = 'SNAPSHOT_FIRST_SEEN'; RunId = $RunId; LastRunId = [string]$last.RunId; LastSeen = $last.Seen; LastEnvironment = [string]$last.Environment; Reason = $(if ($other) { 'Environment' } else { 'Gap' }) }) }
            }
            $line = (@('PCMSEEN1', (& $clean $RunId), $Digest.ToLowerInvariant(), $Now.ToUniversalTime().ToString('o', $invariant), $SnapshotId.ToString($invariant), (& $clean $FileName), (& $clean $Environment), (& $clean $Account)) -join "`t") + "`n"
            [IO.File]::AppendAllText($Path, $(if ($endsClean) { '' } else { "`n" }) + $line, (New-Object Text.UTF8Encoding($false)))
            $result.Recorded = $true
        }
        $result.Findings = $findings.ToArray()
    } catch { $result.Problem = ((@($result.Problem, ($_.Exception.Message -replace '\s+', ' ')) | Where-Object { $_ }) -join '; ') }
    return $result
}

function Read-PcmTable {
    <# Every row of one table for a snapshot. #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][object]$Connection, [Parameter(Mandatory)][ValidateScript({ $_ -in $script:Tables })][string]$Table,
        [Parameter(Mandatory)][long]$SnapshotId)
    return Invoke-PcmSql $Connection ("SELECT * FROM {0} WHERE snapshot_id = @id ORDER BY rowid" -f $Table) @{ id = $SnapshotId } -As Rows
}

function Test-PcmTable {
    <# Does the database hold this table? A snapshot written by an older version of the tool has no target_group and no target_member; a journal of an older version has no batch_run. #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][object]$Connection, [Parameter(Mandatory)][string]$Table)
    return [int](Invoke-PcmSql $Connection "SELECT count(*) FROM sqlite_master WHERE type = 'table' AND name = @n" @{ n = $Table } -As Scalar) -gt 0
}

function Find-PcmTargetGroup {
    <#
    .SYNOPSIS
        The groups captured by Collect in a snapshot that a value names: name, sAMAccountName, distinguished name, SMTP address, display name or GUID,
        with the letter case ignored. Returns HasTables = $false for a snapshot written before the capture existed.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][object]$Connection, [Parameter(Mandatory)][long]$SnapshotId, [Parameter(Mandatory)][string]$Value)
    if (-not (Test-PcmTable $Connection 'target_group')) { return [pscustomobject]@{ HasTables = $false; Groups = @() } }
    $key = ([string]$Value).Trim()
    $guid = [guid]::Empty
    if ([guid]::TryParse($key, [ref]$guid)) { $key = $guid.ToString() }
    $wanted = $key.Normalize([Text.NormalizationForm]::FormC)
    $groups = @(Invoke-PcmSql $Connection 'SELECT * FROM target_group WHERE snapshot_id = @id ORDER BY rowid' @{ id = $SnapshotId } -As Rows | Where-Object {
            $group = $_
            foreach ($column in @('name', 'sam_account_name', 'distinguished_name', 'primary_smtp_address', 'display_name', 'group_guid')) {
                $text = [string]$group.$column
                if ($text -and [string]::Equals($text.Normalize([Text.NormalizationForm]::FormC), $wanted, [StringComparison]::OrdinalIgnoreCase)) { return $true }
            }
            $false
        })
    return [pscustomobject]@{ HasTables = $true; Groups = $groups }
}

function Remove-PcmOldSnapshot {
    <#
    .SYNOPSIS
        Keeps the last Keep Complete snapshots (and anything newer); deletes the older ones and their rows, except the snapshots in -Protect.
    .PARAMETER Protect
        Snapshots that a batch not yet rolled back still needs (Get-PcmSnapshotInUse): each has SnapshotId and RunId. A snapshot is kept when its run is named or, for an entry without a run, its ID.
    .PARAMETER Kept
        Receives the IDs of the old snapshots that were kept because of -Protect.
    .OUTPUTS
        Number of snapshots deleted.
    #>
    [CmdletBinding(SupportsShouldProcess = $true)]
    param([Parameter(Mandatory)][object]$Connection, [Parameter(Mandatory)][ValidateRange(1, 1000)][int]$Keep, [AllowEmptyCollection()][object[]]$Protect = @(), [ref]$Kept)
    $limit = Invoke-PcmSql $Connection "SELECT id FROM snapshot WHERE status = 'Complete' ORDER BY id DESC LIMIT 1 OFFSET @k" @{ k = ($Keep - 1) } -As Scalar
    if ($null -eq $limit -or $limit -is [DBNull]) { return 0 }
    if (-not $PSCmdlet.ShouldProcess('database', "Delete snapshots older than $limit")) { return 0 }
    $needed = [System.Collections.Generic.List[long]]::new()
    foreach ($old in @(Invoke-PcmSql $Connection 'SELECT id, run_id FROM snapshot WHERE id < @limit ORDER BY id' @{ limit = [long]$limit } -As Rows)) {
        foreach ($entry in @($Protect | Where-Object { $null -ne $_ })) {
            $run = [string](Get-PcmStoreValue $entry 'RunId' '')
            $id = [long](Get-PcmStoreValue $entry 'SnapshotId' 0)
            if (($run -and [string]::Equals($run, [string]$old.run_id, [StringComparison]::OrdinalIgnoreCase)) -or (-not $run -and $id -eq [long]$old.id)) { $needed.Add([long]$old.id); break }
        }
    }
    if ($null -ne $Kept) { $Kept.Value = $needed.ToArray() }
    if (-not $needed.Count) { return [int](Invoke-PcmSql $Connection 'DELETE FROM snapshot WHERE id < @limit' @{ limit = [long]$limit }) }
    $deleted = 0
    foreach ($old in @(Invoke-PcmSql $Connection 'SELECT id FROM snapshot WHERE id < @limit ORDER BY id' @{ limit = [long]$limit } -As Rows)) {
        if ([long]$old.id -in $needed) { continue }
        $deleted += [int](Invoke-PcmSql $Connection 'DELETE FROM snapshot WHERE id = @id' @{ id = [long]$old.id })
    }
    return $deleted
}

function Get-PcmStoreValue {
    <# One property of an object or one key of a dictionary, or the default when it is missing (a journal row of an older version lacks the newest columns). #>
    param([AllowNull()][object]$Object, [Parameter(Mandatory)][string]$Name, [AllowNull()][object]$Default = $null)
    if ($null -eq $Object) { return $Default }
    if ($Object -is [System.Collections.IDictionary]) { if ($Object.Contains($Name)) { return $Object[$Name] } else { return $Default } }
    $property = $Object.PSObject.Properties[$Name]
    if ($property -and $null -ne $property.Value -and $property.Value -isnot [DBNull]) { return $property.Value }
    return $Default
}

function Test-PcmStoreColumn {
    <# Does the table hold this column? A journal written by an older version has no snapshot_run_id and no snapshot_hash. #>
    param([Parameter(Mandatory)][object]$Connection, [Parameter(Mandatory)][string]$Table, [Parameter(Mandatory)][string]$Column)
    if ($Table -notmatch '^[a-z_]+\z') { throw "Invalid table name: $Table" }
    return @(Invoke-PcmSql $Connection ('PRAGMA table_info({0})' -f $Table) -As Rows | Where-Object { [string]::Equals([string]$_.name, $Column, [StringComparison]::OrdinalIgnoreCase) }).Count -gt 0
}

function ConvertTo-PcmCanonicalText {
    <# Invariant-culture text of a SQLite column value for Get-PcmSnapshotFingerprint; returns $null for SQL NULL so added nullable columns never alter the fingerprint. #>
    param([AllowNull()][object]$Value)
    if ($null -eq $Value -or $Value -is [DBNull]) { return $null }
    if ($Value -is [string]) { return $Value }
    if ($Value -is [byte[]]) { return [Convert]::ToBase64String($Value) }
    if ($Value -is [double] -or $Value -is [single]) { return ([double]$Value).ToString('R', [Globalization.CultureInfo]::InvariantCulture) }
    if ($Value -is [IFormattable]) { return $Value.ToString($null, [Globalization.CultureInfo]::InvariantCulture) }
    return [string]$Value
}

function Get-PcmSnapshotFingerprint {
    <#
    .SYNOPSIS
        Read-time SHA-256 content fingerprint of one complete snapshot across every content table, independent of snapshot id, rowid and added NULL columns.
    .DESCRIPTION
        Hashes a version label (PCMFP1), the snapshot row (without id) and every snapshot content table (mailbox, permission, group_member, contact,
        distribution_group, dl_member, collect_issue, target_group, target_member). Non-null columns are serialized in ordinal name order with
        invariant-culture text and rows are ordered deterministically, so the live database and its VACUUM INTO copy yield the same value. Tables absent
        from an older schema count as empty sets.
    .OUTPUTS
        64 lower-case hexadecimal characters.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [Parameter(Mandatory)][object]$Connection,
        [Parameter(Mandatory)][long]$SnapshotId
    )
    $snapRow = @(Invoke-PcmSql $Connection 'SELECT * FROM snapshot WHERE id = @id' @{ id = $SnapshotId } -As Rows) | Select-Object -First 1
    if (-not $snapRow) { throw "Snapshot $SnapshotId not found." }
    $ordinal = [StringComparer]::Ordinal
    $formatRow = {
        param([object]$Row, [string]$SkipColumn)
        $names = @($Row.PSObject.Properties | ForEach-Object { $_.Name } | Where-Object { $_ -ne $SkipColumn })
        if ($names.Count -gt 1) { [Array]::Sort($names, $ordinal) }
        $sb = [System.Text.StringBuilder]::new()
        foreach ($name in $names) {
            $text = ConvertTo-PcmCanonicalText $Row.$name
            if ($null -eq $text) { continue }
            [void]$sb.Append($name).Append('=').Append($text).Append([char]0x1F)
        }
        [void]$sb.Append([char]0x1E)
        return $sb.ToString()
    }
    $hash = [Security.Cryptography.IncrementalHash]::CreateHash([Security.Cryptography.HashAlgorithmName]::SHA256)
    $utf8 = New-Object Text.UTF8Encoding($false)
    try {
        $hash.AppendData($utf8.GetBytes("PCMFP1`n[snapshot]`n"))
        $hash.AppendData($utf8.GetBytes((& $formatRow $snapRow 'id')))
        foreach ($table in $script:Tables) {
            $hash.AppendData($utf8.GetBytes(('[{0}]{1}' -f $table, [char]10)))
            if (-not (Test-PcmTable $Connection $table)) { continue }
            $rows = @(Invoke-PcmSql $Connection ("SELECT * FROM {0} WHERE snapshot_id = @id" -f $table) @{ id = $SnapshotId } -As Rows)
            if (-not $rows.Count) { continue }
            $serialized = [string[]]::new($rows.Count)
            for ($i = 0; $i -lt $rows.Count; $i++) { $serialized[$i] = & $formatRow $rows[$i] 'snapshot_id' }
            if ($serialized.Count -gt 1) { [Array]::Sort($serialized, $ordinal) }
            $builder = [System.Text.StringBuilder]::new()
            foreach ($line in $serialized) {
                [void]$builder.Append($line)
                if ($builder.Length -gt 1MB) { $hash.AppendData($utf8.GetBytes($builder.ToString())); [void]$builder.Clear() }
            }
            if ($builder.Length -gt 0) { $hash.AppendData($utf8.GetBytes($builder.ToString())) }
        }
        return ([Convert]::ToHexString($hash.GetHashAndReset())).ToLowerInvariant()
    } finally { $hash.Dispose() }
}

function Format-PcmFingerprint {
    <# Short display form of a snapshot content fingerprint: first 20 hexadecimal characters in 4-character uppercase groups (XXXX-XXXX-XXXX-XXXX-XXXX). #>
    [CmdletBinding()]
    [OutputType([string])]
    param([Parameter(Mandatory)][string]$Fingerprint)
    $hex = ($Fingerprint -replace '[\s-]+', '').ToUpperInvariant()
    if ($hex.Length -lt 20 -or $hex -notmatch '^[0-9A-F]+\z') { throw "Invalid snapshot fingerprint: '$Fingerprint'." }
    $short = $hex.Substring(0, 20)
    return ('{0}-{1}-{2}-{3}-{4}' -f $short.Substring(0, 4), $short.Substring(4, 4), $short.Substring(8, 4), $short.Substring(12, 4), $short.Substring(16, 4))
}

function Test-PcmFingerprintMatch {
    <# Compares an operator-supplied fingerprint (short 20-hex or full 64-hex, ignoring letter case, spaces and dashes) with a full 64-hex snapshot fingerprint. #>
    [CmdletBinding()]
    [OutputType([bool])]
    param([Parameter(Mandatory)][string]$Expected, [Parameter(Mandatory)][string]$Actual)
    $want = $Expected -replace '[\s-]+', ''
    $have = $Actual -replace '[\s-]+', ''
    if ($have.Length -ne 64 -or $have -notmatch '^[0-9a-fA-F]{64}\z') { return $false }
    if ($want.Length -eq 20 -and $want -match '^[0-9a-fA-F]{20}\z') {
        return [string]::Equals($want, $have.Substring(0, 20), [StringComparison]::OrdinalIgnoreCase)
    }
    if ($want.Length -eq 64 -and $want -match '^[0-9a-fA-F]{64}\z') {
        return [string]::Equals($want, $have, [StringComparison]::OrdinalIgnoreCase)
    }
    return $false
}

function Get-PcmSnapshotDigest {
    <#
    .SYNOPSIS
        SHA-256 of the content of one snapshot: the mailboxes, the permissions and the group members that Convert and Recover read, in the order of the database, without the snapshot number.
    .DESCRIPTION
        The hash of the database file changes with every Collect (the file holds several snapshots), so a batch keeps this digest instead: it proves that the snapshot found later is the one the batch was made from.
    .OUTPUTS
        64 lower-case hexadecimal characters.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param([AllowEmptyCollection()][object[]]$Mailbox = @(), [AllowEmptyCollection()][object[]]$Permission = @(), [AllowEmptyCollection()][object[]]$Member = @())
    $hash = [Security.Cryptography.IncrementalHash]::CreateHash([Security.Cryptography.HashAlgorithmName]::SHA256)
    $utf8 = New-Object Text.UTF8Encoding($false)
    try {
        foreach ($set in @(@('mailbox', $Mailbox), @('permission', $Permission), @('group_member', $Member))) {
            $hash.AppendData($utf8.GetBytes(('[{0}]{1}' -f $set[0], [char]10)))
            $builder = [System.Text.StringBuilder]::new()
            foreach ($row in @($set[1] | Where-Object { $null -ne $_ })) {
                foreach ($property in $row.PSObject.Properties) {
                    if ($property.Name -eq 'snapshot_id') { continue }
                    $text = if ($null -eq $property.Value) { '' } else { [string]$property.Value }
                    [void]$builder.Append($property.Name).Append('=').Append($text).Append([char]0x1F)
                }
                [void]$builder.Append([char]0x1E)
                if ($builder.Length -gt 1MB) { $hash.AppendData($utf8.GetBytes($builder.ToString())); [void]$builder.Clear() }
            }
            $hash.AppendData($utf8.GetBytes($builder.ToString()))
        }
        return ([BitConverter]::ToString($hash.GetHashAndReset()) -replace '-', '').ToLowerInvariant()
    } finally { $hash.Dispose() }
}

function Get-PcmSnapshotChange {
    <#
    .SYNOPSIS
        What changed between a snapshot and the one before it: objects added or gone, objects whose kind changed, trustees added or removed on the objects that both hold. Reads rows, writes nothing.
    .OUTPUTS
        KindChanged (ObjectGuid, Identity, From, To), Added and Removed (ObjectGuid, Identity, Kind), TrusteeAdded and TrusteeRemoved (ObjectGuid, Identity, Right, Trustee), Unchanged (count of objects).
    #>
    [CmdletBinding()]
    param([AllowEmptyCollection()][object[]]$Record = @(), [AllowEmptyCollection()][object[]]$Permission = @(), [AllowEmptyCollection()][object[]]$PreviousRecord = @(), [AllowEmptyCollection()][object[]]$PreviousPermission = @())
    $text = { param($row, $column) $property = $row.PSObject.Properties[$column]; if ($property -and $null -ne $property.Value) { [string]$property.Value } else { '' } }
    $identity = { param($row) $upn = & $text $row 'user_principal_name'; if ($upn) { $upn } else { & $text $row 'primary_smtp_address' } }
    $index = { param($rows) $map = [System.Collections.Generic.Dictionary[string, object]]::new([StringComparer]::OrdinalIgnoreCase); foreach ($row in @($rows | Where-Object { $null -ne $_ })) { $map[(& $text $row 'object_guid')] = $row }; $map }
    $now = & $index $Record
    $before = & $index $PreviousRecord
    $kindChanged = [System.Collections.Generic.List[object]]::new(); $added = [System.Collections.Generic.List[object]]::new(); $removed = [System.Collections.Generic.List[object]]::new()
    $unchanged = 0
    foreach ($guid in $now.Keys) {
        $row = $now[$guid]
        if (-not $before.ContainsKey($guid)) { $added.Add([pscustomobject]@{ ObjectGuid = $guid; Identity = (& $identity $row); Kind = (& $text $row 'kind') }); continue }
        $was = & $text $before[$guid] 'kind'; $kind = & $text $row 'kind'
        if (-not [string]::Equals($was, $kind, [StringComparison]::OrdinalIgnoreCase)) { $kindChanged.Add([pscustomobject]@{ ObjectGuid = $guid; Identity = (& $identity $row); From = $was; To = $kind }) } else { $unchanged++ }
    }
    foreach ($guid in $before.Keys) { if (-not $now.ContainsKey($guid)) { $removed.Add([pscustomobject]@{ ObjectGuid = $guid; Identity = (& $identity $before[$guid]); Kind = (& $text $before[$guid] 'kind') }) } }
    $trustees = {
        param($rows, $known)
        $map = [System.Collections.Generic.Dictionary[string, object]]::new([StringComparer]::OrdinalIgnoreCase)
        foreach ($row in @($rows | Where-Object { $null -ne $_ })) {
            $mailbox = & $text $row 'mailbox_guid'
            if (-not $known.ContainsKey($mailbox)) { continue }
            $id = @('trustee_guid', 'trustee_upn', 'trustee_smtp', 'trustee') | ForEach-Object { & $text $row $_ } | Where-Object { $_ } | Select-Object -First 1
            $shown = @('trustee_upn', 'trustee_smtp', 'trustee_name', 'trustee') | ForEach-Object { & $text $row $_ } | Where-Object { $_ } | Select-Object -First 1
            $map['{0}|{1}|{2}' -f $mailbox, (& $text $row 'access_right'), $id] = [pscustomobject]@{ ObjectGuid = $mailbox; Identity = (& $identity $known[$mailbox]); Right = (& $text $row 'access_right'); Trustee = [string]$shown }
        }
        $map
    }
    $both = [System.Collections.Generic.Dictionary[string, object]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($guid in $now.Keys) { if ($before.ContainsKey($guid)) { $both[$guid] = $now[$guid] } }
    $nowTrustee = & $trustees $Permission $both
    $beforeTrustee = & $trustees $PreviousPermission $both
    $trusteeAdded = @(foreach ($key in $nowTrustee.Keys) { if (-not $beforeTrustee.ContainsKey($key)) { $nowTrustee[$key] } })
    $trusteeRemoved = @(foreach ($key in $beforeTrustee.Keys) { if (-not $nowTrustee.ContainsKey($key)) { $beforeTrustee[$key] } })
    return [pscustomobject]@{ KindChanged = $kindChanged.ToArray(); Added = $added.ToArray(); Removed = $removed.ToArray(); TrusteeAdded = $trusteeAdded; TrusteeRemoved = $trusteeRemoved; Unchanged = $unchanged }
}

function Get-PcmSnapshotInUse {
    <#
    .SYNOPSIS
        The snapshots that a Convert batch not yet rolled back still needs: Collect must not delete them.
    .DESCRIPTION
        A Convert batch is rolled back when every object that it converted has a Done item in a Recover batch of it. A Convert batch that is still running counts as not rolled back while it has no object yet or an object not finished (a resume reads the snapshot again).
        The journal is opened read-only; there is no journal yet when no batch was ever made. Readable is $false, with the reason in Message, when the journal exists but cannot be read:
        the caller must then delete nothing.
    .OUTPUTS
        Readable, Message, Items (SnapshotId, RunId, Batch).
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$JournalPath, [Parameter(Mandatory)][string]$Root, [bool]$RefuseForeignObjects = $true)
    $result = [pscustomobject]@{ Readable = $true; Message = ''; Items = @() }
    if (-not [IO.File]::Exists($JournalPath)) { return $result }
    $connection = $null
    try {
        $connection = Open-PcmStore -Path $JournalPath -Root $Root -ReadOnly -Kind Journal -RefuseForeignObjects $RefuseForeignObjects
        $run = if (Test-PcmStoreColumn $connection 'batch' 'snapshot_run_id') { 'b.snapshot_run_id' } else { 'NULL' }
        $result.Items = @(Invoke-PcmSql $connection @"
SELECT b.id AS batch, b.snapshot_id AS snapshot_id, $run AS run_id FROM batch b
WHERE b.action = 'Convert' AND b.snapshot_id IS NOT NULL AND (
    EXISTS (
        SELECT 1 FROM batch_item i WHERE i.batch_id = b.id AND i.status <> 'Skipped' AND i.step IS NOT NULL AND i.step <> '' AND NOT EXISTS (
            SELECT 1 FROM batch_item ri JOIN batch r ON r.id = ri.batch_id
            WHERE r.action = 'Recover' AND r.convert_batch = b.id COLLATE NOCASE AND ri.object_guid = i.object_guid COLLATE NOCASE AND ri.status = 'Done'))
    OR (b.status = 'Running' AND (NOT EXISTS (SELECT 1 FROM batch_item i WHERE i.batch_id = b.id)
        OR EXISTS (SELECT 1 FROM batch_item i WHERE i.batch_id = b.id AND i.status NOT IN ('Done', 'Skipped')))))
"@ -As Rows | ForEach-Object { [pscustomobject]@{ SnapshotId = [long]$_.snapshot_id; RunId = [string]$_.run_id; Batch = [string]$_.batch } })
    } catch {
        $result.Readable = $false
        $result.Message = $_.Exception.Message
    } finally { Close-PcmStore $connection }
    return $result
}

function Backup-PcmStore {
    <#
    .SYNOPSIS
        Writes a consistent copy of the database (VACUUM INTO) and returns its path.
    #>
    [CmdletBinding(SupportsShouldProcess = $true)]
    param([Parameter(Mandatory)][object]$Connection, [Parameter(Mandatory)][string]$Folder, [Parameter(Mandatory)][string]$Name)
    if ($Name -notmatch '^[A-Za-z0-9_.-]+\z') { throw "Invalid backup file name: $Name" }
    Initialize-PcmPrivateFolder -Path $Folder
    $target = Join-Path $Folder $Name
    if (Test-Path -LiteralPath $target) { throw "Backup file already exists: $target" }
    if (-not $PSCmdlet.ShouldProcess($target, 'Backup database')) { return '' }
    $null = Invoke-PcmSql $Connection 'VACUUM INTO @t' @{ t = $target }
    if (-not (Test-Path -LiteralPath $target -PathType Leaf)) { throw "Backup not written: $target" }
    return $target
}

#region Snapshot hash -----------------------------------------------------------------------------

function Get-PcmFileHash {
    <# SHA-256 of a file as 64 lower-case hexadecimal characters; the file may be open for writing by someone else. #>
    [CmdletBinding()]
    [OutputType([string])]
    param([Parameter(Mandatory)][string]$Path)
    $stream = [IO.File]::Open($Path, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::ReadWrite)
    try {
        $algorithm = [Security.Cryptography.SHA256]::Create()
        try { return ([BitConverter]::ToString($algorithm.ComputeHash($stream)) -replace '-', '').ToLowerInvariant() }
        finally { $algorithm.Dispose() }
    } finally { $stream.Dispose() }
}

function Write-PcmHashFile {
    <#
    .SYNOPSIS
        Writes <file>.sha256 beside a file: the hash, two spaces and the file name, like the transfer packages of the other tools. The file is written whole under a
        temporary name and then moved over the old one, so a reader never sees half a hash file.
    .OUTPUTS
        The path of the hash file.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param([Parameter(Mandatory)][string]$Path)
    $hash = Get-PcmFileHash -Path $Path
    $target = $Path + '.sha256'
    $temporary = '{0}.{1}.tmp' -f $target, [guid]::NewGuid().ToString('N').Substring(0, 8)
    try {
        [IO.File]::WriteAllBytes($temporary, (New-Object Text.UTF8Encoding($false)).GetBytes(('{0}  {1}{2}' -f $hash, [IO.Path]::GetFileName($Path), "`n")))
        [IO.File]::Move($temporary, $target, $true)
    } catch { try { [IO.File]::Delete($temporary) } catch { $null = $_ }; throw }
    return $target
}

function Remove-PcmHashFile {
    <# Deletes <file>.sha256 when it exists (a file that is about to change must not keep a hash that no longer fits it). #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path)
    $target = $Path + '.sha256'
    if ([IO.File]::Exists($target)) { [IO.File]::Delete($target) }
}

function Read-PcmHashFile {
    <#
    .SYNOPSIS
        Reads a .sha256 file: Valid, Hash (lower case) and FileName (empty when the file gives none). Accepts '<hash>  <name>' and '<hash> *<name>', any letter case, any line ending, a
        byte order mark. A file that holds no 64-digit hexadecimal hash is not Valid.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path)
    $text = [IO.File]::ReadAllText($Path).TrimStart([char]0xFEFF).Trim()
    $line = @($text -split '\r?\n' | Where-Object { $_.Trim() }) | Select-Object -First 1
    $match = if ($line) { [regex]::Match([string]$line, '^\s*([0-9A-Fa-f]{64})(?:\s+\*?(.+?))?\s*$') } else { $null }
    if (-not $match -or -not $match.Success) { return [pscustomobject]@{ Valid = $false; Hash = ''; FileName = '' } }
    return [pscustomobject]@{ Valid = $true; Hash = $match.Groups[1].Value.ToLowerInvariant(); FileName = $match.Groups[2].Value.Trim() }
}

function Test-PcmSnapshotHash {
    <#
    .SYNOPSIS
        Does the snapshot file still match the hash that Collect wrote beside it?
    .DESCRIPTION
        State is Verified (the hash of the file is the one in <file>.sha256), NotVerifiable (there is no .sha256 beside the file: an old snapshot, or a copy made without it) or
        Changed (the hash differs, or the .sha256 holds no hash). Expected and Actual are the two hashes, HashFile the path of the .sha256, Message the plain sentence for the operator
        (the warning of NotVerifiable, the reason to stop of Changed). The file is only read. The journal is written by Convert and Recover themselves and is not covered.
    .PARAMETER BackupFolder
        Named in the message: the consistent copies that Collect writes there have a .sha256 of their own.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path, [string]$BackupFolder = '')
    $name = [IO.Path]::GetFileName($Path)
    $hashFile = $Path + '.sha256'
    $copy = if ($BackupFolder) { " (the copy in $BackupFolder has its own .sha256)" } else { '' }
    $state = [ordered]@{ State = 'NotVerifiable'; Expected = ''; Actual = ''; HashFile = $hashFile; Message = '' }
    if (-not [IO.File]::Exists($Path)) {
        $state.Message = "The snapshot file $Path does not exist."
        return [pscustomobject]$state
    }
    if (-not [IO.File]::Exists($hashFile)) {
        $state.Message = "The snapshot file $Path has no $name.sha256 beside it, so the tool cannot prove it is the file written by Collect (old snapshot, or the file was copied without it). Copy the .sha256 file with it next time."
        return [pscustomobject]$state
    }
    $read = $null
    try { $read = Read-PcmHashFile -Path $hashFile } catch { $read = [pscustomobject]@{ Valid = $false; Hash = ''; FileName = '' } }
    if (-not $read.Valid) {
        $state.State = 'Changed'
        $state.Message = "The snapshot file $Path cannot be verified: $name.sha256 beside it does not hold a SHA-256 hash. Nothing was changed. Restore the .sha256 file written by Collect$copy, or, if you accept the snapshot as it is, run the same command again with -AcceptUnverifiedSnapshot."
        return [pscustomobject]$state
    }
    $state.Expected = $read.Hash
    $state.Actual = Get-PcmFileHash -Path $Path
    if ([string]::Equals($state.Actual, $state.Expected, [StringComparison]::OrdinalIgnoreCase)) { $state.State = 'Verified'; return [pscustomobject]$state }
    $state.State = 'Changed'
    $state.Message = "The snapshot file $Path was changed after its last Collect: its SHA-256 is $($state.Actual) and the file $name.sha256 written by Collect says $($state.Expected). Nothing was changed. Restore the file from your external backup$copy, or, if you know why it changed and accept it, run the same command again with -AcceptUnverifiedSnapshot."
    return [pscustomobject]$state
}
#endregion

#region Lists written by a person ----------------------------------------------------------------

function Get-PcmCsvDelimiter {
    <# The delimiter of a header line that holds the column Identity (comma or semicolon, the column anywhere, letter case and quotes ignored): ',' or ';'. '' when the line has no such column. #>
    [CmdletBinding()]
    [OutputType([string])]
    param([AllowNull()][AllowEmptyString()][string]$Header, [string]$Column = 'Identity')
    $name = [regex]::Escape($Column)
    if ($Header -match ('(?i)(^|,)\s*"?{0}"?\s*(,|\z)' -f $name)) { return ',' }
    if ($Header -match ('(?i)(^|;)\s*"?{0}"?\s*(;|\z)' -f $name)) { return ';' }
    return ''
}
#endregion

#region Journal (cloud actions) -------------------------------------------------------------------

function New-PcmBatchId {
    <# Short batch ID shown to the operator (8 hex characters). #>
    return [guid]::NewGuid().ToString('N').Substring(0, 8)
}

function New-PcmBatch {
    <#
    .SYNOPSIS
        Creates a batch (Convert or Recover) with the status Running and returns its ID.
    #>
    [CmdletBinding(SupportsShouldProcess = $true)]
    param([Parameter(Mandatory)][object]$Connection, [Parameter(Mandatory)][ValidateSet('Convert','Recover')][string]$Action, [hashtable]$Info = @{})
    $id = New-PcmBatchId
    if (-not $PSCmdlet.ShouldProcess("batch $id", "New $Action batch")) { return '' }
    $null = Invoke-PcmSql $Connection @'
INSERT INTO batch (id, action, convert_batch, status, created_utc, updated_utc, snapshot_id, environment, computer, account, tool_version, scope_json, snapshot_run_id, snapshot_hash, tenant_id)
VALUES (@id, @action, @convert, 'Running', @now, @now, @snapshot, @environment, @computer, @account, @tool, @scope, @run, @hash, @tenant)
'@ @{ id = $id; action = $Action; convert = [string]$Info['ConvertBatch']; now = [datetime]::UtcNow; snapshot = $Info['SnapshotId']
        environment = [string]$Info['Environment']; computer = $env:COMPUTERNAME; account = [string]$Info['Account']; tool = [string]$Info['ToolVersion']
        scope = [string]$Info['ScopeJson']; run = [string]$Info['SnapshotRunId']; hash = [string]$Info['SnapshotHash']; tenant = [string]$Info['TenantId'] }
    return $id
}

function Set-PcmBatch {
    <# Status and counters of a batch. #>
    [CmdletBinding(SupportsShouldProcess = $true)]
    param([Parameter(Mandatory)][object]$Connection, [Parameter(Mandatory)][string]$Id,
        [Parameter(Mandatory)][ValidateSet('Running','Complete','Partial','Failed')][string]$Status, [hashtable]$Counts = @{}, [string]$Note = '')
    if (-not $PSCmdlet.ShouldProcess("batch $Id", "Set status $Status")) { return }
    $changed = Invoke-PcmSql $Connection 'UPDATE batch SET status = @s, updated_utc = @u, counts_json = @c, note = @n WHERE id = @id COLLATE NOCASE' @{
        s = $Status; u = [datetime]::UtcNow; c = ($Counts | ConvertTo-Json -Compress); n = $Note; id = $Id }
    if ($changed -ne 1) { throw "Batch $Id not found." }
}

function Get-PcmBatch {
    <#
    .SYNOPSIS
        One batch by ID (the full 8 characters, or a unique prefix of 4 or more), or the last batch of an action.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][object]$Connection, [string]$Id, [ValidateSet('Convert','Recover')][string]$Action)
    if ($Id) {
        if ($Id -notmatch '^[0-9a-fA-F]{4,8}\z') { throw "Invalid batch ID: $Id (8 hexadecimal characters, printed at the end of Convert)." }
        $rows = @(Invoke-PcmSql $Connection 'SELECT * FROM batch WHERE id LIKE @p ORDER BY created_utc DESC' @{ p = ($Id.ToLowerInvariant() + '%') } -As Rows)
        if ($rows.Count -gt 1) { throw "Batch ID $Id is ambiguous: give more characters." }
        if ($rows.Count -eq 1) { return $rows[0] }
        return $null
    }
    $filter = if ($Action) { 'WHERE action = @a' } else { '' }
    $rows = @(Invoke-PcmSql $Connection ("SELECT * FROM batch {0} ORDER BY created_utc DESC LIMIT 1" -f $filter) @{ a = $Action } -As Rows)
    if ($rows.Count) { return $rows[0] }
    return $null
}

function Set-PcmBatchItem {
    <#
    .SYNOPSIS
        Creates or updates the journal row of one object. Only the given values change.
    .PARAMETER Values
        Keys among kind, identity, entra_id, step, status, original_json, result_json, message.
    #>
    [CmdletBinding(SupportsShouldProcess = $true)]
    param([Parameter(Mandatory)][object]$Connection, [Parameter(Mandatory)][string]$BatchId, [Parameter(Mandatory)][string]$ObjectGuid,
        [Parameter(Mandatory)][hashtable]$Values)
    $allowed = @('kind','identity','entra_id','step','status','original_json','result_json','message')
    foreach ($key in $Values.Keys) { if ($key -notin $allowed) { throw "Invalid journal column: $key" } }
    if (-not $PSCmdlet.ShouldProcess("$BatchId/$ObjectGuid", 'Journal')) { return }
    $exists = [int](Invoke-PcmSql $Connection 'SELECT count(*) FROM batch_item WHERE batch_id = @b COLLATE NOCASE AND object_guid = @o COLLATE NOCASE' @{ b = $BatchId; o = $ObjectGuid } -As Scalar)
    $parameters = @{ b = $BatchId; o = $ObjectGuid; u = [datetime]::UtcNow }
    foreach ($key in $Values.Keys) { $parameters[$key] = $Values[$key] }
    if ($exists) {
        $sets = @($Values.Keys | ForEach-Object { '{0} = @{0}' -f $_ }) + 'updated_utc = @u'
        $null = Invoke-PcmSql $Connection ('UPDATE batch_item SET {0} WHERE batch_id = @b COLLATE NOCASE AND object_guid = @o COLLATE NOCASE' -f ($sets -join ', ')) $parameters
    } else {
        if (-not $Values.ContainsKey('kind') -or -not $Values.ContainsKey('status')) { throw 'A new journal row needs kind and status.' }
        $columns = @($Values.Keys)
        $null = Invoke-PcmSql $Connection ('INSERT INTO batch_item (batch_id, object_guid, {0}, updated_utc) VALUES (@b, @o, {1}, @u)' -f ($columns -join ', '), (($columns | ForEach-Object { '@' + $_ }) -join ', ')) $parameters
    }
}

function Get-PcmBatchItem {
    [CmdletBinding()]
    param([Parameter(Mandatory)][object]$Connection, [Parameter(Mandatory)][string]$BatchId)
    return Invoke-PcmSql $Connection 'SELECT * FROM batch_item WHERE batch_id = @b COLLATE NOCASE ORDER BY kind DESC, identity' @{ b = $BatchId } -As Rows
}

function Add-PcmBatchEvent {
    <# One line of the batch history (every cloud change and every wait result). With -Chain, links rows through the nullable prev SHA-256 column. #>
    [CmdletBinding(SupportsShouldProcess = $true)]
    param([Parameter(Mandatory)][object]$Connection, [Parameter(Mandatory)][string]$BatchId, [string]$ObjectGuid = '',
        [Parameter(Mandatory)][string]$Step, [ValidateSet('Ok','Fail','Info')][string]$Outcome = 'Ok', [string]$Detail = '', [switch]$Chain)
    if (-not $PSCmdlet.ShouldProcess($BatchId, "Event $Step")) { return }
    $hasPrev = $Chain -and (Test-PcmStoreColumn $Connection 'batch_event' 'prev')
    if ($hasPrev) {
        $last = @(Invoke-PcmSql $Connection 'SELECT prev, batch_id, object_guid, time_utc, step, outcome, detail FROM batch_event WHERE batch_id = @b COLLATE NOCASE ORDER BY rowid DESC LIMIT 1' @{ b = $BatchId } -As Rows) | Select-Object -First 1
        $prevHash = if (-not $last) { 'GENESIS' } else { Get-PcmEventRowHash -Row $last }
        $null = Invoke-PcmSql $Connection 'INSERT INTO batch_event (batch_id, object_guid, time_utc, step, outcome, detail, prev) VALUES (@b, @o, @t, @s, @r, @d, @p)' @{
            b = $BatchId; o = $ObjectGuid; t = [datetime]::UtcNow; s = $Step; r = $Outcome; d = $Detail; p = $prevHash }
    } else {
        $null = Invoke-PcmSql $Connection 'INSERT INTO batch_event (batch_id, object_guid, time_utc, step, outcome, detail) VALUES (@b, @o, @t, @s, @r, @d)' @{
            b = $BatchId; o = $ObjectGuid; t = [datetime]::UtcNow; s = $Step; r = $Outcome; d = $Detail }
    }
}

function Get-PcmEventRowHash {
    <# SHA-256 of one batch_event row (prev + immutable fields) for optional event chaining. #>
    param([Parameter(Mandatory)][object]$Row)
    $prev = [string](Get-PcmStoreValue $Row 'prev' '')
    $payload = (@('PCMEVT1', $prev, [string]$Row.batch_id, [string]$Row.object_guid, [string]$Row.time_utc, [string]$Row.step, [string]$Row.outcome, [string]$Row.detail) -join [char]0x1F)
    $utf8 = New-Object Text.UTF8Encoding($false)
    return ([Convert]::ToHexString([Security.Cryptography.SHA256]::HashData($utf8.GetBytes($payload)))).ToLowerInvariant()
}

function New-PcmAuthKeyFile {
    <#
    .SYNOPSIS
        Creates a 32-byte random HMAC/seal key file (64 hex characters, UTF-8 without BOM) with a private ACL (current user, SYSTEM, Administrators).
    .OUTPUTS
        Object with Path and KeyId (first 8 hex characters of SHA-256 of the key bytes).
    #>
    [CmdletBinding(SupportsShouldProcess = $true)]
    param([Parameter(Mandatory)][string]$Path, [switch]$Force)
    $full = [IO.Path]::GetFullPath($Path)
    if ((Test-Path -LiteralPath $full -PathType Leaf) -and -not $Force) {
        throw "Key file already exists: $full (use -Force to overwrite)."
    }
    if (-not $PSCmdlet.ShouldProcess($full, 'Create 32-byte key file')) { return $null }
    $folder = Split-Path -Parent $full
    if ($folder) { Initialize-PcmPrivateFolder -Path $folder }
    $bytes = [byte[]]::new(32)
    [Security.Cryptography.RandomNumberGenerator]::Fill($bytes)
    $hex = ([Convert]::ToHexString($bytes)).ToLowerInvariant()
    $keyId = ([Convert]::ToHexString([Security.Cryptography.SHA256]::HashData($bytes))).ToLowerInvariant().Substring(0, 8)
    $utf8 = New-Object Text.UTF8Encoding($false)
    try {
        [IO.File]::WriteAllText($full, ($hex + "`n"), $utf8)
        $fileInfo = [IO.FileInfo]::new($full)
        $acl = [IO.FileSystemAclExtensions]::GetAccessControl($fileInfo)
        $acl.SetAccessRuleProtection($true, $false)
        foreach ($rule in @($acl.GetAccessRules($true, $true, [Security.Principal.SecurityIdentifier]))) { [void]$acl.RemoveAccessRule($rule) }
        $sids = @([Security.Principal.WindowsIdentity]::GetCurrent().User, [Security.Principal.SecurityIdentifier]::new('S-1-5-18'), [Security.Principal.SecurityIdentifier]::new('S-1-5-32-544'))
        foreach ($sid in $sids) {
            if ($null -eq $sid) { continue }
            $acl.AddAccessRule([Security.AccessControl.FileSystemAccessRule]::new($sid, [Security.AccessControl.FileSystemRights]::FullControl, [Security.AccessControl.AccessControlType]::Allow))
        }
        [IO.FileSystemAclExtensions]::SetAccessControl($fileInfo, $acl)
    } finally { [Array]::Clear($bytes, 0, $bytes.Length) }
    return [pscustomobject]@{ Path = $full; KeyId = $keyId }
}

function Read-PcmAuthKey {
    <# Reads a 32-byte key file (64 hex chars or 32 raw bytes) and returns Bytes and KeyId (first 8 hex of SHA-256 of the key). #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path)
    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { throw "Key file not found: $Path" }
    $raw = [IO.File]::ReadAllBytes($Path)
    $bytes = $null
    if ($raw.Length -eq 32) {
        $bytes = $raw
    } else {
        $text = ([Text.Encoding]::UTF8.GetString($raw)).Trim()
        if ($text.Length -gt 0 -and [int][char]$text[0] -eq 0xFEFF) { $text = $text.Substring(1).Trim() }
        if ($text -notmatch '^[0-9a-fA-F]{64}\z') { throw "Invalid key file '$Path': expected 64 hexadecimal characters (32 bytes) or 32 raw bytes." }
        $bytes = [Convert]::FromHexString($text)
    }
    $keyId = ([Convert]::ToHexString([Security.Cryptography.SHA256]::HashData($bytes))).ToLowerInvariant().Substring(0, 8)
    return [pscustomobject]@{ Bytes = $bytes; KeyId = $keyId }
}

function Get-PcmAuthPayload {
    param([string]$Environment, [string]$RunId, [string]$FinishedUtc, [string]$ContentDigest, [string]$FileHash)
    return (@('PCMAUTH1', 'kind=snapshot', ('environment=' + $Environment.Trim().ToUpperInvariant()), ('run_id=' + $RunId.Trim()), ('finished_utc=' + $FinishedUtc.Trim()), ('content_digest=' + $ContentDigest.Trim().ToLowerInvariant()), ('file_sha256=' + $FileHash.Trim().ToLowerInvariant())) -join "`n")
}

function Write-PcmAuthFile {
    <# Writes the keyed HMAC-SHA-256 sidecar (<Path>.auth) beside a snapshot file or backup copy. #>
    [CmdletBinding(SupportsShouldProcess = $true)]
    param(
        [Parameter(Mandatory)][string]$Path,
        [Parameter(Mandatory)][string]$KeyFile,
        [Parameter(Mandatory)][string]$Environment,
        [Parameter(Mandatory)][string]$RunId,
        [Parameter(Mandatory)][string]$FinishedUtc,
        [Parameter(Mandatory)][string]$ContentDigest
    )
    $authPath = $Path + '.auth'
    if (-not $PSCmdlet.ShouldProcess($authPath, 'Write .auth HMAC sidecar')) { return $null }
    $key = Read-PcmAuthKey -Path $KeyFile
    $fileHash = (Get-PcmFileHash -Path $Path).ToLowerInvariant()
    $payload = Get-PcmAuthPayload -Environment $Environment -RunId $RunId -FinishedUtc $FinishedUtc -ContentDigest $ContentDigest -FileHash $fileHash
    $utf8 = New-Object Text.UTF8Encoding($false)
    $hmac = [Security.Cryptography.HMACSHA256]::new($key.Bytes)
    try {
        $mac = ([Convert]::ToHexString($hmac.ComputeHash($utf8.GetBytes($payload)))).ToLowerInvariant()
    } finally {
        $hmac.Dispose()
        [Array]::Clear($key.Bytes, 0, $key.Bytes.Length)
    }
    $content = @(
        'PCMAUTH1'
        ('key_id=' + $key.KeyId)
        'kind=snapshot'
        ('environment=' + $Environment.Trim().ToUpperInvariant())
        ('run_id=' + $RunId.Trim())
        ('finished_utc=' + $FinishedUtc.Trim())
        ('content_digest=' + $ContentDigest.Trim().ToLowerInvariant())
        ('file_sha256=' + $fileHash)
        ('hmac_sha256=' + $mac)
    ) -join "`n"
    [IO.File]::WriteAllText($authPath, ($content + "`n"), $utf8)
    return [pscustomobject]@{ Path = $authPath; KeyId = $key.KeyId; Hmac = $mac }
}

function Test-PcmAuthFile {
    <# Verifies <Path>.auth against the file, key file, snapshot metadata and content fingerprint using constant-time MAC comparison. #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Path,
        [AllowEmptyString()][string]$KeyFile = '',
        [Parameter(Mandatory)][string]$Environment,
        [Parameter(Mandatory)][string]$RunId,
        [Parameter(Mandatory)][string]$FinishedUtc,
        [Parameter(Mandatory)][string]$ContentDigest
    )
    $authPath = $Path + '.auth'
    if (-not [IO.File]::Exists($authPath)) {
        return [pscustomobject]@{ State = 'Missing'; KeyId = ''; Message = ("No .auth sidecar beside {0}: written by a Collect without Snapshot.Authenticate or by an earlier version." -f $Path) }
    }
    if (-not $KeyFile -or -not [IO.File]::Exists($KeyFile)) {
        return [pscustomobject]@{ State = 'NoKey'; KeyId = ''; Message = ("A .auth sidecar exists beside {0}, but Snapshot.KeyFile is not configured or missing: authenticity cannot be verified." -f $Path) }
    }
    $lines = @([IO.File]::ReadAllText($authPath, [Text.Encoding]::UTF8) -split '\r?\n' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
    if ($lines.Count -lt 9 -or -not (Test-PcmSameText $lines[0] 'PCMAUTH1')) {
        return [pscustomobject]@{ State = 'Invalid'; KeyId = ''; Message = ("The .auth sidecar {0} has an unrecognised format." -f $authPath) }
    }
    $fields = @{}
    for ($i = 1; $i -lt $lines.Count; $i++) {
        $eq = $lines[$i].IndexOf('=')
        if ($eq -gt 0) { $fields[$lines[$i].Substring(0, $eq).Trim().ToLowerInvariant()] = $lines[$i].Substring($eq + 1).Trim() }
    }
    $sidecarKeyId = [string](Get-PcmStoreValue $fields 'key_id' '')
    $storedMac = [string](Get-PcmStoreValue $fields 'hmac_sha256' '')
    if ($storedMac -notmatch '^[0-9a-fA-F]{64}\z') {
        return [pscustomobject]@{ State = 'Invalid'; KeyId = $sidecarKeyId; Message = ("The .auth sidecar {0} does not hold a valid HMAC-SHA-256 value." -f $authPath) }
    }
    $key = $null
    try { $key = Read-PcmAuthKey -Path $KeyFile } catch {
        return [pscustomobject]@{ State = 'NoKey'; KeyId = $sidecarKeyId; Message = ("Cannot read Snapshot.KeyFile ({0}): {1}" -f $KeyFile, $_.Exception.Message) }
    }
    try {
        if (-not (Test-PcmSameText $sidecarKeyId $key.KeyId)) {
            return [pscustomobject]@{ State = 'WrongKey'; KeyId = $sidecarKeyId; Message = ("The .auth sidecar {0} was written with another key ({1}; configured key is {2})." -f $authPath, $sidecarKeyId, $key.KeyId) }
        }
        $fileHash = (Get-PcmFileHash -Path $Path).ToLowerInvariant()
        $payload = Get-PcmAuthPayload -Environment $Environment -RunId $RunId -FinishedUtc $FinishedUtc -ContentDigest $ContentDigest -FileHash $fileHash
        $utf8 = New-Object Text.UTF8Encoding($false)
        $hmac = [Security.Cryptography.HMACSHA256]::new($key.Bytes)
        try {
            $computedBytes = $hmac.ComputeHash($utf8.GetBytes($payload))
            $storedBytes = [Convert]::FromHexString($storedMac)
            $ok = [Security.Cryptography.CryptographicOperations]::FixedTimeEquals($computedBytes, $storedBytes)
        } finally { $hmac.Dispose() }
        if ($ok) {
            return [pscustomobject]@{ State = 'Verified'; KeyId = $key.KeyId; Message = ("Authenticity verified (key {0})." -f $key.KeyId) }
        }
        return [pscustomobject]@{ State = 'Invalid'; KeyId = $key.KeyId; Message = ("The .auth sidecar {0} does not match the snapshot file or its content (key {1})." -f $authPath, $key.KeyId) }
    } finally { [Array]::Clear($key.Bytes, 0, $key.Bytes.Length) }
}

function Get-PcmBatchSealPayload {
    param([Parameter(Mandatory)][object]$Connection, [Parameter(Mandatory)][string]$BatchId)
    $batch = Get-PcmBatch $Connection -Id $BatchId
    if (-not $batch) { throw "Batch $BatchId not found." }
    $items = @(Invoke-PcmSql $Connection 'SELECT object_guid, kind, entra_id, original_json FROM batch_item WHERE batch_id = @b COLLATE NOCASE ORDER BY object_guid COLLATE NOCASE' @{ b = $batch.id } -As Rows)
    $utf8 = New-Object Text.UTF8Encoding($false)
    $sb = [System.Text.StringBuilder]::new()
    [void]$sb.Append("PCMSEAL1`n")
    [void]$sb.Append(([string]$batch.id)).Append([char]0x1F)
    [void]$sb.Append(([string](Get-PcmStoreValue $batch 'snapshot_run_id' ''))).Append([char]0x1F)
    [void]$sb.Append(([string](Get-PcmStoreValue $batch 'snapshot_hash' ''))).Append([char]0x1F)
    [void]$sb.Append(([string](Get-PcmStoreValue $batch 'environment' '')).ToUpperInvariant()).Append([char]0x1F)
    [void]$sb.Append(([string](Get-PcmStoreValue $batch 'tenant_id' '')).ToLowerInvariant()).Append([char]0x1E)
    foreach ($item in $items) {
        $orig = [string](Get-PcmStoreValue $item 'original_json' '')
        $origHash = ([Convert]::ToHexString([Security.Cryptography.SHA256]::HashData($utf8.GetBytes($orig)))).ToLowerInvariant()
        [void]$sb.Append(([string]$item.object_guid).ToLowerInvariant()).Append([char]0x1F)
        [void]$sb.Append(([string]$item.kind)).Append([char]0x1F)
        [void]$sb.Append(([string](Get-PcmStoreValue $item 'entra_id' '')).ToLowerInvariant()).Append([char]0x1F)
        [void]$sb.Append($origHash).Append([char]0x1E)
    }
    return $sb.ToString()
}

function Set-PcmBatchSeal {
    <# Computes an HMAC-SHA-256 seal over the immutable batch header and batch_item fields and stores it in meta as seal:<batch_id>. #>
    [CmdletBinding(SupportsShouldProcess = $true)]
    param([Parameter(Mandatory)][object]$Connection, [Parameter(Mandatory)][string]$BatchId, [Parameter(Mandatory)][string]$KeyFile)
    if (-not $PSCmdlet.ShouldProcess("batch $BatchId", 'Write journal batch seal')) { return $null }
    $batch = Get-PcmBatch $Connection -Id $BatchId
    if (-not $batch) { throw "Batch $BatchId not found." }
    $key = Read-PcmAuthKey -Path $KeyFile
    $payload = Get-PcmBatchSealPayload -Connection $Connection -BatchId ([string]$batch.id)
    $utf8 = New-Object Text.UTF8Encoding($false)
    $hmac = [Security.Cryptography.HMACSHA256]::new($key.Bytes)
    try {
        $mac = ([Convert]::ToHexString($hmac.ComputeHash($utf8.GetBytes($payload)))).ToLowerInvariant()
    } finally {
        $hmac.Dispose()
        [Array]::Clear($key.Bytes, 0, $key.Bytes.Length)
    }
    $metaKey = 'seal:' + ([string]$batch.id).ToLowerInvariant()
    $metaValue = 'PCMSEAL1:{0}:{1}' -f $key.KeyId, $mac
    $null = Invoke-PcmSql $Connection 'INSERT OR REPLACE INTO meta (key, value) VALUES (@k, @v)' @{ k = $metaKey; v = $metaValue }
    return [pscustomobject]@{ BatchId = [string]$batch.id; KeyId = $key.KeyId; Seal = $metaValue }
}

function Test-PcmBatchSeal {
    <# Verifies meta key seal:<batch_id> against the batch header and batch_item rows using constant-time MAC comparison. #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][object]$Connection, [Parameter(Mandatory)][string]$BatchId, [AllowEmptyString()][string]$KeyFile = '')
    $batch = Get-PcmBatch $Connection -Id $BatchId
    if (-not $batch) { return [pscustomobject]@{ State = 'Missing'; KeyId = ''; Message = "Batch $BatchId not found." } }
    $metaKey = 'seal:' + ([string]$batch.id).ToLowerInvariant()
    $stored = Invoke-PcmSql $Connection 'SELECT value FROM meta WHERE key = @k' @{ k = $metaKey } -As Scalar
    if ($null -eq $stored -or $stored -is [DBNull] -or -not [string]$stored) {
        return [pscustomobject]@{ State = 'Missing'; KeyId = ''; Message = ("Batch {0} has no seal in the journal (written with Journal.Seal = `$false or by an earlier version)." -f $batch.id) }
    }
    $parts = ([string]$stored).Split(':')
    if ($parts.Count -ne 3 -or -not (Test-PcmSameText $parts[0] 'PCMSEAL1') -or $parts[2] -notmatch '^[0-9a-fA-F]{64}\z') {
        return [pscustomobject]@{ State = 'Invalid'; KeyId = ''; Message = ("The journal seal for batch {0} is malformed." -f $batch.id) }
    }
    $sealKeyId = $parts[1]; $sealMac = $parts[2]
    if (-not $KeyFile -or -not [IO.File]::Exists($KeyFile)) {
        return [pscustomobject]@{ State = 'NoKey'; KeyId = $sealKeyId; Message = ("Batch {0} carries a journal seal (key {1}), but Journal.KeyFile is not configured or missing." -f $batch.id, $sealKeyId) }
    }
    $key = $null
    try { $key = Read-PcmAuthKey -Path $KeyFile } catch {
        return [pscustomobject]@{ State = 'NoKey'; KeyId = $sealKeyId; Message = ("Cannot read Journal.KeyFile ({0}): {1}" -f $KeyFile, $_.Exception.Message) }
    }
    try {
        if (-not (Test-PcmSameText $sealKeyId $key.KeyId)) {
            return [pscustomobject]@{ State = 'WrongKey'; KeyId = $sealKeyId; Message = ("The journal seal for batch {0} was written with another key ({1}; configured key is {2})." -f $batch.id, $sealKeyId, $key.KeyId) }
        }
        $payload = Get-PcmBatchSealPayload -Connection $Connection -BatchId ([string]$batch.id)
        $utf8 = New-Object Text.UTF8Encoding($false)
        $hmac = [Security.Cryptography.HMACSHA256]::new($key.Bytes)
        try {
            $computed = $hmac.ComputeHash($utf8.GetBytes($payload))
            $expected = [Convert]::FromHexString($sealMac)
            $ok = [Security.Cryptography.CryptographicOperations]::FixedTimeEquals($computed, $expected)
        } finally { $hmac.Dispose() }
        if ($ok) { return [pscustomobject]@{ State = 'Verified'; KeyId = $key.KeyId; Message = ("Journal seal verified for batch {0} (key {1})." -f $batch.id, $key.KeyId) } }
        return [pscustomobject]@{ State = 'Invalid'; KeyId = $key.KeyId; Message = ("The journal does not match its seal for batch {0} (key {1})." -f $batch.id, $key.KeyId) }
    } finally { [Array]::Clear($key.Bytes, 0, $key.Bytes.Length) }
}

function Test-PcmBatchEventChain {
    <# Verifies the optional prev SHA-256 hash chain over batch_event rows for a batch. Returns State: Unchained, Verified, Partial or Broken. #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][object]$Connection, [Parameter(Mandatory)][string]$BatchId)
    if (-not (Test-PcmStoreColumn $Connection 'batch_event' 'prev')) {
        return [pscustomobject]@{ State = 'Unchained'; Count = 0; Message = '' }
    }
    $rows = @(Invoke-PcmSql $Connection 'SELECT rowid AS seq, batch_id, object_guid, time_utc, step, outcome, detail, prev FROM batch_event WHERE batch_id = @b COLLATE NOCASE ORDER BY rowid' @{ b = $BatchId } -As Rows)
    if (-not $rows.Count) { return [pscustomobject]@{ State = 'Unchained'; Count = 0; Message = '' } }
    $chainedCount = @($rows | Where-Object { -not [string]::IsNullOrEmpty([string]$_.prev) }).Count
    if ($chainedCount -eq 0) { return [pscustomobject]@{ State = 'Unchained'; Count = $rows.Count; Message = '' } }
    $seenChained = $false
    $lastChainedTime = ''
    for ($i = 0; $i -lt $rows.Count; $i++) {
        $row = $rows[$i]
        $prev = [string](Get-PcmStoreValue $row 'prev' '')
        if (-not $prev) {
            if ($seenChained) {
                return [pscustomobject]@{ State = 'Partial'; Count = $rows.Count; Message = ("Journal event chain for batch {0} has unchained rows after {1} (for example rows appended by an earlier version or with Journal.ChainEvents = `$false)." -f $BatchId, $lastChainedTime) }
            }
            continue
        }
        $expected = if ($i -eq 0) { 'GENESIS' } else { Get-PcmEventRowHash -Row $rows[$i - 1] }
        if (-not (Test-PcmSameText $prev $expected)) {
            return [pscustomobject]@{ State = 'Broken'; Count = $rows.Count; Message = ("Journal event chain for batch {0} is broken at event {1} ({2}): the preceding row was edited or deleted." -f $BatchId, $row.seq, $row.step) }
        }
        $seenChained = $true
        $lastChainedTime = [string]$row.time_utc
    }
    return [pscustomobject]@{ State = 'Verified'; Count = $rows.Count; Message = ("Journal event chain verified for batch {0} ({1} event(s))." -f $BatchId, $rows.Count) }
}

function Set-PcmTenantChange {
    <# Tenant-level change and restoration. UpdateOriginal explicitly advances a journaled room-list creation intent; legacy originals stay immutable. #>
    [CmdletBinding(SupportsShouldProcess = $true)]
    param([Parameter(Mandatory)][object]$Connection, [Parameter(Mandatory)][string]$BatchId, [Parameter(Mandatory)][string]$Kind,
        [Parameter(Mandatory)][string]$TargetId, [string]$OriginalJson, [switch]$Restored, [switch]$UpdateOriginal)
    if (-not $PSCmdlet.ShouldProcess("$Kind $TargetId", 'Journal')) { return }
    $exists = [int](Invoke-PcmSql $Connection 'SELECT count(*) FROM tenant_change WHERE batch_id = @b COLLATE NOCASE AND kind = @k AND target_id = @t COLLATE NOCASE' @{ b = $BatchId; k = $Kind; t = $TargetId } -As Scalar)
    if ($exists) {
        $setOriginal = if ($UpdateOriginal) { ', original_json = @o' } else { '' }
        $null = Invoke-PcmSql $Connection ("UPDATE tenant_change SET restored = @r, updated_utc = @u{0} WHERE batch_id = @b COLLATE NOCASE AND kind = @k AND target_id = @t COLLATE NOCASE" -f $setOriginal) @{
            r = [bool]$Restored; u = [datetime]::UtcNow; b = $BatchId; k = $Kind; t = $TargetId; o = $OriginalJson }
    }
    else { $null = Invoke-PcmSql $Connection 'INSERT INTO tenant_change (batch_id, kind, target_id, original_json, restored, updated_utc) VALUES (@b, @k, @t, @o, @r, @u)' @{ b = $BatchId; k = $Kind; t = $TargetId; o = $OriginalJson; r = [bool]$Restored; u = [datetime]::UtcNow } }
}

function Get-PcmTenantChange {
    [CmdletBinding()]
    param([Parameter(Mandatory)][object]$Connection, [Parameter(Mandatory)][string]$BatchId)
    return Invoke-PcmSql $Connection 'SELECT * FROM tenant_change WHERE batch_id = @b COLLATE NOCASE' @{ b = $BatchId } -As Rows
}

function Add-PcmBatchRun {
    <# One run of a batch (Convert, a resume of Convert, a Recover wave): when, who, with which source and settings, and how it ended. Written by the run itself, at its end. #>
    [CmdletBinding(SupportsShouldProcess = $true)]
    param([Parameter(Mandatory)][object]$Connection, [Parameter(Mandatory)][string]$BatchId, [Parameter(Mandatory)][hashtable]$Run)
    if (-not $PSCmdlet.ShouldProcess($BatchId, 'Journal run')) { return }
    $null = Invoke-PcmSql $Connection @'
INSERT OR REPLACE INTO batch_run (run_id, batch_id, action, mode, started_utc, ended_utc, account, computer, tool_version, source_text, overrides_text, status, exit_code,
    done_count, pending_count, error_count, skipped_count, log_file)
VALUES (@run_id, @batch_id, @action, @mode, @started, @ended, @account, @computer, @tool, @source, @overrides, @status, @exit, @done, @pending, @errors, @skipped, @log)
'@ @{ run_id = [string]$Run['RunId']; batch_id = $BatchId; action = [string]$Run['Action']; mode = [string]$Run['Mode']; started = [datetime]$Run['Started']; ended = [datetime]::UtcNow
        account = [string]$Run['Account']; computer = $env:COMPUTERNAME; tool = [string]$Run['ToolVersion']; source = [string]$Run['Source']; overrides = [string]$Run['Overrides']
        status = [string]$Run['Status']; exit = [int]$Run['ExitCode']; done = [int]$Run['Done']; pending = [int]$Run['Pending']; errors = [int]$Run['Errors']; skipped = [int]$Run['Skipped']; log = [string]$Run['LogFile'] }
}

function Get-PcmBatchHistory {
    <#
    .SYNOPSIS
        Everything the journal knows about one Convert batch and the Recover batches that rolled it back: the batches, their objects, their events and their runs.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][object]$Connection, [Parameter(Mandatory)][string]$ConvertBatchId)
    $batches = @(Invoke-PcmSql $Connection 'SELECT * FROM batch WHERE id = @c COLLATE NOCASE OR convert_batch = @c COLLATE NOCASE ORDER BY created_utc, id' @{ c = $ConvertBatchId } -As Rows)
    $items = [System.Collections.Generic.List[object]]::new(); $events = [System.Collections.Generic.List[object]]::new(); $runs = [System.Collections.Generic.List[object]]::new()
    $hasRuns = Test-PcmTable $Connection 'batch_run'
    foreach ($batch in $batches) {
        foreach ($row in @(Invoke-PcmSql $Connection 'SELECT * FROM batch_item WHERE batch_id = @b ORDER BY identity' @{ b = $batch.id } -As Rows)) { $items.Add($row) }
        foreach ($row in @(Invoke-PcmSql $Connection 'SELECT rowid AS seq, * FROM batch_event WHERE batch_id = @b ORDER BY time_utc, rowid' @{ b = $batch.id } -As Rows)) { $events.Add($row) }
        if ($hasRuns) { foreach ($row in @(Invoke-PcmSql $Connection 'SELECT * FROM batch_run WHERE batch_id = @b ORDER BY started_utc' @{ b = $batch.id } -As Rows)) { $runs.Add($row) } }
    }
    return [pscustomobject]@{ Batches = $batches; Items = $items.ToArray(); Events = $events.ToArray(); Runs = $runs.ToArray() }
}

function Find-PcmStorageCertificate {
    <# Looks up an X.509 certificate by thumbprint across CurrentUser\My and LocalMachine\My. #>
    param([Parameter(Mandatory)][string]$Thumbprint, [switch]$RequirePrivateKey)
    $want = ($Thumbprint -replace '\s+', '').ToUpperInvariant()
    foreach ($location in @([Security.Cryptography.X509Certificates.StoreLocation]::CurrentUser, [Security.Cryptography.X509Certificates.StoreLocation]::LocalMachine)) {
        $store = [Security.Cryptography.X509Certificates.X509Store]::new([Security.Cryptography.X509Certificates.StoreName]::My, $location)
        try {
            $store.Open([Security.Cryptography.X509Certificates.OpenFlags]::ReadOnly)
            foreach ($cert in $store.Certificates) {
                $tp = ([string]$cert.Thumbprint -replace '\s+', '').ToUpperInvariant()
                if (-not (Test-PcmSameText $tp $want)) { continue }
                if ($RequirePrivateKey -and -not $cert.HasPrivateKey) { continue }
                return $cert
            }
        } catch { $null = $_ }
        finally { $store.Close() }
    }
    return $null
}

function ConvertTo-PcmWrappedKey {
    param(
        [Parameter(Mandatory)][byte[]]$Dek,
        [Parameter(Mandatory)][string]$Role,
        [Parameter(Mandatory)][ValidateSet('KeyFile','Certificate')][string]$Mode,
        [string]$KeyFile = '',
        [string]$CertificateThumbprint = '',
        [Security.Cryptography.X509Certificates.X509Certificate2]$Certificate = $null
    )
    $utf8 = New-Object Text.UTF8Encoding($false)
    if ($Mode -eq 'KeyFile') {
        $kek = Read-PcmAuthKey -Path $KeyFile
        try {
            $nonce = [byte[]]::new(12)
            [Security.Cryptography.RandomNumberGenerator]::Fill($nonce)
            $cipher = [byte[]]::new($Dek.Length)
            $tag = [byte[]]::new(16)
            $aad = $utf8.GetBytes(('PCMENC1-WRAP:{0}:{1}' -f $Role, $kek.KeyId))
            $aes = [Security.Cryptography.AesGcm]::new($kek.Bytes, 16)
            try { $aes.Encrypt($nonce, $Dek, $cipher, $tag, $aad) } finally { $aes.Dispose() }
            return [ordered]@{
                role = $Role
                kind = 'KeyFile'
                id = $kek.KeyId
                nonce = [Convert]::ToBase64String($nonce)
                tag = [Convert]::ToBase64String($tag)
                wrappedKey = [Convert]::ToBase64String($cipher)
            }
        } finally { [Array]::Clear($kek.Bytes, 0, $kek.Bytes.Length) }
    }
    $cert = if ($null -ne $Certificate) { $Certificate } else { Find-PcmStorageCertificate -Thumbprint $CertificateThumbprint }
    if ($null -eq $cert) { throw ("Storage {0} certificate '{1}' not found in CurrentUser\My or LocalMachine\My." -f $Role, $CertificateThumbprint) }
    $rsa = [Security.Cryptography.X509Certificates.RSACertificateExtensions]::GetRSAPublicKey($cert)
    if ($null -eq $rsa) { throw ("Storage {0} certificate '{1}' does not carry an RSA public key." -f $Role, $cert.Thumbprint) }
    try {
        $wrapped = $rsa.Encrypt($Dek, [Security.Cryptography.RSAEncryptionPadding]::OaepSHA256)
        return [ordered]@{
            role = $Role
            kind = 'Certificate'
            id = ([string]$cert.Thumbprint -replace '\s+', '').ToUpperInvariant()
            wrappedKey = [Convert]::ToBase64String($wrapped)
        }
    } finally { $rsa.Dispose() }
}

function ConvertFrom-PcmWrappedKey {
    param(
        [Parameter(Mandatory)][object]$Wrapper,
        [string]$KeyFile = '',
        [string]$CertificateThumbprint = '',
        [Security.Cryptography.X509Certificates.X509Certificate2]$Certificate = $null
    )
    $utf8 = New-Object Text.UTF8Encoding($false)
    $kind = [string]$Wrapper.kind
    if (Test-PcmSameText $kind 'KeyFile') {
        if (-not $KeyFile -or -not [IO.File]::Exists($KeyFile)) { return $null }
        $kek = Read-PcmAuthKey -Path $KeyFile
        try {
            if (-not (Test-PcmSameText ([string]$Wrapper.id) $kek.KeyId)) { return $null }
            $nonce = [Convert]::FromBase64String([string]$Wrapper.nonce)
            $tag = [Convert]::FromBase64String([string]$Wrapper.tag)
            $cipher = [Convert]::FromBase64String([string]$Wrapper.wrappedKey)
            $plain = [byte[]]::new($cipher.Length)
            $aad = $utf8.GetBytes(('PCMENC1-WRAP:{0}:{1}' -f [string]$Wrapper.role, $kek.KeyId))
            $aes = [Security.Cryptography.AesGcm]::new($kek.Bytes, 16)
            try { $aes.Decrypt($nonce, $cipher, $tag, $plain, $aad) } finally { $aes.Dispose() }
            return $plain
        } catch { return $null }
        finally { [Array]::Clear($kek.Bytes, 0, $kek.Bytes.Length) }
    }
    if (Test-PcmSameText $kind 'Certificate') {
        $cert = $null
        if ($null -ne $Certificate) {
            $tp = ([string]$Certificate.Thumbprint -replace '\s+', '').ToUpperInvariant()
            if (Test-PcmSameText $tp ([string]$Wrapper.id)) { $cert = $Certificate }
        } else {
            $want = if ($CertificateThumbprint) { $CertificateThumbprint } else { [string]$Wrapper.id }
            if (Test-PcmSameText ($want -replace '\s+', '') ([string]$Wrapper.id)) {
                $cert = Find-PcmStorageCertificate -Thumbprint ([string]$Wrapper.id) -RequirePrivateKey
            }
        }
        if ($null -eq $cert -or -not $cert.HasPrivateKey) { return $null }
        $rsa = [Security.Cryptography.X509Certificates.RSACertificateExtensions]::GetRSAPrivateKey($cert)
        if ($null -eq $rsa) { return $null }
        try {
            $wrapped = [Convert]::FromBase64String([string]$Wrapper.wrappedKey)
            return $rsa.Decrypt($wrapped, [Security.Cryptography.RSAEncryptionPadding]::OaepSHA256)
        } catch { return $null }
        finally { $rsa.Dispose() }
    }
    return $null
}

function Protect-PcmBackupCopy {
    <#
    .SYNOPSIS
        Writes an additional AES-256-GCM encrypted copy (<Path>.pcmenc) of a snapshot backup file, wrapped with two independent wrappers (primary and recovery).
    .DESCRIPTION
        Never removes or modifies the clear source file. Enforces two distinct wrappers so losing the primary key or certificate does not lose the backup.
    #>
    [CmdletBinding(SupportsShouldProcess = $true)]
    param(
        [Parameter(Mandatory)][string]$Path,
        [string]$DestinationPath = '',
        [Parameter(Mandatory)][ValidateSet('KeyFile','Certificate')][string]$Mode,
        [string]$KeyFile = '',
        [string]$RecoveryKeyFile = '',
        [string]$CertificateThumbprint = '',
        [string]$RecoveryCertificateThumbprint = '',
        [Security.Cryptography.X509Certificates.X509Certificate2]$Certificate = $null,
        [Security.Cryptography.X509Certificates.X509Certificate2]$RecoveryCertificate = $null
    )
    if (-not [IO.File]::Exists($Path)) { throw "Backup file not found: $Path" }
    $target = if ($DestinationPath) { [IO.Path]::GetFullPath($DestinationPath) } else { [IO.Path]::GetFullPath($Path + '.pcmenc') }
    if (-not $PSCmdlet.ShouldProcess($target, 'Write AES-256-GCM encrypted backup copy')) { return $null }
    $folder = Split-Path -Parent $target
    if ($folder) { Initialize-PcmPrivateFolder -Path $folder }
    $dek = [byte[]]::new(32)
    $nonce = [byte[]]::new(12)
    $tag = [byte[]]::new(16)
    [Security.Cryptography.RandomNumberGenerator]::Fill($dek)
    [Security.Cryptography.RandomNumberGenerator]::Fill($nonce)
    $utf8 = New-Object Text.UTF8Encoding($false)
    try {
        $primary = ConvertTo-PcmWrappedKey -Dek $dek -Role 'primary' -Mode $Mode -KeyFile $KeyFile -CertificateThumbprint $CertificateThumbprint -Certificate $Certificate
        $recovery = ConvertTo-PcmWrappedKey -Dek $dek -Role 'recovery' -Mode $Mode -KeyFile $RecoveryKeyFile -CertificateThumbprint $RecoveryCertificateThumbprint -Certificate $RecoveryCertificate
        if (Test-PcmSameText ([string]$primary.id) ([string]$recovery.id)) {
            throw 'Storage protection requires two independent keys or certificates: primary and recovery wrappers hold the same key material.'
        }
        $headerObj = [ordered]@{
            version = 1
            cipher = 'AES-256-GCM'
            nonce = [Convert]::ToBase64String($nonce)
            sourceName = (Split-Path -Leaf $Path)
            createdUtc = [datetime]::UtcNow.ToString('o', [Globalization.CultureInfo]::InvariantCulture)
            wrappers = @($primary, $recovery)
        }
        $headerBytes = $utf8.GetBytes(($headerObj | ConvertTo-Json -Depth 6 -Compress))
        $plain = [IO.File]::ReadAllBytes($Path)
        $cipher = [byte[]]::new($plain.Length)
        $aes = [Security.Cryptography.AesGcm]::new($dek, 16)
        try { $aes.Encrypt($nonce, $plain, $cipher, $tag, $headerBytes) } finally { $aes.Dispose() }
        $magic = [byte[]]@(0x50, 0x43, 0x4D, 0x45, 0x4E, 0x43, 0x31, 0x00)
        $lenBytes = [BitConverter]::GetBytes([uint32]$headerBytes.Length)
        if ([BitConverter]::IsLittleEndian) { [Array]::Reverse($lenBytes) }
        $tmp = $target + '.tmp.' + [guid]::NewGuid().ToString('N').Substring(0, 8)
        try {
            $fs = [IO.File]::Create($tmp)
            try {
                $fs.Write($magic, 0, $magic.Length)
                $fs.Write($lenBytes, 0, $lenBytes.Length)
                $fs.Write($headerBytes, 0, $headerBytes.Length)
                $fs.Write($tag, 0, $tag.Length)
                $fs.Write($cipher, 0, $cipher.Length)
                $fs.Flush()
            } finally { $fs.Dispose() }
            [IO.File]::Move($tmp, $target, $true)
        } finally {
            if ([IO.File]::Exists($tmp)) { try { [IO.File]::Delete($tmp) } catch { $null = $_ } }
        }
        return [pscustomobject]@{
            Path = $target
            PrimaryId = [string]$primary.id
            RecoveryId = [string]$recovery.id
            SizeBytes = ([IO.FileInfo]::new($target)).Length
        }
    } finally {
        [Array]::Clear($dek, 0, $dek.Length)
    }
}

function Unprotect-PcmBackupCopy {
    <#
    .SYNOPSIS
        Decrypts a .pcmenc AES-256-GCM snapshot backup copy into DestinationPath using either the primary wrapper or the independent recovery wrapper.
    .DESCRIPTION
        Verifies the GCM authentication tag over the raw header bytes and ciphertext before writing any plaintext byte to DestinationPath.
    #>
    [CmdletBinding(SupportsShouldProcess = $true)]
    param(
        [Parameter(Mandatory)][string]$Path,
        [Parameter(Mandatory)][string]$DestinationPath,
        [string]$KeyFile = '',
        [string]$RecoveryKeyFile = '',
        [string]$CertificateThumbprint = '',
        [string]$RecoveryCertificateThumbprint = '',
        [Security.Cryptography.X509Certificates.X509Certificate2]$Certificate = $null,
        [Security.Cryptography.X509Certificates.X509Certificate2]$RecoveryCertificate = $null
    )
    if (-not [IO.File]::Exists($Path)) { throw "Protected backup file not found: $Path" }
    $target = [IO.Path]::GetFullPath($DestinationPath)
    if (-not $PSCmdlet.ShouldProcess($target, 'Decrypt AES-256-GCM backup copy')) { return $null }
    $raw = [IO.File]::ReadAllBytes($Path)
    if ($raw.Length -lt 32) { throw "Protected backup file '$Path' is truncated or not a PCMENC1 file." }
    $magicText = [Text.Encoding]::ASCII.GetString($raw, 0, 8)
    if ($magicText -ne "PCMENC1`0") { throw "Protected backup file '$Path' does not start with the PCMENC1 header." }
    $lenBytes = [byte[]]@($raw[8], $raw[9], $raw[10], $raw[11])
    if ([BitConverter]::IsLittleEndian) { [Array]::Reverse($lenBytes) }
    $headerLen = [BitConverter]::ToUInt32($lenBytes, 0)
    if ($headerLen -lt 20 -or $headerLen -gt 65536 -or (12 + $headerLen + 16) -gt $raw.Length) {
        throw "Protected backup file '$Path' has an invalid header length."
    }
    $headerBytes = [byte[]]::new([int]$headerLen)
    [Array]::Copy($raw, 12, $headerBytes, 0, [int]$headerLen)
    $utf8 = New-Object Text.UTF8Encoding($false)
    $headerJson = $utf8.GetString($headerBytes)
    $header = $headerJson | ConvertFrom-PcmJson
    if ([int]$header.version -ne 1 -or -not (Test-PcmSameText ([string]$header.cipher) 'AES-256-GCM')) {
        throw "Unsupported protected backup version or cipher in '$Path'."
    }
    $wrappers = @($header.wrappers | ForEach-Object { $_ } | Where-Object { $null -ne $_ })
    if (-not $wrappers.Count) { throw "Protected backup file '$Path' contains no key wrappers." }
    $dek = $null
    $usedRole = ''
    $usedId = ''
    $candidates = @(
        @{ Role = 'primary'; KeyFile = $KeyFile; Thumbprint = $CertificateThumbprint; Cert = $Certificate }
        @{ Role = 'recovery'; KeyFile = $RecoveryKeyFile; Thumbprint = $RecoveryCertificateThumbprint; Cert = $RecoveryCertificate }
    )
    foreach ($wrapper in $wrappers) {
        foreach ($cand in $candidates) {
            $tryDek = ConvertFrom-PcmWrappedKey -Wrapper $wrapper -KeyFile $cand.KeyFile -CertificateThumbprint $cand.Thumbprint -Certificate $cand.Cert
            if ($null -ne $tryDek -and $tryDek.Length -eq 32) {
                $dek = $tryDek
                $usedRole = [string]$wrapper.role
                $usedId = [string]$wrapper.id
                break
            }
        }
        if ($null -ne $dek) { break }
    }
    if ($null -eq $dek) {
        $ids = (@($wrappers | ForEach-Object { '{0}:{1}' -f $_.role, $_.id }) -join ', ')
        throw ("Cannot unwrap data key for '{0}' (available wrappers: {1}): supply the primary or recovery key file or certificate." -f (Split-Path -Leaf $Path), $ids)
    }
    try {
        $nonce = [Convert]::FromBase64String([string]$header.nonce)
        $tagOffset = 12 + [int]$headerLen
        $tag = [byte[]]::new(16)
        [Array]::Copy($raw, $tagOffset, $tag, 0, 16)
        $cipherOffset = $tagOffset + 16
        $cipherLen = $raw.Length - $cipherOffset
        $cipher = [byte[]]::new($cipherLen)
        [Array]::Copy($raw, $cipherOffset, $cipher, 0, $cipherLen)
        $plain = [byte[]]::new($cipherLen)
        $aes = [Security.Cryptography.AesGcm]::new($dek, 16)
        try {
            $aes.Decrypt($nonce, $cipher, $tag, $plain, $headerBytes)
        } catch {
            throw ("Protected backup '{0}' failed AES-256-GCM authentication (file or header modified, or corrupted): {1}" -f (Split-Path -Leaf $Path), $_.Exception.Message)
        } finally { $aes.Dispose() }
        $folder = Split-Path -Parent $target
        if ($folder) { Initialize-PcmPrivateFolder -Path $folder }
        [IO.File]::WriteAllBytes($target, $plain)
        return [pscustomobject]@{
            Path = $target
            WrapperRole = $usedRole
            WrapperId = $usedId
            SourceName = [string]$header.sourceName
            SizeBytes = $plain.Length
        }
    } finally {
        [Array]::Clear($dek, 0, $dek.Length)
    }
}

function Get-PcmRestoreTestMarkerPath {
    <# Path of the last-restore-test marker beside the journal on the cloud admin server. #>
    [CmdletBinding()]
    [OutputType([string])]
    param([Parameter(Mandatory)][string]$JournalPath)
    $folder = Split-Path -Parent ([IO.Path]::GetFullPath($JournalPath))
    return (Join-Path $folder 'PraCloudMailbox-restore-test.txt')
}

function Write-PcmRestoreTestMarker {
    <# Records the last successful -TestRestore timestamp, file name, wrapper role and fingerprint. #>
    [CmdletBinding(SupportsShouldProcess = $true)]
    param(
        [Parameter(Mandatory)][string]$Path,
        [Parameter(Mandatory)][string]$FileName,
        [Parameter(Mandatory)][string]$WrapperRole,
        [Parameter(Mandatory)][string]$Fingerprint,
        [datetime]$Now = [datetime]::UtcNow
    )
    if (-not $PSCmdlet.ShouldProcess($Path, 'Record restore test result')) { return $null }
    $folder = Split-Path -Parent $Path
    if ($folder) { Initialize-PcmPrivateFolder -Path $folder }
    $utc = $Now.ToUniversalTime().ToString('o', [Globalization.CultureInfo]::InvariantCulture)
    $cleanName = ($FileName -replace '[\r\n\t]+', ' ').Trim()
    $line = (@('PCMRESTORE1', $utc, $cleanName, $WrapperRole, $Fingerprint.ToLowerInvariant()) -join "`t") + "`n"
    [IO.File]::WriteAllText($Path, $line, (New-Object Text.UTF8Encoding($false)))
    return [pscustomobject]@{ Path = $Path; TestedUtc = $Now.ToUniversalTime(); FileName = $cleanName; WrapperRole = $WrapperRole; Fingerprint = $Fingerprint.ToLowerInvariant() }
}

function Read-PcmRestoreTestMarker {
    <# Reads the last-restore-test marker; returns $null when absent or unreadable. #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path)
    if (-not [IO.File]::Exists($Path)) { return $null }
    try {
        $line = ([IO.File]::ReadAllText($Path, [Text.Encoding]::UTF8) -split '\r?\n' | Where-Object { $_ } | Select-Object -First 1)
        if (-not $line) { return $null }
        $parts = $line.Split("`t")
        if ($parts.Count -lt 5 -or -not (Test-PcmSameText $parts[0] 'PCMRESTORE1')) { return $null }
        $when = [datetime]::Parse($parts[1], [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::RoundtripKind).ToUniversalTime()
        return [pscustomobject]@{ TestedUtc = $when; FileName = $parts[2]; WrapperRole = $parts[3]; Fingerprint = $parts[4] }
    } catch { return $null }
}
#endregion

Export-ModuleMember -Function Import-PcmSqlite, Get-PcmSqliteEnvironmentWarning, Get-PcmStoreSchemaFinding, Open-PcmStore, Close-PcmStore, Invoke-PcmSql, New-PcmSnapshot, Set-PcmSnapshotStatus, Get-PcmPreviousSnapshot, Get-PcmSeenLedgerPath, Update-PcmSeenLedger, Get-PcmSnapshotChange,
    Add-PcmRow, Get-PcmSnapshot, Get-PcmSnapshotList, Read-PcmTable, Test-PcmTable, Find-PcmTargetGroup, Remove-PcmOldSnapshot, Get-PcmSnapshotDigest, Get-PcmSnapshotFingerprint, Format-PcmFingerprint, Test-PcmFingerprintMatch, Get-PcmSnapshotInUse, Backup-PcmStore, Get-PcmFileHash, Write-PcmHashFile, Remove-PcmHashFile, Read-PcmHashFile, Test-PcmSnapshotHash,
    Get-PcmCsvDelimiter,
    New-PcmBatch, Set-PcmBatch, Get-PcmBatch, Set-PcmBatchItem, Get-PcmBatchItem, Add-PcmBatchEvent, Set-PcmTenantChange, Get-PcmTenantChange, Add-PcmBatchRun, Get-PcmBatchHistory,
    New-PcmAuthKeyFile, Read-PcmAuthKey, Write-PcmAuthFile, Test-PcmAuthFile, Set-PcmBatchSeal, Test-PcmBatchSeal, Test-PcmBatchEventChain,
    Protect-PcmBackupCopy, Unprotect-PcmBackupCopy, Get-PcmRestoreTestMarkerPath, Read-PcmRestoreTestMarker, Write-PcmRestoreTestMarker

# SIG # Begin signature block
# MIImKwYJKoZIhvcNAQcCoIImHDCCJhgCAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCAPQmMaFX9/kBvK
# hbEgDlvJ3WZxNPO7mZjItntPZ2dpsqCCDW8wggZyMIIEWqADAgECAghkM1HTxzif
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
# wZislcdCZuS6MYIYEjCCGA4CAQEwgYwweDELMAkGA1UEBhMCVVMxDjAMBgNVBAgM
# BVRleGFzMRAwDgYDVQQHDAdIb3VzdG9uMREwDwYDVQQKDAhTU0wgQ29ycDE0MDIG
# A1UEAwwrU1NMLmNvbSBDb2RlIFNpZ25pbmcgSW50ZXJtZWRpYXRlIENBIFJTQSBS
# MQIQBof4ljXihJpmCqqt2mhAWzANBglghkgBZQMEAgEFAKCBhDAYBgorBgEEAYI3
# AgEMMQowCKACgAChAoAAMBkGCSqGSIb3DQEJAzEMBgorBgEEAYI3AgEEMBwGCisG
# AQQBgjcCAQsxDjAMBgorBgEEAYI3AgEVMC8GCSqGSIb3DQEJBDEiBCDNANaaMjd6
# ViWeGo197rPe9g8UmOR6dODHowfo0qr2QzANBgkqhkiG9w0BAQEFAASCAgAgHwyK
# Foxsf1SQLp+3k6pVq9MRGGCWp8S6/B3MQFvVjyH6cQ78EiLH4aGpeA8CCrgiwWLT
# ztiHIQ6WsOlFP6V0t2wavpT58xtLOflmrl1xADk2GHT873e4lOYqDVR3Q/W/fowk
# 64s/73vwjRRfuW6FxoEmTzP3aNH1uhAomHZNkwG46uyGGgtRQ17QigDmUVXyNzYg
# FfmffMgYlGmN5pXnH6xmHTWoPvld0Y6JRq0GQqneMsAl/5mwlj5+/0Ozug5B/mvV
# zNMTwrFmE+Z/+d3Zpa5CnPaT4ZWkf0LqP14mzLp0icWzLKZz4zOVHly3wKo6Ksub
# KqU19TzP+wx+vstSilsqTMcYs6PEHEwE6nmQqRWh8FCOPXounwTOWV8cNczubcEJ
# ab0b60QycXSFpwW6ymKZZJIJfvN9P4PazXkx1//ylBoc5F4py2xmsgmenBCRwz5v
# 2LywMcp7mTFiKuEWPCSQG1ogord3QeYmkntAp5HKO8JlnvJ2baMc7dGQDVHeSeU/
# 0FV6PjVT78UKZw6lYg3RWx7BEs7LLnvAVDvNJintbJ+2XMOVgKvDz7bVwadh0+SS
# OZAHdEpf06Q64tiv2zHUxOv5YhPst8y0MH1FmUCAyteiY6QzS0zfggC4N3ELuVfw
# t5ix4S4YBvU8WJJhVibd5k696KUFOU4BHiPVfqGCFM8wghTLBgorBgEEAYI3AwMB
# MYIUuzCCFLcGCSqGSIb3DQEHAqCCFKgwghSkAgEDMQ0wCwYJYIZIAWUDBAIBMIGJ
# BgsqhkiG9w0BCRABBKB6BHgwdgIBAQYMKwYBBAGCqTABAwYBMDEwDQYJYIZIAWUD
# BAIBBQAEIMCWqPdDNjZqdtG/snYnYJIQXq6WLP8XJ3Uu9cKgp0O4AghYxZYAzFhq
# 2BgPMjAyNjExMjkxOTE0MTJaMAMCAQECEAvaRpqsEZ2YWvAIZcDsrL+gghGnMIIE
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
# wzSPOzGCAlcwggJTAgEBMIGGMHIxCzAJBgNVBAYTAlVTMQ4wDAYDVQQIDAVUZXhh
# czEQMA4GA1UEBwwHSG91c3RvbjERMA8GA1UECgwIU1NMIENvcnAxLjAsBgNVBAMM
# JVNTTC5jb20gVGltZXN0YW1waW5nIElzc3VpbmcgUlNBIENBIDICEFRD+De9Wu4Y
# AYRyuFzajuMwCwYJYIZIAWUDBAIBoIIBYDAaBgkqhkiG9w0BCQMxDQYLKoZIhvcN
# AQkQAQQwHAYJKoZIhvcNAQkFMQ8XDTI2MTEyOTE5MTQxMlowKAYJKoZIhvcNAQk0
# MRswGTALBglghkgBZQMEAgGhCgYIKoZIzj0EAwIwLwYJKoZIhvcNAQkEMSIEILou
# 4gjXxHGrhxg2kb78Yh/W7PbfF+ewA/46KoGrPTS1MIHIBgsqhkiG9w0BCRACLzGB
# uDCBtTCBsjCBrwQgV0/qF6r6XnxqK5sIyZixc15FCzhzykTmokygkw5j87AwgYow
# dqR0MHIxCzAJBgNVBAYTAlVTMQ4wDAYDVQQIDAVUZXhhczEQMA4GA1UEBwwHSG91
# c3RvbjERMA8GA1UECgwIU1NMIENvcnAxLjAsBgNVBAMMJVNTTC5jb20gVGltZXN0
# YW1waW5nIElzc3VpbmcgUlNBIENBIDICEFRD+De9Wu4YAYRyuFzajuMwCgYIKoZI
# zj0EAwIESDBGAiEA5klMCegqIZ4uR0hTyHKWb2ZtQwiwPxoL+6azW4WP6SsCIQC/
# T6oW7XjTJh8kd4SZy2vaPjfPZ6dO/BK7Ynlg/nsoNA==
# SIG # End signature block
