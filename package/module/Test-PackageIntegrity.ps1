#Requires -Version 7.6
<#
.SYNOPSIS
    Verifies the authenticated PRA Cloud Mailbox package before any of its code runs.

.DESCRIPTION
    Invoked by Invoke-PraCloudMailbox.ps1, by every runtime module and by the package builder. It requires a valid, timestamped owner signature on this script, on PackageIntegrity.psd1
    and on every PowerShell file of the inventory, then compares the SHA256 of every inventory file (XAML,
    report template, sample CSV files, README, licence, guides and images) with the signed manifest. Missing,
    changed, unknown, duplicated or reparse-point files fail closed. There is no unsigned mode and no bypass.

    Not protected, by design: config\PraCloudMailbox.config.psd1, the credential file of the Entra Connect script and the
    operational CSV lists the administrator keeps in config\ (data that is edited, never executed), and the generated root
    folders data\, logs\ and reports\. A signature and a hash detect a change; they do not prevent the
    file system from being written.

.PARAMETER Root
    Package folder to verify (the folder that holds Invoke-PraCloudMailbox.ps1). This script must belong to
    that package's module folder.

.PARAMETER Distribution
    Also requires CHANGELOG.md, which the package builder copies from the repository root.
#>
[CmdletBinding()]
param([Parameter(Mandatory)][string]$Root, [switch]$Distribution)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$signer = '0F28E442889F17B5F4D251E8F96E7CC6E2C9C6D6'
$rootPath = [IO.Path]::GetFullPath($Root).TrimEnd('\')
$required = @(
    'Invoke-PraCloudMailbox.ps1'
    'PraCloudMailbox.psd1'
    'PraCloudMailbox.psm1'
    'module\PRA.Common.psm1'
    'module\PRA.Store.psm1'
    'module\PRA.Collect.psm1'
    'module\PRA.Cloud.psm1'
    'module\PRA.Gui.psm1'
    'module\PRA.Gui.Data.ps1'
    'module\PRA.Gui.Detect.ps1'
    'module\PRA.Gui.Process.ps1'
    'module\PRA.Gui.Run.ps1'
    'module\PRA.Gui.RunConfig.ps1'
    'module\PRA.Gui.View.ps1'
    'module\Test-PackageIntegrity.ps1'
    'module\PRA.Gui.xaml'
    'templates\Report.template.html'
    'templates\GlobalReport.template.html'
    'config\Targets.sample.csv'
    'config\EntraConnect.sample.ps1'
    'lib\sqlite\README.txt'
    'lib\sqlite\netstandard2.0\System.Data.SQLite.dll'
    'lib\sqlite\netstandard2.0\x64\e_sqlite3.dll'
    'README.md'
    'LICENSE'
    'THIRD-PARTY-NOTICES.md'
    'docs\PraCloudMailbox-Guide.html'
    'docs\PraCloudMailbox-Guide.md'
    'docs\PraCloudMailbox-UserGuide.html'
    'docs\PraCloudMailbox-UserGuide.md'
    'docs\images\cli-check-dark.png'
    'docs\images\cli-check-light.png'
    'docs\images\cli-convert-dark.png'
    'docs\images\cli-convert-group-dark.png'
    'docs\images\cli-convert-group-light.png'
    'docs\images\cli-convert-light.png'
    'docs\images\cli-follow-dark.png'
    'docs\images\cli-follow-light.png'
    'docs\images\cli-recover-dark.png'
    'docs\images\cli-recover-light.png'
    'docs\images\console-collect-next-dark.png'
    'docs\images\console-collect-next-light.png'
    'docs\images\console-collect-run-done-dark.png'
    'docs\images\console-collect-run-done-light.png'
    'docs\images\console-collect-setup-dark.png'
    'docs\images\console-collect-setup-light.png'
    'docs\images\console-collect-task-dark.png'
    'docs\images\console-collect-task-light.png'
    'docs\images\console-collect-verify-preview-dark.png'
    'docs\images\console-collect-verify-preview-light.png'
    'docs\images\console-next-check-blocked-dark.png'
    'docs\images\console-next-check-blocked-light.png'
    'docs\images\console-next-dark.png'
    'docs\images\console-next-failed-dark.png'
    'docs\images\console-next-failed-light.png'
    'docs\images\console-next-light.png'
    'docs\images\console-run-check-blocked-dark.png'
    'docs\images\console-run-check-blocked-light.png'
    'docs\images\console-run-dark.png'
    'docs\images\console-run-done-dark.png'
    'docs\images\console-run-done-light.png'
    'docs\images\console-run-failed-dark.png'
    'docs\images\console-run-failed-light.png'
    'docs\images\console-run-light.png'
    'docs\images\console-setup-dark.png'
    'docs\images\console-setup-light.png'
    'docs\images\console-setup-settings-dark.png'
    'docs\images\console-setup-settings-light.png'
    'docs\images\console-setup-signin-dark.png'
    'docs\images\console-setup-signin-light.png'
    'docs\images\console-task-check-dark.png'
    'docs\images\console-task-check-light.png'
    'docs\images\console-task-continue-dark.png'
    'docs\images\console-task-continue-light.png'
    'docs\images\console-task-convert-csv-dark.png'
    'docs\images\console-task-convert-csv-light.png'
    'docs\images\console-task-convert-group-dark.png'
    'docs\images\console-task-convert-group-light.png'
    'docs\images\console-task-convert-one-dark.png'
    'docs\images\console-task-convert-one-light.png'
    'docs\images\console-task-convert-ou-dark.png'
    'docs\images\console-task-convert-ou-light.png'
    'docs\images\console-task-rollback-dark.png'
    'docs\images\console-task-rollback-light.png'
    'docs\images\console-task-rollback-wave-dark.png'
    'docs\images\console-task-rollback-wave-light.png'
    'docs\images\console-verify-before-dark.png'
    'docs\images\console-verify-before-light.png'
    'docs\images\console-verify-confirmed-dark.png'
    'docs\images\console-verify-confirmed-light.png'
    'docs\images\console-verify-preview-dark.png'
    'docs\images\console-verify-preview-light.png'
    'docs\images\readme-banner-dark.png'
    'docs\images\readme-banner-light.png'
    'docs\images\readme-flows-dark.png'
    'docs\images\readme-flows-light.png'
    'docs\images\readme-how-it-works-dark.png'
    'docs\images\readme-how-it-works-light.png'
    'docs\images\readme-permissions-dark.png'
    'docs\images\readme-permissions-light.png'
    'docs\images\readme-principles-dark.png'
    'docs\images\readme-principles-light.png'
    'docs\images\readme-resources-dark.png'
    'docs\images\readme-resources-light.png'
    'docs\images\readme-states-dark.png'
    'docs\images\readme-states-light.png'
    'docs\images\report-check-dark.png'
    'docs\images\report-check-light.png'
    'docs\images\report-convert-dark.png'
    'docs\images\report-convert-light.png'
    'docs\images\report-global-dark.png'
    'docs\images\report-global-light.png'
)
# Copied from the repository root by the package builder: hashed, required only in a distribution.
$distributionOnly = @('CHANGELOG.md')
# Written or edited by the administrator; data, never executed. The operational lists are CSV files of config\.
$editableFiles = @('config\PraCloudMailbox.config.psd1', 'config\EntraConnect.cred.xml')
# Created at run time, never loaded as code: exact names, at the package root only.
$generatedFolders = @('data', 'logs', 'reports')
$inventory = @($required) + @($distributionOnly)
# Ordinal comparisons only: on .NET with ICU, -eq/-ceq/-in/-cin ignore zero-weight characters (U+0001, U+200B, ...), so "a" -ceq "a<U+0001>" is true.
# This verifier is fail-closed: every comparison of a manifest value, a path or a hash goes through these two helpers.
function Test-Ordinal([AllowNull()][string]$Left, [AllowNull()][string]$Right) { [string]::Equals($Left, $Right, [StringComparison]::Ordinal) }
function Test-OrdinalIn([AllowNull()][string]$Value, [string[]]$Set) {
    foreach ($item in $Set) { if ([string]::Equals($Value, $item, [StringComparison]::Ordinal)) { return $true } }
    return $false
}
function Test-OrdinalIgnoreCaseIn([AllowNull()][string]$Value, [string[]]$Set) {
    foreach ($item in $Set) { if ([string]::Equals($Value, $item, [StringComparison]::OrdinalIgnoreCase)) { return $true } }
    return $false
}
# A reparse point is judged by its tag, not by the attribute (the same text is in the bootstrap of every runtime file). Accepted: the cloud files of OneDrive
# (0x9000001A and its variants, that is the tag with the bits 0x0000F000 cleared), data deduplication 0x80000013 and WOF 0x80000017: they do not redirect. Refused: every tag
# with the name-surrogate bit 0x20000000 (symbolic links, junctions, mount points), every other tag, and a tag that cannot be read. The SHA256 of the signed manifest still
# detects any change of content. FindFirstFileW reads dwReserved0 from the directory entry without opening the item, so a cloud placeholder is not downloaded.
function Get-PathReparseTag {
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
function Test-ReparseTagAllowed([long]$Tag) {
    if ($Tag -band 0x20000000L) { return $false }
    return (($Tag -band 0xFFFF0FFFL) -eq 0x9000001AL) -or $Tag -eq 0x80000013L -or $Tag -eq 0x80000017L
}
function Get-RefusedReparseTag($Item) {
    if (-not ($Item.Attributes -band [IO.FileAttributes]::ReparsePoint)) { return $null }
    try { $tag = [long](Get-PathReparseTag $Item.FullName) } catch { return 'UNREADABLE' }
    if (Test-ReparseTagAllowed $tag) { return $null }
    return $tag.ToString('X8')
}
function Get-ReadFailureCode($Exception) {
    for ($depth = 0; $null -ne $Exception -and $depth -lt 8; $depth++) {
        if ($Exception -is [ComponentModel.Win32Exception]) { return [int]$Exception.NativeErrorCode }
        $hresult = [long]$Exception.HResult -band 0xFFFFFFFFL
        if (($hresult -shr 16) -eq 0x8007) { return [int]($hresult -band 0xFFFFL) }
        $Exception = $Exception.InnerException
    }
    return 0
}
function Get-PackageFileHash([string]$Path) {
    try { (Microsoft.PowerShell.Utility\Get-FileHash -LiteralPath $Path -Algorithm SHA256 -ErrorAction Stop).Hash }
    catch {
        # 362, 369, 386, 388, 389, 393, 398, 404 and 426 are the Windows errors of a cloud file that is not downloaded and cannot be downloaded now.
        if (Test-OrdinalIn ([string](Get-ReadFailureCode $_.Exception)) @('362', '369', '386', '388', '389', '393', '398', '404', '426')) {
            throw "Package integrity: this cloud file (OneDrive) is not downloaded and cannot be downloaded now: $Path. Reconnect this computer to the network so that the file can be downloaded, then start the tool again, or install the tool outside OneDrive."
        }
        throw
    }
}
function Assert-PlainPath([string]$Path, [bool]$Directory = $false) {
    if (-not (Microsoft.PowerShell.Management\Test-Path -LiteralPath $Path)) { throw "Package integrity: missing path: $Path" }
    $item = Microsoft.PowerShell.Management\Get-Item -LiteralPath $Path -Force -ErrorAction Stop
    $refused = Get-RefusedReparseTag $item
    if ($refused) { throw "Package integrity: reparse point that is not accepted (tag 0x$refused): $Path" }
    if ($item.PSIsContainer -ne $Directory) {
        throw "Package integrity: unsafe path or unexpected type: $Path"
    }
    $parent = [IO.Path]::GetDirectoryName([IO.Path]::GetFullPath($Path))
    while ($parent) {
        $ancestor = Microsoft.PowerShell.Management\Get-Item -LiteralPath $parent -Force -ErrorAction Stop
        $refused = Get-RefusedReparseTag $ancestor
        if ($refused) {
            throw "Package integrity: reparse-point ancestor that is not accepted (tag 0x$refused): $parent"
        }
        $parent = [IO.Path]::GetDirectoryName($parent)
    }
}
# The publisher is accepted on the pinned thumbprint when only the certificate chain of the signature cannot be built here (an isolated server: no root, no revocation list). The
# signature value, the signed digest of the text, the signer and the timestamp token are checked without the chain; the chain, evaluated at the time of the timestamp, may only report an
# untrusted root, a partial chain or an unknown revocation status. The timestamp token must verify, cover the signature value and lie within the validity of the signer certificate, which must also be valid now. A changed
# text, a changed signature value, another signer, text outside the signature block, a missing or invalid timestamp or any other chain error is refused.
function Test-ChainOnlySignature {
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
function Assert-OwnerSignature([string]$Path) {
    $signature = Microsoft.PowerShell.Security\Get-AuthenticodeSignature -LiteralPath $Path -ErrorAction Stop
    if (-not (Test-Ordinal ([string]$signature.Status) 'Valid') -or $null -eq $signature.SignerCertificate -or
        -not (Test-Ordinal ([string]$signature.SignerCertificate.Thumbprint) $signer) -or $null -eq $signature.TimeStamperCertificate) {
        if (-not (Test-ChainOnlySignature -Signature $signature -Path $Path -Thumbprint $signer)) { throw "Package integrity: expected trusted, timestamped owner signature: $Path" }
        if ($null -eq [AppDomain]::CurrentDomain.GetData('PRA.ChainOnlyWarned')) {
            [AppDomain]::CurrentDomain.SetData('PRA.ChainOnlyWarned', $true)
            Microsoft.PowerShell.Utility\Write-Warning 'Package integrity: the certificate chain of the publisher cannot be built on this computer (no trusted root certificate or no revocation list, as on an isolated server). The signature is valid, the publisher is the expected one, the file is intact and the signature is timestamped, so the package starts. Install the publisher root certificate on this computer to remove this warning.'
        }
    }
}
Assert-PlainPath $rootPath $true
if (-not [string]::Equals([IO.Path]::GetFullPath($PSCommandPath),
    [IO.Path]::Combine($rootPath, 'module', 'Test-PackageIntegrity.ps1'), [StringComparison]::OrdinalIgnoreCase)) {
    throw 'Package integrity: verifier must belong to this package root.'
}
Assert-PlainPath $PSCommandPath
Assert-OwnerSignature $PSCommandPath
$manifestPath = [IO.Path]::Combine($rootPath, 'PackageIntegrity.psd1')
Assert-PlainPath $manifestPath
Assert-OwnerSignature $manifestPath
# Authenticate the raw PSD1 before parsing its restricted data language.
$manifest = Microsoft.PowerShell.Utility\Import-PowerShellDataFile -LiteralPath $manifestPath -ErrorAction Stop
if ($manifest.Count -ne 4 -or -not $manifest.ContainsKey('SchemaVersion') -or
    -not $manifest.ContainsKey('Algorithm') -or -not $manifest.ContainsKey('SignerThumbprint') -or
    -not $manifest.ContainsKey('Files') -or $manifest.SchemaVersion -isnot [int] -or
    $manifest.SchemaVersion -ne 1 -or -not (Test-Ordinal $manifest.Algorithm 'SHA256') -or
    -not (Test-Ordinal $manifest.SignerThumbprint $signer) -or $manifest.Files -isnot [array] -or
    $manifest.Files.Count -ne $inventory.Count) {
    throw 'Package integrity: unsupported or incomplete manifest schema.'
}
$seen = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
foreach ($entry in $manifest.Files) {
    if ($entry -isnot [hashtable] -or $entry.Count -ne 2 -or
        -not $entry.ContainsKey('Path') -or -not $entry.ContainsKey('Sha256') -or
        $entry.Path -isnot [string] -or $entry.Sha256 -isnot [string] -or
        -not (Test-OrdinalIn $entry.Path $inventory) -or $entry.Sha256 -cnotmatch '^[0-9A-F]{64}\z' -or
        -not $seen.Add($entry.Path)) {
        throw 'Package integrity: invalid, duplicate or unapproved inventory path/hash.'
    }
    $path = [IO.Path]::Combine($rootPath, $entry.Path)
    if ((Test-OrdinalIn $entry.Path $distributionOnly) -and -not $Distribution -and
        -not (Microsoft.PowerShell.Management\Test-Path -LiteralPath $path)) { continue }
    Assert-PlainPath $path
    $hash = Get-PackageFileHash $path
    if (-not (Test-Ordinal $hash $entry.Sha256)) { throw "Package integrity: SHA256 mismatch: $($entry.Path)" }
    if ($entry.Path -cmatch '\.ps(m1|d1|1)$') { Assert-OwnerSignature $path }
}
foreach ($path in $inventory) {
    if (-not $seen.Contains($path)) { throw "Package integrity: missing inventory path: $path" }
}
$queue = [Collections.Generic.Queue[string]]::new()
$queue.Enqueue($rootPath)
while ($queue.Count) {
    $directory = $queue.Dequeue()
    foreach ($item in Microsoft.PowerShell.Management\Get-ChildItem -LiteralPath $directory -Force -ErrorAction Stop) {
        $relative = $item.FullName.Substring($rootPath.Length + 1)
        if ((Test-Ordinal $directory $rootPath) -and $item.PSIsContainer -and (Test-OrdinalIgnoreCaseIn $item.Name $generatedFolders)) { continue }
        $refused = Get-RefusedReparseTag $item
        if ($refused) {
            throw "Package integrity: protected reparse point that is not accepted (tag 0x$refused): $relative"
        }
        if ($item.PSIsContainer) { $queue.Enqueue($item.FullName); continue }
        if (Test-OrdinalIn $relative $editableFiles) { continue }
        if (Test-Ordinal $relative 'PackageIntegrity.psd1') { continue }
        if ((Test-Ordinal $directory ([IO.Path]::Combine($rootPath, 'config'))) -and [string]::Equals($item.Extension, '.csv', [StringComparison]::OrdinalIgnoreCase) -and
            -not (Test-OrdinalIn $relative $inventory)) { continue }
        if (-not (Test-OrdinalIn $relative $inventory)) { throw "Package integrity: unexpected stable file: $relative" }
    }
}
