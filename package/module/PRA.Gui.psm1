<#
.SYNOPSIS
    PRA Cloud Mailbox - the guided console (Invoke-PraCloudMailbox.ps1 -Gui).

.DESCRIPTION
    Five pages: Setup (what this computer can do, run settings), Task (what to do, on which objects), Verify (a preview that must run first, then a typed
    confirmation), Run (the steps of the engine, object by object) and Next steps (what to do now, the command line, the batch ID).

    The console never changes anything itself: every run starts Invoke-PraCloudMailbox.ps1 in a child PowerShell 7.6 or later with its own console, exactly as on the
    command line, with the same log, transcript, journal and report. The window follows the run through a file of
    events (PRA_EVENT_FILE, one JSON object per line), asks for a stop with PRA_STOP_FILE (no new object is started, the run ends normally and can be continued) and
    answers the questions of the run (Entra Connect Manual mode) in the answer file of the event. What the operator changes on the Setup page is for that run only: the
    configuration file is never written (a generated copy is passed with -ConfigPath, the original with -BaseConfigPath).

    Runs in PowerShell 7.6 or later with the native Fluent theme of Windows 11 (light or dark). The layout is in PRA.Gui.xaml; the helpers are in PRA.Gui.*.ps1 (data, detection, process, run configuration, views, run).

.NOTES
    Author  : Nicolas Fabert
    Version : 2.4.2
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
$script:Gui = $null
$script:GuiModuleRoot = $PSScriptRoot
. (Join-Path $PSScriptRoot 'PRA.Gui.Data.ps1')
. (Join-Path $PSScriptRoot 'PRA.Gui.Process.ps1')
. (Join-Path $PSScriptRoot 'PRA.Gui.RunConfig.ps1')
. (Join-Path $PSScriptRoot 'PRA.Gui.Detect.ps1')

# The text boxes, choices and tick boxes of the console, by key (the controls are F_<key>, S_<key>_<choice> and C_<key>_<choice>).
$script:GuiTextFields = @('Env', 'Tenant', 'Org', 'AppId', 'Thumb', 'Upn', 'Store', 'SnapId', 'ExpConfig', 'Identity', 'Ou', 'Group', 'Csv', 'Parallel', 'KeepFree', 'WaveSize')
$script:GuiChoices = [ordered]@{
    Scope = @('All', 'UsersOnly', 'SharedOnly'); Snap = @('Latest', 'Specific'); Signin = @('Certificate', 'Interactive')
    Source = @('Single', 'All', 'Ou', 'Group', 'Csv'); Wave = @('Whole', 'Wave'); Expect = @('Provisioned', 'Deprovisioned', 'Retained')
}
# The settings that can differ from the configuration file for one run (what the task asks, Source, Identity, Ou, Group, Csv, Wave, Expect, belongs to the task, not to the settings).
$script:GuiSettingKeys = @('Env', 'Scope', 'Snap', 'SnapId', 'ExpConfig', 'Store', 'Signin', 'Tenant', 'Org', 'AppId', 'Thumb', 'Upn', 'Parallel', 'KeepFree', 'WaveSize')
# The whole-number settings, with their range (WaveSize may also be empty: the same as Parallel).
$script:GuiNumberRange = @{ Parallel = @(1, 1000); KeepFree = @(0, 100000); WaveSize = @(1, 1000) }
$script:GuiSettingLabel = [ordered]@{ Env = 'Environment'; Scope = 'Scope'; Snap = 'Snapshot'; SnapId = 'Snapshot'; ExpConfig = 'Configuration file'; Store = 'Snapshot file'; Signin = 'Sign-in'; Tenant = 'Tenant ID'; Org = 'Organization'; AppId = 'Application ID'; Thumb = 'Certificate'; Upn = 'Administrator'; Parallel = 'Temporary licences'; KeepFree = 'Licences kept free'; WaveSize = 'Wave size' }
$script:GuiActionTitle = @{ Collect = 'Collect a snapshot'; Convert = 'Move mailboxes to Exchange Online'; Recover = 'Roll back a conversion'; Check = 'Check'; Schedule = 'Schedule the daily Collect' }
$script:GuiActionWord = @{ Collect = 'COLLECT'; Convert = 'CONVERT'; Recover = 'RECOVER' }
$script:GuiScopeText = @{ All = 'All'; UsersOnly = 'Users only'; SharedOnly = 'Shared only' }

#region Rows, theme
# The rows shown by the window are ExpandoObject instances: they notify WPF whenever a value is set, so a step, an object or a light changes on screen at once.
function New-PcmGuiRow {
    param([hashtable]$Data)
    $row = [Dynamic.ExpandoObject]::new()
    foreach ($key in $Data.Keys) { $row.$key = $Data[$key] }
    return , $row
}

function Set-PcmGuiRow {
    param($Row, [hashtable]$Data)
    foreach ($key in $Data.Keys) { $Row.$key = $Data[$key] }
}

function Test-PcmGuiDarkMode {
    <# Windows shows the applications in dark mode (AppsUseLightTheme = 0); light when the setting is missing. #>
    $personalize = Get-ItemProperty -LiteralPath 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Themes\Personalize' -ErrorAction SilentlyContinue
    if (-not $personalize -or -not $personalize.PSObject.Properties['AppsUseLightTheme']) { return $false }
    return [string]$personalize.AppsUseLightTheme -eq '0'
}

function Initialize-PcmGuiTheme {
    <#
        Loads WPF and applies the native Fluent theme (.NET 9 and later, PowerShell 7.6+), light or dark as Windows (System) or as chosen (Light, Dark). Returns Dark and the application.
    #>
    param([ValidateSet('System', 'Light', 'Dark')][string]$Theme = 'System')
    Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase, System.Xaml
    $app = [Windows.Application]::Current
    if (-not $app) {
        $app = [Windows.Application]::new()
        $app.ShutdownMode = [Windows.ShutdownMode]::OnExplicitShutdown
    }
    $property = [Windows.Application].GetProperty('ThemeMode')
    if (-not $property) { throw 'The console needs PowerShell 7.6 or later (.NET 9, which brings the Fluent theme of Windows). Open it with pwsh.exe 7.6 or later.' }
    $dark = [string]::Equals($Theme, 'Dark', [StringComparison]::OrdinalIgnoreCase)
    if ([string]::Equals($Theme, 'System', [StringComparison]::OrdinalIgnoreCase)) { $dark = Test-PcmGuiDarkMode }
    # Light or Dark, never System: without the setting (Windows Server) WPF would pick dark while the window is light.
    $mode = [Activator]::CreateInstance($property.PropertyType, [object[]]@($(if ($dark) { 'Dark' } else { 'Light' })))
    $property.SetValue($app, $mode, $null)
    return [pscustomobject]@{ Dark = $dark; Application = $app }
}

function Set-PcmGuiTheme {
    <#
        The colours of the console: the brand and the status colours, and the surface, card and text colours that the Fluent theme does not define. Two palettes, light and dark.
    #>
    param([Parameter(Mandatory)]$Window, [Parameter(Mandatory)]$Theme)
    $colors = @{
        PraBrand = @('#B11F4B', '#FD8EA1'); PraBrandText = @('#B11F4B', '#FD8EA1'); PraOnBrand = @('#FFFFFF', '#1B1B1B'); PraAccentSoft = @('#14B11F4B', '#33FD8EA1')
        PraCritical = @('#DC2626', '#F87171'); PraSuccess = @('#16A34A', '#4ADE80'); PraCaution = @('#B45309', '#FBBF24')
        PraInfoBg = @('#F0EEEA', '#2E2E2E'); PraSuccessBg = @('#EAF7EE', '#334ADE80'); PraCautionBg = @('#FFF7E8', '#33FBBF24'); PraCriticalBg = @('#FDECEC', '#33F87171')
        PraTrack = @('#E6E3DE', '#4A4A4A')
        AccentFillColorDefaultBrush = @('#B11F4B', '#FD8EA1'); AccentFillColorSecondaryBrush = @('#E6B11F4B', '#E6FD8EA1'); AccentFillColorTertiaryBrush = @('#CCB11F4B', '#CCFD8EA1')
        # The main buttons keep the brand colour, opaque, in every state: a little darker under the mouse and pressed in the light theme, a little lighter and then dimmer in the dark theme.
        # The text is the colour on the brand in every state but disabled (the disabled keys keep the values of the native theme).
        AccentButtonBackground = @('#B11F4B', '#FD8EA1'); AccentButtonBackgroundPointerOver = @('#9C1A41', '#FFA3B3'); AccentButtonBackgroundPressed = @('#82153A', '#E57A8E')
        AccentButtonBorderBrush = @('#B11F4B', '#FD8EA1'); AccentButtonBorderBrushPointerOver = @('#9C1A41', '#FFA3B3'); AccentButtonBorderBrushPressed = @('#82153A', '#E57A8E')
        AccentButtonForeground = @('#FFFFFF', '#1B1B1B'); AccentButtonForegroundPointerOver = @('#FFFFFF', '#1B1B1B'); AccentButtonForegroundPressed = @('#FFFFFF', '#1B1B1B')
    }
    $surface = @{
        ApplicationBackgroundBrush = @('#F7F4EF', '#202020'); CardBackgroundFillColorDefaultBrush = @('#FFFFFF', '#2B2B2B'); CardStrokeColorDefaultBrush = @('#DEDEDE', '#3D3D3D')
        ControlFillColorDefaultBrush = @('#FFFFFF', '#2D2D2D'); ControlFillColorSecondaryBrush = @('#F5F5F5', '#363636'); DividerStrokeColorDefaultBrush = @('#DEDEDE', '#3D3D3D')
        LayerFillColorDefaultBrush = @('#FCFBF8', '#262626'); TextFillColorPrimaryBrush = @('#242424', '#FFFFFF'); TextFillColorSecondaryBrush = @('#5C5C5C', '#C5C5C5')
        TextFillColorTertiaryBrush = @('#8A8A8A', '#9A9A9A')
    }
    $index = [int][bool]$Theme.Dark
    foreach ($key in $colors.Keys) {
        $brush = [Windows.Media.SolidColorBrush]::new([Windows.Media.ColorConverter]::ConvertFromString($colors[$key][$index]))
        $brush.Freeze(); $Window.Resources[$key] = $brush
    }
    foreach ($key in $surface.Keys) {
        if ($null -ne $Window.TryFindResource($key)) { continue }
        $brush = [Windows.Media.SolidColorBrush]::new([Windows.Media.ColorConverter]::ConvertFromString($surface[$key][$index]))
        $brush.Freeze(); $Window.Resources[$key] = $brush
    }
}

function Get-PcmGuiBrush {
    <# The brush of a resource key in the window ($null before the window exists). #>
    param([string]$Key)
    if ($script:Gui -and $script:Gui.Form) { return $script:Gui.Form.TryFindResource($Key) }
    return $null
}

function Set-PcmGuiPill {
    <# Colours a pill (border and text) for a level: Ok, Warn, Fail, Brand or neutral. #>
    param($Border, $Text, [string]$Level)
    $pair = switch ($Level) {
        'Ok' { 'PraSuccessBg', 'PraSuccess' } 'Warn' { 'PraCautionBg', 'PraCaution' } 'Fail' { 'PraCriticalBg', 'PraCritical' }
        'Brand' { 'PraAccentSoft', 'PraBrandText' } default { 'PraInfoBg', 'TextFillColorSecondaryBrush' }
    }
    $Border.SetResourceReference([Windows.Controls.Border]::BackgroundProperty, $pair[0])
    $Text.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, $pair[1])
}

function Set-PcmGuiLevelColor {
    <# The colour of a text for a level (Ok, Warn, Fail or neutral). #>
    param($Text, [string]$Level)
    $key = switch ($Level) { 'Ok' { 'PraSuccess' } 'Warn' { 'PraCaution' } 'Fail' { 'PraCritical' } default { 'TextFillColorSecondaryBrush' } }
    $Text.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, $key)
}

function Get-PcmGuiVisibility {
    param([bool]$Visible)
    if ($Visible) { return 'Visible' }
    return 'Collapsed'
}
#endregion

#region Run settings: fields, defaults, overrides
function Get-PcmGuiField {
    param([string]$Key)
    $c = $script:Gui.Controls
    if ($script:GuiChoices.Contains($Key)) {
        foreach ($value in $script:GuiChoices[$Key]) {
            $radio = $c[('S_{0}_{1}' -f $Key, $value)]
            if ($radio -and $radio.IsChecked) { return [string]$value }
        }
        return [string]$script:GuiChoices[$Key][0]
    }
    if ($Key -eq 'Once') { return [bool]$c.F_Once.IsChecked }
    return ([string]$c[('F_' + $Key)].Text).Trim()
}

function Set-PcmGuiField {
    param([string]$Key, $Value)
    $g = $script:Gui; $c = $g.Controls
    $g.Updating++
    try {
        if ($script:GuiChoices.Contains($Key)) {
            foreach ($choice in $script:GuiChoices[$Key]) {
                $radio = $c[('S_{0}_{1}' -f $Key, $choice)]
                if ($radio) { $radio.IsChecked = (Test-PcmGuiOrdinal $choice $Value) }
                $mirror = $c[('C_{0}_{1}' -f $Key, $choice)]
                if ($mirror) { $mirror.IsChecked = (Test-PcmGuiOrdinal $choice $Value) }
            }
        }
        elseif ($Key -eq 'Once') { $c.F_Once.IsChecked = [bool]$Value }
        else { $c[('F_' + $Key)].Text = [string]$Value }
    } finally { $g.Updating-- }
}

function Set-PcmGuiDefault {
    <# The default of every run setting is the value of the configuration file: what the file says is what the run does unless the operator changes it. #>
    $g = $script:Gui
    $config = $g.State.Config
    if (-not $config) { $g.Defaults = @{ Env = ''; Scope = 'All'; Snap = 'Latest'; SnapId = ''; ExpConfig = ''; Store = ''; Signin = 'Certificate'; Tenant = ''; Org = ''; AppId = ''; Thumb = ''; Upn = ''; Parallel = '100'; KeepFree = '0'; WaveSize = '' }; return }
    $shared = $config.Licensing.Shared
    $keepFree = [string](Get-PcmGuiValue $shared 'KeepFree' 0)
    $waveSize = [string](Get-PcmGuiValue (Get-PcmGuiValue $config 'Recover' @{}) 'WaveSize' 0)
    $g.Defaults = @{
        Env = [string]$config.Environment; Scope = 'All'; Snap = 'Latest'; SnapId = ''; ExpConfig = ''; Store = [string]$config.Store.Path
        Signin = [string]$config.Cloud.SignIn; Tenant = [string]$config.Cloud.TenantId; Org = [string]$config.Cloud.Organization
        AppId = [string]$config.Cloud.AppId; Thumb = [string]$config.Cloud.CertificateThumbprint; Upn = [string]$config.Cloud.UserPrincipalName
        Parallel = [string]$shared.Parallel; KeepFree = $keepFree; WaveSize = $(if ($waveSize -eq '0') { '' } else { $waveSize })
    }
}

function Reset-PcmGuiField {
    param([string]$Key)
    Set-PcmGuiField $Key $script:Gui.Defaults[$Key]
    if ($Key -eq 'Snap') { Set-PcmGuiField 'SnapId' '' }
}

function Test-PcmGuiSettingUsed {
    <# Is a run setting meaningful here? The certificate fields only with the certificate sign-in, the administrator only with the interactive sign-in, the snapshot number only when a snapshot is chosen, the wave size only for Recover. #>
    param([string]$Key)
    $g = $script:Gui
    $signin = Get-PcmGuiField 'Signin'
    switch ($Key) {
        { $_ -in @('AppId', 'Thumb') } { return (Test-PcmGuiOrdinal $signin 'Certificate') }
        'Upn' { return (Test-PcmGuiOrdinal $signin 'Interactive') }
        'SnapId' { return (Test-PcmGuiOrdinal (Get-PcmGuiField 'Snap') 'Specific') }
        'WaveSize' { return $g.Action -eq 'Recover' }
        default { return $true }
    }
}

function ConvertTo-PcmGuiWholeNumber {
    <# A whole number typed with spaces around it (' 40 ') as a number; $null for anything else (empty, a decimal, '4 0', a sign). #>
    param([AllowNull()][AllowEmptyString()][string]$Text)
    $value = ([string]$Text).Trim()
    $number = 0
    if ($value -match '^\d{1,9}$' -and [int]::TryParse($value, [ref]$number)) { return $number }
    return $null
}

function Test-PcmGuiModified {
    param([string]$Key)
    $g = $script:Gui
    if (-not $g.Defaults) { return $false }
    if ($Key -eq 'SnapId') { return (Test-PcmGuiSettingUsed 'SnapId') -and -not (Test-PcmGuiOrdinal (Get-PcmGuiField 'SnapId') $g.Defaults.SnapId) }
    if ($Key -eq 'Store') { return -not (Test-PcmGuiOrdinal (Get-PcmGuiField 'Store') $g.Defaults.Store) -and [bool](Get-PcmGuiField 'Store') }
    if ($script:GuiNumberRange.ContainsKey($Key)) {
        $now = ConvertTo-PcmGuiWholeNumber (Get-PcmGuiField $Key); $was = ConvertTo-PcmGuiWholeNumber $g.Defaults[$Key]
        if ($null -ne $now -and $null -ne $was) { return $now -ne $was }
        return -not (Test-PcmGuiOrdinal (Get-PcmGuiField $Key) $g.Defaults[$Key])
    }
    return -not (Test-PcmGuiOrdinal (Get-PcmGuiField $Key) $g.Defaults[$Key])
}

function Get-PcmGuiChangedSetting {
    <# The labels of the run settings that differ from the configuration file and matter here (one per setting). #>
    $names = [Collections.Generic.List[string]]::new()
    foreach ($key in $script:GuiSettingKeys) {
        if ($key -eq 'SnapId') { continue }
        if (-not (Test-PcmGuiSettingUsed $key) -and $key -ne 'Env' -and $key -ne 'Scope' -and $key -ne 'ExpConfig') { continue }
        if (Test-PcmGuiModified $key) { $names.Add([string]$script:GuiSettingLabel[$key]) }
    }
    if ((Test-PcmGuiModified 'SnapId') -and -not $names.Contains('Snapshot')) { $names.Add('Snapshot') }
    return $names.ToArray()
}

function Get-PcmGuiOverride {
    <# The configuration settings the operator changed for this run, nested like the configuration (empty when nothing differs from the file). #>
    $override = @{}; $cloud = @{}
    if (Test-PcmGuiModified 'Env') { $override.Environment = Get-PcmGuiField 'Env' }
    if (Test-PcmGuiModified 'Store') { $override.Store = @{ Path = (Get-PcmGuiField 'Store') } }
    if (Test-PcmGuiSettingUsed 'Signin') {
        foreach ($pair in @(@('Signin', 'SignIn'), @('Tenant', 'TenantId'), @('Org', 'Organization'))) {
            if (Test-PcmGuiModified $pair[0]) { $cloud[$pair[1]] = Get-PcmGuiField $pair[0] }
        }
        foreach ($pair in @(@('AppId', 'AppId'), @('Thumb', 'CertificateThumbprint'), @('Upn', 'UserPrincipalName'))) {
            if ((Test-PcmGuiSettingUsed $pair[0]) -and (Test-PcmGuiModified $pair[0])) { $cloud[$pair[1]] = Get-PcmGuiField $pair[0] }
        }
    }
    if ($cloud.Count) { $override.Cloud = $cloud }
    $shared = @{}
    foreach ($key in @('Parallel', 'KeepFree')) { if ((Test-PcmGuiSettingUsed $key) -and (Test-PcmGuiModified $key)) { $shared[$key] = [int](ConvertTo-PcmGuiWholeNumber (Get-PcmGuiField $key)) } }
    if ($shared.Count) { $override.Licensing = @{ Shared = $shared } }
    if ((Test-PcmGuiSettingUsed 'WaveSize') -and (Test-PcmGuiModified 'WaveSize')) { $override.Recover = @{ WaveSize = [int](ConvertTo-PcmGuiWholeNumber (Get-PcmGuiField 'WaveSize')) } }
    return $override
}

function Get-PcmGuiSettingsProblem {
    <# Cheap checks of what the operator typed; the engine validates the whole configuration again. #>
    $g = $script:Gui
    if (-not $g.State.Config) { return '' }
    if ((Get-PcmGuiField 'Env') -notmatch '^[A-Za-z0-9_.-]{1,64}$') { return 'Environment: 1 to 64 letters, digits, dot, dash or underscore.' }
    if ((Test-PcmGuiSettingUsed 'SnapId')) {
        $id = [long]0
        if (-not [long]::TryParse((Get-PcmGuiField 'SnapId'), [ref]$id) -or $id -lt 1) { return 'Snapshot: type the number of the snapshot (1 or more).' }
    }
    $tenant = Get-PcmGuiField 'Tenant'
    $guid = [guid]::Empty
    if ((Test-PcmGuiSettingUsed 'Tenant') -and $tenant -and -not [guid]::TryParse($tenant, [ref]$guid)) { return 'Tenant ID: a GUID (00000000-0000-0000-0000-000000000000).' }
    foreach ($key in @('Parallel', 'KeepFree', 'WaveSize')) {
        if (-not (Test-PcmGuiSettingUsed $key)) { continue }
        $text = Get-PcmGuiField $key
        if ($key -eq 'WaveSize' -and -not $text) { continue }
        $range = $script:GuiNumberRange[$key]; $number = ConvertTo-PcmGuiWholeNumber $text
        if ($null -eq $number -or $number -lt $range[0] -or $number -gt $range[1]) { return ('{0}: a whole number from {1} to {2}.' -f $script:GuiSettingLabel[$key], $range[0], $range[1]) }
    }
    $organization = Get-PcmGuiField 'Org'
    if ((Test-PcmGuiSettingUsed 'Org') -and $organization -and $organization -notmatch '^[A-Za-z0-9.-]+\.[A-Za-z]{2,}$') { return 'Organization: tenant.onmicrosoft.com.' }
    return ''
}

function Get-PcmGuiCloudProblem {
    <# What a cloud action still needs from the settings (empty when nothing). #>
    if ((Test-PcmGuiOrdinal (Get-PcmGuiField 'Signin') 'Certificate')) {
        if (-not (Get-PcmGuiField 'AppId') -or -not (Get-PcmGuiField 'Thumb')) { return 'The certificate sign-in needs the application ID and the certificate thumbprint (Setup, Change).' }
        if (-not (Get-PcmGuiField 'Tenant') -or -not (Get-PcmGuiField 'Org')) { return 'The certificate sign-in needs the Tenant ID and the Organization (Setup, Change).' }
    } elseif (-not (Get-PcmGuiField 'Tenant')) { return 'The interactive sign-in needs the Tenant ID (Setup, Change).' }
    return ''
}
#endregion

#region Detection: lights, Microsoft 365, role
function Invoke-PcmGuiDetection {
    <# Runs the detection (the real one by default) with the settings of the window, and shows the lights. -Refresh looks at the installed modules again. #>
    param([switch]$Refresh)
    $g = $script:Gui
    $config = $g.State.Config
    $request = @{ SignIn = (Get-PcmGuiField 'Signin'); Thumbprint = (Get-PcmGuiField 'Thumb'); AppId = (Get-PcmGuiField 'AppId'); Tenant = (Get-PcmGuiField 'Tenant') }
    if ($config) {
        $request.MinExoVersion = [string]$config.Exo.MinModuleVersion
        $wamSetting = Get-PcmValue $config.Exo 'DisableWAM' $false
        $request.DisableWam = ($wamSetting -is [bool]) -and $wamSetting
        $request.DisableWamInvalid = ($wamSetting -isnot [bool])
        $request.UseSubprocess = ((Get-PcmValue $config.Exo 'UseSubprocess' $false) -eq $true)
        $request.AcceptedModuleHash = [string[]]@(Get-PcmAcceptedModuleHash -Config $config)
        $request.ExchangeServer = [string]$config.Exchange.Server
        $request.Snapshot = Get-PcmGuiSnapshotInfo -State $g.State
        $request.Journal = [pscustomobject]@{ Path = [string]$config.Store.JournalPath; Exists = [bool]$g.State.JournalExists; Batches = @($g.State.Batches).Count; Error = [string]$g.State.JournalError }
        $request.AcceptedHostTopology = [bool](Get-PcmValue (Get-PcmValue $config 'Security' @{}) 'AcceptedHostTopology' $false)
        $request.Protection = @{ Config = $config; Root = [string]$g.State.Root }
    }
    if ($Refresh) { $request.Refresh = $true; Stop-PcmGuiProbe }
    $g.Detect = & $g.Probe $request
    $g.Controls.RecheckNote.Text = 'Checked at ' + [datetime]::Now.ToString('HH:mm', [Globalization.CultureInfo]::InvariantCulture)
    Add-PcmGuiProbeLight
    $g.LightRows.Clear()
    foreach ($light in @($g.Detect.Lights)) { $g.LightRows.Add((New-PcmGuiRow @{ Name = [string]$light.Name; Status = [string]$light.Status; Detail = [string]$light.Detail })) }
}

function Get-PcmGuiNetworkState {
    <# The state of the Microsoft 365 test: '' (not tested), Checking, Ok, Partial or Fail. #>
    $g = $script:Gui
    if ($g.NetJob) { return 'Checking' }
    if ($g.NetResult) { return [string]$g.NetResult.State }
    return ''
}

function Get-PcmGuiExchangeState {
    <# The state of the Exchange test: '' (not tested), Checking, Ok or Fail. #>
    $g = $script:Gui
    if ($g.ExchJob) { return 'Checking' }
    if ($g.ExchResult) { return $(if ($g.ExchResult.Ok) { 'Ok' } else { 'Fail' }) }
    return ''
}

function Test-PcmGuiNetworkDown {
    return (Test-PcmGuiOrdinalIn (Get-PcmGuiNetworkState) @('Fail', 'Partial'))
}

function Stop-PcmGuiProbe {
    $g = $script:Gui
    $g.NetJob = $null; $g.NetResult = $null; $g.ExchJob = $null; $g.ExchResult = $null
}

function Start-PcmGuiNetworkCheck {
    <# Sends the requests and returns at once; Complete-PcmGuiNetworkCheck (window timer) reads the answers. #>
    $g = $script:Gui
    $g.NetResult = $null
    $targets = @(foreach ($name in $script:GuiM365Hosts) {
            $task = $null; $failure = ''
            try { $task = & $g.NetProbe $name $g.NetSeconds } catch { $failure = $_.Exception.Message }
            [pscustomobject]@{ Host = $name; Task = $task; Failure = $failure }
        })
    $g.NetJob = @{ Targets = $targets; Clock = [Diagnostics.Stopwatch]::StartNew() }
    $g.Timer.Start()
}

function Start-PcmGuiExchangeCheck {
    <# Opens (and closes) a remote session to Exchange.Server in the background and returns at once; Complete-PcmGuiExchangeCheck (window timer) reads the answer. #>
    $g = $script:Gui
    $g.ExchResult = $null
    $server = [string]$g.Detect.ExchangeServer
    $task = $null; $failure = ''
    try { $task = & $g.ExchProbe $server $g.ExchSeconds } catch { $failure = $_.Exception.Message }
    $g.ExchJob = @{ Target = [pscustomobject]@{ Host = $server; Task = $task; Failure = $failure }; Clock = [Diagnostics.Stopwatch]::StartNew() }
    $g.Timer.Start()
}

function Complete-PcmGuiNetworkCheck {
    <# Called by the window timer: does nothing until both answers are in or the time is up. #>
    $g = $script:Gui; $job = $g.NetJob
    if (-not $job) { return }
    $expired = $job.Clock.Elapsed.TotalSeconds -ge $g.NetSeconds
    $waiting = @($job.Targets | Where-Object { $_.Task -and -not $_.Task.IsCompleted })
    if ($waiting.Count -and -not $expired) { return }
    $answers = @(ConvertTo-PcmGuiNetworkAnswer -Targets $job.Targets -Seconds $g.NetSeconds)
    $g.NetJob = $null
    $g.NetResult = [pscustomobject]@{ State = (Get-PcmGuiNetworkVerdict $answers); Answers = $answers }
    Sync-PcmGuiTimer
    $text = @($answers | ForEach-Object { if ($_.Ok) { '{0}: reachable' -f $_.Host } else { '{0}: not reachable ({1})' -f $_.Host, $_.Why } }) -join '; '
    Add-PcmGuiLine ('Microsoft 365 check from this computer. ' + $text) $(if ($g.NetResult.State -eq 'Ok') { 'Info' } else { 'Warn' })
    if (-not $g.Run) { Reset-PcmGuiPreview }
    Invoke-PcmGuiDetection
    Update-PcmGuiView
}

function Complete-PcmGuiExchangeCheck {
    <# Called by the window timer: does nothing until the answer is in or the time is up. #>
    $g = $script:Gui; $job = $g.ExchJob
    if (-not $job) { return }
    $expired = $job.Clock.Elapsed.TotalSeconds -ge $g.ExchSeconds
    if ($job.Target.Task -and -not $job.Target.Task.IsCompleted -and -not $expired) { return }
    $answer = ConvertTo-PcmGuiExchangeAnswer -Target $job.Target -Seconds $g.ExchSeconds
    $g.ExchJob = $null
    $g.ExchResult = $answer
    Sync-PcmGuiTimer
    Add-PcmGuiLine ('Exchange check from this computer. ' + $(if ($answer.Ok) { '{0}: a remote session opens.' -f $answer.Host } else { '{0}: no remote session ({1}).' -f $answer.Host, $answer.Why })) $(if ($answer.Ok) { 'Info' } else { 'Warn' })
    if (-not $g.Run) { Reset-PcmGuiPreview }
    Invoke-PcmGuiDetection
    Update-PcmGuiView
}

function Test-PcmGuiProbesOff {
    <# True when Console.NetworkProbes is Off in the configuration (any letter case). #>
    $g = $script:Gui
    if (-not $g -or -not $g.State -or -not $g.State.Config) { return $false }
    $console = Get-PcmGuiValue $g.State.Config 'Console' @{}
    return (Test-PcmGuiOrdinal ([string](Get-PcmGuiValue $console 'NetworkProbes' 'Auto')) 'Off')
}

function Add-PcmGuiProbeLight {
    <# Adds the Microsoft 365 light and the Exchange light, starts their tests, and settles the role. Each light is absent where its test cannot apply (a test passes its own probes). #>
    $g = $script:Gui; $d = $g.Detect
    $probesOff = Test-PcmGuiProbesOff
    if ($probesOff) {
        Stop-PcmGuiNetworkCheck
        Stop-PcmGuiExchangeCheck
    } else {
        if ($d.CanCloudBase -and $g.NetProbe -and -not $g.NetResult -and -not $g.NetJob) { Start-PcmGuiNetworkCheck }
        if ($d.CanCollect -and $g.ExchProbe -and -not $g.ExchResult -and -not $g.ExchJob) { Start-PcmGuiExchangeCheck }
    }
    $state = if ($probesOff) { '' } elseif ($d.CanCloudBase -and $g.NetProbe) { Get-PcmGuiNetworkState } else { '' }
    $exchangeState = if ($probesOff) { '' } elseif ($d.CanCollect -and $g.ExchProbe) { Get-PcmGuiExchangeState } else { '' }
    $items = [Collections.Generic.List[object]]::new()
    foreach ($item in @($d.Lights)) { $items.Add($item) }
    if ($g.NetProbe) {
        if ($probesOff -and $d.CanCloudBase) {
            $status = 'Info'; $detail = 'Not tested (Console.NetworkProbes is Off in the configuration). The cloud actions still need this computer to reach Microsoft 365.'
        } elseif ($d.CanCloudBase) {
            $answers = @(if ($g.NetResult) { $g.NetResult.Answers })
            $shown = Get-PcmGuiNetworkLight -State $state -Answers $answers; $status = $shown.Status; $detail = $shown.Detail
        } else { $status = 'NA'; $detail = 'Not tested: the lights above must be green first.' }
        $items.Insert([Math]::Min(2, $items.Count), [ordered]@{ Name = $script:GuiNetLight; Status = $status; Detail = $detail })
    }
    if ($g.ExchProbe) {
        if ($probesOff -and $d.ExchangeServer) {
            $shown = @{ Status = 'Info'; Detail = ('Not tested from this window (Console.NetworkProbes is Off in the configuration). Collect opens a remote session to {0} when it runs.' -f [string]$d.ExchangeServer) }
        } else {
            $shown = Get-PcmGuiExchangeLight -State $exchangeState -Answer $g.ExchResult -Server ([string]$d.ExchangeServer)
        }
        $at = $items.Count
        for ($i = 0; $i -lt $items.Count; $i++) { if (Test-PcmGuiOrdinal $items[$i].Name 'Daily Collect') { $at = $i; break } }
        $items.Insert($at, [ordered]@{ Name = $script:GuiExchangeLight; Status = $shown.Status; Detail = $shown.Detail })
    }
    Add-Member -InputObject $d -NotePropertyName Lights -NotePropertyValue $items.ToArray() -Force
    Add-Member -InputObject $d -NotePropertyName Net -NotePropertyValue $state -Force
    Add-Member -InputObject $d -NotePropertyName Role -NotePropertyValue (Get-PcmGuiRole -Detect $d -Net $(if ($g.NetProbe -and -not $probesOff) { $state } else { 'Ok' }) -Exchange $exchangeState) -Force
}

function Test-PcmGuiCanCollect {
    <# Can this computer run Collect? Not known to be unable: PowerShell 7.6, Exchange.Server set, and Exchange not known to be unreachable. #>
    $d = $script:Gui.Detect
    if (-not $d -or -not $d.CanCollect) { return $false }
    return (Get-PcmGuiExchangeState) -ne 'Fail'
}

function Test-PcmGuiCanCloud {
    <# Can this computer run the cloud actions? Not known to be unable: the lights are green and Microsoft 365 is not known to be unreachable. #>
    $d = $script:Gui.Detect
    if (-not $d -or -not $d.CanCloudBase) { return $false }
    return -not (Test-PcmGuiNetworkDown)
}
#endregion

#region Task: what the operator asked
function Get-PcmGuiNeedsCloud {
    $g = $script:Gui
    return $g.Action -in @('Check', 'Convert', 'Recover')
}

function Get-PcmGuiCollectProblem {
    <# Why this computer cannot run Collect (empty when it can). #>
    $d = $script:Gui.Detect
    if (-not $d) { return '' }
    if (-not $d.CanCloudEngine) { return 'This computer cannot run Collect: it needs PowerShell 7.6 or later (see Setup).' }
    if (-not $d.ExchangeServer) { return 'This computer cannot run Collect: Exchange.Server is not set in the configuration file. Collect reads Exchange through a remote session to that server.' }
    if ((Get-PcmGuiExchangeState) -eq 'Fail') {
        $light = @($d.Lights | Where-Object { Test-PcmGuiOrdinal $_.Name $script:GuiExchangeLight })
        return $(if ($light.Count) { 'This computer cannot run Collect: ' + [string]$light[0].Detail } else { 'This computer cannot run Collect: Exchange cannot be reached from here.' })
    }
    return ''
}

function Get-PcmGuiSnapshotBlocker {
    <# The snapshot file was changed after its last Collect: nothing runs from it until it is restored (empty when it is intact or cannot be checked). #>
    $info = Get-PcmGuiSnapshotInfo -State $script:Gui.State
    if (-not (Test-PcmGuiOrdinal $info.Integrity 'Changed')) { return '' }
    return ('The snapshot file was changed after its last Collect, so nothing runs from it. ' + [string]$info.IntegrityDetail)
}

function Get-PcmGuiBlocker {
    <# Why this computer cannot do the chosen task yet (empty when it can). #>
    $g = $script:Gui
    if (-not $g.Action -or -not $g.Detect) { return '' }
    if ($g.Action -eq 'Collect') {
        if (-not (Test-PcmGuiCanCollect)) { return Get-PcmGuiCollectProblem }
        return ''
    }
    if (-not (Test-PcmGuiCanCloud)) {
        $reason = ''
        if (Test-PcmGuiNetworkDown) { $net = @($g.Detect.Lights | Where-Object { Test-PcmGuiOrdinal $_.Name $script:GuiNetLight }); $reason = if ($net.Count) { [string]$net[0].Detail } else { 'Microsoft 365 is not reachable from this computer.' } }
        else { foreach ($light in $g.Detect.Lights) { if ((Test-PcmGuiOrdinal $light.Status 'Fail') -and -not (Test-PcmGuiOrdinalIn $light.Name @('Snapshot', 'Protection'))) { $reason = [string]$light.Detail; break } } }
        if (-not $reason) { $reason = 'a prerequisite is missing.' }
        return ('This computer cannot run the cloud actions yet: {0} Fix it on the Setup page, or run this on the cloud admin server.' -f $reason)
    }
    $cloud = Get-PcmGuiCloudProblem
    if ($cloud) { return $cloud }
    if (-not $g.State.Snapshot) { return 'There is no complete snapshot to work from. Copy the database written by Collect to this computer (Setup shows where the tool looks for it), then check again.' }
    return Get-PcmGuiSnapshotBlocker
}

function Get-PcmGuiSourceKind {
    <# The way the objects are picked for the current task: Single, All, Ou, Group or Csv; '' when the task picks no objects (Collect, a batch). #>
    $g = $script:Gui
    switch ($g.Action) {
        'Convert' { if ($g.Mode -eq 'New') { return Get-PcmGuiField 'Source' } return '' }
        'Check' { if ($g.Mode -eq 'New') { return Get-PcmGuiField 'Source' } return '' }
        default { return '' }
    }
}

function Get-PcmGuiBatchKind {
    <# The kind of the batch list of the current task, '' when the task has none. #>
    $g = $script:Gui
    switch ($g.Action) {
        'Convert' { if ($g.Mode -eq 'Continue') { return 'ContinueConvert' } }
        'Recover' { if ($g.Mode -eq 'Continue') { return 'ContinueRollback' } else { return 'Rollback' } }
        'Check' { if ($g.Mode -eq 'Continue') { return 'Follow' } }
    }
    return ''
}

function Get-PcmGuiTicked {
    <# The rows ticked in the grid of the wave. #>
    $g = $script:Gui
    return @($g.WaveRows | Where-Object { $_.Checked })
}

function Get-PcmGuiSourceProblem {
    <# What is missing to pick the objects (empty when nothing). Looks in the snapshot, never in the cloud. #>
    $g = $script:Gui
    switch (Get-PcmGuiSourceKind) {
        'Single' {
            $identity = Get-PcmGuiField 'Identity'
            if (-not $identity) { return 'Type the e-mail address, the sign-in name or the account name of the mailbox.' }
            if ($g.State.Snapshot -and -not @(Find-PcmGuiMailbox -State $g.State -Text $identity).Count) { return ("'{0}' is not in snapshot #{1}. Check the spelling." -f $identity, $g.State.Snapshot.id) }
        }
        'Ou' {
            $ou = Get-PcmGuiField 'Ou'
            if (-not $ou) { return 'Pick an OU, or type its name.' }
            if ($g.State.Snapshot -and -not @(Get-PcmGuiOuMatch -State $g.State -Text $ou).Count) { return ("No mailbox of snapshot #{0} is in '{1}'." -f $g.State.Snapshot.id, $ou) }
        }
        'Group' { if (-not (Get-PcmGuiField 'Group')) { return 'Type the name of the group.' } }
        'Csv' {
            $csv = Get-PcmGuiField 'Csv'
            if (-not $csv) { return 'Choose a CSV file.' }
            if (-not (Test-Path -LiteralPath $csv -PathType Leaf)) { return ("The file '{0}' does not exist." -f $csv) }
        }
    }
    return ''
}

function Test-PcmGuiTaskReady {
    $g = $script:Gui
    if (-not $g.Action) { return $false }
    if ($g.State.ConfigError -or (Get-PcmGuiSettingsProblem) -or (Get-PcmGuiBlocker)) { return $false }
    if ($g.Action -eq 'Collect') { return $true }
    $kind = Get-PcmGuiBatchKind
    if ($kind) {
        if (-not $g.SelectedBatch) { return $false }
        if ($g.Action -eq 'Recover' -and $g.Mode -eq 'New' -and (Get-PcmGuiField 'Wave') -eq 'Wave') { return @(Get-PcmGuiTicked).Count -gt 0 }
        return $true
    }
    return -not (Get-PcmGuiSourceProblem)
}

function Get-PcmGuiSnapshotNumber {
    <# The snapshot given to -Snapshot: the one typed on the Setup page, 0 for the latest complete one. #>
    if (-not (Test-PcmGuiOrdinal (Get-PcmGuiField 'Snap') 'Specific')) { return [long]0 }
    $id = [long]0
    if ([long]::TryParse((Get-PcmGuiField 'SnapId'), [ref]$id)) { return $id }
    return [long]0
}

function Get-PcmGuiWindowRequest {
    <# The request of the current task for the engine. Mode Preview or Apply; a wave is written to its CSV file (the same file for the preview and for the run that follows it). #>
    param([string]$Mode = 'Preview')
    $g = $script:Gui
    if (-not $g.Action) { throw 'Choose a task first.' }
    $action = $g.Action
    $values = @{ Action = $action; Mode = $(if ($action -eq 'Check') { 'Preview' } else { $Mode }); Scope = (Get-PcmGuiField 'Scope'); Snapshot = (Get-PcmGuiSnapshotNumber) }
    if ($action -eq 'Collect') { $values.Snapshot = [long]0 }
    switch (Get-PcmGuiSourceKind) {
        'Single' { $values.Identity = Get-PcmGuiField 'Identity' }
        'Ou' { $values.SearchBase = Get-PcmGuiField 'Ou' }
        'Group' { $values.Group = Get-PcmGuiField 'Group' }
        'Csv' { $values.CsvPath = Get-PcmGuiField 'Csv' }
    }
    if (Get-PcmGuiBatchKind) {
        if (-not $g.SelectedBatch) { throw 'Pick the batch first.' }
        $values.Batch = [string]$g.SelectedBatch.BatchId
        if ($action -eq 'Recover' -and $g.Mode -eq 'New' -and (Get-PcmGuiField 'Wave') -eq 'Wave') {
            $ticked = @(Get-PcmGuiTicked)
            if (-not $ticked.Count) { throw 'Tick the objects of the wave.' }
            if (-not $g.WaveFile -or -not $g.WaveKey -or $g.WaveKey -ne (Get-PcmGuiSelectionKey -Prefix $values.Batch -Guids @($ticked | ForEach-Object { $_.Guid }))) {
                $folder = Join-Path (Join-Path $g.Root 'logs') 'gui'
                Initialize-PcmGuiFolder (Join-Path $g.Root 'logs'); Initialize-PcmGuiFolder $folder
                $g.WaveFile = Write-PcmGuiWave -Folder $folder -Name $values.Batch -Rows $ticked
                $g.WaveKey = Get-PcmGuiSelectionKey -Prefix $values.Batch -Guids @($ticked | ForEach-Object { $_.Guid })
            }
            $values.CsvPath = $g.WaveFile
        }
        elseif ($action -eq 'Recover' -and @($g.SelectedBatch.Wave).Count) {
            $remaining = @($g.SelectedBatch.Wave)
            $selectionKey = Get-PcmGuiSelectionKey -Prefix ('continue-' + $values.Batch) -Guids @($remaining | ForEach-Object { $_.Guid })
            if (-not $g.WaveFile -or -not $g.WaveKey -or $g.WaveKey -ne $selectionKey) {
                $folder = Join-Path (Join-Path $g.Root 'logs') 'gui'
                Initialize-PcmGuiFolder (Join-Path $g.Root 'logs'); Initialize-PcmGuiFolder $folder
                $g.WaveFile = Write-PcmGuiWave -Folder $folder -Name $values.Batch -Rows $remaining
                $g.WaveKey = $selectionKey
            }
            $values.CsvPath = $g.WaveFile
        }
        if ($action -eq 'Check') {
            $values.Expect = Get-PcmGuiField 'Expect'
            $values.Once = [bool](Get-PcmGuiField 'Once')
        }
    }
    return New-PcmGuiRequest @values
}

function Get-PcmGuiSelectionKey {
    <# What a preview was run on: a run is possible only on exactly the same selection. #>
    param([Parameter(Mandatory)][string]$Prefix, [AllowEmptyCollection()][string[]]$Guids = @())
    if (-not $Guids.Count) { return $Prefix }
    $sorted = @($Guids | ForEach-Object { $_.ToLowerInvariant() } | Sort-Object) -join ','
    $sha = [Security.Cryptography.SHA256]::Create()
    try { $hash = [BitConverter]::ToString($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes($sorted))).Replace('-', '').Substring(0, 16) } finally { $sha.Dispose() }
    return '{0}|{1}|{2}' -f $Prefix, $Guids.Count, $hash
}

function Get-PcmGuiCommandPreview {
    <# The command line equivalent to what the console would run now (settings changed in the window are not on the command line). #>
    $g = $script:Gui
    if (-not $g.Action) { return '' }
    try {
        $request = Get-PcmGuiWindowRequest -Mode 'Apply'
        return (Get-PcmGuiCommand -Root $g.Root -ConfigPath $g.ConfigPath -Request $request -Engine 'pwsh.exe').Display
    } catch { return '' }
}
#endregion

#region Batches and the wave grid
function Update-PcmGuiEnvLock {
    <# A batch only continues in its own environment: choosing one sets the environment and locks it. #>
    $g = $script:Gui
    $row = $g.SelectedBatch
    if ($row -and $row.Environment) {
        if ($null -eq $g.EnvSaved) { $g.EnvSaved = Get-PcmGuiField 'Env' }
        Set-PcmGuiField 'Env' ([string]$row.Environment); $g.EnvLock = [string]$row.Environment
    }
    elseif ($null -ne $g.EnvSaved) { Set-PcmGuiField 'Env' $g.EnvSaved; $g.EnvSaved = $null; $g.EnvLock = $null }
    else { $g.EnvLock = $null }
}

function Update-PcmGuiBatchList {
    <# Rebuilds the list of batches for the current task, keeping the selection when the batch is still there. #>
    $g = $script:Gui; $c = $g.Controls
    $keep = if ($g.SelectedBatch) { [string]$g.SelectedBatch.BatchId } else { '' }
    $g.Updating++
    try {
        $g.BatchRows.Clear()
        $selected = $null
        $kind = Get-PcmGuiBatchKind
        if ($kind -and $g.State.Config -and -not $g.State.JournalError) {
            foreach ($row in @(Get-PcmGuiBatchEntry -State $g.State -Kind $kind)) {
                $g.BatchRows.Add($row)
                if ($keep -and (Test-PcmGuiOrdinal $row.BatchId $keep) -and $row.Selectable) { $selected = $row }
            }
        }
        if ($selected) { $c.BatchList.SelectedItem = $selected } else { $c.BatchList.SelectedItem = $null }
        $g.SelectedBatch = $selected
        Update-PcmGuiEnvLock
    } finally { $g.Updating-- }
    $c.BatchEmpty.Text = if ($g.State.JournalError) { 'The journal cannot be read: ' + $g.State.JournalError } elseif ($kind -and $g.BatchRows.Count -eq 0) {
        switch ($kind) {
            'ContinueConvert' { 'No batch to continue. A new batch starts from the other choice above.' }
            'Rollback' { 'No batch with mailboxes in the cloud. Convert first, or copy the journal file (Setup shows where the tool looks for it) to this computer.' }
            'ContinueRollback' { 'No interrupted rollback.' }
            default { 'No batch yet: the journal is written by Convert and Recover.' }
        }
    } else { '' }
    Update-PcmGuiWaveRows
}

function Update-PcmGuiWaveRows {
    <# The grid of a wave: the mailboxes of the chosen batch that are in the cloud. The ticks are kept while the batch stays the same, and start empty for another batch. #>
    $g = $script:Gui
    $keep = New-Object 'Collections.Generic.HashSet[string]' -ArgumentList ([StringComparer]::OrdinalIgnoreCase)
    $batchId = if ($g.SelectedBatch) { [string]$g.SelectedBatch.BatchId } else { '' }
    if ($batchId -and (Test-PcmGuiOrdinal $batchId $g.WaveBatch)) { foreach ($row in @(Get-PcmGuiTicked)) { [void]$keep.Add([string]$row.Guid) } }
    $g.WaveRows.Clear()
    $g.WaveBatch = $batchId
    if ($g.Action -ne 'Recover' -or -not $g.SelectedBatch -or $g.Mode -ne 'New') { return }
    foreach ($row in @(Get-PcmGuiWaveRow -State $g.State -BatchId $batchId)) {
        $g.WaveRows.Add((New-PcmGuiRow @{ Checked = $keep.Contains([string]$row.Guid); Guid = [string]$row.Guid; Name = [string]$row.Name; Upn = [string]$row.Upn; Type = [string]$row.Type; Result = [string]$row.Result }))
    }
}

function Update-PcmGuiWaveCount {
    $g = $script:Gui; $c = $g.Controls
    $c.WaveCount.Text = '{0} ticked of {1} in the cloud' -f @(Get-PcmGuiTicked).Count, $g.WaveRows.Count
}
#endregion

#region Pages, steps of the run (defined in the view and run files)
. (Join-Path $PSScriptRoot 'PRA.Gui.View.ps1')
. (Join-Path $PSScriptRoot 'PRA.Gui.Run.ps1')
#endregion

#region Window
function Set-PcmGuiWindowBounds {
    param($Window, $WorkArea = $null)
    if ($null -eq $WorkArea) { $WorkArea = [Windows.SystemParameters]::WorkArea }
    $Window.MinWidth = [Math]::Min($Window.MinWidth, $WorkArea.Width)
    $Window.MinHeight = [Math]::Min($Window.MinHeight, $WorkArea.Height)
    $Window.Width = [Math]::Min($Window.Width, $WorkArea.Width)
    $Window.Height = [Math]::Min($Window.Height, $WorkArea.Height)
    $Window.WindowStartupLocation = [Windows.WindowStartupLocation]::Manual
    $Window.Left = $WorkArea.Left + [Math]::Max(0, ($WorkArea.Width - $Window.Width) / 2)
    $Window.Top = $WorkArea.Top + [Math]::Max(0, ($WorkArea.Height - $Window.Height) / 2)
}

function Update-PcmGuiState {
    <# Reads the configuration, the snapshot and the journal again; the run settings go back to the values of the file. #>
    param([switch]$Refresh)
    $g = $script:Gui; $c = $g.Controls
    $c.ConfigPathText.Text = $g.ConfigPath
    $g.State = Read-PcmGuiState -Root $g.Root -ConfigPath $g.ConfigPath -SnapshotId $g.SnapshotId
    Set-PcmGuiDefault
    foreach ($key in $script:GuiSettingKeys) { Set-PcmGuiField $key $g.Defaults[$key] }
    Set-PcmGuiField 'ExpConfig' $(if (Test-PcmGuiSamePath $g.ConfigPath $g.InitialConfigPath) { '' } else { $g.ConfigPath })
    $g.SelectedBatch = $null; $g.EnvLock = $null; $g.EnvSaved = $null
    Reset-PcmGuiPreview
    Invoke-PcmGuiDetection -Refresh:$Refresh
    Update-PcmGuiBatchList
    Update-PcmGuiView
}

function Read-PcmGuiStateKeepingSettings {
    <# The state again after a run (the journal and the snapshot changed), without touching the run settings. #>
    $g = $script:Gui
    $g.State = Read-PcmGuiState -Root $g.Root -ConfigPath $g.ConfigPath -SnapshotId $g.SnapshotId
}

function Select-PcmGuiTask {
    param([string]$Action)
    $g = $script:Gui
    if ($g.Run) { return }
    $g.Action = $Action; $g.Mode = 'New'; $g.SelectedBatch = $null
    Update-PcmGuiEnvLock
    Reset-PcmGuiPreview
    $g.Controls.TaskError.Text = ''
    Update-PcmGuiBatchList
    Update-PcmGuiView
}

function Show-PcmGuiError {
    param([string]$Message)
    $c = $script:Gui.Controls
    Add-PcmGuiLine $Message 'Fail'
    $c.TaskError.Text = $Message; $c.ValidationText.Text = $Message; $c.Footer.Text = $Message
}

function Assert-PcmGuiUnder {
    <# A path reported by the engine is only opened when its physical location is inside the folder of the configuration meant for it (reports, logs). #>
    param([string]$Path, [string]$Folder)
    if (-not $Path) { return '' }
    if (-not $Folder) { throw 'The configuration is not valid: nothing is opened.' }
    try { $full = Get-PcmPhysicalPath $Path; $root = (Get-PcmPhysicalPath $Folder).TrimEnd('\') + '\' }
    catch { throw ('Refused: {0} cannot be resolved to its physical location, so nothing is opened.' -f $Path) }
    if (-not $full.StartsWith($root, [StringComparison]::OrdinalIgnoreCase)) { throw ('Refused: {0} is not inside {1}.' -f $full, $root.TrimEnd('\')) }
    return $full
}

function Open-PcmGuiPath {
    param([string]$Path)
    if (-not $Path) { return }
    if (-not (Test-Path -LiteralPath $Path)) { throw "File or folder missing: $Path" }
    $extension = [IO.Path]::GetExtension($Path)
    if (-not (Test-Path -LiteralPath $Path -PathType Container) -and -not (Test-PcmGuiOrdinalIn $extension @('.csv', '.html', '.txt', '.log', '.json', '.psd1'))) { throw 'Only reports, logs, configuration files and folders may be opened.' }
    $info = New-Object Diagnostics.ProcessStartInfo
    $info.FileName = $Path; $info.UseShellExecute = $true
    try { $null = [Diagnostics.Process]::Start($info) }
    catch { if (Test-PcmGuiOrdinal $extension '.psd1') { $null = [Diagnostics.Process]::Start((Join-Path $env:SystemRoot 'notepad.exe'), ('"{0}"' -f $Path)) } else { throw } }
}

function Get-PcmGuiHook {
    <# The hook of this name that the window was given (the tests and the pictures give some), or $null: a hashtable without the key is an error under strict mode. #>
    param([Parameter(Mandatory)][string]$Name)
    $hooks = $script:Gui.Hooks
    if ($hooks -and $hooks.ContainsKey($Name)) { return $hooks[$Name] }
    return $null
}

function Select-PcmGuiOu {
    <# The dialog that lists the OUs of the snapshot. Returns the name picked, or ''. #>
    param([object[]]$Units)
    $g = $script:Gui
    $pick = Get-PcmGuiHook 'PickOu'
    if ($pick) { return [string](& $pick $Units) }
    $xaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
 Title="Pick an OU" Width="720" Height="500" WindowStartupLocation="CenterOwner" FontFamily="Segoe UI" Background="{DynamicResource ApplicationBackgroundBrush}">
 <Grid Margin="18"><Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="*"/><RowDefinition Height="Auto"/></Grid.RowDefinitions>
 <TextBlock x:Name="Info" TextWrapping="Wrap" Margin="0,0,0,8" Foreground="{DynamicResource TextFillColorPrimaryBrush}"/>
 <TextBox x:Name="Filter" Grid.Row="1" Margin="0,0,0,8" ToolTip="Filter the name"/>
 <ListBox x:Name="Units" Grid.Row="2" DisplayMemberPath="Text"/>
 <StackPanel Grid.Row="3" Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,12,0,0">
 <Button x:Name="Select" Content="Pick" IsDefault="True" Padding="14,6" Margin="0,0,8,0"/>
 <Button Content="Cancel" IsCancel="True" Padding="14,6"/></StackPanel></Grid>
</Window>
'@
    $dialog = [Windows.Markup.XamlReader]::Parse($xaml)
    Set-PcmGuiTheme -Window $dialog -Theme $g.Theme
    if ($g.Form.IsVisible) { $dialog.Owner = $g.Form }
    $items = @($Units | ForEach-Object { [pscustomobject]@{ Name = [string]$_.Name; Text = ('{0}  ({1})' -f $_.Name, (ConvertTo-PcmGuiPlural ([int]$_.Count) 'mailbox' 'mailboxes')) } })
    $dialog.FindName('Info').Text = 'The OUs of the snapshot. Pick one: its sub-OUs are included.'
    $dialog.Tag = $items
    $dialog.FindName('Units').ItemsSource = $items
    $dialog.FindName('Filter').Add_TextChanged({
            param($box)
            $owner = [Windows.Window]::GetWindow($box)
            $text = [string]$box.Text
            $owner.FindName('Units').ItemsSource = @($owner.Tag | Where-Object { $_.Name.IndexOf($text, [StringComparison]::OrdinalIgnoreCase) -ge 0 })
        })
    $dialog.FindName('Select').Add_Click({ param($button) $owner = [Windows.Window]::GetWindow($button); if ($owner.FindName('Units').SelectedItem) { $owner.DialogResult = $true } })
    $dialog.FindName('Units').Add_MouseDoubleClick({ param($list) if ($list.SelectedItem) { [Windows.Window]::GetWindow($list).DialogResult = $true } })
    if ($dialog.ShowDialog()) { return [string]$dialog.FindName('Units').SelectedItem.Name }
    return ''
}

function Show-PcmGuiQuestion {
    <# A yes/no question of the engine (No by default). #>
    param([Parameter(Mandatory)][string]$Title, [Parameter(Mandatory)][string]$Text)
    $g = $script:Gui
    $ask = Get-PcmGuiHook 'Question'
    if ($ask) { return [bool](& $ask $Title $Text) }
    $buttons = [Windows.MessageBoxButton]::YesNo; $image = [Windows.MessageBoxImage]::Question; $default = [Windows.MessageBoxResult]::No
    $answer = if ($g.Form.IsVisible) { [Windows.MessageBox]::Show($g.Form, $Text, $Title, $buttons, $image, $default) } else { [Windows.MessageBox]::Show($Text, $Title, $buttons, $image, $default) }
    return $answer -eq [Windows.MessageBoxResult]::Yes
}

function Show-PcmGuiNotice {
    param([Parameter(Mandatory)][string]$Text)
    $g = $script:Gui
    $notice = Get-PcmGuiHook 'Notice'
    if ($notice) { [void](& $notice $Text); return }
    $buttons = [Windows.MessageBoxButton]::OK; $image = [Windows.MessageBoxImage]::Information
    if ($g.Form.IsVisible) { [void][Windows.MessageBox]::Show($g.Form, $Text, 'PRA Cloud Mailbox', $buttons, $image) } else { [void][Windows.MessageBox]::Show($Text, 'PRA Cloud Mailbox', $buttons, $image) }
}

function Invoke-PcmGuiClick {
    param([string]$Name)
    $g = $script:Gui; $c = $g.Controls
    try {
        $c.TaskError.Text = ''; $c.ValidationText.Text = ''
        switch ($Name) {
            'BtnRecheck' { Invoke-PcmGuiDetection -Refresh; $c.RecheckNote.Text = 'Checked at ' + [datetime]::Now.ToString('HH:mm', [Globalization.CultureInfo]::InvariantCulture); Update-PcmGuiView }
            'BtnChange' { $c.SettingsCard.Visibility = Get-PcmGuiVisibility ($c.SettingsCard.Visibility -ne 'Visible') }
            'BtnDoneSettings' { $c.SettingsCard.Visibility = 'Collapsed' }
            'BtnResetAll' {
                foreach ($key in $script:GuiSettingKeys) { if ($key -ne 'ExpConfig' -and -not ($key -eq 'Env' -and $g.EnvLock)) { Reset-PcmGuiField $key } }
                Invoke-PcmGuiChange
            }
            'BtnOpenConfig' { Open-PcmGuiPath $g.ConfigPath }
            'BtnReload' { if (-not $g.Run) { Update-PcmGuiState } }
            'BtnPickOu' { $picked = Select-PcmGuiOu -Units @(Get-PcmGuiOuList -State $g.State); if ($picked) { Set-PcmGuiField 'Ou' $picked; Invoke-PcmGuiChange } }
            'BtnCheckGroup' { Start-PcmGuiGroupLookup }
            'BtnPickCsv' {
                $dialog = New-Object Microsoft.Win32.OpenFileDialog; $dialog.Filter = 'List (*.csv;*.txt)|*.csv;*.txt|All files (*.*)|*.*'
                if ($dialog.ShowDialog($g.Form)) { Set-PcmGuiField 'Csv' $dialog.FileName; Invoke-PcmGuiChange }
            }
            'BtnPickConfig' {
                $dialog = New-Object Microsoft.Win32.OpenFileDialog; $dialog.Filter = 'Configuration (*.psd1)|*.psd1'
                if ($dialog.ShowDialog($g.Form)) { $g.ConfigPath = $dialog.FileName; Update-PcmGuiState }
            }
            'BtnTickAll' { foreach ($row in $g.WaveRows) { $row.Checked = $true }; Invoke-PcmGuiChange }
            'BtnUntickAll' { foreach ($row in $g.WaveRows) { $row.Checked = $false }; Invoke-PcmGuiChange }
            'BtnFixHome' { Show-PcmGuiPage 1; $c.SettingsCard.Visibility = 'Visible' }
            'BtnEditSettings' { Show-PcmGuiPage 1; $c.SettingsCard.Visibility = 'Visible' }
            'BtnBack' { if (-not $g.Run -and $g.Page -gt 1 -and -not (Test-PcmGuiApplied)) { Show-PcmGuiPage ($g.Page - 1) } }
            'BtnPreview' { Start-PcmGuiRun -Mode Preview }
            'BtnSchedule' { Start-PcmGuiSchedule }
            'BtnStop' { Stop-PcmGuiRun }
            'BtnNext' {
                switch ($g.Page) {
                    1 { if (-not $g.NetJob) { Show-PcmGuiPage 2 } }
                    2 { Show-PcmGuiPage 3 }
                    3 { if ($g.Action -eq 'Check') { Start-PcmGuiRun -Mode Preview -Purpose Run } else { Start-PcmGuiRun -Mode Apply }; Show-PcmGuiPage 4 }
                    4 { if ($g.LastRun) { Show-PcmGuiPage 5 } }
                    5 {
                        $g.Action = ''; $g.Mode = 'New'; $g.SelectedBatch = $null; $g.Model = $null; $g.LastRun = $null
                        Update-PcmGuiEnvLock; Reset-PcmGuiPreview
                        Show-PcmGuiPage 2
                    }
                }
            }
            'BtnCopyNextCmd' { [Windows.Clipboard]::SetText($c.NextCmd.Text) }
            'BtnCopyContinueCmd' { [Windows.Clipboard]::SetText($c.ContinueCmd.Text) }
            'BtnCopyBatch' { [Windows.Clipboard]::SetText($c.BatchIdText.Text) }
            'BtnReport' { Open-PcmGuiPath (Assert-PcmGuiUnder ([string](Get-PcmGuiValue $g.LastResult 'htmlReport' '')) $(if ($g.State.Config) { [string]$g.State.Config.Report.Folder } else { '' })) }
            'BtnReportLink' { Open-PcmGuiPath (Assert-PcmGuiUnder ([string](Get-PcmGuiValue $g.LastResult 'htmlReport' '')) $(if ($g.State.Config) { [string]$g.State.Config.Report.Folder } else { '' })) }
            'BtnGlobalReport' { Open-PcmGuiPath (Assert-PcmGuiUnder ([string](Get-PcmGuiValue $g.LastResult 'globalReport' '')) $(if ($g.State.Config) { [string]$g.State.Config.Report.Folder } else { '' })) }
            'BtnLog' { Open-PcmGuiPath (Assert-PcmGuiUnder ([string](Get-PcmGuiValue $g.LastResult 'logFile' '')) $(if ($g.State.Config) { [string]$g.State.Config.Logging.Folder } else { '' })) }
            default {
                if ($Name.StartsWith('R_', [StringComparison]::Ordinal)) {
                    $key = $Name.Substring(2)
                    if (Test-PcmGuiOrdinal $key 'ExpConfig') { $g.ConfigPath = $g.InitialConfigPath; Update-PcmGuiState } else { Reset-PcmGuiField $key; Invoke-PcmGuiChange }
                }
            }
        }
    } catch { Show-PcmGuiError $_.Exception.Message }
}

function Invoke-PcmGuiChoice {
    <# A mode, a filter or the theme changed. #>
    param([string]$Name)
    $g = $script:Gui
    if (-not $g -or $g.Updating -gt 0) { return }
    if ($Name.StartsWith('Mode_', [StringComparison]::Ordinal)) {
        if ($g.Run) { return }
        $g.Mode = $Name.Substring(5); $g.SelectedBatch = $null
        Update-PcmGuiEnvLock; Reset-PcmGuiPreview; Update-PcmGuiBatchList; Update-PcmGuiView
        return
    }
    if ($Name.StartsWith('Fl_', [StringComparison]::Ordinal)) { $g.Filter = $Name.Substring(3); $g.VerView.Refresh(); return }
    if ($Name.StartsWith('Th_', [StringComparison]::Ordinal)) {
        $info = Initialize-PcmGuiTheme $Name.Substring(3)
        $g.Theme = $info; Set-PcmGuiTheme $g.Form $info
        return
    }
    if ($Name.StartsWith('C_Scope_', [StringComparison]::Ordinal)) {
        Set-PcmGuiField 'Scope' $Name.Substring(8)
        Invoke-PcmGuiChange
        return
    }
    if ($Name.StartsWith('S_Expect_', [StringComparison]::Ordinal) -or $Name.StartsWith('S_Wave_', [StringComparison]::Ordinal)) { Invoke-PcmGuiChange; return }
    Invoke-PcmGuiChange
}

function New-PcmGuiXmlNamespace {
    param([xml]$Xml)
    $manager = New-Object Xml.XmlNamespaceManager $Xml.NameTable
    $manager.AddNamespace('x', 'http://schemas.microsoft.com/winfx/2006/xaml')
    return , $manager
}

function New-PcmGuiWindow {
    <#
    .SYNOPSIS
        Builds and binds the window without showing it and without starting anything. -PrerequisiteProbe replaces the real detection (tests, pictures); with it, Microsoft 365 and Exchange
        are not tested unless -NetworkProbe (a task per host) and -ExchangeProbe (a task for the Exchange server) are given too. -GroupProbe replaces the group lookup of the engine. -Hooks answer the questions and the dialogs.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Root, [string]$ConfigPath = '', [string]$Version = '', [ValidateSet('System', 'Light', 'Dark')][string]$Theme = 'System',
        [scriptblock]$PrerequisiteProbe, [scriptblock]$NetworkProbe, [double]$NetworkSeconds = 3, [scriptblock]$ExchangeProbe, [double]$ExchangeSeconds = 15, [scriptblock]$GroupProbe, [hashtable]$Hooks = @{})
    if ([Threading.Thread]::CurrentThread.GetApartmentState() -ne [Threading.ApartmentState]::STA) { throw 'The console needs a single-threaded apartment: start PowerShell with -STA (the default of pwsh.exe).' }
    if ($script:Gui -and $script:Gui.Run) { throw 'Cannot replace a window while its engine is running.' }
    if ($script:Gui -and $script:Gui.Form.IsVisible) { throw 'A PRA window is already open in this host.' }
    if (-not $ConfigPath) { $ConfigPath = Join-Path $Root 'config\PraCloudMailbox.config.psd1' }
    $themeInfo = Initialize-PcmGuiTheme $Theme
    $text = [IO.File]::ReadAllText((Join-Path $script:GuiModuleRoot 'PRA.Gui.xaml'))
    $xml = [xml]$text
    $reader = New-Object Xml.XmlNodeReader $xml
    try { $form = [Windows.Markup.XamlReader]::Load($reader) } finally { $reader.Dispose() }
    Set-PcmGuiWindowBounds -Window $form
    Set-PcmGuiTheme $form $themeInfo
    $controls = @{}
    foreach ($node in $xml.SelectNodes('//*[@x:Name]', (New-PcmGuiXmlNamespace $xml))) {
        $name = $node.GetAttribute('Name', 'http://schemas.microsoft.com/winfx/2006/xaml')
        $controls[$name] = $form.FindName($name)
    }
    $timer = New-Object Windows.Threading.DispatcherTimer
    $timer.Interval = [timespan]::FromMilliseconds(250)
    $probe = if ($PrerequisiteProbe) { $PrerequisiteProbe } else { { param($Request) Get-PcmGuiPrerequisite -Request $Request } }
    $netProbe = if ($NetworkProbe) { $NetworkProbe } elseif ($PrerequisiteProbe) { $null } else { { param($HostName, $Seconds) Start-PcmGuiHttpsProbe $HostName $Seconds } }
    $exchangeProbe = if ($ExchangeProbe) { $ExchangeProbe } elseif ($PrerequisiteProbe) { $null } else { { param($Server, $Seconds) Start-PcmGuiExchangeProbe $Server $Seconds } }
    $script:Gui = @{
        Form = $form; Controls = $controls; Timer = $timer; Root = [IO.Path]::GetFullPath($Root); ConfigPath = $ConfigPath; InitialConfigPath = $ConfigPath; SnapshotId = [long]0
        State = $null; Run = $null; Pending = $null; LastResult = $null; LastRun = $null; Model = $null; Updating = 1; InTick = $false; Page = 1
        Action = ''; Mode = 'New'; SelectedBatch = $null; EnvLock = $null; EnvSaved = $null; Defaults = $null; Detect = $null; Probe = $probe
        NetProbe = $netProbe; NetSeconds = $NetworkSeconds; NetJob = $null; NetResult = $null; GroupProbe = $GroupProbe; GroupLookup = $null
        ExchProbe = $exchangeProbe; ExchSeconds = $ExchangeSeconds; ExchJob = $null; ExchResult = $null
        Previewed = $false; PreviewError = ''; Filter = 'All'; Hooks = $Hooks; WaveFile = ''; WaveKey = ''; WaveBatch = ''; PreviewResult = $null
        Lines = (New-Object 'Collections.ObjectModel.ObservableCollection[object]')
        LightRows = (New-Object 'Collections.ObjectModel.ObservableCollection[object]'); BatchRows = (New-Object 'Collections.ObjectModel.ObservableCollection[object]')
        VerRows = (New-Object 'Collections.ObjectModel.ObservableCollection[object]'); NextRows = (New-Object 'Collections.ObjectModel.ObservableCollection[object]')
        TimelineRows = (New-Object 'Collections.ObjectModel.ObservableCollection[object]'); WaveRows = (New-Object 'Collections.ObjectModel.ObservableCollection[object]')
        Theme = $themeInfo; ThemeName = $Theme
    }
    $g = $script:Gui; $c = $controls
    $c.VersionText.Text = $(if ($Version) { 'v' + $Version } else { '' })
    $c.HeaderSub.ToolTip = 'Computer: ' + $env:COMPUTERNAME + ' · PowerShell ' + $PSVersionTable.PSVersion
    $c.ActivityLog.ItemsSource = $g.Lines; $c.Lights.ItemsSource = $g.LightRows; $c.BatchList.ItemsSource = $g.BatchRows; $c.NextSteps.ItemsSource = $g.NextRows
    $c.Timeline.ItemsSource = $g.TimelineRows; $c.WaveGrid.ItemsSource = $g.WaveRows; $c.VerList.ItemsSource = $g.VerRows
    $g.VerView = [Windows.Data.CollectionViewSource]::GetDefaultView($g.VerRows)
    $g.VerView.Filter = [Predicate[object]] {
        param($row)
        switch ($script:Gui.Filter) {
            'User' { return (Test-PcmGuiOrdinal $row.Type 'User') } 'Shared' { return (Test-PcmGuiOrdinal $row.Type 'Shared') }
            'Warn' { return (Test-PcmGuiOrdinalIn $row.Status @('Warn', 'Fail')) } default { return $true }
        }
    }
    foreach ($name in @($controls.Keys)) {
        $control = $controls[$name]
        if ($control -is [Windows.Controls.Button]) {
            $control.Tag = $name
            $control.Add_Click({ param($origin) Invoke-PcmGuiClick ([string]$origin.Tag) })
        }
        elseif ($control -is [Windows.Controls.RadioButton]) {
            if ($name.StartsWith('T_', [StringComparison]::Ordinal)) { $control.Tag = $name.Substring(2); $control.Add_Checked({ param($origin) if ($script:Gui.Updating -eq 0) { Select-PcmGuiTask ([string]$origin.Tag) } }) }
            elseif ($name.StartsWith('Nav', [StringComparison]::Ordinal) -and $name.Length -eq 4) {
                $control.Add_Checked({ param($origin)
                        $gui = $script:Gui
                        if ($gui.Updating -gt 0) { return }
                        $number = [int]([string]$origin.Name).Substring(3)
                        if (($number -ne $gui.Page) -and (Test-PcmGuiPageReachable $number)) { Show-PcmGuiPage $number }
                        else { $gui.Updating++; try { $gui.Controls[('Nav' + $gui.Page)].IsChecked = $true } finally { $gui.Updating-- } }
                    })
            }
            else { $control.Tag = $name; $control.Add_Checked({ param($origin) Invoke-PcmGuiChoice ([string]$origin.Tag) }) }
        }
        elseif ($control -is [Windows.Controls.TextBox] -and -not $control.IsReadOnly -and $name.StartsWith('F_', [StringComparison]::Ordinal)) {
            $control.Add_TextChanged({ Invoke-PcmGuiChange })
        }
    }
    $c.F_Once.Add_Checked({ Invoke-PcmGuiChange }); $c.F_Once.Add_Unchecked({ Invoke-PcmGuiChange })
    # The mailbox and the group are looked up when the field loses the focus or Enter is pressed; typing again clears the answer.
    $c.F_Group.Add_TextChanged({ if ($script:Gui.Updating -eq 0) { Set-PcmGuiGroupInfo '' } })
    $c.F_Group.Add_LostFocus({ if ($script:Gui.Updating -eq 0 -and $script:Gui.Page -eq 2) { try { Start-PcmGuiGroupLookup } catch { Set-PcmGuiGroupInfo $_.Exception.Message 'Warn' } } })
    $c.F_Group.Add_KeyDown({ if ([int]$args[1].Key -eq [int][Windows.Input.Key]::Return) { try { Start-PcmGuiGroupLookup } catch { Set-PcmGuiGroupInfo $_.Exception.Message 'Warn' } } })
    $c.ConfirmBox.Add_TextChanged({ if ($script:Gui.Updating -eq 0) { Update-PcmGuiView } })
    $c.WaveGrid.AddHandler([Windows.Controls.Primitives.ToggleButton]::ClickEvent, [Windows.RoutedEventHandler] {
            $box = $args[1].OriginalSource
            if ($box -is [Windows.Controls.CheckBox] -and $box.DataContext) { $box.DataContext.Checked = [bool]$box.IsChecked; Invoke-PcmGuiChange }
        })
    $c.BatchList.Add_SelectionChanged({
            $gui = $script:Gui
            if ($gui.Updating -gt 0 -or $gui.Run) { return }
            $gui.SelectedBatch = $gui.Controls.BatchList.SelectedItem
            # A check that follows a rollback expects the mailboxes back on-premises, one that follows a conversion expects them in the cloud.
            if ($gui.SelectedBatch -and $gui.Action -eq 'Check') { Set-PcmGuiField 'Expect' $(if ($gui.SelectedBatch.Action -eq 'Recover') { 'Deprovisioned' } else { 'Provisioned' }) }
            Update-PcmGuiEnvLock; Reset-PcmGuiPreview; Update-PcmGuiWaveRows; Update-PcmGuiView
        })
    $c.StepList.Add_SelectionChanged({
            $gui = $script:Gui
            if ($gui.Updating -gt 0 -or -not $gui.Model) { return }
            $gui.Model.Selected = $gui.Controls.StepList.SelectedItem; $gui.Model.Follow = $false
            Show-PcmGuiStepDetail $gui.Model.Selected
        })
    $c.DetObjList.Add_SelectionChanged({ $gui = $script:Gui; if ($gui.Model) { Show-PcmGuiObjectCard $gui.Controls.DetObjList.SelectedItem } })
    $timer.Add_Tick({ Invoke-PcmGuiTick })
    $form.Add_Closing({
            if ($script:Gui.Run) {
                $args[1].Cancel = $true
                Add-PcmGuiLine 'This window cannot be closed while a run is going: every change is journaled, wait for the end of the run, or stop it with "Stop after the current object".' 'Warn'
            }
        })
    $form.Add_Closed({ $script:Gui.Timer.Stop(); $script:Gui.Pending = $null; $script:Gui.NetJob = $null; $script:Gui.ExchJob = $null; if ($script:Gui.GroupLookup) { try { $script:Gui.GroupLookup.Process.Kill() } catch { Write-Verbose $_.Exception.Message }; $script:Gui.GroupLookup = $null }; if ($script:GuiNetHttp) { $script:GuiNetHttp.Dispose(); $script:GuiNetHttp = $null } })
    foreach ($name in @('System', 'Light', 'Dark')) { $c['Th_' + $name].IsChecked = (Test-PcmGuiOrdinal $name $Theme) }
    $c.Nav1.IsChecked = $true
    Set-PcmGuiField 'Source' 'Single'
    $g.Updating = 0
    Update-PcmGuiState -Refresh
    return $g
}

function Show-PcmGui {
    <#
    .SYNOPSIS
        Opens the console (Invoke-PraCloudMailbox.ps1 -Gui) and returns when it is closed.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Root, [string]$ConfigPath = '', [string]$Version = '')
    $window = New-PcmGuiWindow -Root $Root -ConfigPath $ConfigPath -Version $Version
    # The files of the runs older than 30 days (the logs and reports of the engine stay).
    try {
        $limit = (Get-Date).AddDays(-30)
        $folder = Join-Path (Join-Path $window.Root 'logs') 'gui'
        if (Test-Path -LiteralPath $folder) { Get-ChildItem -LiteralPath $folder -File -ErrorAction SilentlyContinue | Where-Object { $_.LastWriteTime -lt $limit } | Remove-Item -Force -ErrorAction SilentlyContinue }
    } catch { Write-Verbose $_.Exception.Message }
    # Ctrl+C in the console would stop the command that owns the window, and with it every handler of the window.
    $previousCtrlC = $null
    try { if (-not [Console]::IsInputRedirected) { $previousCtrlC = [Console]::TreatControlCAsInput; [Console]::TreatControlCAsInput = $true } } catch { $previousCtrlC = $null }
    try { $null = $window.Form.ShowDialog() }
    finally {
        if ($null -ne $previousCtrlC) { try { [Console]::TreatControlCAsInput = $previousCtrlC } catch { Write-Verbose $_.Exception.Message } }
        if ($script:Gui -and $script:Gui.Timer) { $script:Gui.Timer.Stop() }
        $script:Gui = $null
    }
}
#endregion

Export-ModuleMember -Function Show-PcmGui, New-PcmGuiWindow, New-PcmGuiRequest, Get-PcmGuiCommand, Get-PcmGuiEngine, Read-PcmGuiEvents, Read-PcmGuiState, Get-PcmGuiBatchSummary,
    Get-PcmGuiBatchEntry, Get-PcmGuiWaveRow, Write-PcmGuiWave, Get-PcmGuiSelectionKey, Test-PcmGuiConfirmation, Format-PcmGuiTime, Get-PcmGuiPrerequisite, Get-PcmGuiRole,
    Get-PcmGuiNetworkWhy, Get-PcmGuiNetworkVerdict, ConvertTo-PcmGuiNativeArgument, New-PcmGuiRunConfig, ConvertTo-PcmGuiDataLiteral, Find-PcmGuiMailbox, Get-PcmGuiOuList, Get-PcmGuiOuMatch,
    Get-PcmGuiGroupInSnapshot, Start-PcmGuiChildProcess, Get-PcmGuiNetworkLight, Get-PcmGuiExchangeLight, Get-PcmGuiSnapshotInfo, Get-PcmGuiSignInLight
