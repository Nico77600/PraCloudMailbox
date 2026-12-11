# What the console knows without running anything: the request of a run and its command line, the events of the engine, the configuration, the snapshot and the
# journal read read-only, the batches, the waves and the lookups made in the snapshot. Pure functions (no window). Dot-sourced by PRA.Gui.psm1.

#region Comparisons and values
# Ordinal comparisons, private to the console: the culture comparison ignores zero-weight characters (a string and the same string followed by U+200B compare as equal), and every
# guard of the console (typed confirmation, batch, environment) must see them as different.
function Test-PcmGuiOrdinal {
    param([AllowNull()][object]$Left, [AllowNull()][object]$Right)
    if ($null -eq $Left -or $null -eq $Right) { return ($null -eq $Left -and $null -eq $Right) }
    return [string]::Equals([string]$Left, [string]$Right, [StringComparison]::OrdinalIgnoreCase)
}

function Test-PcmGuiOrdinalIn {
    param([AllowNull()][object]$Value, [AllowNull()][AllowEmptyCollection()][object]$Set)
    foreach ($item in @($Set)) { if (Test-PcmGuiOrdinal $Value $item) { return $true } }
    return $false
}

function Get-PcmGuiOrdinalUnique {
    <# Distinct strings, first spelling and first order kept, letter case ignored (Select-Object -Unique uses the culture comparison). #>
    param([AllowNull()][AllowEmptyCollection()][object]$Items)
    $seen = New-Object 'Collections.Generic.HashSet[string]' -ArgumentList ([StringComparer]::OrdinalIgnoreCase)
    foreach ($item in @($Items)) { if ($null -ne $item -and $seen.Add([string]$item)) { [string]$item } }
}

function Get-PcmGuiValue {
    param($Object, [string]$Name, $Default = $null)
    if ($null -eq $Object) { return $Default }
    if ($Object -is [Collections.IDictionary]) {
        if ($Object.Contains($Name)) { return $Object[$Name] }
    } elseif ($Object.PSObject.Properties[$Name]) { return $Object.$Name }
    return $Default
}

function Resolve-PcmGuiOfficialValue {
    <# The official spelling of a value (letter case ignored); throws when no member of the set matches. #>
    param([string]$Value, [string[]]$Set)
    foreach ($item in $Set) { if ([string]::Equals($Value, $item, [StringComparison]::OrdinalIgnoreCase)) { return $item } }
    throw ("'{0}' is not one of the accepted values ({1})." -f $Value, ($Set -join ', '))
}

function Test-PcmGuiConfirmation {
    <# The typed confirmation is the name of the action (CONVERT, RECOVER) in any letter case, spaces around it ignored. Compared by character code: an invisible character makes it differ. #>
    param([AllowNull()][AllowEmptyString()][string]$Typed, [AllowNull()][string]$Word)
    if (-not $Word -or $null -eq $Typed) { return $false }
    return [string]::Equals($Typed.Trim(), $Word.Trim(), [StringComparison]::OrdinalIgnoreCase)
}

function ConvertTo-PcmGuiPlural {
    param([int]$Count, [string]$One, [string]$Many)
    if ($Count -eq 1) { return ('{0} {1}' -f $Count, $One) }
    return ('{0} {1}' -f $Count, $Many)
}

function Format-PcmGuiTime {
    <# A UTC time of the store or the journal (ISO 8601) in local time, yyyy-MM-dd HH:mm; '' when empty. #>
    param([AllowEmptyString()][AllowNull()][string]$Value)
    if (-not $Value) { return '' }
    $time = [datetime]::MinValue
    if (-not [datetime]::TryParse($Value, [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::RoundtripKind, [ref]$time)) { return $Value }
    if ($time.Kind -eq [DateTimeKind]::Unspecified) { $time = [datetime]::SpecifyKind($time, [DateTimeKind]::Utc) }
    return $time.ToLocalTime().ToString('yyyy-MM-dd HH:mm', [Globalization.CultureInfo]::InvariantCulture)
}

function Format-PcmGuiDate {
    <# 'Today 14:30' or '11 Nov 2026 23:41' for the list of batches. #>
    param([AllowEmptyString()][AllowNull()][string]$Value)
    $time = [datetime]::MinValue
    if (-not $Value -or -not [datetime]::TryParse($Value, [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::RoundtripKind, [ref]$time)) { return 'date unknown' }
    if ($time.Kind -eq [DateTimeKind]::Unspecified) { $time = [datetime]::SpecifyKind($time, [DateTimeKind]::Utc) }
    $time = $time.ToLocalTime()
    if ($time.Date -eq [datetime]::Today) { return 'Today ' + $time.ToString('HH:mm', [Globalization.CultureInfo]::InvariantCulture) }
    return $time.ToString('d MMM yyyy HH:mm', [Globalization.CultureInfo]::InvariantCulture)
}

function Format-PcmGuiClock {
    param([double]$Seconds)
    $total = [int][Math]::Max(0, [Math]::Floor($Seconds))
    return ('{0:00}:{1:00}' -f [Math]::Floor($total / 60), ($total % 60))
}

function Test-PcmGuiSamePath {
    <# Windows paths ignore the letter case: the FULL paths are compared, not the typed text. #>
    param([AllowEmptyString()][string]$Left, [AllowEmptyString()][string]$Right)
    if (-not $Left.Trim() -or -not $Right.Trim()) { return $false }
    try { $a = [IO.Path]::GetFullPath($Left.Trim()).TrimEnd('\'); $b = [IO.Path]::GetFullPath($Right.Trim()).TrimEnd('\') } catch { return $false }
    return [string]::Equals($a, $b, [StringComparison]::OrdinalIgnoreCase)
}
#endregion

#region The request of a run and its command line
function New-PcmGuiRequest {
    <#
    .SYNOPSIS
        What one run asks of the engine, checked: the same rules as the command line. One source of objects at most (-Identity, -CsvPath, -SearchBase or -Group); -Scope and -MaxObjects go with any of them.
    #>
    param(
        [ValidateSet('Collect', 'Check', 'Convert', 'Recover', 'Schedule')][string]$Action = 'Check',
        [ValidateSet('Preview', 'Apply')][string]$Mode = 'Preview',
        [string]$Batch = '', [string]$Identity = '', [string]$SearchBase = '', [string]$CsvPath = '', [string]$Group = '',
        [ValidateSet('All', 'UsersOnly', 'SharedOnly')][string]$Scope = 'All',
        [int]$MaxObjects = 0, [long]$Snapshot = 0, [string]$Expect = '', [bool]$Once = $false, [bool]$ResolveOnly = $false
    )
    $Action = Resolve-PcmGuiOfficialValue $Action @('Collect', 'Check', 'Convert', 'Recover', 'Schedule')
    $Mode = Resolve-PcmGuiOfficialValue $Mode @('Preview', 'Apply')
    $Scope = Resolve-PcmGuiOfficialValue $Scope @('All', 'UsersOnly', 'SharedOnly')
    if ($Expect) { $Expect = Resolve-PcmGuiOfficialValue $Expect @('Provisioned', 'Deprovisioned', 'Retained') }
    foreach ($value in @($Batch, $Identity, $SearchBase, $CsvPath, $Group, $Expect)) {
        if ($value -match '[\x00-\x1f]') { throw 'A value contains a control character (a pasted line break is the usual cause): retype it.' }
    }
    if ($MaxObjects -lt 0) { throw 'The maximum number of objects must be zero (no limit) or more.' }
    $sources = @(@($Identity, $CsvPath, $SearchBase, $Group) | Where-Object { $_ })
    if ($sources.Count -gt 1) { throw 'Choose one way to pick the objects: one mailbox, an OU, a group or a CSV file, not several.' }
    if ($Action -eq 'Check' -and $Mode -eq 'Apply') { throw 'A check only reads: it never has an Apply.' }
    if ($Action -eq 'Recover' -and -not $Batch) { throw 'Pick the batch to roll back.' }
    if ($Action -eq 'Collect' -and ($Batch -or $SearchBase -or $Group -or $CsvPath)) { throw 'Collect reads Exchange: it takes no batch, OU, group or CSV file.' }
    if ($Action -eq 'Schedule' -and ($Batch -or $Identity -or $SearchBase -or $Group -or $CsvPath -or $MaxObjects -gt 0 -or $Snapshot -gt 0)) { throw 'Scheduling the daily Collect takes no mailbox, batch, OU, group, CSV file or snapshot.' }
    if ($Action -eq 'Schedule' -and ($Expect -or $Once -or $ResolveOnly)) { throw 'Scheduling the daily Collect takes no check option.' }
    if ($Expect -and ($Action -ne 'Check' -or -not $Batch)) { throw 'What the batch should look like is only asked when a check follows a batch.' }
    if ($Once -and $Action -ne 'Check') { throw 'Looking once is only for a check.' }
    if ($ResolveOnly -and ($Action -ne 'Check' -or -not $Group -or $Batch)) { throw 'Looking a group up is only for a check of a group.' }
    $request = [ordered]@{ Action = $Action; Mode = $Mode; Batch = $Batch; Identity = $Identity; SearchBase = $SearchBase; CsvPath = $CsvPath; Group = $Group
        Scope = $Scope; MaxObjects = $MaxObjects; Snapshot = $Snapshot; Expect = $Expect; Once = $Once }
    if ($ResolveOnly) { $request.ResolveOnly = $true }
    return $request
}

function ConvertTo-PcmGuiNativeArgument {
    <# CommandLineToArgvW: backslashes before a quote are doubled, then the text is put between quotes. No shell is used. #>
    param([AllowEmptyString()][string]$Value)
    if ($Value.Contains([string][char]0)) { throw 'NUL is not a valid argument.' }
    $escaped = [regex]::Replace($Value, '(\\*)"', '$1$1\"')
    $escaped = [regex]::Replace($escaped, '(\\+)$', '$1$1')
    return '"' + $escaped + '"'
}

function ConvertTo-PcmGuiShownArgument {
    <#
    A value as an operator would type it: bare when it is plain, otherwise a single-quoted PowerShell literal, which PowerShell never expands (no sub-expression, no variable, no
    escape): the apostrophe AND the typographic quotes that PowerShell also reads as quotes are doubled.
    #>
    param([AllowEmptyString()][string]$Value)
    if ($Value -match '^[A-Za-z0-9_.:\\/][A-Za-z0-9_.:@\\/-]*\z') { return $Value }
    $escaped = $Value.Replace("'", "''")
    foreach ($code in @(0x2018, 0x2019, 0x201A, 0x201B)) { $quote = [string][char]$code; $escaped = $escaped.Replace($quote, $quote + $quote) }
    return "'" + $escaped + "'"
}

function Get-PcmGuiEngine {
    <#
        The PowerShell that runs an action (every action, Collect included): PowerShell 7.6 or later. Returns Ok, Path, Version and the problem when there is none.
    #>
    $candidates = [Collections.Generic.List[string]]::new()
    if ($PSVersionTable.PSEdition -eq 'Core') { $candidates.Add((Join-Path $PSHOME 'pwsh.exe')) }
    $command = Get-Command pwsh.exe -CommandType Application -ErrorAction SilentlyContinue | Select-Object -First 1
    if ($command) { $candidates.Add($command.Source) }
    $candidates.Add((Join-Path $env:ProgramFiles 'PowerShell\7\pwsh.exe'))
    $best = $null
    foreach ($candidate in (Get-PcmGuiOrdinalUnique @($candidates | Where-Object { $_ -and (Test-Path -LiteralPath $_) }))) {
        $text = [regex]::Match([string](Get-Item -LiteralPath $candidate).VersionInfo.ProductVersion, '^\d+(\.\d+){1,3}').Value
        if (-not $text) { continue }
        if ([version]$text -ge [version]'7.6') { return [pscustomobject]@{ Ok = $true; Path = $candidate; Version = $text; Problem = '' } }
        if (-not $best) { $best = "$candidate ($text)" }
    }
    $problem = 'PowerShell 7.6 or later (pwsh.exe) not found: every action runs in PowerShell 7.6 or later (winget install Microsoft.PowerShell).'
    if ($best) { $problem = "PowerShell 7.6 or later needed, found ${best}: every action runs in PowerShell 7.6 or later." }
    return [pscustomobject]@{ Ok = $false; Path = ''; Version = ''; Problem = $problem }
}

function Get-PcmGuiCommand {
    <#
    .SYNOPSIS
        The command line of one run: the same script and parameters as by hand. Apply gets -Force: the console asked its own typed confirmation. Never -NonInteractive: an interactive
        sign-in must be allowed to open its window. Returns FilePath, Tokens, Arguments, Display (as an operator would type it) and NeedsConsoleWindow.
    .PARAMETER BaseConfigPath
        The original configuration file, when -ConfigPath is the copy generated for this run (settings changed in the window).
    #>
    param([Parameter(Mandatory)][string]$Root, [Parameter(Mandatory)][string]$ConfigPath, [Parameter(Mandatory)][Collections.IDictionary]$Request, [string]$Engine = '', [string]$BaseConfigPath = '', [string]$ScriptPath = '')
    if (-not $ScriptPath) { $ScriptPath = Join-Path $Root 'Invoke-PraCloudMailbox.ps1' }
    $action = [string]$Request.Action
    if (-not $Engine) { $Engine = (Get-PcmGuiEngine).Path }
    $mode = if ($Request.Contains('Mode') -and $Request.Mode) { [string]$Request.Mode } else { 'Preview' }
    $options = [Collections.Generic.List[string]]::new()
    # The names of the options are shown as they are; every value goes through ConvertTo-PcmGuiShownArgument.
    $optionNames = [Collections.Generic.HashSet[int]]::new()
    $addName = { param([string]$Text) [void]$optionNames.Add($options.Count); $options.Add($Text) }
    $batchValues = [Collections.Generic.HashSet[int]]::new()
    & $addName '-Action'; $options.Add($action)
    if ($action -ne 'Check') { & $addName '-Mode'; $options.Add($mode) }
    if ($Request.Contains('Scope') -and $Request.Scope -and -not (Test-PcmGuiOrdinal $Request.Scope 'All')) { & $addName '-Scope'; $options.Add([string]$Request.Scope) }
    foreach ($name in @('Batch', 'Identity', 'CsvPath', 'SearchBase', 'Group')) {
        if ($Request.Contains($name) -and $Request[$name]) {
            & $addName ('-' + $name)
            if ($name -eq 'Batch') { [void]$batchValues.Add($options.Count) }
            $options.Add([string]$Request[$name])
        }
    }
    if ($Request.Contains('MaxObjects') -and [int]$Request.MaxObjects -gt 0) { & $addName '-MaxObjects'; $options.Add([string][int]$Request.MaxObjects) }
    if ($Request.Contains('Snapshot') -and [long]$Request.Snapshot -gt 0) { & $addName '-Snapshot'; $options.Add([string][long]$Request.Snapshot) }
    if ($Request.Contains('Expect') -and $Request.Expect) { & $addName '-Expect'; $options.Add([string]$Request.Expect) }
    if ($Request.Contains('Once') -and [bool]$Request.Once) { & $addName '-Once' }
    if ($Request.Contains('ResolveOnly') -and [bool]$Request.ResolveOnly) { & $addName '-ResolveOnly' }
    $tokens = [Collections.Generic.List[string]]::new()
    foreach ($token in @('-NoProfile', '-STA', '-File', $ScriptPath)) { $tokens.Add($token) }
    foreach ($token in $options) { $tokens.Add($token) }
    $tokens.Add('-ConfigPath'); $tokens.Add($ConfigPath)
    if ($BaseConfigPath) { $tokens.Add('-BaseConfigPath'); $tokens.Add($BaseConfigPath) }
    if ($mode -eq 'Apply' -and $action -ne 'Check') { $tokens.Add('-Force') }
    # As an operator would type it in the package folder: the script as .\Invoke-PraCloudMailbox.ps1, the original configuration file only when it is not the default one.
    $shown = [Collections.Generic.List[string]]::new()
    $shown.Add('.\Invoke-PraCloudMailbox.ps1')
    for ($i = 0; $i -lt $options.Count; $i++) { $shown.Add($(if ($optionNames.Contains($i)) { $options[$i] } elseif ($batchValues.Contains($i)) { ConvertTo-PcmBatchArgument $options[$i] } else { ConvertTo-PcmGuiShownArgument $options[$i] })) }
    $shownConfig = if ($BaseConfigPath) { $BaseConfigPath } else { $ConfigPath }
    $defaultConfig = Join-Path $Root 'config\PraCloudMailbox.config.psd1'
    if (-not (Test-PcmGuiSamePath $shownConfig $defaultConfig)) { $shown.Add('-ConfigPath'); $shown.Add((ConvertTo-PcmGuiShownArgument $shownConfig)) }
    if ($mode -eq 'Apply' -and $action -ne 'Check') { $shown.Add('-Force') }
    return [pscustomobject]@{
        FilePath = $Engine; Tokens = $tokens.ToArray(); NeedsConsoleWindow = $true
        Arguments = (@($tokens | ForEach-Object { ConvertTo-PcmGuiShownTokenForProcess $_ }) -join ' ')
        Display = ($shown -join ' ')
    }
}

function ConvertTo-PcmGuiShownTokenForProcess {
    <# One token of the command line given to CreateProcess: plain tokens bare, everything else quoted for CommandLineToArgvW. #>
    param([AllowEmptyString()][string]$Value)
    if ($Value -match '^[A-Za-z0-9_.:-]+$') { return $Value }
    return ConvertTo-PcmGuiNativeArgument $Value
}
#endregion

#region Events of the engine
function Read-PcmGuiEvents {
    <# The events written since Position (complete lines only: the run may be writing the next one). Returns the events and the new position. #>
    param([Parameter(Mandatory)][string]$Path, [long]$Position = 0)
    $none = [pscustomobject]@{ Events = @(); Position = $Position; HasPartial = $false }
    if (-not (Test-Path -LiteralPath $Path)) { return $none }
    $stream = [IO.File]::Open($Path, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::ReadWrite)
    try {
        if ($stream.Length -le $Position) { return $none }
        [void]$stream.Seek($Position, [IO.SeekOrigin]::Begin)
        $buffer = New-Object byte[] ([int]($stream.Length - $Position))
        $read = $stream.Read($buffer, 0, $buffer.Length)
    } finally { $stream.Dispose() }
    $last = -1
    for ($i = $read - 1; $i -ge 0; $i--) { if ($buffer[$i] -eq 10) { $last = $i; break } }
    $partial = $last -lt ($read - 1)
    if ($last -lt 0) { return [pscustomobject]@{ Events = @(); Position = $Position; HasPartial = $partial } }
    $text = [Text.Encoding]::UTF8.GetString($buffer, 0, $last + 1).TrimStart([char]0xFEFF)
    $events = [Collections.Generic.List[object]]::new()
    foreach ($line in $text.Split([char]10)) {
        if (-not $line.Trim()) { continue }
        try { $events.Add(($line | ConvertFrom-PcmJson)) } catch { $events.Add([pscustomobject]@{ kind = 'item'; status = 'Info'; text = $line.Trim(); identity = '' }) }
    }
    return [pscustomobject]@{ Events = $events.ToArray(); Position = $Position + $last + 1; HasPartial = $partial }
}
#endregion

#region The configuration, the snapshot and the journal, read-only
function Read-PcmGuiState {
    <#
        What the console shows, read without changing anything: the configuration, the snapshots and the objects of the one in use, the batches of the journal with their objects. A file
        that cannot be read is reported in the state (ConfigError, SnapshotError, JournalError), never thrown.
    #>
    param([Parameter(Mandatory)][string]$Root, [Parameter(Mandatory)][string]$ConfigPath, [long]$SnapshotId = 0)
    $state = [pscustomobject]@{ Root = $Root; ConfigPath = $ConfigPath; Config = $null; ConfigError = ''; Snapshot = $null; Snapshots = @(); Objects = @()
        Permissions = 0; SnapshotError = ''; SnapshotExists = $false; Batches = @(); Items = @(); JournalError = ''; JournalExists = $false; Read = (Get-Date) }
    try { $state.Config = Import-PcmConfiguration -Path $ConfigPath -Root $Root }
    catch { $state.ConfigError = $_.Exception.Message; return $state }
    $config = $state.Config
    $state.SnapshotExists = Test-Path -LiteralPath $config.Store.Path
    if ($state.SnapshotExists) {
        try {
            $connection = Open-PcmStore -Path $config.Store.Path -Root $Root -ReadOnly -RefuseForeignObjects ([bool](Get-PcmValue $config.Store 'RefuseForeignObjects' $true))
            try {
                $state.Snapshots = @(Get-PcmSnapshotList $connection)
                $state.Snapshot = if ($SnapshotId -gt 0) { Get-PcmSnapshot $connection -Id $SnapshotId } else { Get-PcmSnapshot $connection }
                if ($state.Snapshot) {
                    $id = [long]$state.Snapshot.id
                    $state.Objects = @(Invoke-PcmSql $connection 'SELECT object_guid, kind, user_principal_name, primary_smtp_address, sam_account_name, name, display_name, distinguished_name, organizational_unit FROM mailbox WHERE snapshot_id = @id ORDER BY rowid' @{ id = $id } -As Rows)
                    $state.Permissions = [int](Invoke-PcmSql $connection 'SELECT COUNT(*) FROM permission WHERE snapshot_id = @id' @{ id = $id } -As Scalar)
                }
            } finally { Close-PcmStore $connection }
        } catch { $state.SnapshotError = $_.Exception.Message }
    }
    $state.JournalExists = Test-Path -LiteralPath $config.Store.JournalPath
    if ($state.JournalExists) {
        try {
            $journal = Open-PcmStore -Path $config.Store.JournalPath -Root $Root -Kind Journal -ReadOnly -RefuseForeignObjects ([bool](Get-PcmValue $config.Store 'RefuseForeignObjects' $true))
            try {
                $state.Batches = @(Invoke-PcmSql $journal 'SELECT * FROM batch ORDER BY created_utc DESC' -As Rows)
                $state.Items = @(Invoke-PcmSql $journal 'SELECT batch_id, object_guid, kind, identity, step, status, message FROM batch_item' -As Rows)
            } finally { Close-PcmStore $journal }
        } catch { $state.JournalError = $_.Exception.Message }
    }
    return $state
}

$script:GuiIntegrityCache = $null

function Get-PcmGuiFileStamp {
    <# Where each file is, how long it is and when it was last written (a file that is not there is named as missing): what tells that a file changed without reading it. #>
    param([Parameter(Mandatory)][string[]]$Path)
    return (@($Path | ForEach-Object {
                $file = [IO.FileInfo]::new($_)
                if ($file.Exists) { '{0}:{1}:{2}' -f $file.FullName, $file.Length, $file.LastWriteTimeUtc.Ticks } else { $_ + ':missing' }
            }) -join '|')
}

function Get-PcmGuiSnapshotInfo {
    <#
        What the Setup page says about the snapshot file: Path, Exists, Id, Taken, AgeHours, MaxAgeDays, Error, and Integrity (Verified, Not verifiable or Changed: the file against the
        .sha256 that Collect wrote beside it; empty when there is no file) with IntegrityDetail, the plain sentence for the operator.
    #>
    param([Parameter(Mandatory)]$State)
    if (-not $State.Config) { return $null }
    $info = [ordered]@{ Path = [string]$State.Config.Store.Path; Exists = [bool]$State.SnapshotExists; Id = 0; Taken = ''; AgeHours = 0.0; MaxAgeDays = [int]$State.Config.Store.MaxSnapshotAgeDays; Error = [string]$State.SnapshotError
        Integrity = ''; IntegrityDetail = '' }
    if ($info.Exists) {
        # The file is hashed once, then again only when its length or its time of last write (or those of its .sha256 file) change: the window asks for this at every keystroke.
        $backupFolder = [string]$State.Config.Store.BackupFolder
        $stamp = '{0}|{1}' -f $backupFolder, (Get-PcmGuiFileStamp -Path @($info.Path, ($info.Path + '.sha256')))
        if ($script:GuiIntegrityCache -and [string]::Equals($script:GuiIntegrityCache.Stamp, $stamp, [StringComparison]::OrdinalIgnoreCase)) {
            $info.Integrity = $script:GuiIntegrityCache.Integrity; $info.IntegrityDetail = $script:GuiIntegrityCache.Detail
        }
        else {
            try {
                $check = Test-PcmSnapshotHash -Path $info.Path -BackupFolder $backupFolder
                $info.Integrity = switch ($check.State) { 'Verified' { 'Verified' } 'Changed' { 'Changed' } default { 'Not verifiable' } }
                $info.IntegrityDetail = [string]$check.Message
            } catch { $info.Integrity = ''; $info.IntegrityDetail = '' }
            $script:GuiIntegrityCache = @{ Stamp = $stamp; Integrity = $info.Integrity; Detail = $info.IntegrityDetail }
        }
    }
    if ($State.Snapshot) {
        $info.Id = [long]$State.Snapshot.id
        $finished = [string](Get-PcmGuiValue $State.Snapshot 'finished_utc' '')
        $info.Taken = Format-PcmGuiTime $finished
        $time = [datetime]::MinValue
        if ($finished -and [datetime]::TryParse($finished, [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::RoundtripKind, [ref]$time)) { $info.AgeHours = ([datetime]::UtcNow - $time.ToUniversalTime()).TotalHours }
    }
    return [pscustomobject]$info
}

function Get-PcmGuiBatchSummary {
    <#
        One line per Convert batch: its objects, its status, and how far its Recover went. An object is waiting for Recover when it was converted (at least started) and no Recover batch of
        this Convert batch finished it.
    #>
    param([Parameter(Mandatory)][object]$State)
    $itemsByBatch = @{}
    foreach ($item in $State.Items) {
        $key = ([string]$item.batch_id).ToLowerInvariant()
        if (-not $itemsByBatch.ContainsKey($key)) { $itemsByBatch[$key] = [Collections.Generic.List[object]]::new() }
        $itemsByBatch[$key].Add($item)
    }
    $summary = [Collections.Generic.List[object]]::new()
    foreach ($batch in @($State.Batches | Where-Object { $_.action -eq 'Convert' })) {
        $id = [string]$batch.id
        $items = @(if ($itemsByBatch.ContainsKey($id.ToLowerInvariant())) { $itemsByBatch[$id.ToLowerInvariant()] })
        $recovers = @($State.Batches | Where-Object { $_.action -eq 'Recover' -and (Test-PcmGuiOrdinal ([string]$_.convert_batch) $id) })
        $back = New-Object 'Collections.Generic.HashSet[string]' -ArgumentList ([StringComparer]::OrdinalIgnoreCase)
        foreach ($recover in $recovers) {
            $rid = ([string]$recover.id).ToLowerInvariant()
            if ($itemsByBatch.ContainsKey($rid)) { foreach ($done in @($itemsByBatch[$rid] | Where-Object { $_.status -eq 'Done' })) { [void]$back.Add([string]$done.object_guid) } }
        }
        $converted = @($items | Where-Object { $_.step -and $_.status -ne 'Skipped' })
        $waiting = @($converted | Where-Object { -not $back.Contains([string]$_.object_guid) })
        # A rollback is interrupted when it did not end or failed, or when it ended with objects of its own that are not back yet. One that ended with all its objects back is a wave that finished.
        $openRecovers = [Collections.Generic.List[object]]::new(); $undone = [Collections.Generic.List[object]]::new()
        $undoneSeen = New-Object 'Collections.Generic.HashSet[string]' -ArgumentList ([StringComparer]::OrdinalIgnoreCase)
        foreach ($recover in $recovers) {
            $rid = ([string]$recover.id).ToLowerInvariant()
            $own = @(if ($itemsByBatch.ContainsKey($rid)) { $itemsByBatch[$rid] | Where-Object { $_.status -notin @('Done', 'Skipped') -and -not $back.Contains([string]$_.object_guid) } })
            if ($recover.status -in @('Running', 'Failed') -or ($recover.status -eq 'Partial' -and $own.Count)) {
                $openRecovers.Add($recover)
                foreach ($item in $own) { if ($undoneSeen.Add([string]$item.object_guid)) { $undone.Add($item) } }
            }
        }
        $wave = @(if ($undone.Count -and $undone.Count -lt $waiting.Count) { foreach ($item in $undone) { [pscustomobject]@{ Guid = [string]$item.object_guid; Name = [string]$item.identity } } })
        $left = @($items | Where-Object { $_.status -in @('Planned', 'Running', 'Failed') })
        $recover = if (-not $recovers.Count) { if ($converted.Count) { 'Not started' } else { '-' } }
            elseif (@($recovers | Where-Object { $_.status -eq 'Complete' }).Count -and -not $waiting.Count) { 'Complete' }
            else { 'Partial: {0} of {1} back' -f ($converted.Count - $waiting.Count), $converted.Count }
        $tone = if ($recover -eq 'Complete') { 'Success' } elseif ($recover -like 'Partial*') { 'Caution' } else { 'Secondary' }
        $summary.Add([pscustomobject]@{ Id = $id; Created = (Format-PcmGuiTime ([string]$batch.created_utc)); CreatedUtc = [string]$batch.created_utc
                Status = [string]$batch.status; Objects = $items.Count; Users = @($items | Where-Object { $_.kind -eq 'User' }).Count
                Shared = @($items | Where-Object { $_.kind -ne 'User' }).Count; Converted = $converted.Count; Waiting = $waiting.Count; Left = $left.Count
                Recover = $recover; Tone = $tone; Items = $items; Back = $back; Account = [string]$batch.account; Environment = [string](Get-PcmGuiValue $batch 'environment' '')
                SnapshotId = [string](Get-PcmGuiValue $batch 'snapshot_id' ''); Recovers = $recovers; OpenRecovers = $openRecovers.ToArray(); Undone = $undone.Count; Wave = $wave })
    }
    return $summary.ToArray()
}

function Get-PcmGuiBatchEntry {
    <#
    .SYNOPSIS
        The rows of the batch list of the Task page for a task: the batches of the journal with what can be done with them. Selectable = false greys a row.
    .PARAMETER Kind
        ContinueConvert (a Convert batch with objects left), Rollback (a Convert batch with mailboxes in the cloud), ContinueRollback (a rollback that stopped), Follow (any batch, for a check).
    #>
    param([Parameter(Mandatory)][object]$State, [Parameter(Mandatory)][ValidateSet('ContinueConvert', 'Rollback', 'ContinueRollback', 'Follow')][string]$Kind)
    $rows = [Collections.Generic.List[object]]::new()
    $row = {
        param($Title, $Sub, $State_, $Level, $Selectable, $Glyph, $BatchId, $Environment, $Action, $Wave = @())
        [Dynamic.ExpandoObject]$object = [Dynamic.ExpandoObject]::new()
        foreach ($pair in @{ Title = $Title; Sub = $Sub; State = $State_; Level = $Level; Selectable = $Selectable; Glyph = $Glyph; BatchId = $BatchId; Environment = $Environment; Action = $Action; Wave = @($Wave) }.GetEnumerator()) { $object.($pair.Key) = $pair.Value }
        return , $object
    }
    $convertGlyph = [string][char]0xE753; $recoverGlyph = [string][char]0xE7A7
    $summary = if ($Kind -eq 'Follow') { @() } else { @(Get-PcmGuiBatchSummary -State $State) }
    if ($Kind -eq 'Follow') {
        $objectCount = New-Object 'Collections.Generic.Dictionary[string,int]' -ArgumentList ([StringComparer]::OrdinalIgnoreCase)
        foreach ($item in @($State.Items)) { $objectCount[[string]$item.batch_id] = 1 + $(if ($objectCount.ContainsKey([string]$item.batch_id)) { $objectCount[[string]$item.batch_id] } else { 0 }) }
        foreach ($entry in @($State.Batches | Sort-Object { [string]$_.created_utc } -Descending)) {
            $isRecover = $entry.action -eq 'Recover'
            $own = [pscustomobject]@{ Count = $(if ($objectCount.ContainsKey([string]$entry.id)) { $objectCount[[string]$entry.id] } else { 0 }) }
            $sub = 'Batch {0} · snapshot #{1} · {2}' -f $entry.id, (Get-PcmGuiValue $entry 'snapshot_id' '?'), (ConvertTo-PcmGuiPlural $own.Count 'object' 'objects')
            if ($isRecover -and $entry.convert_batch) { $sub += ' · rolls back {0}' -f $entry.convert_batch }
            $level = switch ([string]$entry.status) { 'Complete' { 'Ok' } 'Failed' { 'Fail' } default { 'Warn' } }
            $rows.Add((& $row ('{0} · {1}' -f $entry.action, (Format-PcmGuiDate ([string]$entry.created_utc))) $sub ([string]$entry.status) $level $true $(if ($isRecover) { $recoverGlyph } else { $convertGlyph }) ([string]$entry.id) ([string](Get-PcmGuiValue $entry 'environment' '')) ([string]$entry.action)))
        }
        return $rows.ToArray()
    }
    foreach ($batch in $summary) {
        $subBase = 'Batch {0} · snapshot #{1}' -f $batch.Id, $(if ($batch.SnapshotId) { $batch.SnapshotId } else { '?' })
        switch ($Kind) {
            'ContinueConvert' {
                $done = $batch.Objects - $batch.Left
                $selectable = $batch.Left -gt 0 -or ($batch.Status -in @('Partial', 'Running', 'Failed'))
                $reason = switch ($batch.Status) { 'Failed' { ' (it failed)' } 'Running' { ' (it did not end)' } 'Partial' { ' (it stopped)' } default { '' } }
                $sub = '{0} · {1}, {2} done, {3} left{4}' -f $subBase, (ConvertTo-PcmGuiPlural $batch.Objects 'object' 'objects'), $done, $batch.Left, $reason
                $rows.Add((& $row ('Convert · ' + (Format-PcmGuiDate $batch.CreatedUtc)) $sub $(if ($selectable) { 'Can be continued' } else { 'Complete' }) $(if ($selectable) { 'Warn' } else { 'Ok' }) $selectable $convertGlyph $batch.Id $batch.Environment 'Convert'))
            }
            'Rollback' {
                $selectable = $batch.Waiting -gt 0
                $state_ = if ($batch.Waiting -gt 0 -and $batch.Recover -like 'Partial*') { 'Partly rolled back' } elseif ($batch.Waiting -gt 0) { 'Can be rolled back' } elseif ($batch.Converted -gt 0) { 'Rolled back' } else { 'Nothing in the cloud' }
                $level = if ($state_ -eq 'Partly rolled back') { 'Warn' } elseif ($selectable) { 'Ok' } else { 'Info' }
                $sub = '{0} · {1}, {2} in the cloud' -f $subBase, (ConvertTo-PcmGuiPlural $batch.Objects 'object' 'objects'), $batch.Waiting
                if ($batch.Converted -gt $batch.Waiting) { $sub += ', {0} already rolled back' -f ($batch.Converted - $batch.Waiting) }
                $rows.Add((& $row ('Convert · ' + (Format-PcmGuiDate $batch.CreatedUtc)) $sub $state_ $level $selectable $recoverGlyph $batch.Id $batch.Environment 'Convert'))
            }
            'ContinueRollback' {
                $open = @($batch.OpenRecovers)
                if (-not $open.Count) { continue }
                $reason = switch ([string]$open[0].status) { 'Failed' { 'it failed' } 'Running' { 'it did not end' } default { 'it stopped' } }
                $sub = if ($batch.Wave.Count) { '{0} · {1} of the interrupted wave still in the cloud ({2})' -f $subBase, $batch.Wave.Count, $reason } else { '{0} · {1} still in the cloud ({2})' -f $subBase, $batch.Waiting, $reason }
                $rows.Add((& $row ('Rollback · ' + (Format-PcmGuiDate ([string]$open[0].created_utc))) $sub 'Can be continued' 'Warn' ($batch.Waiting -gt 0) $recoverGlyph $batch.Id $batch.Environment 'Recover' $batch.Wave))
            }
        }
    }
    return $rows.ToArray()
}

function Get-PcmGuiWaveRow {
    <# The mailboxes of a Convert batch that are in the cloud (converted, not rolled back), for the grid of a wave: Guid, Name, Upn, Type, Result. #>
    param([Parameter(Mandatory)][object]$State, [Parameter(Mandatory)][string]$BatchId)
    $batch = @(Get-PcmGuiBatchSummary -State $State | Where-Object { Test-PcmGuiOrdinal $_.Id $BatchId }) | Select-Object -First 1
    if (-not $batch) { return @() }
    $names = @{}
    foreach ($object in $State.Objects) { $names[([string]$object.object_guid).ToLowerInvariant()] = $object }
    $rows = [Collections.Generic.List[object]]::new()
    foreach ($item in @($batch.Items | Where-Object { $_.step -and $_.status -ne 'Skipped' -and -not $batch.Back.Contains([string]$_.object_guid) })) {
        $object = $names[([string]$item.object_guid).ToLowerInvariant()]
        $name = if ($object -and $object.display_name) { [string]$object.display_name } elseif ($object -and $object.name) { [string]$object.name } else { [string]$item.identity }
        $rows.Add([pscustomobject]@{ Guid = [string]$item.object_guid; Name = $name; Upn = [string]$item.identity; Type = $(if ($item.kind -eq 'User') { 'User' } else { 'Shared' })
                Result = $(if ($item.status -eq 'Done') { 'Active in Exchange Online' } else { 'Conversion not finished ({0})' -f $item.status }) })
    }
    return $rows.ToArray()
}

function Write-PcmGuiWave {
    <# The objects ticked for a wave, as the CSV given to -CsvPath: a column Identity (the object ID) and a column Name for the reader. #>
    param([Parameter(Mandatory)][string]$Folder, [Parameter(Mandatory)][string]$Name, [Parameter(Mandatory)][object[]]$Rows)
    $null = New-Item -ItemType Directory -Path $Folder -Force
    $path = Join-Path $Folder ('wave-{0}-{1}.csv' -f $Name, (Get-Date).ToString('yyyyMMdd-HHmmss-fff', [Globalization.CultureInfo]::InvariantCulture))
    $lines = [Collections.Generic.List[string]]::new()
    $lines.Add('Identity,Name')
    foreach ($row in $Rows) { $lines.Add(('{0},"{1}"' -f $row.Guid, ([string]$row.Name).Replace('"', "'"))) }
    [IO.File]::WriteAllLines($path, $lines, (New-Object Text.UTF8Encoding($true)))
    return $path
}
#endregion

#region Lookups made in the snapshot (no engine, no cloud)
$script:GuiObjectIndex = $null

function Get-PcmGuiObjectCache {
    <#
        The mailboxes of the snapshot arranged for lookups, built once for each state that is read: ByGuid (by object ID), ByName (every text that names a mailbox: sign-in name, e-mail address,
        account name, name, display name, object ID; a list of mailboxes each), and the organizational unit and distinguished name of each mailbox. Letter case is ignored.
    #>
    param([Parameter(Mandatory)][object]$State)
    if ($script:GuiObjectIndex -and [object]::ReferenceEquals($script:GuiObjectIndex.State, $State)) { return $script:GuiObjectIndex }
    $comparer = [StringComparer]::OrdinalIgnoreCase
    $byGuid = New-Object 'Collections.Generic.Dictionary[string,object]' -ArgumentList $comparer
    $byName = New-Object 'Collections.Generic.Dictionary[string,Collections.Generic.List[object]]' -ArgumentList $comparer
    $objects = @($State.Objects)
    $units = [string[]]::new($objects.Count); $names = [string[]]::new($objects.Count)
    for ($i = 0; $i -lt $objects.Count; $i++) {
        $object = $objects[$i]
        $guid = [string]$object.object_guid
        if ($guid -and -not $byGuid.ContainsKey($guid)) { $byGuid[$guid] = $object }
        foreach ($field in 'object_guid', 'user_principal_name', 'primary_smtp_address', 'sam_account_name', 'name', 'display_name') {
            $property = $object.PSObject.Properties[$field]
            if (-not $property) { continue }
            $text = [string]$property.Value
            if (-not $text) { continue }
            if (-not $byName.ContainsKey($text)) { $byName[$text] = [Collections.Generic.List[object]]::new() }
            if (-not $byName[$text].Contains($object)) { $byName[$text].Add($object) }
        }
        $units[$i] = [string](Get-PcmGuiValue $object 'organizational_unit' '')
        $names[$i] = [string](Get-PcmGuiValue $object 'distinguished_name' '')
    }
    $script:GuiObjectIndex = @{ State = $State; Objects = $objects; ByGuid = $byGuid; ByName = $byName; Unit = $units; Dn = $names }
    return $script:GuiObjectIndex
}

function Get-PcmGuiObjectIndex {
    <# The mailboxes of the snapshot by object ID, letter case ignored. #>
    param([Parameter(Mandatory)][object]$State)
    return (Get-PcmGuiObjectCache -State $State).ByGuid
}

function Find-PcmGuiMailbox {
    <# The mailboxes of the snapshot that a text names: sign-in name, e-mail address, account name, name, display name or ID, letter case ignored. #>
    param([Parameter(Mandatory)][object]$State, [AllowEmptyString()][string]$Text)
    $key = $Text.Trim()
    if (-not $key) { return @() }
    $guid = [guid]::Empty
    if ([guid]::TryParse($key, [ref]$guid)) { $key = $guid.ToString() }
    $list = $null
    if ((Get-PcmGuiObjectCache -State $State).ByName.TryGetValue($key, [ref]$list)) { return $list.ToArray() }
    return @()
}

function Get-PcmGuiOuList {
    <# The organizational units of the snapshot with the number of mailboxes under each (sub-OUs included): Name (the path shown by Exchange, contoso.com/Paris) and Count. #>
    param([Parameter(Mandatory)][object]$State)
    $counts = New-Object 'Collections.Generic.Dictionary[string,int]' -ArgumentList ([StringComparer]::OrdinalIgnoreCase)
    foreach ($object in $State.Objects) {
        $path = [string](Get-PcmGuiValue $object 'organizational_unit' '')
        if (-not $path) { continue }
        $parts = $path.Split('/')
        for ($depth = 2; $depth -le $parts.Count; $depth++) {
            $name = ($parts[0..($depth - 1)]) -join '/'
            if ($counts.ContainsKey($name)) { $counts[$name]++ } else { $counts[$name] = 1 }
        }
    }
    return @($counts.Keys | Sort-Object | ForEach-Object { [pscustomobject]@{ Name = [string]$_; Count = [int]$counts[$_] } })
}

function Get-PcmGuiOuMatch {
    <# The mailboxes of the snapshot under an OU given as a path (contoso.com/Paris) or a distinguished name (OU=Paris,DC=contoso,DC=com), sub-OUs included. #>
    param([Parameter(Mandatory)][object]$State, [AllowEmptyString()][string]$Text)
    $key = $Text.Trim().TrimEnd('/')
    if (-not $key) { return @() }
    $isDn = $key -match '^(OU|DC|CN)\s*=' -and $key.Contains('=')
    $cache = Get-PcmGuiObjectCache -State $State
    $found = [Collections.Generic.List[object]]::new()
    $suffix = ',' + $key; $prefix = $key + '/'
    for ($i = 0; $i -lt $cache.Objects.Count; $i++) {
        if ($isDn) {
            $dn = $cache.Dn[$i]
            if ($dn.EndsWith($suffix, [StringComparison]::OrdinalIgnoreCase) -or [string]::Equals($dn, $key, [StringComparison]::OrdinalIgnoreCase)) { $found.Add($cache.Objects[$i]) }
            continue
        }
        $ou = $cache.Unit[$i]
        if ([string]::Equals($ou, $key, [StringComparison]::OrdinalIgnoreCase) -or $ou.StartsWith($prefix, [StringComparison]::OrdinalIgnoreCase)) { $found.Add($cache.Objects[$i]) }
    }
    return $found.ToArray()
}

function Get-PcmGuiGroupInSnapshot {
    <#
    .SYNOPSIS
        Is this group one that Collect captured in the snapshot? Reads the groups and members of the snapshot, read-only.
    .OUTPUTS
        HasTables (the snapshot knows captured groups), Count (groups that match), Name, Members (people and mailboxes, nested groups followed), Mailboxes, Skipped, Candidates, Error.
    #>
    param([Parameter(Mandatory)][object]$State, [AllowEmptyString()][string]$Value)
    $answer = [pscustomobject]@{ HasTables = $false; Count = 0; Name = ''; Members = 0; Mailboxes = 0; Skipped = 0; Candidates = @(); Error = '' }
    if (-not $State.Config -or -not $State.Snapshot -or -not $Value.Trim()) { return $answer }
    try {
        $connection = Open-PcmStore -Path $State.Config.Store.Path -Root $State.Root -ReadOnly -RefuseForeignObjects ([bool](Get-PcmValue $State.Config.Store 'RefuseForeignObjects' $true))
        try {
            $found = Find-PcmTargetGroup $connection ([long]$State.Snapshot.id) $Value
            $answer.HasTables = [bool]$found.HasTables
            $groups = @($found.Groups)
            $answer.Count = $groups.Count
            $answer.Candidates = @($groups | ForEach-Object { [string]$_.name })
            if ($groups.Count -eq 1) {
                $group = $groups[0]
                $answer.Name = [string]$group.name
                $members = @(Invoke-PcmSql $connection 'SELECT member_guid, member_class FROM target_member WHERE snapshot_id = @id AND group_guid = @g COLLATE NOCASE' @{ id = [long]$State.Snapshot.id; g = [string]$group.group_guid } -As Rows)
                $guids = New-Object 'Collections.Generic.HashSet[string]' -ArgumentList ([StringComparer]::OrdinalIgnoreCase)
                foreach ($object in $State.Objects) { [void]$guids.Add([string]$object.object_guid) }
                $people = @($members | Where-Object { -not (Test-PcmGuiOrdinal $_.member_class 'Group') })
                $distinct = Get-PcmGuiOrdinalUnique @($people | ForEach-Object { [string]$_.member_guid })
                $answer.Members = @($distinct).Count
                $answer.Mailboxes = @($distinct | Where-Object { $guids.Contains([string]$_) }).Count
                $answer.Skipped = $answer.Members - $answer.Mailboxes
            }
        } finally { Close-PcmStore $connection }
    } catch { $answer.Error = $_.Exception.Message }
    return $answer
}

function Get-PcmGuiSnapshotFact {
    <# What the snapshot holds about one object, as lines of text for the object card of the Run page. #>
    param([Parameter(Mandatory)][object]$State, [AllowEmptyString()][string]$Identity)
    if (-not $State.Config -or -not $State.Snapshot -or -not $Identity) { return 'Nothing in the snapshot for this object.' }
    $match = @(Find-PcmGuiMailbox -State $State -Text $Identity) | Select-Object -First 1
    if (-not $match) { return 'Nothing in the snapshot for this object.' }
    $lines = [Collections.Generic.List[string]]::new()
    $lines.Add(('Snapshot #{0} ({1})' -f $State.Snapshot.id, (Format-PcmGuiTime ([string](Get-PcmGuiValue $State.Snapshot 'finished_utc' '')))))
    try {
        $connection = Open-PcmStore -Path $State.Config.Store.Path -Root $State.Root -ReadOnly -RefuseForeignObjects ([bool](Get-PcmValue $State.Config.Store 'RefuseForeignObjects' $true))
        try {
            $row = @(Invoke-PcmSql $connection 'SELECT email_addresses_json, recipient_type_details, organizational_unit FROM mailbox WHERE snapshot_id = @id AND object_guid = @g COLLATE NOCASE' @{ id = [long]$State.Snapshot.id; g = [string]$match.object_guid } -As Rows) | Select-Object -First 1
            if ($row -and $row.email_addresses_json) { foreach ($address in @($row.email_addresses_json | ConvertFrom-PcmJson)) { foreach ($one in @($address)) { $lines.Add(([string]$one -replace '^smtp:', 'SMTP ')) } } }
            else { $lines.Add('SMTP ' + [string]$match.primary_smtp_address) }
            $lines.Add('Mailbox type: ' + $(if ($row -and $row.recipient_type_details) { [string]$row.recipient_type_details } else { ([string]$match.kind).ToLowerInvariant() }))
            if ($row -and $row.organizational_unit) { $lines.Add('OU: ' + [string]$row.organizational_unit) }
        } finally { Close-PcmStore $connection }
    } catch { $lines.Add('SMTP ' + [string]$match.primary_smtp_address); $lines.Add('Mailbox type: ' + ([string]$match.kind).ToLowerInvariant()) }
    return ($lines -join "`r`n")
}
#endregion
