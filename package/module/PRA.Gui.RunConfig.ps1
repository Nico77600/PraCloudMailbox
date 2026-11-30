# The configuration of one run started from the window. What the operator changes in the window is for THIS RUN ONLY: the configuration file is never
# written. The changed settings are written to a generated copy of the file (logs\gui\run-<id>\effective.config.psd1), which the engine reads with
# -ConfigPath, while -BaseConfigPath names the original file so that the log, the report and the next steps can say what differs from it.
# Dot-sourced by PRA.Gui.psm1.

function Initialize-PcmGuiFolder {
    <# Creates a missing folder (and its parents) readable by the current account, SYSTEM and the administrators only; an existing folder is left as it is. A folder that cannot be created or made private is an error. #>
    param([Parameter(Mandatory)][string]$Path)
    Initialize-PcmPrivateFolder -Path $Path
}

function ConvertTo-PcmGuiDataLiteral {
    <# A hashtable of text, numbers, booleans, lists and sections as the text of a PowerShell data file (.psd1). #>
    param([AllowNull()]$Value, [int]$Indent = 0)
    $pad = ' ' * $Indent
    if ($Value -is [Collections.IDictionary]) {
        $lines = [Collections.Generic.List[string]]::new()
        $lines.Add('@{')
        foreach ($key in @($Value.Keys | Sort-Object { [string]$_ })) {
            $lines.Add(("{0}    {1} = {2}" -f $pad, ('' + $key), (ConvertTo-PcmGuiDataLiteral $Value[$key] ($Indent + 4))))
        }
        $lines.Add($pad + '}')
        return ($lines -join "`r`n")
    }
    if ($Value -is [bool]) { return $(if ($Value) { '$true' } else { '$false' }) }
    if ($null -eq $Value) { return "''" }
    if ($Value -is [int] -or $Value -is [long] -or $Value -is [double]) { return [string]::Format([Globalization.CultureInfo]::InvariantCulture, '{0}', $Value) }
    if ($Value -is [Collections.IEnumerable] -and $Value -isnot [string]) {
        $items = @($Value | ForEach-Object { ConvertTo-PcmGuiDataLiteral $_ ($Indent + 4) })
        return '@(' + ($items -join ', ') + ')'
    }
    $text = [string]$Value
    $text = $text.Replace("'", "''")
    foreach ($code in @(0x2018, 0x2019, 0x201A, 0x201B)) { $quote = [string][char]$code; $text = $text.Replace($quote, $quote + $quote) }
    return "'" + $text + "'"
}

function Get-PcmGuiOverrideKey {
    <# The dotted names of the settings of an overrides table (Cloud.TenantId). #>
    param([Collections.IDictionary]$Overrides, [string]$Prefix = '')
    foreach ($key in @($Overrides.Keys | ForEach-Object { [string]$_ } | Sort-Object)) {
        $value = $Overrides[$key]
        if ($value -is [Collections.IDictionary]) { Get-PcmGuiOverrideKey -Overrides $value -Prefix ($Prefix + $key + '.') } else { $Prefix + $key }
    }
}

function Set-PcmGuiConfigOverride {
    param([hashtable]$Target, [Collections.IDictionary]$Overrides)
    foreach ($key in @($Overrides.Keys)) {
        $value = $Overrides[$key]
        if ($value -is [Collections.IDictionary]) {
            if (-not $Target.ContainsKey($key) -or $Target[$key] -isnot [hashtable]) { $Target[$key] = @{} }
            Set-PcmGuiConfigOverride -Target $Target[$key] -Overrides $value
        } else { $Target[$key] = $value }
    }
}

function New-PcmGuiRunConfig {
    <#
    .SYNOPSIS
        The configuration file of one run: the file itself when nothing was changed, otherwise a generated copy with the changes, in a private folder of the run.
    .OUTPUTS
        Path (what -ConfigPath receives), Base (the original file, for -BaseConfigPath; empty when nothing was changed), Keys (the dotted names of the changed settings).
    #>
    param([Parameter(Mandatory)][string]$Root, [Parameter(Mandatory)][string]$ConfigPath, [Collections.IDictionary]$Overrides = @{})
    $base = if ([IO.Path]::IsPathRooted($ConfigPath)) { $ConfigPath } else { Join-Path $Root $ConfigPath }
    $base = [IO.Path]::GetFullPath($base)
    if (-not $Overrides -or $Overrides.Count -eq 0) { return [pscustomobject]@{ Path = $ConfigPath; Base = ''; Keys = @(); Hash = '' } }
    if (-not (Test-Path -LiteralPath $base -PathType Leaf)) { throw "Configuration file not found: $base" }
    $config = Import-PowerShellDataFile -LiteralPath $base -ErrorAction Stop
    Set-PcmGuiConfigOverride -Target $config -Overrides $Overrides
    $logs = Join-Path $Root 'logs'
    $folder = Join-Path $logs 'gui'
    Initialize-PcmGuiFolder $logs; Initialize-PcmGuiFolder $folder
    $runFolder = Join-Path $folder ('run-' + [guid]::NewGuid().ToString('N'))
    Initialize-PcmGuiFolder $runFolder
    $target = Join-Path $runFolder 'effective.config.psd1'
    $text = "# Generated for one run started from the window - never edit - the original file is unchanged.`r`n# Original: $($base -replace '[\x00-\x1f]', '?')`r`n" + (ConvertTo-PcmGuiDataLiteral $config) + "`r`n"
    [IO.File]::WriteAllText($target, $text, (New-Object Text.UTF8Encoding($true)))
    try {
        # The engine validates the whole file, exactly as the run will.
        $null = Import-PcmConfiguration -Path $target -Root $Root
    } catch {
        $failure = $_.Exception.Message
        try { [IO.File]::Delete($target) } catch { Write-Verbose $_.Exception.Message }
        throw ('The settings changed in the window are not valid: {0}' -f $failure)
    }
    $sha = [Security.Cryptography.SHA256]::Create()
    try { $hash = ([BitConverter]::ToString($sha.ComputeHash([IO.File]::ReadAllBytes($target))) -replace '-', '').ToLowerInvariant() } finally { $sha.Dispose() }
    return [pscustomobject]@{ Path = $target; Base = $base; Keys = [string[]]@(Get-PcmGuiOverrideKey -Overrides $Overrides); Hash = $hash }
}
