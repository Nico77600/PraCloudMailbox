function global:Get-MgContext {
    [CmdletBinding()]
    param()
    $global:PraFakeGraphAuth
}

function global:Get-MgRequestContext {
    [CmdletBinding()]
    param()
    $global:PraFakeGraphRequest
}

function global:Set-MgRequestContext {
    [CmdletBinding()]
    param([ValidateRange(0, 10)][int]$MaxRetry, [int]$ClientTimeout)
    if ($PSBoundParameters.ContainsKey('MaxRetry')) { $global:PraFakeGraphRequest.MaxRetry = $MaxRetry }
    if ($PSBoundParameters.ContainsKey('ClientTimeout')) { $global:PraFakeGraphRequest.ClientTimeout = [timespan]::FromSeconds($ClientTimeout) }
    $global:PraFakeGraphClientGeneration++
    $global:PraFakeGraphRequest
}

function global:Get-MgGraphOption {
    [CmdletBinding()]
    param()
    [pscustomobject]@{ DisableWAMForMSGraph = $false; DisableLoginByWAM = [bool]$global:PraFakeGraphWamOption }
}

function global:Set-MgGraphOption {
    [CmdletBinding()]
    param([bool]$DisableLoginByWAM)
    $global:PraFakeGraphWamOption = $DisableLoginByWAM
}

$global:PraFakeGraphStub = @{}
$global:PraFakeGraphModuleFolder = $null

# The production code calls Microsoft Graph with the name of its module (Microsoft.Graph.Authentication\Get-MgContext). The fakes of a test are global functions: this loads a module
# of that name whose functions hand every call to the fake of the same name, so that a qualified call reaches it. Call it again after a test defines another fake (Connect-MgGraph,
# Disconnect-MgGraph, Invoke-MgGraphRequest).
function global:Initialize-PraFakeGraphModule {
    [CmdletBinding()]
    param()
    $moduleName = 'Microsoft.Graph.Authentication'
    $found = [System.Collections.Generic.List[string]]::new()
    foreach ($name in 'Get-MgContext', 'Get-MgRequestContext', 'Set-MgRequestContext', 'Get-MgGraphOption', 'Set-MgGraphOption', 'Connect-MgGraph', 'Disconnect-MgGraph', 'Invoke-MgGraphRequest') {
        $command = Get-Item -LiteralPath ('Function:\' + $name) -ErrorAction SilentlyContinue | Where-Object { -not $_.Module } | Select-Object -First 1
        if ($command) { $global:PraFakeGraphStub[$name] = $command }
        if ($global:PraFakeGraphStub.ContainsKey($name)) { $found.Add($name) }
    }
    if (-not $found.Count) { return }
    if (-not $global:PraFakeGraphModuleFolder) { $global:PraFakeGraphModuleFolder = Join-Path ([IO.Path]::GetTempPath()) ('PCM-GRAPHFAKE-' + [guid]::NewGuid().ToString('N').Substring(0, 8)) }
    $folder = Join-Path $global:PraFakeGraphModuleFolder $moduleName
    $null = New-Item -ItemType Directory -Path $folder -Force
    $code = foreach ($name in $found) {
        'function ' + $name + ' { [CmdletBinding()]param(' + [Management.Automation.ProxyCommand]::GetParamBlock($global:PraFakeGraphStub[$name]) + ")`n& `$global:PraFakeGraphStub['" + $name + "'] @PSBoundParameters }"
    }
    [IO.File]::WriteAllText((Join-Path $folder ($moduleName + '.psm1')), (($code -join "`n") + "`nExport-ModuleMember -Function " + ($found -join ',') + "`n"), (New-Object Text.UTF8Encoding($true)))
    [IO.File]::WriteAllText((Join-Path $folder ($moduleName + '.psd1')), "@{ RootModule = '$moduleName.psm1'; ModuleVersion = '2.41.1'; GUID = '5b0d1c7e-1111-4222-8333-94445555ee03'; Author = 'SYNTHETIC'; FunctionsToExport = @('" + ($found -join "','") + "') }", (New-Object Text.UTF8Encoding($true)))
    Import-Module (Join-Path $folder ($moduleName + '.psd1')) -Global -Force
}

function global:Remove-PraFakeGraphModule {
    [CmdletBinding()]
    param()
    if ($global:PraFakeGraphModuleFolder) {
        foreach ($module in @(Get-Module -Name 'Microsoft.Graph.Authentication' | Where-Object { [string]$_.ModuleBase -like ($global:PraFakeGraphModuleFolder + '*') })) { Remove-Module -ModuleInfo $module -Force -ErrorAction SilentlyContinue }
        if ([IO.Directory]::Exists($global:PraFakeGraphModuleFolder)) { Remove-Item -LiteralPath $global:PraFakeGraphModuleFolder -Recurse -Force -ErrorAction SilentlyContinue }
        $global:PraFakeGraphModuleFolder = $null
    }
    $global:PraFakeGraphStub = @{}
}

function global:Reset-PraFakeGraphTransport {
    $global:PraFakeGraphAuth = $null
    $global:PraFakeGraphWamOption = $false
    $global:PraFakeGraphRequest = [pscustomobject]@{ MaxRetry = 3; RetryDelay = 3; RetriesTimeLimit = [timespan]::Zero; ClientTimeout = [timespan]::FromMinutes(5) }
    $global:PraFakeGraphClientGeneration = 0
    & (Get-Module PRA.Cloud) {
        $script:GraphRequestOwner = $null
        $script:GraphTransportReady = $false
        $script:GraphPreviousMaxRetry = $null
        Initialize-PcmGraphTransport -Context @{}
        Set-PcmWriteApproval -Approval { param($Target, $Operation) $true }
    }
}

Initialize-PraFakeGraphModule
