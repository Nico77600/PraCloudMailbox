<#
.SYNOPSIS
    PRA Cloud Mailbox - tests of the Exchange Online child process (Exo.UseSubprocess, Exo.ChildStart) that lets the cloud actions run under the execution policy AllSigned (Pester 5+, offline, synthetic data only).
.DESCRIPTION
    Exchange Online runs in ONE child PowerShell 7 process of the run when Exo.UseSubprocess is $true; this process gets stand-in functions with the names of the commands, which send each call to the child
    through a named pipe. The production Cloud and Common modules are tested: the configuration, the reading of the execution policy, the recognition of a refusal by the policy (by type and error identifier,
    never by the words of a message, in any Windows language), the choice of the start mode, the arguments of the child, the private script folder, the protocol, the proxies generated from the metadata of the real
    commands, the error that comes back, and real child processes that run a stand-in ExchangeOnlineManagement module (no Microsoft module has to be installed).
.NOTES
    Author  : Nicolas Fabert
#>
#Requires -Version 7.6

BeforeAll {
    . (Join-Path $PSScriptRoot 'GlobalState.ps1')
    $script:GlobalBefore = Save-PcmGlobalState
    $script:Repo = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '..'))
    $script:TestDir = $PSScriptRoot
    . (Join-Path $PSScriptRoot 'IntegrityFixture.ps1')
    $script:Root = New-PcmTestPackage -Repository $script:Repo
    Import-Module (Join-Path $script:Root 'module\PRA.Common.psm1') -Force -Global
    Import-Module (Join-Path $script:Root 'module\PRA.Cloud.psm1') -Force -Global
    . (Join-Path $PSScriptRoot 'GraphRequestContext.Fake.ps1')
    function global:Connect-MgGraph { [CmdletBinding()] param($ClientId, $TenantId, $CertificateThumbprint, $ContextScope, [switch]$NoWelcome, $Scopes) }
    function global:Disconnect-MgGraph { [CmdletBinding()] param() }
    Initialize-PraFakeGraphModule
    $script:Tree = Join-Path ([IO.Path]::GetTempPath()) ('EXOCHILD-' + [guid]::NewGuid().ToString('N').Substring(0, 8))
    $null = New-Item -ItemType Directory -Path $script:Tree -Force
    $script:FakeModules = Join-Path $script:Tree 'fake'
    $folder = Join-Path $script:FakeModules 'ExchangeOnlineManagement'
    $null = New-Item -ItemType Directory -Path $folder -Force
    # A stand-in ExchangeOnlineManagement: the sign-in defines the data commands in the global scope (as the real module does), the commands answer with values whose type the tests read.
    [IO.File]::WriteAllText((Join-Path $folder 'ExchangeOnlineManagement.psm1'), @'
$script:Connections = [System.Collections.Generic.List[object]]::new()
function Get-ConnectionInformation { [CmdletBinding()] param() foreach ($item in $script:Connections) { $item } }
function Connect-ExchangeOnline {
    [CmdletBinding()]
    param([string]$AppId, [string]$CertificateThumbprint, [string]$Organization, [switch]$ShowBanner, [switch]$DisableWAM, [string[]]$CommandName, [string]$UserPrincipalName)
    if ([string]$env:PCM_FAKE_EXO_CONNECT -eq 'refuse') { throw [System.Management.Automation.PSSecurityException]::new('SYNTHETIC refusal') }
    [void]$script:Connections.Add([pscustomobject]@{ ConnectionId = [guid]::NewGuid().ToString(); TenantID = $Organization; AppId = $AppId; State = 'Connected' })
    Set-Item -Path Function:\global:Get-Recipient -Value {
        [CmdletBinding()] param([object]$Identity, [string]$Filter, [object]$ResultSize, [switch]$IncludeSoftDeletedRecipients)
        if ([string]$Identity -eq 'missing') {
            $exception = [System.Exception]::new('SYNTHETIC The operation could not be performed because object was not found.')
            $PSCmdlet.ThrowTerminatingError([System.Management.Automation.ErrorRecord]::new($exception, '[Server=A,RequestId=B,TimeStamp=C] [FailureCategory=Cmdlet-ManagementObjectNotFoundException],Get-Recipient', [System.Management.Automation.ErrorCategory]::ObjectNotFound, $Identity))
        }
        if ([string]$Identity -eq 'warn') { Write-Warning 'SYNTHETIC warning of the module' }
        if ([string]$Identity -eq 'soft-error') { $PSCmdlet.WriteError([System.Management.Automation.ErrorRecord]::new([System.Exception]::new('SYNTHETIC non-terminating'), 'SoftError', [System.Management.Automation.ErrorCategory]::NotSpecified, $null)); return }
        if ($Filter -eq 'three') { foreach ($n in 1..3) { [pscustomobject]@{ Name = ('item' + $n); Number = $n } }; return }
        [pscustomobject]@{ Identity = [string]$Identity; ExchangeGuid = [guid]'11111111-2222-3333-4444-555555555555'; IsShared = $true; Aliases = @('a', 'b'); Nested = [pscustomobject]@{ Name = 'inner'; Locations = @([pscustomobject]@{ ImmutableIdentity = 'x' }) }; Soft = [bool]$IncludeSoftDeletedRecipients }
    }
    Set-Item -Path Function:\global:Get-Mailbox -Value {
        [CmdletBinding()] param([object]$Identity, [switch]$SoftDeletedMailbox)
        if ([string]$Identity -eq 'die') { [Environment]::Exit(7) }
        [pscustomobject]@{ Identity = [string]$Identity }
    }
    Set-Item -Path Function:\global:Set-Mailbox -Value {
        [CmdletBinding(SupportsShouldProcess)] param([object]$Identity, [object]$GrantSendOnBehalfTo, [object]$HiddenFromAddressListsEnabled, [object]$ExchangeGuid, [object]$Number, [string[]]$Names)
        [pscustomobject]@{ GrantType = [string]$GrantSendOnBehalfTo.GetType().Name; GrantAdd = [string]$GrantSendOnBehalfTo['Add']; HiddenType = [string]$HiddenFromAddressListsEnabled.GetType().Name; GuidType = [string]$ExchangeGuid.GetType().Name; GuidValue = [string]$ExchangeGuid; NumberType = [string]$Number.GetType().Name; Names = @($Names); ConfirmPreference = [string]$ConfirmPreference; WhatIf = [bool]$WhatIfPreference }
    }
}
function Connect-IPPSSession {
    [CmdletBinding()]
    param([string]$AppId, [string]$CertificateThumbprint, [string]$Organization, [switch]$ShowBanner, [switch]$EnableSearchOnlySession, [string[]]$CommandName, [string]$UserPrincipalName)
    if ([string]$env:PCM_FAKE_EXO_CONNECT -eq 'refuse') { throw [System.Management.Automation.PSSecurityException]::new('SYNTHETIC refusal') }
    [void]$script:Connections.Add([pscustomobject]@{ ConnectionId = [guid]::NewGuid().ToString(); TenantID = $Organization; AppId = $AppId; State = 'Connected' })
    Set-Item -Path Function:\global:Get-CaseHoldPolicy -Value { [CmdletBinding()] param([object]$Identity, [object]$Case) [pscustomobject]@{ Name = [string]$Identity; CaseId = 'case'; Mode = 'Enforce'; Guid = [guid]::Empty; ExchangeLocation = @() } }
}
function Disconnect-ExchangeOnline {
    [CmdletBinding(SupportsShouldProcess)]
    param([string]$ConnectionId)
    $null = $script:Connections.RemoveAll([Predicate[object]]{ param($c) $c.ConnectionId -eq $ConnectionId })
}
function Get-EXORecipient { [CmdletBinding()] param([string]$Filter, [object]$ResultSize, [string[]]$Properties) [pscustomobject]@{ Name = 'exo'; Filter = $Filter } }
function Get-EXOMailbox { [CmdletBinding()] param([string]$Filter, [object]$ResultSize, [string[]]$Properties) [pscustomobject]@{ Name = 'exo-mailbox' } }
Export-ModuleMember -Function Get-ConnectionInformation, Connect-ExchangeOnline, Connect-IPPSSession, Disconnect-ExchangeOnline, Get-EXORecipient, Get-EXOMailbox
'@)
    [IO.File]::WriteAllText((Join-Path $folder 'ExchangeOnlineManagement.psd1'), "@{ RootModule = 'ExchangeOnlineManagement.psm1'; ModuleVersion = '99.0.0'; GUID = '5b0c9f3e-6a54-4a52-9a7b-1f7a5a6c9d02'; FunctionsToExport = '*' }")
    $script:Module = [pscustomobject]@{ Name = 'ExchangeOnlineManagement'; ManifestPath = (Join-Path $folder 'ExchangeOnlineManagement.psd1'); ModuleBase = $folder; Version = '99.0.0'; MinimumVersion = '3.10.1' }
    $script:OriginalModulePath = $env:PSModulePath

    function script:New-ChildContext {
        param([string]$Start = 'Auto', [bool]$Use = $true, [string]$SignIn = 'Certificate', [string]$Name = 'ctx')
        $folder = Join-Path $script:Tree ($Name + '-' + [guid]::NewGuid().ToString('N').Substring(0, 6))
        $null = New-Item -ItemType Directory -Path (Join-Path $folder 'logs') -Force
        @{ Config = @{ Cloud = @{ TenantId = '33333333-3333-3333-3333-333333333333'; Organization = 'contoso.onmicrosoft.com'; AppId = $(if ($SignIn -eq 'Certificate') { 'app' } else { '' }); CertificateThumbprint = $(if ($SignIn -eq 'Certificate') { 'ABCDEF0123456789ABCDEF0123456789ABCDEF01' } else { '' }); SignIn = $SignIn; UserPrincipalName = '' }
            Exo = @{ MinModuleVersion = '3.10.1'; UseSubprocess = $Use; ChildStart = $Start; DisableWAM = $false }; Licensing = @{ Users = @{ Mode = 'Group' } }; Scope = @{ ResourceMode = 'SynchronizedShared' }; Retention = @{ TagAttribute = 'CustomAttribute1'; TagValue = 'Converted'; HoldPolicy = 'Hold' } }
            Approval = { param($Target, $Operation) $true }; GraphOptionFolder = (Join-Path $folder 'mg'); LogFile = (Join-Path $folder 'logs\run.log'); Warnings = 0; Issues = (New-Object 'Collections.Generic.List[object]') }
    }
    function script:Read-ChildLog { param($Context) if ([IO.File]::Exists($Context.LogFile)) { [IO.File]::ReadAllText($Context.LogFile) } else { '' } }
}

AfterAll {
    $env:PSModulePath = $script:OriginalModulePath
    $env:PSExecutionPolicyPreference = $null
    $env:PCM_FAKE_EXO_CONNECT = $null
    foreach ($name in @('Connect-MgGraph', 'Disconnect-MgGraph')) { Remove-Item -Path "function:$name" -ErrorAction SilentlyContinue }
    if ($script:Tree -and [IO.Directory]::Exists($script:Tree)) { Remove-Item -LiteralPath $script:Tree -Recurse -Force -ErrorAction SilentlyContinue }
    Remove-PcmTestPackage $script:Root
    Restore-PcmGlobalState $script:GlobalBefore
}

Describe 'Release 2.4.0 - Exo.UseSubprocess and Exo.ChildStart in the configuration (production Common module)' -Tag 'Release240A' {
    BeforeAll {
        $script:Write = {
            param([string]$Body)
            $path = Join-Path $script:Tree ('cfg-' + [guid]::NewGuid().ToString('N').Substring(0, 6) + '.psd1')
            [IO.File]::WriteAllText($path, "@{ Scope = @{ Mode = 'Auto' }; EntraConnect = @{ Mode = 'Manual' }; $Body }", (New-Object Text.UTF8Encoding($true)))
            $path
        }
    }
    It 'has the child process off and the start mode Auto by default, with the same key names as the other tool' {
        $config = Import-PcmConfiguration -Path (& $script:Write '') -Root $script:Tree
        $config.Exo.UseSubprocess | Should -BeFalse
        $config.Exo.ChildStart | Should -BeExactly 'Auto'
        $config.Exo.DisableWAM | Should -BeFalse
        $config.Exo.MinModuleVersion | Should -BeExactly '3.10.1'
    }
    It 'stores the official spelling of Exo.ChildStart whatever the letter case of the value (<Typed>)' -ForEach @(
        @{ Typed = 'auto'; Expect = 'Auto' }, @{ Typed = 'AUTO'; Expect = 'Auto' }, @{ Typed = 'stdIN'; Expect = 'Stdin' }, @{ Typed = 'STDIN'; Expect = 'Stdin' }, @{ Typed = 'file'; Expect = 'File' }, @{ Typed = 'fILE'; Expect = 'File' }, @{ Typed = 'File'; Expect = 'File' }) {
        $config = Import-PcmConfiguration -Path (& $script:Write "Exo = @{ ChildStart = '$Typed' }") -Root $script:Tree
        $config.Exo.ChildStart | Should -BeExactly $Expect
    }
    It 'refuses a start mode that is not one of the three, with the key, the accepted words, the value and the file (<Typed>)' -ForEach @(@{ Typed = 'Pipe' }, @{ Typed = 'Bypass' }, @{ Typed = '' }, @{ Typed = ' Auto' }) {
        $path = & $script:Write "Exo = @{ ChildStart = '$Typed' }"
        { Import-PcmConfiguration -Path $path -Root $script:Tree } | Should -Throw ('*Exo.ChildStart must be Auto, Stdin or File: the value is ' + $(if ($Typed) { "'$Typed'" } else { 'empty' }) + ' in ' + $path + '.*')
    }
    It 'refuses a start mode that is not text, and a UseSubprocess that is not a boolean, in the words of the other settings' {
        { Import-PcmConfiguration -Path (& $script:Write 'Exo = @{ ChildStart = 1 }') -Root $script:Tree } | Should -Throw '*Exo.ChildStart must be text between quotes*'
        { Import-PcmConfiguration -Path (& $script:Write "Exo = @{ UseSubprocess = 'yes' }") -Root $script:Tree } | Should -Throw '*Exo.UseSubprocess must be $true or $false*'
        { Import-PcmConfiguration -Path (& $script:Write 'Exo = @{ UseSubprocess = 1 }') -Root $script:Tree } | Should -Throw '*Exo.UseSubprocess must be $true or $false*'
    }
    It 'reads the shipped sample file with both keys, the child process off and Auto' {
        $sample = Import-PowerShellDataFile -LiteralPath (Join-Path $script:Repo 'package\config\PraCloudMailbox.config.psd1')
        $sample.Exo.UseSubprocess | Should -BeFalse
        $sample.Exo.ChildStart | Should -BeExactly 'Auto'
        [IO.File]::ReadAllText((Join-Path $script:Repo 'package\config\PraCloudMailbox.config.psd1')) | Should -Match 'AllSigned'
    }
    It 'reads Exo.UseSubprocess and Exo.ChildStart in the run with the same refusal and the same default (<Case>)' -ForEach @(
        @{ Case = 'missing section'; Exo = $null; Use = $false; Start = 'Auto'; Message = '' }
        @{ Case = 'lower case value'; Exo = @{ UseSubprocess = $true; ChildStart = 'file' }; Use = $true; Start = 'File'; Message = '' }
        @{ Case = 'not a boolean'; Exo = @{ UseSubprocess = 'yes' }; Use = $false; Start = ''; Message = 'Exo.UseSubprocess must be $true or $false.' }
        @{ Case = 'unknown start'; Exo = @{ ChildStart = 'Pipe' }; Use = $false; Start = ''; Message = 'Exo.ChildStart must be Auto, Stdin or File.' }) {
        $result = InModuleScope PRA.Cloud -Parameters @{ Exo = $Exo } {
            param($Exo)
            $config = @{}; if ($null -ne $Exo) { $config.Exo = $Exo }
            try { Get-PcmExoChildStartSetting -Context @{ Config = $config } } catch { [pscustomobject]@{ Error = $_.Exception.Message } }
        }
        if ($Message) { $result.Error | Should -BeExactly $Message }
        else { $result.UseSubprocess | Should -Be $Use; $result.ChildStart | Should -BeExactly $Start }
    }
}

Describe 'Release 2.4.0 - the execution policy that applies, the refusal that it makes and the start mode that follows (production Cloud module, mocked policy)' -Tag 'Release240B' {
    It 'reads the policy from the first scope that defines one, as the names of the enumeration, and says when it is a Group Policy (<Name>)' -ForEach @(
        @{ Name = 'machine policy'; Levels = @('AllSigned', 'Undefined', 'Undefined', 'RemoteSigned', 'Restricted'); Effective = 'AllSigned'; Source = 'MachinePolicy'; Enforced = $true }
        @{ Name = 'user policy over the others'; Levels = @('Undefined', 'AllSigned', 'Bypass', 'RemoteSigned', 'Restricted'); Effective = 'AllSigned'; Source = 'UserPolicy'; Enforced = $true }
        @{ Name = 'process'; Levels = @('Undefined', 'Undefined', 'AllSigned', 'RemoteSigned', 'Restricted'); Effective = 'AllSigned'; Source = 'Process'; Enforced = $false }
        @{ Name = 'current user'; Levels = @('Undefined', 'Undefined', 'Undefined', 'AllSigned', 'RemoteSigned'); Effective = 'AllSigned'; Source = 'CurrentUser'; Enforced = $false }
        @{ Name = 'local machine'; Levels = @('Undefined', 'Undefined', 'Undefined', 'Undefined', 'AllSigned'); Effective = 'AllSigned'; Source = 'LocalMachine'; Enforced = $false }
        @{ Name = 'a group policy that is not AllSigned'; Levels = @('RemoteSigned', 'Undefined', 'Undefined', 'AllSigned', 'AllSigned'); Effective = 'RemoteSigned'; Source = 'MachinePolicy'; Enforced = $true }) {
        $state = InModuleScope PRA.Cloud -Parameters @{ Levels = $Levels } {
            param($Levels)
            $global:PcmChildLevels = $Levels
            Mock Get-ExecutionPolicy {
                if ($List) {
                    $scopes = 'MachinePolicy', 'UserPolicy', 'Process', 'CurrentUser', 'LocalMachine'
                    foreach ($index in 0..4) { [pscustomobject]@{ Scope = [Microsoft.PowerShell.ExecutionPolicyScope]$scopes[$index]; ExecutionPolicy = [Microsoft.PowerShell.ExecutionPolicy]$global:PcmChildLevels[$index] } }
                }
                else { [Microsoft.PowerShell.ExecutionPolicy]$global:PcmChildLevels[0] }
            }
            try { Get-PcmExecutionPolicyState } finally { Remove-Variable -Name PcmChildLevels -Scope Global -ErrorAction SilentlyContinue }
        }
        $state.Effective | Should -BeExactly $Effective
        $state.Source | Should -BeExactly $Source
        $state.Enforced | Should -Be $Enforced
    }
    It 'reports an empty policy, and no Group Policy, when the policy cannot be read' {
        $state = InModuleScope PRA.Cloud { Mock Get-ExecutionPolicy { throw 'cannot read' }; Get-PcmExecutionPolicyState }
        $state.Effective | Should -BeExactly ''
        $state.Enforced | Should -BeFalse
    }
    It 'recognises the refusal of a policy by its type, its identifier and its category, and never by the words of its message (<Name>)' -ForEach @(
        @{ Name = 'the security exception'; Build = { [System.Management.Automation.ErrorRecord]::new([System.Management.Automation.PSSecurityException]::new('x'), 'AnyId', [System.Management.Automation.ErrorCategory]::NotSpecified, $null) }; Expect = $true }
        @{ Name = 'the security exception in an inner exception'; Build = { [System.Management.Automation.ErrorRecord]::new([InvalidOperationException]::new('outer', [InvalidOperationException]::new('middle', [System.Management.Automation.PSSecurityException]::new('x'))), 'AnyId', [System.Management.Automation.ErrorCategory]::NotSpecified, $null) }; Expect = $true }
        @{ Name = 'the identifier UnauthorizedAccess'; Build = { [System.Management.Automation.ErrorRecord]::new([Exception]::new('x'), 'UnauthorizedAccess', [System.Management.Automation.ErrorCategory]::NotSpecified, $null) }; Expect = $true }
        @{ Name = 'the identifier of the import of a module'; Build = { [System.Management.Automation.ErrorRecord]::new([Exception]::new('x'), 'UnauthorizedAccess,Microsoft.PowerShell.Commands.ImportModuleCommand', [System.Management.Automation.ErrorCategory]::NotSpecified, $null) }; Expect = $true }
        @{ Name = 'the identifier of a format file that the policy refuses'; Build = { [System.Management.Automation.ErrorRecord]::new([Exception]::new('x'), 'FormatXmlUpdateException,Microsoft.PowerShell.Commands.ImportModuleCommand', [System.Management.Automation.ErrorCategory]::InvalidOperation, $null) }; Expect = $true }
        @{ Name = 'the identifier of a type file that the policy refuses'; Build = { [System.Management.Automation.ErrorRecord]::new([Exception]::new('x'), 'TypesXmlUpdateException', [System.Management.Automation.ErrorCategory]::InvalidOperation, $null) }; Expect = $true }
        @{ Name = 'the category SecurityError'; Build = { [System.Management.Automation.ErrorRecord]::new([Exception]::new('x'), 'AnyId', [System.Management.Automation.ErrorCategory]::SecurityError, $null) }; Expect = $true }
        @{ Name = 'an unwrapped policy UnauthorizedAccessException'; Build = { [System.Management.Automation.ErrorRecord]::new([UnauthorizedAccessException]::new('File tmpEXO.psm1 cannot be loaded. See about_Execution_Policies at https://go.microsoft.com/fwlink/?LinkID=135170.'), 'File tmpEXO.psm1 cannot be loaded. See about_Execution_Policies', [System.Management.Automation.ErrorCategory]::OperationStopped, $null) }; Expect = $true }
        @{ Name = 'the words of the message only'; Build = { [System.Management.Automation.ErrorRecord]::new([Exception]::new('File C:\x.psm1 cannot be loaded because it is not digitally signed. UnauthorizedAccess PSSecurityException'), 'AnyId', [System.Management.Automation.ErrorCategory]::NotSpecified, $null) }; Expect = $false }
        @{ Name = 'a French message and no identifier'; Build = { [System.Management.Automation.ErrorRecord]::new([Exception]::new('Le fichier n''est pas signe numeriquement'), 'AnyId', [System.Management.Automation.ErrorCategory]::NotSpecified, $null) }; Expect = $false }
        @{ Name = 'an ordinary access denied'; Build = { [System.Management.Automation.ErrorRecord]::new([UnauthorizedAccessException]::new('Access to the path is denied.'), 'System.UnauthorizedAccessException', [System.Management.Automation.ErrorCategory]::PermissionDenied, $null) }; Expect = $false }
        @{ Name = 'an identifier that only starts like it'; Build = { [System.Management.Automation.ErrorRecord]::new([Exception]::new('x'), 'UnauthorizedAccessError', [System.Management.Automation.ErrorCategory]::NotSpecified, $null) }; Expect = $false }) {
        $record = & $Build
        InModuleScope PRA.Cloud -Parameters @{ Record = $record } { param($Record) Test-PcmExoSecurityError -ErrorRecord $Record } | Should -Be $Expect
    }
    It 'recognises a refusal in the same way under a French user interface, whatever the message says (<Culture>)' -ForEach @(@{ Culture = 'en-US' }, @{ Culture = 'fr-FR' }) {
        $thread = [Threading.Thread]::CurrentThread
        $before = @($thread.CurrentCulture, $thread.CurrentUICulture)
        try {
            $thread.CurrentCulture = [Globalization.CultureInfo]::GetCultureInfo($Culture); $thread.CurrentUICulture = [Globalization.CultureInfo]::GetCultureInfo($Culture)
            $texts = @('Le fichier C:\x\tmpEXO_1.psm1 ne peut pas etre charge car il n''est pas signe numeriquement.', 'File C:\x\tmpEXO_1.psm1 cannot be loaded because it is not digitally signed.')
            foreach ($text in $texts) {
                $plain = [System.Management.Automation.ErrorRecord]::new([Exception]::new($text), 'AnyId', [System.Management.Automation.ErrorCategory]::NotSpecified, $null)
                $security = [System.Management.Automation.ErrorRecord]::new([System.Management.Automation.PSSecurityException]::new($text), 'AnyId', [System.Management.Automation.ErrorCategory]::NotSpecified, $null)
                InModuleScope PRA.Cloud -Parameters @{ Plain = $plain; Security = $security } { param($Plain, $Security) (Test-PcmExoSecurityError -ErrorRecord $Plain), (Test-PcmExoSecurityError -ErrorRecord $Security) } | Should -Be @($false, $true)
            }
        }
        finally { $thread.CurrentCulture = $before[0]; $thread.CurrentUICulture = $before[1] }
    }
    It 'gives the type and the identifier of an error for the end of the text, the security exception first (<Name>)' -ForEach @(
        @{ Name = 'security exception inside'; Build = { [System.Management.Automation.ErrorRecord]::new([InvalidOperationException]::new('o', [System.Management.Automation.PSSecurityException]::new('x')), 'UnauthorizedAccess,Import', [System.Management.Automation.ErrorCategory]::NotSpecified, $null) }; Expect = 'System.Management.Automation.PSSecurityException|UnauthorizedAccess,Import' }
        @{ Name = 'unwrapped policy exception'; Build = { [System.Management.Automation.ErrorRecord]::new([UnauthorizedAccessException]::new('See about_Execution_Policies'), 'Whatever', [System.Management.Automation.ErrorCategory]::OperationStopped, $null) }; Expect = 'System.UnauthorizedAccessException|UnauthorizedAccess' }
        @{ Name = 'other error'; Build = { [System.Management.Automation.ErrorRecord]::new([InvalidOperationException]::new('x'), 'Other', [System.Management.Automation.ErrorCategory]::NotSpecified, $null) }; Expect = 'System.InvalidOperationException|Other' }) {
        $record = & $Build
        InModuleScope PRA.Cloud -Parameters @{ Record = $record } { param($Record) Get-PcmExoErrorDetail -ErrorRecord $Record } | Should -BeExactly $Expect
    }
    It 'tells a refusal by the policy only for AllSigned, a security exception or UnauthorizedAccess (<Name>)' -ForEach @(
        @{ Name = 'AllSigned, any error'; Effective = 'AllSigned'; Detail = 'System.InvalidOperationException|Whatever'; Expect = $true }
        @{ Name = 'AllSigned, no detail, any letter case'; Effective = 'allsigned'; Detail = ''; Expect = $true }
        @{ Name = 'RemoteSigned, security exception'; Effective = 'RemoteSigned'; Detail = 'System.Management.Automation.PSSecurityException|Whatever'; Expect = $true }
        @{ Name = 'RemoteSigned, UnauthorizedAccess'; Effective = 'RemoteSigned'; Detail = 'System.Exception|UnauthorizedAccess,Import'; Expect = $true }
        @{ Name = 'RemoteSigned, a format file refused'; Effective = 'RemoteSigned'; Detail = 'System.Management.Automation.RuntimeException|FormatXmlUpdateException'; Expect = $false }
        @{ Name = 'RemoteSigned, ordinary error'; Effective = 'RemoteSigned'; Detail = 'System.InvalidOperationException|Other'; Expect = $false }) {
        InModuleScope PRA.Cloud -Parameters @{ Effective = $Effective; Detail = $Detail } { param($Effective, $Detail) Test-PcmExoPolicyRefusal -Policy ([pscustomobject]@{ Effective = $Effective; Source = 'LocalMachine'; Enforced = $false }) -Detail $Detail } | Should -Be $Expect
    }
    It 'ends every refusal text with the original error and names the policy in force, never AllSigned when it is another one (<Mode>, <Effective>, <Source>)' -ForEach @(
        @{ Mode = 'File'; Effective = 'AllSigned'; Source = 'CurrentUser'; Like = '*even in a child process started from a script file with -ExecutionPolicy Bypass*MachinePolicy and UserPolicy come first*Error: System.Management.Automation.PSSecurityException, UnauthorizedAccess,*'; Steps = 2 }
        @{ Mode = 'Stdin'; Effective = 'AllSigned'; Source = 'CurrentUser'; Like = '*in the child process started from its standard input (ExchangeOnlineManagement writes an unsigned temporary module when it connects)*Exo.ChildStart = Stdin cannot work*Error: System.Management.Automation.PSSecurityException, UnauthorizedAccess,*'; Steps = 2 }
        @{ Mode = 'InProcess'; Effective = 'AllSigned'; Source = 'LocalMachine'; Like = '*in this PowerShell process (ExchangeOnlineManagement writes an unsigned temporary module when it connects)*Error: System.Management.Automation.PSSecurityException, UnauthorizedAccess,*'; Steps = 2 }
        @{ Mode = 'InProcess'; Effective = 'AllSigned'; Source = 'MachinePolicy'; Like = '*is set by Group Policy (MachinePolicy)*cannot override a Group Policy*Error: System.Management.Automation.PSSecurityException, UnauthorizedAccess,*'; Steps = 2 }
        @{ Mode = 'Stdin'; Effective = 'RemoteSigned'; Source = 'LocalMachine'; Like = '*execution policy (RemoteSigned)*'; Steps = 1 }) {
        $context = @{}
        $text = InModuleScope PRA.Cloud -Parameters @{ Context = $context; Mode = $Mode; Effective = $Effective; Source = $Source } {
            param($Context, $Mode, $Effective, $Source)
            Get-PcmExoPolicyRefusal -Context $Context -Policy ([pscustomobject]@{ Effective = $Effective; Source = $Source; Enforced = ($Source -ceq 'MachinePolicy' -or $Source -ceq 'UserPolicy') }) -Mode $Mode -Detail 'System.Management.Automation.PSSecurityException|UnauthorizedAccess,Microsoft.PowerShell.Commands.ImportModuleCommand'
        }
        $text | Should -BeLike $Like
        if ($Effective -cne 'AllSigned') { $text | Should -Not -Match 'AllSigned' }
        @($context.NextSteps).Count | Should -Be $Steps
        $context.NextOnFailure | Should -BeTrue
        @($context.ModuleAdvice) | Should -BeExactly @($context.NextSteps)
        if ($Mode -eq 'Stdin' -and $Effective -eq 'AllSigned' -and $Source -ne 'MachinePolicy') { $context.NextSteps[0] | Should -BeLike 'Set Exo.ChildStart to Auto or File*-ExecutionPolicy Bypass for that process only*' }
        if ($Mode -eq 'InProcess' -and $Source -ne 'MachinePolicy') { $context.NextSteps[0] | Should -BeLike 'Set Exo.UseSubprocess = $true*child process*-ExecutionPolicy Bypass for that process only.' }
        if ($Effective -eq 'AllSigned') { $context.NextSteps[-1] | Should -BeLike 'Under AllSigned the publishers of the Microsoft modules*Trusted Publishers*' }
    }
    It 'chooses the start modes from the policy and Exo.ChildStart (<Case>)' -ForEach @(
        @{ Case = 'RemoteSigned, Auto'; Start = 'Auto'; Effective = 'RemoteSigned'; Source = 'LocalMachine'; Modes = 'Stdin,File'; Group = $false; Refuse = $false }
        @{ Case = 'RemoteSigned, Stdin'; Start = 'Stdin'; Effective = 'RemoteSigned'; Source = 'LocalMachine'; Modes = 'Stdin'; Group = $false; Refuse = $false }
        @{ Case = 'RemoteSigned, File'; Start = 'File'; Effective = 'RemoteSigned'; Source = 'LocalMachine'; Modes = 'File'; Group = $false; Refuse = $false }
        @{ Case = 'Bypass, Auto'; Start = 'Auto'; Effective = 'Bypass'; Source = 'Process'; Modes = 'Stdin,File'; Group = $false; Refuse = $false }
        @{ Case = 'Unrestricted, Auto'; Start = 'auto'; Effective = 'Unrestricted'; Source = 'LocalMachine'; Modes = 'Stdin,File'; Group = $false; Refuse = $false }
        @{ Case = 'unreadable policy, Auto'; Start = 'Auto'; Effective = ''; Source = ''; Modes = 'Stdin,File'; Group = $false; Refuse = $false }
        @{ Case = 'AllSigned (local machine), Auto'; Start = 'Auto'; Effective = 'AllSigned'; Source = 'LocalMachine'; Modes = 'File'; Group = $false; Refuse = $false }
        @{ Case = 'AllSigned (current user), Auto'; Start = 'AUTO'; Effective = 'allsigned'; Source = 'CurrentUser'; Modes = 'File'; Group = $false; Refuse = $false }
        @{ Case = 'AllSigned (process), Auto'; Start = 'Auto'; Effective = 'AllSigned'; Source = 'Process'; Modes = 'File'; Group = $false; Refuse = $false }
        @{ Case = 'AllSigned (local machine), Stdin'; Start = 'Stdin'; Effective = 'AllSigned'; Source = 'LocalMachine'; Modes = 'Stdin'; Group = $false; Refuse = $false }
        @{ Case = 'AllSigned (local machine), File'; Start = 'File'; Effective = 'AllSigned'; Source = 'LocalMachine'; Modes = 'File'; Group = $false; Refuse = $false }
        @{ Case = 'AllSigned by Group Policy, Auto'; Start = 'Auto'; Effective = 'AllSigned'; Source = 'MachinePolicy'; Modes = 'Stdin'; Group = $true; Refuse = $false }
        @{ Case = 'AllSigned by user Group Policy, Stdin'; Start = 'Stdin'; Effective = 'AllSigned'; Source = 'UserPolicy'; Modes = 'Stdin'; Group = $true; Refuse = $false }
        @{ Case = 'AllSigned by Group Policy, File'; Start = 'File'; Effective = 'AllSigned'; Source = 'MachinePolicy'; Modes = 'File'; Group = $true; Refuse = $true }
        @{ Case = 'RemoteSigned by Group Policy, File'; Start = 'File'; Effective = 'RemoteSigned'; Source = 'MachinePolicy'; Modes = 'File'; Group = $false; Refuse = $false }) {
        $plan = InModuleScope PRA.Cloud -Parameters @{ Start = $Start; Effective = $Effective; Source = $Source } {
            param($Start, $Effective, $Source)
            Get-PcmExoChildPlan -ChildStart $Start -Policy ([pscustomobject]@{ Effective = $Effective; Source = $Source; Enforced = ($Source -eq 'MachinePolicy' -or $Source -eq 'UserPolicy') })
        }
        ($plan.Attempts -join ',') | Should -BeExactly $Modes
        $plan.ByGroupPolicy | Should -Be $Group
        $plan.RefuseFile | Should -Be $Refuse
    }
    It 'allows the second start only after the first one never ran or was refused by the policy, never after a connection, a timeout or a file start (<Case>)' -ForEach @(
        @{ Case = 'never ran'; Mode = 'Stdin'; Attempt = 0; Attempts = 2; Started = $false; Connected = $false; TimedOut = $false; Policy = $false; Expect = $true }
        @{ Case = 'never ran, lower case mode'; Mode = 'stdin'; Attempt = 0; Attempts = 2; Started = $false; Connected = $false; TimedOut = $false; Policy = $false; Expect = $true }
        @{ Case = 'ran, refused by the policy'; Mode = 'Stdin'; Attempt = 0; Attempts = 2; Started = $true; Connected = $false; TimedOut = $false; Policy = $true; Expect = $true }
        @{ Case = 'ran, failed for another reason'; Mode = 'Stdin'; Attempt = 0; Attempts = 2; Started = $true; Connected = $false; TimedOut = $false; Policy = $false; Expect = $false }
        @{ Case = 'connected'; Mode = 'Stdin'; Attempt = 0; Attempts = 2; Started = $true; Connected = $true; TimedOut = $false; Policy = $true; Expect = $false }
        @{ Case = 'timed out'; Mode = 'Stdin'; Attempt = 0; Attempts = 2; Started = $false; Connected = $false; TimedOut = $true; Policy = $false; Expect = $false }
        @{ Case = 'one attempt only'; Mode = 'Stdin'; Attempt = 0; Attempts = 1; Started = $false; Connected = $false; TimedOut = $false; Policy = $false; Expect = $false }
        @{ Case = 'the second attempt'; Mode = 'File'; Attempt = 1; Attempts = 2; Started = $false; Connected = $false; TimedOut = $false; Policy = $true; Expect = $false }) {
        InModuleScope PRA.Cloud -Parameters @{ P = $PSBoundParameters; Mode = $Mode; Attempt = $Attempt; Attempts = $Attempts; Started = $Started; Connected = $Connected; TimedOut = $TimedOut; Policy = $Policy } {
            param($P, $Mode, $Attempt, $Attempts, $Started, $Connected, $TimedOut, $Policy)
            Test-PcmExoChildFallback -Mode $Mode -Attempt $Attempt -Attempts $Attempts -Started $Started -Connected $Connected -TimedOut $TimedOut -PolicyRefused $Policy
        } | Should -Be $Expect
    }
}

Describe 'Release 2.4.0 - the arguments, the line and the private folder of the child (production Cloud module)' -Tag 'Release240C' {
    It 'starts from the standard input without any execution policy parameter, and from the file with -ExecutionPolicy Bypass for that process only' {
        $arguments = InModuleScope PRA.Cloud {
            [pscustomobject]@{ Stdin = @(Get-PcmExoChildArgumentList -Mode Stdin); File = @(Get-PcmExoChildArgumentList -Mode File -ScriptPath 'C:\Temp\pcmexo_1\child.ps1'); Lower = @(Get-PcmExoChildArgumentList -Mode stdin) }
        }
        ($arguments.Stdin -join ' ') | Should -BeExactly '-NoLogo -NoProfile -NonInteractive -Command -'
        $arguments.Stdin | Should -Not -Contain '-ExecutionPolicy'
        $arguments.Stdin | Should -Not -Contain 'Bypass'
        ($arguments.File -join ' ') | Should -BeExactly '-NoLogo -NoProfile -NonInteractive -ExecutionPolicy Bypass -File C:\Temp\pcmexo_1\child.ps1'
        ($arguments.Lower -join ' ') | Should -BeExactly ($arguments.Stdin -join ' ')
        { InModuleScope PRA.Cloud { Get-PcmExoChildArgumentList -Mode File } } | Should -Throw '*script file*missing*'
    }
    It 'keeps a script path with spaces and apostrophes as ONE argument all the way to the child process (<Name>)' -ForEach @(
        @{ Name = 'spaces'; Folder = 'a folder with spaces' }
        @{ Name = 'apostrophe'; Folder = "o'brien" }
        @{ Name = 'spaces and apostrophes'; Folder = "it's a 'quoted' folder" }
        @{ Name = 'accent'; Folder = 'dossier d''été' }) {
        $folder = Join-Path $script:Tree ($Folder + '-' + [guid]::NewGuid().ToString('N').Substring(0, 4))
        $null = New-Item -ItemType Directory -Path $folder -Force
        $script = Join-Path $folder 'echo.ps1'
        [IO.File]::WriteAllText($script, "[Console]::OutputEncoding = [Text.UTF8Encoding]::new(`$false); [Console]::Out.Write(`$PSCommandPath)", (New-Object Text.UTF8Encoding($true)))
        $arguments = InModuleScope PRA.Cloud -Parameters @{ Script = $script } { param($Script) , @(Get-PcmExoChildArgumentList -Mode File -ScriptPath $Script) }
        $info = New-Object Diagnostics.ProcessStartInfo
        $info.FileName = Join-Path $PSHOME 'pwsh.exe'
        foreach ($argument in $arguments) { $info.ArgumentList.Add($argument) }
        $info.UseShellExecute = $false; $info.CreateNoWindow = $true; $info.RedirectStandardOutput = $true; $info.RedirectStandardError = $true
        $info.StandardOutputEncoding = New-Object Text.UTF8Encoding($false)
        $process = [Diagnostics.Process]::Start($info)
        try {
            $out = $process.StandardOutput.ReadToEndAsync(); $err = $process.StandardError.ReadToEndAsync()
            $process.WaitForExit(120000) | Should -BeTrue
            $out.Result | Should -BeExactly $script -Because $err.Result
        }
        finally { $process.Dispose() }
    }
    It 'writes the line of the standard input as one line that decodes and runs the script, whatever it holds' {
        $line = InModuleScope PRA.Cloud { Get-PcmExoChildStdinLine -Child "Write-Output 'o''brien é'`n# line two" }
        $line.EndsWith("`n") | Should -BeTrue
        @($line.TrimEnd("`n") -split "`n").Count | Should -Be 1
        $line | Should -Match '^& \(\[scriptblock\]::Create\(\[Text\.Encoding\]::UTF8\.GetString\(\[Convert\]::FromBase64String\(''[A-Za-z0-9+/=]+''\)\)\)\)\n$'
        $encoded = [regex]::Match($line, "FromBase64String\('([A-Za-z0-9+/=]+)'\)").Groups[1].Value
        [Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($encoded)) | Should -BeExactly "Write-Output 'o''brien é'`n# line two"
    }
    It 'gives the script of the child no script that is not its own: the request holds the checked module path, the pipe, the token and the closed list of commands' {
        $text = InModuleScope PRA.Cloud -Parameters @{ Module = $script:Module } {
            param($Module)
            Get-PcmExoChildScript -Pipe ('pcmexo_' + ('a' * 32)) -Token ('b' * 64) -Module $Module
        }
        $encoded = [regex]::Match($text, "FromBase64String\('([A-Za-z0-9+/=]+)'\)").Groups[1].Value
        $request = [Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($encoded)) | ConvertFrom-Json
        $request.Protocol | Should -Be 1
        $request.ExoManifest | Should -BeExactly $script:Module.ManifestPath
        $request.ExoMinVersion | Should -BeExactly '3.10.1'
        $request.Pipe | Should -Match '^pcmexo_[a-f0-9]{32}$'
        @($request.Allowed) | Should -Contain 'Get-Recipient'
        @($request.Allowed) | Should -Contain 'Connect-IPPSSession'
        @($request.Allowed) | Should -Not -Contain 'Connect-MgGraph'
        @($request.Allowed) | Should -Not -Contain 'Invoke-MgGraphRequest'
        @($request.Allowed) | Should -Not -Contain 'Invoke-Expression'
        $text | Should -Match 'function Test-PcmExoSecurityError'
        $text | Should -Match 'function Get-PcmExoErrorDetail'
        $text | Should -Not -Match '__[A-Z]+__'
    }
    It 'makes a new private folder for the script file, owned by the account of the run, with a fresh name, and deletes it' {
        $result = InModuleScope PRA.Cloud -Parameters @{ Module = $script:Module } {
            param($Module)
            $launch = Start-PcmExoChildProcess -Mode File -Child 'Start-Sleep -Seconds 1; exit 0' -Context @{}
            try {
                $owner = ([IO.FileSystemAclExtensions]::GetAccessControl((New-Object IO.DirectoryInfo $launch.Folder))).GetOwner([Security.Principal.SecurityIdentifier]).Value
                $protected = ([IO.FileSystemAclExtensions]::GetAccessControl((New-Object IO.DirectoryInfo $launch.Folder))).AreAccessRulesProtected
                [pscustomobject]@{ Folder = $launch.Folder; Exists = [IO.Directory]::Exists($launch.Folder); File = [IO.File]::Exists((Join-Path $launch.Folder 'child.ps1')); Owner = $owner; Protected = $protected; Leaf = (Split-Path $launch.Folder -Leaf); Parent = (Split-Path $launch.Folder -Parent) }
            }
            finally {
                if (-not $launch.Process.WaitForExit(30000)) { $launch.Process.Kill($true) }
                $launch.Process.Dispose()
                Remove-PcmExoChildFolder -Path $launch.Folder -Context @{}
            }
        }
        $result.Exists | Should -BeTrue
        $result.File | Should -BeTrue
        $result.Owner | Should -BeExactly ([Security.Principal.WindowsIdentity]::GetCurrent().User.Value)
        $result.Protected | Should -BeTrue
        $result.Leaf | Should -Match '^pcmexo_[a-f0-9]{32}$'
        $result.Parent | Should -BeExactly ([IO.Path]::GetTempPath().TrimEnd('\'))
        [IO.Directory]::Exists($result.Folder) | Should -BeFalse
    }
    It 'refuses a folder that already exists, never uses it and never deletes it' {
        $existing = Join-Path $script:Tree ('pcmexo_' + [guid]::NewGuid().ToString('N'))
        $null = New-Item -ItemType Directory -Path $existing -Force
        [IO.File]::WriteAllText((Join-Path $existing 'keep.txt'), 'keep')
        $global:PcmChildFolder = $existing
        try {
            $message = InModuleScope PRA.Cloud {
                Mock Get-PcmExoChildFolderPath { $global:PcmChildFolder }
                try { Start-PcmExoChildProcess -Mode File -Child 'exit 0' -Context @{}; '' } catch { $_.Exception.Message }
            }
        }
        finally { Remove-Variable -Name PcmChildFolder -Scope Global -ErrorAction SilentlyContinue }
        $message | Should -BeLike '*already exists. This run did not create it, so it is not used. Delete it, then run the same command again: Remove-Item -LiteralPath*'
        [IO.File]::Exists((Join-Path $existing 'keep.txt')) | Should -BeTrue
    }
    It 'reports a folder that cannot be deleted as one detail line of the log, never as an error' {
        $context = New-ChildContext -Name 'del'
        $folder = Join-Path $script:Tree ('pcmexo_' + [guid]::NewGuid().ToString('N'))
        $null = New-Item -ItemType Directory -Path $folder -Force
        $lock = [IO.File]::Open((Join-Path $folder 'locked.txt'), [IO.FileMode]::Create, [IO.FileAccess]::Write, [IO.FileShare]::None)
        try { InModuleScope PRA.Cloud -Parameters @{ Folder = $folder; Context = $context } { param($Folder, $Context) { Remove-PcmExoChildFolder -Path $Folder -Context $Context } | Should -Not -Throw } }
        finally { $lock.Dispose(); Remove-Item -LiteralPath $folder -Recurse -Force -ErrorAction SilentlyContinue }
        Read-ChildLog $context | Should -Match '\[DETAIL\] The temporary folder of the Exchange Online child process was not deleted \(\w+\)\. Delete it when no program uses it: Remove-Item -LiteralPath'
    }
}

Describe 'Release 2.4.0 - the stand-in functions, the error and the answer of the child (production Cloud module, no process)' -Tag 'Release240D' {
    It 'builds a function with the parameters of the command by name, alias and position, switches as switches, and nothing that the child could use to inject text' {
        $text = InModuleScope PRA.Cloud {
            $meta = @(
                @{ N = 'Identity'; S = $false; A = @('Id', 'Name'); P = 0 }
                @{ N = 'SoftDeletedMailbox'; S = $true; A = @(); P = -1 }
                @{ N = 'ResultSize'; S = $false; A = @(); P = 0 }
                @{ N = 'Confirm'; S = $true; A = @(); P = -1 }
                @{ N = 'WhatIf'; S = $true; A = @(); P = -1 }
                @{ N = 'Verbose'; S = $true; A = @(); P = -1 }
                @{ N = 'bad name'; S = $false; A = @(); P = -1 }
                @{ N = 'X$(calc)'; S = $false; A = @(); P = -1 }
                @{ N = 'Dup'; S = $false; A = @('identity', 'Fine'); P = -1 })
            ConvertTo-PcmExoProxyText -Name 'Get-Mailbox' -Parameter $meta
        }
        $errors = $null
        $ast = [Management.Automation.Language.Parser]::ParseInput($text, [ref]$null, [ref]$errors)
        $errors.Count | Should -Be 0
        $names = @($ast.ParamBlock.Parameters | ForEach-Object { $_.Name.VariablePath.UserPath })
        $names | Should -Be @('Identity', 'SoftDeletedMailbox', 'ResultSize', 'Dup')
        $text | Should -Match '\[CmdletBinding\(SupportsShouldProcess\)\]'
        $text | Should -Match "\[Parameter\(Position = 0\)\]\[Alias\('Id', 'Name'\)\]\[object\]\`$Identity"
        $text | Should -Match '\[Parameter\(\)\]\[switch\]\$SoftDeletedMailbox'
        $text | Should -Match '\[Parameter\(\)\]\[object\]\$ResultSize'
        $text | Should -Match "\[Parameter\(\)\]\[Alias\('Fine'\)\]\[object\]\`$Dup"
        $text | Should -Match "Invoke-PcmExoForward -Command 'Get-Mailbox' -Parameters"
        $text | Should -Not -Match 'calc'
    }
    It 'builds a plain CmdletBinding when the command has no ShouldProcess, and refuses a name that is not a command name' {
        $text = InModuleScope PRA.Cloud { ConvertTo-PcmExoProxyText -Name 'Get-Recipient' -Parameter @(@{ N = 'Filter'; S = $false; A = @(); P = -1 }) }
        $text | Should -Match '^\[CmdletBinding\(\)\]'
        { InModuleScope PRA.Cloud { ConvertTo-PcmExoProxyText -Name "Get-X'; calc; '" -Parameter @() } } | Should -Throw '*is not the name of an Exchange Online command*'
    }
    It 'rebuilds the error of the child with the same identifier and category, and the type names that the recipient tests read, in any language of the message (<Message>)' -ForEach @(
        @{ Message = 'The operation could not be performed because object was not found.' }
        @{ Message = 'L''opération n''a pas pu être effectuée car l''objet est introuvable.' }) {
        $failure = [pscustomobject]@{ Message = $Message; ErrorId = '[Server=A] [FailureCategory=Cmdlet-ManagementObjectNotFoundException],Get-Recipient'; Category = 'ObjectNotFound'; Security = $false; Detail = ''
            Chain = @([pscustomobject]@{ Type = 'System.Management.Automation.RemoteException'; Remote = 'Microsoft.Exchange.Configuration.Tasks.ManagementObjectNotFoundException'; Message = $Message }, [pscustomobject]@{ Type = 'System.InvalidOperationException'; Remote = ''; Message = 'inner' }) }
        $outcome = InModuleScope PRA.Cloud -Parameters @{ Failure = $failure } {
            param($Failure)
            $record = ConvertTo-PcmExoErrorRecord -Failure $Failure
            [pscustomobject]@{ Id = $record.FullyQualifiedErrorId; Category = [string]$record.CategoryInfo.Category; Message = $record.Exception.Message; Inner = $record.Exception.InnerException.Message; RemoteTop = $record.Exception.Data['RemoteException'].TypeName; RemoteInner = $record.Exception.InnerException.Data['RemoteException'].TypeName
                NotFound = (Test-PcmRecipientNotFound -ErrorRecord $record); Ambiguous = (Test-PcmRecipientAmbiguous -ErrorRecord $record) }
        }
        $outcome.Id | Should -BeExactly $failure.ErrorId
        $outcome.Category | Should -BeExactly 'ObjectNotFound'
        $outcome.Message | Should -BeExactly $Message
        $outcome.Inner | Should -BeExactly 'inner'
        $outcome.RemoteTop | Should -BeExactly 'Microsoft.Exchange.Configuration.Tasks.ManagementObjectNotFoundException'
        $outcome.RemoteInner | Should -BeExactly 'System.InvalidOperationException'
        $outcome.NotFound | Should -BeTrue
        $outcome.Ambiguous | Should -BeFalse
    }
    It 'rebuilds an ambiguous-identity error and an error without a chain or with an unknown category' {
        $outcome = InModuleScope PRA.Cloud {
            $ambiguous = ConvertTo-PcmExoErrorRecord -Failure ([pscustomobject]@{ Message = 'm'; ErrorId = 'x,[FailureCategory=Cmdlet-ManagementObjectAmbiguousException]'; Category = 'NotSpecified'; Chain = @([pscustomobject]@{ Type = 'System.Exception'; Remote = 'Microsoft.Exchange.Configuration.Tasks.ManagementObjectAmbiguousException'; Message = 'm' }) })
            $bare = ConvertTo-PcmExoErrorRecord -Failure ([pscustomobject]@{ Message = 'only text'; ErrorId = ''; Category = 'NoSuchCategory'; Chain = @() })
            [pscustomobject]@{ Ambiguous = (Test-PcmRecipientAmbiguous -ErrorRecord $ambiguous); NotFound = (Test-PcmRecipientNotFound -ErrorRecord $ambiguous); BareMessage = $bare.Exception.Message; BareCategory = [string]$bare.CategoryInfo.Category; BareId = $bare.FullyQualifiedErrorId }
        }
        $outcome.Ambiguous | Should -BeTrue
        $outcome.NotFound | Should -BeFalse
        $outcome.BareMessage | Should -BeExactly 'only text'
        $outcome.BareCategory | Should -BeExactly 'NotSpecified'
        $outcome.BareId | Should -Not -BeNullOrEmpty
    }
    It 'applies the error action of the caller itself: Stop when nothing is asked, silent for SilentlyContinue and Ignore, written for Continue (<Asked>)' -ForEach @(
        @{ Asked = $null; Expect = 'Stop' }, @{ Asked = 'Stop'; Expect = 'Stop' }, @{ Asked = 'stop'; Expect = 'Stop' }, @{ Asked = 'SilentlyContinue'; Expect = 'Silent' }, @{ Asked = 'silentlycontinue'; Expect = 'Silent' }
        @{ Asked = 'Ignore'; Expect = 'Silent' }, @{ Asked = 'Continue'; Expect = 'Continue' }, @{ Asked = 'INQUIRE'; Expect = 'Continue' }, @{ Asked = 'Break'; Expect = 'Stop' }) {
        InModuleScope PRA.Cloud -Parameters @{ Asked = $Asked } { param($Asked) Resolve-PcmExoErrorAction -Requested $Asked } | Should -BeExactly $Expect
    }
    It 'sends a switch as its boolean and every other value as it is' {
        $values = InModuleScope PRA.Cloud {
            $on = [switch]$true; $off = [switch]$false
            [pscustomobject]@{ On = (ConvertTo-PcmExoCallValue $on); Off = (ConvertTo-PcmExoCallValue $off); Null = (ConvertTo-PcmExoCallValue $null); Text = (ConvertTo-PcmExoCallValue 'a'); List = (ConvertTo-PcmExoCallValue @('a', 'b')); Guid = (ConvertTo-PcmExoCallValue ([guid]::Empty)) }
        }
        $values.On | Should -BeOfType [bool]; $values.On | Should -BeTrue
        $values.Off | Should -BeOfType [bool]; $values.Off | Should -BeFalse
        $values.Null | Should -BeNullOrEmpty
        $values.Text | Should -BeExactly 'a'
        @($values.List) | Should -Be @('a', 'b')
        $values.Guid | Should -Be ([guid]::Empty)
    }
    It 'describes the sign-in with the child only when the child runs, and refuses a call when there is none (<Command>)' -ForEach @(
        @{ Command = 'Get-Recipient'; Empty = $false }, @{ Command = 'Disconnect-ExchangeOnline'; Empty = $true }, @{ Command = 'Get-ConnectionInformation'; Empty = $true }) {
        $answer = InModuleScope PRA.Cloud -Parameters @{ Command = $Command } {
            param($Command)
            $script:ExoChild = $null
            [pscustomobject]@{ Note = (Get-PcmExoChildNote); Answer = (Invoke-PcmExoForward -Command $Command -Parameters ([ordered]@{})) }
        }
        $answer.Note | Should -BeExactly ''
        if ($Empty) { $answer.Answer.Error | Should -BeNullOrEmpty; @($answer.Answer.Output).Count | Should -Be 0 }
        else { $answer.Answer.Error.FullyQualifiedErrorId | Should -BeExactly 'ExchangeOnlineChildNotRunning' }
    }
    It 'reads a pipe answer with the protocol and the token of this start, and refuses another one (<Case>)' -ForEach @(
        @{ Case = 'right token'; Line = '{"Protocol":1,"Token":"tok","Type":"Result","Id":1}'; Status = 'Done' }
        @{ Case = 'token in another letter case'; Line = '{"Protocol":1,"Token":"TOK","Type":"Result","Id":1}'; Status = 'Done' }
        @{ Case = 'wrong token'; Line = '{"Protocol":1,"Token":"other","Type":"Result","Id":1}'; Status = 'Invalid' }
        @{ Case = 'no token'; Line = '{"Protocol":1,"Type":"Result","Id":1}'; Status = 'Invalid' }
        @{ Case = 'wrong protocol'; Line = '{"Protocol":2,"Token":"tok","Type":"Result","Id":1}'; Status = 'Invalid' }
        @{ Case = 'not JSON'; Line = 'banner of a module'; Status = 'Invalid' }) {
        $status = InModuleScope PRA.Cloud -Parameters @{ Line = $Line } {
            param($Line)
            $pipeName = 'pcmexo_' + [guid]::NewGuid().ToString('N')
            $server = [IO.Pipes.NamedPipeServerStream]::new($pipeName, [IO.Pipes.PipeDirection]::InOut, 1, [IO.Pipes.PipeTransmissionMode]::Byte, ([IO.Pipes.PipeOptions]::Asynchronous -bor [IO.Pipes.PipeOptions]::CurrentUserOnly), 65536, 65536)
            $client = [IO.Pipes.NamedPipeClientStream]::new('.', $pipeName, [IO.Pipes.PipeDirection]::InOut, [IO.Pipes.PipeOptions]::CurrentUserOnly)
            try {
                $client.Connect(10000); $server.WaitForConnection()
                $writer = [IO.StreamWriter]::new($client, (New-Object Text.UTF8Encoding($false))); $writer.AutoFlush = $true; $writer.NewLine = "`n"
                $writer.WriteLine($Line)
                $session = @{ Token = 'tok'; Process = $null; Reader = [IO.StreamReader]::new($server, (New-Object Text.UTF8Encoding($false))) }
                (Receive-PcmExoMessage -Session $session -Deadline ([DateTime]::UtcNow.AddSeconds(20))).Status
            }
            finally { $client.Dispose(); $server.Dispose() }
        }
        $status | Should -BeExactly $Status
    }
    It 'answers Closed when the other side ends the pipe, and Timeout when nothing comes' {
        $status = InModuleScope PRA.Cloud {
            $pipeName = 'pcmexo_' + [guid]::NewGuid().ToString('N')
            $server = [IO.Pipes.NamedPipeServerStream]::new($pipeName, [IO.Pipes.PipeDirection]::InOut, 1, [IO.Pipes.PipeTransmissionMode]::Byte, ([IO.Pipes.PipeOptions]::Asynchronous -bor [IO.Pipes.PipeOptions]::CurrentUserOnly), 65536, 65536)
            $client = [IO.Pipes.NamedPipeClientStream]::new('.', $pipeName, [IO.Pipes.PipeDirection]::InOut, [IO.Pipes.PipeOptions]::CurrentUserOnly)
            try {
                $client.Connect(10000); $server.WaitForConnection()
                $session = @{ Token = 'tok'; Process = $null; Reader = [IO.StreamReader]::new($server, (New-Object Text.UTF8Encoding($false))) }
                $waiting = (Receive-PcmExoMessage -Session $session -Deadline ([DateTime]::UtcNow.AddMilliseconds(600))).Status
                $client.Dispose()
                $session.Reader = [IO.StreamReader]::new($server, (New-Object Text.UTF8Encoding($false)))
                $closed = (Receive-PcmExoMessage -Session $session -Deadline ([DateTime]::UtcNow.AddSeconds(20))).Status
                @($waiting, $closed)
            }
            finally { $client.Dispose(); $server.Dispose() }
        }
        $status | Should -Be @('Timeout', 'Closed')
    }
    It 'tells a refusal of the in-process connection only when the Exchange Online part is not in the child, and only for a security error (<Case>)' -ForEach @(
        @{ Case = 'AllSigned, in process'; Effective = 'AllSigned'; Child = $false; Security = $true; Expect = 'in this PowerShell process' }
        @{ Case = 'RemoteSigned, security exception'; Effective = 'RemoteSigned'; Child = $false; Security = $true; Expect = 'in this PowerShell process' }
        @{ Case = 'AllSigned, not a security error'; Effective = 'AllSigned'; Child = $false; Security = $false; Expect = '' }
        @{ Case = 'AllSigned, in the child'; Effective = 'AllSigned'; Child = $true; Security = $true; Expect = '' }) {
        $text = InModuleScope PRA.Cloud -Parameters @{ Effective = $Effective; Child = $Child; Security = $Security } {
            param($Effective, $Child, $Security)
            Mock Get-PcmExecutionPolicyState { [pscustomobject]@{ Effective = $Effective; Source = 'LocalMachine'; Enforced = $false } }
            $script:ExoChild = $(if ($Child) { @{ Broken = $true } } else { $null })
            try {
                $exception = if ($Security) { [System.Management.Automation.PSSecurityException]::new('x') } else { [InvalidOperationException]::new('plain') }
                Get-PcmExoInProcessRefusal -Context @{} -ErrorRecord ([System.Management.Automation.ErrorRecord]::new($exception, 'Other', [System.Management.Automation.ErrorCategory]::NotSpecified, $null))
            }
            finally { $script:ExoChild = $null }
        }
        if ($Expect) { $text | Should -BeLike ('*' + $Expect + '*') } else { $text | Should -BeExactly '' }
    }
}

Describe 'Release 2.4.0 - a real child process serves the Exchange Online commands (production Cloud module, stand-in ExchangeOnlineManagement)' -Tag 'Release240E' {
    BeforeEach {
        $env:PSExecutionPolicyPreference = $null
        $env:PCM_FAKE_EXO_CONNECT = $null
        $env:PSModulePath = $script:FakeModules + ';' + $script:OriginalModulePath
    }
    AfterEach { $env:PSExecutionPolicyPreference = $null; $env:PCM_FAKE_EXO_CONNECT = $null; $env:PSModulePath = $script:OriginalModulePath }
    It 'serves a sign-in, reads and writes with their types, warnings and errors, and sign-out, from the standard input and from the script file (<Start>)' -ForEach @(@{ Start = 'Stdin' }, @{ Start = 'File' }) {
        $context = New-ChildContext -Start $Start -Name 'serve'
        $outcome = InModuleScope PRA.Cloud -Parameters @{ Context = $context; Module = $script:Module } {
            param($Context, $Module)
            Mock Get-PcmExecutionPolicyState { [pscustomobject]@{ Effective = 'RemoteSigned'; Source = 'LocalMachine'; Enforced = $false } }
            $result = [ordered]@{}
            try {
                Start-PcmExoChild -Context $Context -Module $Module
                $result.ChildRuns = ($null -ne $script:ExoChild); $result.Mode = [string]$script:ExoChild.Mode; $result.ProcessId = [int]$script:ExoChild.Process.Id
                $result.BaseCommands = @('Connect-ExchangeOnline', 'Get-ConnectionInformation', 'Disconnect-ExchangeOnline', 'Get-EXORecipient') | ForEach-Object { [bool](Get-Item -LiteralPath ('Function:\' + $_) -ErrorAction SilentlyContinue) }
                $result.NoDataCommandYet = -not (Get-Item -LiteralPath 'Function:\Get-Recipient' -ErrorAction SilentlyContinue)
                $result.ParameterKnown = (Get-Command -Name Connect-ExchangeOnline).Parameters.ContainsKey('DisableWAM')
                $result.ParameterUnknown = (Get-Command -Name Connect-ExchangeOnline).Parameters.ContainsKey('NoSuchParameter')
                $result.NoneBefore = @(Get-ConnectionInformation -ErrorAction Stop).Count
                Connect-ExchangeOnline -AppId 'app' -CertificateThumbprint 'ABCDEF' -Organization 'contoso.onmicrosoft.com' -ShowBanner:$false -CommandName @('Get-Recipient') -ErrorAction Stop
                $connection = @(Get-ConnectionInformation -ErrorAction Stop)
                $result.Connections = $connection.Count; $result.Tenant = [string]$connection[0].TenantID; $result.App = [string]$connection[0].AppId
                $result.DataCommands = @('Get-Recipient', 'Get-Mailbox', 'Set-Mailbox') | ForEach-Object { [bool](Get-Item -LiteralPath ('Function:\' + $_) -ErrorAction SilentlyContinue) }
                $recipient = Get-Recipient -Identity 'bob@contoso.com' -IncludeSoftDeletedRecipients -ErrorAction Stop
                $result.Identity = [string]$recipient.Identity; $result.GuidType = $recipient.ExchangeGuid.GetType().Name; $result.Guid = [string]$recipient.ExchangeGuid; $result.Shared = $recipient.IsShared; $result.Aliases = @($recipient.Aliases)
                $result.NestedName = [string]$recipient.Nested.Name; $result.Location = [string]@($recipient.Nested.Locations)[0].ImmutableIdentity; $result.Soft = $recipient.Soft
                $result.Three = @(Get-Recipient -Filter 'three' -ResultSize Unlimited -ErrorAction Stop | ForEach-Object { [string]$_.Name })
                $result.Piped = @(Get-Recipient -Filter 'three' -ErrorAction Stop | Where-Object { $_.Number -gt 1 }).Count
                $write = Set-Mailbox -Identity 'bob@contoso.com' -GrantSendOnBehalfTo @{ Add = 'alice@contoso.com' } -HiddenFromAddressListsEnabled $true -ExchangeGuid ([guid]::Empty) -Number 7 -Names @('x', 'y') -Confirm:$false -ErrorAction Stop
                $result.Write = $write
                $result.AfterWarning = @(Get-Recipient -Identity 'warn' -ErrorAction Stop).Count
                $result.Warnings = @(Read-PcmModuleWarning)
                $result.SilentMissing = @(Get-Recipient -Identity 'missing' -ErrorAction SilentlyContinue).Count
                $result.SilentSoft = @(Get-Recipient -Identity 'soft-error' -ErrorAction SilentlyContinue).Count
                $caught = $null
                try { $null = Get-Recipient -Identity 'missing' -ErrorAction Stop } catch { $caught = $_ }
                $result.CaughtId = [string]$caught.FullyQualifiedErrorId; $result.CaughtCategory = [string]$caught.CategoryInfo.Category; $result.CaughtNotFound = (Test-PcmRecipientNotFound -ErrorRecord $caught)
                $unbound = $null
                try { $null = Get-Recipient -Identity 'missing' } catch { $unbound = $_ }
                $result.UnboundNotFound = ($null -ne $unbound -and (Test-PcmRecipientNotFound -ErrorRecord $unbound))
                $soft = $null
                try { $null = Get-Recipient -Identity 'soft-error' -ErrorAction Stop } catch { $soft = $_ }
                $result.SoftId = [string]$soft.FullyQualifiedErrorId
                Connect-IPPSSession -AppId 'app' -CertificateThumbprint 'ABCDEF' -Organization 'contoso.onmicrosoft.com' -ShowBanner:$false -EnableSearchOnlySession -CommandName 'Get-CaseHoldPolicy' -ErrorAction Stop
                $result.Compliance = [string](Get-CaseHoldPolicy -Identity 'Hold' -ErrorAction Stop).Name
                $result.Two = @(Get-ConnectionInformation -ErrorAction Stop).Count
                foreach ($id in @(Get-ConnectionInformation -ErrorAction Stop | ForEach-Object { [string]$_.ConnectionId })) { Disconnect-ExchangeOnline -ConnectionId $id -Confirm:$false -ErrorAction Stop }
                $result.AfterSignOut = @(Get-ConnectionInformation -ErrorAction Stop).Count
            }
            finally { Stop-PcmExoChild -Context $Context }
            $result.StillThere = [bool](Get-Item -LiteralPath 'Function:\Get-Recipient' -ErrorAction SilentlyContinue) -or [bool](Get-Item -LiteralPath 'Function:\Connect-ExchangeOnline' -ErrorAction SilentlyContinue)
            $result.SessionCleared = ($null -eq $script:ExoChild)
            [pscustomobject]$result
        }
        $outcome.ChildRuns | Should -BeTrue
        $outcome.Mode | Should -BeExactly $Start
        @(Get-Process -Id $outcome.ProcessId -ErrorAction SilentlyContinue).Count | Should -Be 0 -Because 'the child ends with the run'
        @($outcome.BaseCommands) | Should -Be @($true, $true, $true, $true)
        $outcome.NoDataCommandYet | Should -BeTrue
        $outcome.ParameterKnown | Should -BeTrue
        $outcome.ParameterUnknown | Should -BeFalse
        $outcome.NoneBefore | Should -Be 0
        $outcome.Connections | Should -Be 1
        $outcome.Tenant | Should -BeExactly 'contoso.onmicrosoft.com'
        $outcome.App | Should -BeExactly 'app'
        @($outcome.DataCommands) | Should -Be @($true, $true, $true)
        $outcome.Identity | Should -BeExactly 'bob@contoso.com'
        $outcome.GuidType | Should -BeExactly 'Guid'
        $outcome.Guid | Should -BeExactly '11111111-2222-3333-4444-555555555555'
        $outcome.Shared | Should -BeTrue
        @($outcome.Aliases) | Should -Be @('a', 'b')
        $outcome.NestedName | Should -BeExactly 'inner'
        $outcome.Location | Should -BeExactly 'x'
        $outcome.Soft | Should -BeTrue
        @($outcome.Three) | Should -Be @('item1', 'item2', 'item3')
        $outcome.Piped | Should -Be 2
        $outcome.Write.GrantType | Should -BeExactly 'Hashtable'
        $outcome.Write.GrantAdd | Should -BeExactly 'alice@contoso.com'
        $outcome.Write.HiddenType | Should -BeExactly 'Boolean'
        $outcome.Write.GuidType | Should -BeExactly 'Guid'
        $outcome.Write.GuidValue | Should -BeExactly '00000000-0000-0000-0000-000000000000'
        $outcome.Write.NumberType | Should -BeExactly 'Int32'
        @($outcome.Write.Names) | Should -Be @('x', 'y')
        $outcome.Write.ConfirmPreference | Should -BeExactly 'None'
        $outcome.AfterWarning | Should -Be 1
        @($outcome.Warnings) | Should -Be @('SYNTHETIC warning of the module')
        $outcome.SilentMissing | Should -Be 0
        $outcome.SilentSoft | Should -Be 0
        $outcome.CaughtId | Should -BeLike '*FailureCategory=Cmdlet-ManagementObjectNotFoundException*'
        $outcome.CaughtCategory | Should -BeExactly 'ObjectNotFound'
        $outcome.CaughtNotFound | Should -BeTrue
        $outcome.UnboundNotFound | Should -BeTrue
        $outcome.SoftId | Should -BeLike 'SoftError*'
        $outcome.Compliance | Should -BeExactly 'Hold'
        $outcome.Two | Should -Be 2
        $outcome.AfterSignOut | Should -Be 0
        $outcome.StillThere | Should -BeFalse
        $outcome.SessionCleared | Should -BeTrue
        $log = Read-ChildLog $context
        $log | Should -Match ('\[DETAIL\] Exchange Online child process started from ' + $(if ($Start -eq 'Stdin') { 'its standard input \(no script file\)' } else { 'a temporary script file in a private folder' }) + '\.')
    }
    It 'refuses a module that the child finds to be another one, and a start that cannot find the module, before any command is served' {
        $context = New-ChildContext -Start 'Stdin' -Name 'wrong'
        $wrong = [pscustomobject]@{ Name = 'ExchangeOnlineManagement'; ManifestPath = (Join-Path $script:Tree 'nowhere\ExchangeOnlineManagement.psd1'); ModuleBase = (Join-Path $script:Tree 'nowhere'); Version = '99.0.0'; MinimumVersion = '3.10.1' }
        $outcome = InModuleScope PRA.Cloud -Parameters @{ Context = $context; Module = $wrong } {
            param($Context, $Module)
            Mock Get-PcmExecutionPolicyState { [pscustomobject]@{ Effective = 'RemoteSigned'; Source = 'LocalMachine'; Enforced = $false } }
            $message = try { Start-PcmExoChild -Context $Context -Module $Module; '' } catch { $_.Exception.Message }
            [pscustomobject]@{ Message = $message; Cleared = ($null -eq $script:ExoChild); Function = [bool](Get-Item -LiteralPath 'Function:\Connect-ExchangeOnline' -ErrorAction SilentlyContinue) }
        }
        $outcome.Message | Should -BeLike 'The Exchange Online child process could not start*Nothing was sent to Exchange Online.'
        $outcome.Cleared | Should -BeTrue
        $outcome.Function | Should -BeFalse
    }
    It 'tells the error of the child that dies in the middle of a call, with its exit code, and goes on signing out without error' {
        $context = New-ChildContext -Start 'File' -Name 'die'
        $outcome = InModuleScope PRA.Cloud -Parameters @{ Context = $context; Module = $script:Module } {
            param($Context, $Module)
            Mock Get-PcmExecutionPolicyState { [pscustomobject]@{ Effective = 'RemoteSigned'; Source = 'LocalMachine'; Enforced = $false } }
            $result = [ordered]@{}
            try {
                Start-PcmExoChild -Context $Context -Module $Module
                $result.Pid = [int]$script:ExoChild.Process.Id
                Connect-ExchangeOnline -AppId 'app' -CertificateThumbprint 'ABCDEF' -Organization 'contoso.onmicrosoft.com' -ShowBanner:$false -ErrorAction Stop
                $result.Message = try { $null = Get-Mailbox -Identity 'die' -ErrorAction Stop; '' } catch { $_.Exception.Message }
                $result.NextCall = try { $null = Get-Recipient -Identity 'x' -ErrorAction Stop; 'no error' } catch { $_.Exception.Message }
                $result.Connections = @(Get-ConnectionInformation -ErrorAction SilentlyContinue).Count
                $result.SignOut = try { Disconnect-ExchangeOnline -ConnectionId 'x' -Confirm:$false -ErrorAction Stop; '' } catch { $_.Exception.Message }
            }
            finally { Stop-PcmExoChild -Context $Context }
            [pscustomobject]$result
        }
        $outcome.Message | Should -BeLike 'Exchange Online child process: the call Get-Mailbox did not complete (it ended before it answered). Exit code 7.*Its result is unknown.'
        $outcome.NextCall | Should -BeLike '*child process is not running*'
        $outcome.Connections | Should -Be 0
        $outcome.SignOut | Should -BeExactly ''
        @(Get-Process -Id $outcome.Pid -ErrorAction SilentlyContinue).Count | Should -Be 0
    }
    It 'starts from the script file after the standard input was refused by the policy before any connection, once, with one warning (the child runs under AllSigned, the policy read by the tool says RemoteSigned)' {
        $context = New-ChildContext -Start 'Auto' -Name 'fallback'
        $env:PSExecutionPolicyPreference = 'AllSigned'
        $outcome = InModuleScope PRA.Cloud -Parameters @{ Context = $context; Module = $script:Module } {
            param($Context, $Module)
            Mock Get-PcmExecutionPolicyState { [pscustomobject]@{ Effective = 'RemoteSigned'; Source = 'LocalMachine'; Enforced = $false } }
            $result = [ordered]@{}
            try {
                Start-PcmExoChild -Context $Context -Module $Module
                $result.Mode = [string]$script:ExoChild.Mode
                Connect-ExchangeOnline -AppId 'app' -CertificateThumbprint 'ABCDEF' -Organization 'contoso.onmicrosoft.com' -ShowBanner:$false -ErrorAction Stop
                $result.Connections = @(Get-ConnectionInformation -ErrorAction Stop).Count
            }
            catch { $result.Error = $_.Exception.Message }
            finally { Stop-PcmExoChild -Context $Context }
            [pscustomobject]$result
        }
        $log = Read-ChildLog $context
        $outcome.PSObject.Properties['Error'] | Should -BeNullOrEmpty -Because ([string]$outcome.Error + $log)
        $outcome.Mode | Should -BeExactly 'File'
        $outcome.Connections | Should -Be 1
        ([regex]::Matches($log, '\[WARN +\] The execution policy refused a PowerShell file of the Exchange Online module in the child process started from its standard input')).Count | Should -Be 1
        $log | Should -Match '\[DETAIL\] Exchange Online child process started from a temporary script file in a private folder\.'
    }
    It 'starts the child directly from the script file under AllSigned with one warning that names the scope and the module, and signs in (<Source>)' -ForEach @(@{ Source = 'LocalMachine' }, @{ Source = 'CurrentUser' }) {
        $context = New-ChildContext -Start 'Auto' -Name 'allsigned'
        $env:PSExecutionPolicyPreference = 'AllSigned'
        $outcome = InModuleScope PRA.Cloud -Parameters @{ Context = $context; Module = $script:Module; Source = $Source } {
            param($Context, $Module, $Source)
            $global:PcmChildSource = $Source
            Mock Get-PcmExecutionPolicyState { [pscustomobject]@{ Effective = 'AllSigned'; Source = $global:PcmChildSource; Enforced = $false } }
            $result = [ordered]@{}
            try {
                Start-PcmExoChild -Context $Context -Module $Module
                $result.Mode = [string]$script:ExoChild.Mode
                Connect-ExchangeOnline -AppId 'app' -CertificateThumbprint 'ABCDEF' -Organization 'contoso.onmicrosoft.com' -ShowBanner:$false -ErrorAction Stop
                $result.Connections = @(Get-ConnectionInformation -ErrorAction Stop).Count
                $result.Read = [string](Get-Recipient -Identity 'bob@contoso.com' -ErrorAction Stop).Identity
            }
            catch { $result.Error = $_.Exception.Message }
            finally { Stop-PcmExoChild -Context $Context; Remove-Variable -Name PcmChildSource -Scope Global -ErrorAction SilentlyContinue }
            [pscustomobject]$result
        }
        $log = Read-ChildLog $context
        $outcome.PSObject.Properties['Error'] | Should -BeNullOrEmpty -Because ([string]$outcome.Error + $log)
        $outcome.Mode | Should -BeExactly 'File'
        $outcome.Connections | Should -Be 1
        $outcome.Read | Should -BeExactly 'bob@contoso.com'
        ([regex]::Matches($log, '\[WARN +\] The execution policy is AllSigned \(scope ' + $Source + '\)')).Count | Should -Be 1
        $log | Should -Match ('files of ExchangeOnlineManagement 99\.0\.0 \(' + [regex]::Escape($script:Module.ManifestPath) + '\)')
    }
    It 'tells a refusal by the policy for Exo.ChildStart = Stdin under AllSigned, with the Next steps, and starts nothing else' {
        $context = New-ChildContext -Start 'Stdin' -Name 'stdinrefused'
        $env:PSExecutionPolicyPreference = 'AllSigned'
        $outcome = InModuleScope PRA.Cloud -Parameters @{ Context = $context; Module = $script:Module } {
            param($Context, $Module)
            Mock Get-PcmExecutionPolicyState { [pscustomobject]@{ Effective = 'AllSigned'; Source = 'LocalMachine'; Enforced = $false } }
            $message = try { Start-PcmExoChild -Context $Context -Module $Module; '' } catch { $_.Exception.Message }
            [pscustomobject]@{ Message = $message; Cleared = ($null -eq $script:ExoChild) }
        }
        $outcome.Message | Should -BeLike 'The execution policy (AllSigned) refused a PowerShell file of the Exchange Online module in the child process started from its standard input*Exo.ChildStart = Stdin cannot work*Nothing was sent to Exchange Online. Error: *UnauthorizedAccess*'
        $context.NextSteps[0] | Should -BeLike 'Set Exo.ChildStart to Auto or File*'
        $outcome.Cleared | Should -BeTrue
    }
    It 'refuses Exo.ChildStart = File under a Group Policy that enforces AllSigned before it starts anything, and tells the Group Policy for the other modes' {
        $context = New-ChildContext -Start 'File' -Name 'grouppolicy'
        $outcome = InModuleScope PRA.Cloud -Parameters @{ Context = $context; Module = $script:Module } {
            param($Context, $Module)
            Mock Get-PcmExecutionPolicyState { [pscustomobject]@{ Effective = 'AllSigned'; Source = 'MachinePolicy'; Enforced = $true } }
            Mock Start-PcmExoChildAttempt { throw 'nothing may start' }
            $message = try { Start-PcmExoChild -Context $Context -Module $Module; '' } catch { $_.Exception.Message }
            Should -Not -Invoke Start-PcmExoChildAttempt
            [pscustomobject]@{ Message = $message }
        }
        $outcome.Message | Should -BeLike 'The Exchange Online part cannot run on this computer: the execution policy AllSigned is set by Group Policy (MachinePolicy)*cannot override a Group Policy*Nothing was sent to Exchange Online.'
        $context.NextSteps[0] | Should -BeLike 'Ask the administrator of that Group Policy for an exception*'
    }
    It 'tells a sign-in that the child refused under a Group Policy, once, from the standard input, with no second start' {
        $context = New-ChildContext -Start 'Auto' -Name 'grouppolicy2'
        $env:PSExecutionPolicyPreference = 'AllSigned'
        $env:PCM_FAKE_EXO_CONNECT = 'refuse'
        $outcome = InModuleScope PRA.Cloud -Parameters @{ Context = $context; Module = $script:Module } {
            param($Context, $Module)
            Mock Get-PcmExecutionPolicyState { [pscustomobject]@{ Effective = 'AllSigned'; Source = 'MachinePolicy'; Enforced = $true } }
            $result = [ordered]@{}
            try {
                Start-PcmExoChild -Context $Context -Module $Module
                $result.Mode = [string]$script:ExoChild.Mode
            }
            catch { $result.Error = $_.Exception.Message }
            finally { Stop-PcmExoChild -Context $Context }
            [pscustomobject]$result
        }
        $log = Read-ChildLog $context
        $log | Should -Not -Match 'started once more'
        ([string]$outcome.Error) | Should -BeLike '*Group Policy*' -Because $log
    }
}

Describe 'Release 2.4.0 - the sign-in of the run with the child process (production Cloud module, stand-in Graph and ExchangeOnlineManagement)' -Tag 'Release240F' {
    BeforeEach {
        $env:PSExecutionPolicyPreference = $null
        $env:PCM_FAKE_EXO_CONNECT = $null
        $env:PSModulePath = $script:FakeModules + ';' + $script:OriginalModulePath
        Reset-PraFakeGraphTransport
        InModuleScope PRA.Cloud { $script:GraphRequestOwner = $null; $script:GraphTransportReady = $false }
        $global:PraFakeGraphRequest.MaxRetry = 3
    }
    AfterEach { $env:PSExecutionPolicyPreference = $null; $env:PCM_FAKE_EXO_CONNECT = $null; $env:PSModulePath = $script:OriginalModulePath; Remove-Variable -Name PcmChildModule -Scope Global -ErrorAction SilentlyContinue; if (Test-Path -LiteralPath 'Function:\Remove-PraFakeExoSession') { Remove-PraFakeExoSession } }
    It 'signs in with the certificate through the child, confirms the session in the child, guards the commands, and signs out and ends the child (<Start>)' -ForEach @(@{ Start = 'Stdin' }, @{ Start = 'File' }) {
        $context = New-ChildContext -Start $Start -Name 'run'
        $outcome = InModuleScope PRA.Cloud -Parameters @{ Context = $context; Module = $script:Module } {
            param($Context, $Module)
            Mock Get-PcmExecutionPolicyState { [pscustomobject]@{ Effective = 'RemoteSigned'; Source = 'LocalMachine'; Enforced = $false } }
            Mock Get-PcmCloudModuleReport { [pscustomobject]@{ Ok = $true; Messages = @(); Graph = [pscustomobject]@{ Ok = $true; Version = '2.41.1'; Message = ''; Skipped = @() }; Exo = [pscustomobject]@{ Ok = $true; Version = '99.0.0'; Message = '' } } }
            Mock Get-ChildItem { [pscustomobject]@{ HasPrivateKey = $true; NotAfter = (Get-Date).AddYears(1) } }
            $global:PcmChildModule = $Module
            Mock Get-PcmExoVerifiedModule { $global:PcmChildModule }
            Mock Get-PcmVerifiedModule { [pscustomobject]@{ Name = $Name; ManifestPath = ('C:\Modules\' + $Name + '.psd1'); ModuleBase = ('C:\Modules\' + $Name); Version = '2.41.1'; MinimumVersion = '' } }
            Mock Import-PcmVerifiedModule { }
            Mock Connect-MgGraph { $global:PraFakeGraphAuth = [pscustomobject]@{ TenantId = '33333333-3333-3333-3333-333333333333'; ContextScope = 'Process'; Account = '' } }
            $result = [ordered]@{}
            try {
                $result.How = Connect-PcmCloud -Context $Context
                $result.Guarded = @($script:CallGuarded.Keys).Count -gt 0
                $result.GuardedRecipient = $script:CallGuarded.ContainsKey('Get-Recipient')
                $result.Recipient = [string](Get-Recipient -Identity 'bob@contoso.com' -ErrorAction Stop).Identity
                $result.Pid = [int]$script:ExoChild.Process.Id
                $result.OwnedIds = @($Context['ExoConnectionIds']).Count
            }
            finally { Disconnect-PcmCloud -Context $Context }
            $result.AfterChild = ($null -eq $script:ExoChild)
            $result.AfterGuard = @($script:CallGuarded.Keys).Count
            $result.AfterFunction = [bool](Get-Item -LiteralPath 'Function:\Connect-ExchangeOnline' -ErrorAction SilentlyContinue)
            [pscustomobject]$result
        }
        $outcome.How | Should -BeLike 'Microsoft Graph and Exchange Online, app app, certificate ABCDEF01 (valid until *), Exchange Online in a child process'
        $outcome.Guarded | Should -BeTrue
        $outcome.GuardedRecipient | Should -BeTrue
        $outcome.Recipient | Should -BeExactly 'bob@contoso.com'
        $outcome.OwnedIds | Should -Be 1
        $outcome.AfterChild | Should -BeTrue
        $outcome.AfterGuard | Should -Be 0
        $outcome.AfterFunction | Should -BeFalse
        @(Get-Process -Id $outcome.Pid -ErrorAction SilentlyContinue).Count | Should -Be 0
    }
    It 'imports the module in this process, as before, when Exo.UseSubprocess is off (and starts no child)' {
        $context = New-ChildContext -Use $false -Name 'inproc'
        . (Join-Path $script:TestDir 'ExoSession.Fake.ps1')
        $calls = InModuleScope PRA.Cloud -Parameters @{ Context = $context; Module = $script:Module } {
            param($Context, $Module)
            $global:PcmChildCalls = New-Object 'Collections.Generic.List[string]'
            Mock Get-PcmCloudModuleReport { [pscustomobject]@{ Ok = $true; Messages = @(); Graph = [pscustomobject]@{ Ok = $true; Version = '2.41.1'; Message = ''; Skipped = @() }; Exo = [pscustomobject]@{ Ok = $true; Version = '99.0.0'; Message = '' } } }
            Mock Get-ChildItem { [pscustomobject]@{ HasPrivateKey = $true; NotAfter = (Get-Date).AddYears(1) } }
            $global:PcmChildModule = $Module
            Mock Get-PcmExoVerifiedModule { $global:PcmChildModule }
            Mock Get-PcmVerifiedModule { [pscustomobject]@{ Name = $Name; ManifestPath = ('C:\Modules\' + $Name + '.psd1'); ModuleBase = ('C:\Modules\' + $Name); Version = '2.41.1'; MinimumVersion = '' } }
            Mock Import-PcmVerifiedModule { $global:PcmChildCalls.Add('Import ' + $Module.Name) }
            Mock Start-PcmExoChild { $global:PcmChildCalls.Add('Start child') }
            Mock Connect-MgGraph { $global:PraFakeGraphAuth = [pscustomobject]@{ TenantId = '33333333-3333-3333-3333-333333333333'; ContextScope = 'Process'; Account = '' } }
            Mock Connect-ExchangeOnline { $global:PcmChildCalls.Add('Connect-ExchangeOnline'); $null = Add-PraFakeExoConnection -TenantId 'contoso.onmicrosoft.com' -AppId 'app' }
            Reset-PraFakeExoSession
            try { $how = Connect-PcmCloud -Context $Context } finally { Disconnect-PcmCloud -Context $Context }
            $list = @($global:PcmChildCalls); Remove-Variable -Name PcmChildCalls -Scope Global -ErrorAction SilentlyContinue
            [pscustomobject]@{ Calls = $list; How = $how }
        }
        @($calls.Calls) | Should -Be @('Import Microsoft.Graph.Authentication', 'Import ExchangeOnlineManagement', 'Connect-ExchangeOnline')
        $calls.How | Should -Not -BeLike '*child process*'
    }
    It 'tells a refusal by the policy at the in-process sign-in with the Next step Exo.UseSubprocess, whatever the language of the message' {
        $context = New-ChildContext -Use $false -Name 'inprocrefused'
        . (Join-Path $script:TestDir 'ExoSession.Fake.ps1')
        $outcome = InModuleScope PRA.Cloud -Parameters @{ Context = $context; Module = $script:Module } {
            param($Context, $Module)
            Mock Get-PcmExecutionPolicyState { [pscustomobject]@{ Effective = 'AllSigned'; Source = 'LocalMachine'; Enforced = $false } }
            Mock Get-PcmCloudModuleReport { [pscustomobject]@{ Ok = $true; Messages = @(); Graph = [pscustomobject]@{ Ok = $true; Version = '2.41.1'; Message = ''; Skipped = @() }; Exo = [pscustomobject]@{ Ok = $true; Version = '99.0.0'; Message = '' } } }
            Mock Get-ChildItem { [pscustomobject]@{ HasPrivateKey = $true; NotAfter = (Get-Date).AddYears(1) } }
            $global:PcmChildModule = $Module
            Mock Get-PcmExoVerifiedModule { $global:PcmChildModule }
            Mock Get-PcmVerifiedModule { [pscustomobject]@{ Name = $Name; ManifestPath = ('C:\Modules\' + $Name + '.psd1'); ModuleBase = ('C:\Modules\' + $Name); Version = '2.41.1'; MinimumVersion = '' } }
            Mock Import-PcmVerifiedModule { }
            Mock Connect-MgGraph { $global:PraFakeGraphAuth = [pscustomobject]@{ TenantId = '33333333-3333-3333-3333-333333333333'; ContextScope = 'Process'; Account = '' } }
            Mock Connect-ExchangeOnline { throw [System.Management.Automation.PSSecurityException]::new('Le fichier tmpEXO_1.psm1 n''est pas signe numeriquement.') }
            Reset-PraFakeExoSession
            $message = try { $null = Connect-PcmCloud -Context $Context; '' } catch { $_.Exception.Message }
            [pscustomobject]@{ Message = $message }
        }
        $outcome.Message | Should -BeLike 'The execution policy (AllSigned) refused a PowerShell file of the Exchange Online module in this PowerShell process*Nothing was sent to Exchange Online. Error: System.Management.Automation.PSSecurityException*'
        $context.NextSteps[0] | Should -BeLike 'Set Exo.UseSubprocess = $true*'
        $context.NextOnFailure | Should -BeTrue
    }
}
