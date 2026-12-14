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
    # The folders have a space and an apostrophe in their names: the module path, the manifest path and the module path of the child must stay whole.
    $script:FakeModules = Join-Path $script:Tree "fake dir's"
    $script:FakeText = @'
$script:Connections = [System.Collections.Generic.List[object]]::new()
function Write-FakeLog { param([string]$Text) if ($env:PCM_FAKE_EXO_LOG) { [IO.File]::AppendAllText($env:PCM_FAKE_EXO_LOG, $Text + "`n") } }
function Get-ConnectionInformation { [CmdletBinding()] param() foreach ($item in $script:Connections) { $item } }
function Connect-ExchangeOnline {
    [CmdletBinding()]
    param([string]$AppId, [string]$CertificateThumbprint, [string]$Organization, [switch]$ShowBanner, [switch]$DisableWAM, [string[]]$CommandName, [string]$UserPrincipalName)
    if ([string]$env:PCM_FAKE_EXO_CONNECT -eq 'refuse') { throw [System.Management.Automation.PSSecurityException]::new('SYNTHETIC refusal') }
    Write-FakeLog ('Connect-ExchangeOnline AppId=' + $AppId + ' DisableWAM=' + [bool]$DisableWAM + ' UPN=' + $UserPrincipalName)
    [void]$script:Connections.Add([pscustomobject]@{ ConnectionId = [guid]::NewGuid().ToString(); TenantID = $Organization; AppId = $AppId; State = 'Connected'; Secret = 'must not cross' })
    Set-Item -Path Function:\global:Get-Recipient -Value {
        [CmdletBinding()] param([object]$Identity, [string]$Filter, [object]$ResultSize, [switch]$IncludeSoftDeletedRecipients)
        $notFound = '[Server=A,RequestId=B,TimeStamp=C] [FailureCategory=Cmdlet-ManagementObjectNotFoundException],Get-Recipient'
        if ([string]$Identity -eq 'missing') { $PSCmdlet.WriteError([System.Management.Automation.ErrorRecord]::new([System.Exception]::new('SYNTHETIC The operation could not be performed because object was not found.'), $notFound, [System.Management.Automation.ErrorCategory]::ObjectNotFound, $Identity)); return }
        if ([string]$Identity -eq 'hard') { $PSCmdlet.ThrowTerminatingError([System.Management.Automation.ErrorRecord]::new([System.Exception]::new('SYNTHETIC terminating'), 'HardError', [System.Management.Automation.ErrorCategory]::InvalidOperation, $null)) }
        if ([string]$Identity -eq 'warn') { Write-Warning 'SYNTHETIC warning of the module' }
        if ([string]$Identity -eq 'soft-error') { $PSCmdlet.WriteError([System.Management.Automation.ErrorRecord]::new([System.Exception]::new('SYNTHETIC non-terminating'), 'SoftError', [System.Management.Automation.ErrorCategory]::NotSpecified, $null)); return }
        if ([string]$Identity -eq 'partial') {
            [pscustomobject]@{ Identity = 'partial-1'; Name = 'partial-1' }
            $PSCmdlet.WriteError([System.Management.Automation.ErrorRecord]::new([System.Exception]::new('SYNTHETIC one entry cannot be read'), 'PartialError', [System.Management.Automation.ErrorCategory]::NotSpecified, $null))
            [pscustomobject]@{ Identity = 'partial-2'; Name = 'partial-2' }
            return
        }
        if ([string]$Identity -eq 'noisy') {
            foreach ($n in 1..200) { Write-Warning ('SYNTHETIC warning ' + $n + ' ' + ('w' * 3000)); $PSCmdlet.WriteError([System.Management.Automation.ErrorRecord]::new([System.Exception]::new('SYNTHETIC error ' + $n + ' ' + ('e' * 3000)), 'NoisyError', [System.Management.Automation.ErrorCategory]::NotSpecified, $null)) }
            [pscustomobject]@{ Identity = 'noisy'; Name = 'noisy' }
            return
        }
        if ($Filter -eq 'three') { foreach ($n in 1..3) { [pscustomobject]@{ Name = ('item' + $n); Identity = ('item' + $n) } }; return }
        [pscustomobject]@{ Identity = [string]$Identity; Name = ('name:' + [string]$Identity); ExchangeGuid = [guid]'11111111-2222-3333-4444-555555555555'; Guid = [guid]'aaaaaaaa-2222-3333-4444-555555555555'
            EmailAddresses = @('SMTP:a@x.test', 'smtp:b@x.test'); RecipientTypeDetails = [System.DayOfWeek]::Monday; WhenSoftDeleted = [datetime]::new(2026, 1, 2, 3, 4, 5, [DateTimeKind]::Utc)
            ExternalDirectoryObjectId = $null; DisplayName = ('soft:' + [bool]$IncludeSoftDeletedRecipients); Secret = 'must not cross'; PrimarySmtpAddress = 'p@x.test' }
    }
    Set-Item -Path Function:\global:Get-MailContact -Value {
        [CmdletBinding()] param([object]$Identity)
        [pscustomobject]@{ Identity = [string]$Identity; Guid = [guid]'cccccccc-2222-3333-4444-555555555555'; HiddenFromAddressListsEnabled = $true; ExternalEmailAddress = 'SMTP:route@x.test'; CustomAttribute15 = 'marker' }
    }
    Set-Item -Path Function:\global:Get-Mailbox -Value {
        [CmdletBinding()] param([object]$Identity, [switch]$SoftDeletedMailbox)
        $text = [string]$Identity
        if ($text -eq 'die') { [Environment]::Exit(7) }
        if ($text -eq 'slow') { Start-Sleep -Seconds 60 }
        if ($text -eq 'noguid') { [pscustomobject]@{ Identity = 'no guid here' }; return }
        if ($text -eq 'huge') { [pscustomobject]@{ ExchangeGuid = [guid]::Empty; DisplayName = ('x' * 2097152) }; return }
        if ($text -eq 'big') { foreach ($n in 1..3000) { [pscustomobject]@{ ExchangeGuid = [guid]::NewGuid(); Identity = ('mailbox' + $n); EmailAddresses = @(1..5 | ForEach-Object { 'smtp:' + ('a' * 100) + $_ + '@x.test' }) } }; return }
        [pscustomobject]@{ Identity = $text; ExchangeGuid = [guid]'11111111-2222-3333-4444-555555555555' }
    }
    Set-Item -Path Function:\global:Set-Mailbox -Value {
        [CmdletBinding(SupportsShouldProcess)] param([object]$Identity, [object]$GrantSendOnBehalfTo, [object]$HiddenFromAddressListsEnabled, [object]$ExchangeGuid, [object]$Number, [string[]]$Names)
        Write-FakeLog ('Set-Mailbox GrantType=' + $GrantSendOnBehalfTo.GetType().Name + ' GrantAdd=' + $GrantSendOnBehalfTo['Add'] + ' HiddenType=' + $HiddenFromAddressListsEnabled.GetType().Name + ' GuidType=' + $ExchangeGuid.GetType().Name + ' GuidValue=' + $ExchangeGuid + ' NumberType=' + $Number.GetType().Name + ' Names=' + (@($Names) -join ',') + ' ConfirmPreference=' + $ConfirmPreference)
    }
}
function Connect-IPPSSession {
    [CmdletBinding()]
    param([string]$AppId, [string]$CertificateThumbprint, [string]$Organization, [switch]$ShowBanner, [switch]$EnableSearchOnlySession, [string[]]$CommandName, [string]$UserPrincipalName)
    if ([string]$env:PCM_FAKE_EXO_CONNECT -eq 'refuse') { throw [System.Management.Automation.PSSecurityException]::new('SYNTHETIC refusal') }
    [void]$script:Connections.Add([pscustomobject]@{ ConnectionId = [guid]::NewGuid().ToString(); TenantID = $Organization; AppId = $AppId; State = 'Connected' })
    Set-Item -Path Function:\global:Get-CaseHoldPolicy -Value {
        [CmdletBinding()] param([object]$Identity, [object]$Case)
        if ([string]$Identity -eq 'nopolicy') { [pscustomobject]@{ Name = 'nopolicy'; Mode = 'Enforce' }; return }
        [pscustomobject]@{ Name = [string]$Identity; CaseId = 'case'; Mode = 'Enforce'; Guid = [guid]'bbbbbbbb-2222-3333-4444-555555555555'; ExchangeLocation = @([pscustomobject]@{ ImmutableIdentity = 'loc-1'; Name = 'Location One' }) }
    }
}
function Disconnect-ExchangeOnline {
    [CmdletBinding(SupportsShouldProcess)]
    param([string]$ConnectionId)
    $null = $script:Connections.RemoveAll([Predicate[object]]{ param($c) $c.ConnectionId -eq $ConnectionId })
}
function Get-EXORecipient { [CmdletBinding()] param([string]$Filter, [object]$ResultSize, [string[]]$Properties) [pscustomobject]@{ Name = 'exo'; ExternalDirectoryObjectId = 'e1'; RecipientTypeDetails = 'UserMailbox' } }
function Get-EXOMailbox { [CmdletBinding()] param([string]$Filter, [object]$ResultSize, [string[]]$Properties) [pscustomobject]@{ ExternalDirectoryObjectId = 'e1'; InPlaceHolds = @('h1'); LitigationHoldEnabled = $false; MailboxLocations = @('1;a;b') } }
Export-ModuleMember -Function Get-ConnectionInformation, Connect-ExchangeOnline, Connect-IPPSSession, Disconnect-ExchangeOnline, Get-EXORecipient, Get-EXOMailbox
'@
    $script:NewFakeModule = {
        param([string]$Root, [string]$GuidText = '5b0c9f3e-6a54-4a52-9a7b-1f7a5a6c9d02')
        $folder = Join-Path $Root 'ExchangeOnlineManagement'
        $null = New-Item -ItemType Directory -Path $folder -Force
        [IO.File]::WriteAllText((Join-Path $folder 'ExchangeOnlineManagement.psm1'), $script:FakeText)
        [IO.File]::WriteAllText((Join-Path $folder 'ExchangeOnlineManagement.psd1'), "@{ RootModule = 'ExchangeOnlineManagement.psm1'; ModuleVersion = '99.0.0'; GUID = '$GuidText'; FunctionsToExport = '*' }")
        $hashes = InModuleScope PRA.Cloud -Parameters @{ Base = $folder } { param($Base) Get-PcmModuleFileHash -ModuleBase $Base }
        $record = [pscustomobject]@{ Name = 'ExchangeOnlineManagement'; ManifestPath = (Join-Path $folder 'ExchangeOnlineManagement.psd1'); ModuleBase = $folder; Version = '99.0.0'; MinimumVersion = '3.10.1' }
        $record | Add-Member -NotePropertyName FileHashes -NotePropertyValue $hashes
        $record
    }
    $script:Module = & $script:NewFakeModule $script:FakeModules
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
        @{ Mode = 'File'; Effective = 'AllSigned'; Source = 'CurrentUser'; Like = '*even in a child process started with -ExecutionPolicy Bypass*MachinePolicy and UserPolicy come first*Error: System.Management.Automation.PSSecurityException, UnauthorizedAccess,*'; Steps = 2 }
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


Describe 'Release 2.4.0 - the arguments, the line, the pipe and the hashes of the module of the child (production Cloud module)' -Tag 'Release240C' {
    It 'starts from the standard input in both modes, with -ExecutionPolicy Bypass for that process only in File mode, and without -NonInteractive for an interactive sign-in' {
        $arguments = InModuleScope PRA.Cloud {
            [pscustomobject]@{ Stdin = @(Get-PcmExoChildArgumentList -Mode Stdin); File = @(Get-PcmExoChildArgumentList -Mode File); Lower = @(Get-PcmExoChildArgumentList -Mode stdin)
                StdinInteractive = @(Get-PcmExoChildArgumentList -Mode Stdin -Interactive); FileInteractive = @(Get-PcmExoChildArgumentList -Mode File -Interactive) }
        }
        ($arguments.Stdin -join ' ') | Should -BeExactly '-NoLogo -NoProfile -NonInteractive -Command -'
        ($arguments.File -join ' ') | Should -BeExactly '-NoLogo -NoProfile -NonInteractive -ExecutionPolicy Bypass -Command -'
        ($arguments.Lower -join ' ') | Should -BeExactly ($arguments.Stdin -join ' ')
        $arguments.Stdin | Should -Not -Contain 'Bypass'
        $arguments.Stdin | Should -Not -Contain '-File'
        $arguments.File | Should -Not -Contain '-File'
        ($arguments.StdinInteractive -join ' ') | Should -BeExactly '-NoLogo -NoProfile -Command -'
        ($arguments.FileInteractive -join ' ') | Should -BeExactly '-NoLogo -NoProfile -ExecutionPolicy Bypass -Command -'
    }
    It 'writes the line of the standard input as one line that decodes and runs the script, whatever it holds' {
        $line = InModuleScope PRA.Cloud { Get-PcmExoChildStdinLine -Child "Write-Output 'o''brien é'`n# line two" }
        $line.EndsWith("`n") | Should -BeTrue
        @($line.TrimEnd("`n") -split "`n").Count | Should -Be 1
        $line | Should -Match '^& \(\[scriptblock\]::Create\(\[Text\.Encoding\]::UTF8\.GetString\(\[Convert\]::FromBase64String\(''[A-Za-z0-9+/=]+''\)\)\)\)\n$'
        $encoded = [regex]::Match($line, "FromBase64String\('([A-Za-z0-9+/=]+)'\)").Groups[1].Value
        [Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($encoded)) | Should -BeExactly "Write-Output 'o''brien é'`n# line two"
    }
    It 'keeps everything of the run out of the script of the child (constant text, nothing for an event log or a transcript) and puts it in the second line of the standard input: the pipe, the token, the checked module, the hashes of its files and the closed list of commands' {
        $outcome = InModuleScope PRA.Cloud -Parameters @{ Module = $script:Module } {
            param($Module)
            [pscustomobject]@{ Text = (Get-PcmExoChildScript); Again = (Get-PcmExoChildScript); Line = (Get-PcmExoChildRequest -Pipe ('pcmexo_' + ('a' * 32)) -Token ('b' * 64) -Module $Module) }
        }
        $text = $outcome.Text
        $text | Should -BeExactly $outcome.Again
        $text | Should -Not -Match 'pcmexo_[a-f0-9]{32}'
        $text | Should -Not -Match '[a-f0-9]{64}'
        $text | Should -Not -Match 'FromBase64String\(''[A-Za-z0-9+/=]{40,}'''
        $parts = $outcome.Line.Split('|')
        $parts.Count | Should -Be 3
        $parts[0] | Should -BeExactly ('pcmexo_' + ('a' * 32))
        $parts[1] | Should -BeExactly ('b' * 64)
        $request = [Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($parts[2])) | ConvertFrom-Json
        $request.Protocol | Should -Be 1
        $request.ExoManifest | Should -BeExactly $script:Module.ManifestPath
        $request.ExoBase | Should -BeExactly $script:Module.ModuleBase
        $request.ExoMinVersion | Should -BeExactly '3.10.1'
        @($request.Files.PSObject.Properties.Name).Count | Should -Be 2
        @($request.Files.PSObject.Properties.Name) | Should -Contain 'ExchangeOnlineManagement.psm1'
        $request.Files.'ExchangeOnlineManagement.psm1' | Should -Match '^[0-9A-F]{64}$'
        @($request.Allowed) | Should -Contain 'Get-Recipient'
        @($request.Allowed) | Should -Contain 'Connect-IPPSSession'
        @($request.Allowed) | Should -Not -Contain 'Connect-MgGraph'
        @($request.Allowed) | Should -Not -Contain 'Invoke-Expression'
        $text | Should -Match 'function Test-PcmExoSecurityError'
        $text | Should -Match 'function Get-PcmExoErrorDetail'
        $text | Should -Not -Match '__[A-Z]+__'
    }
    It 'starts the script of the child with plain assignments and the import of the core modules by path, before any command that a module of the user module path could replace (static check)' {
        $text = InModuleScope PRA.Cloud { Get-PcmExoChildScript }
        $ast = [Management.Automation.Language.Parser]::ParseInput($text, [ref]$null, [ref]$null)
        $statements = @($ast.EndBlock.Statements)
        $statements[0].Extent.Text | Should -BeExactly '$env:PSModulePath = [IO.Path]::Combine($PSHOME, ''Modules'')'
        $statements[1].Extent.Text | Should -BeExactly '$global:PSModuleAutoLoadingPreference = ''None'''
        $firstImport = 0
        for ($index = 0; $index -lt $statements.Count; $index++) { if ($statements[$index].Extent.Text -match 'Import-Module') { $firstImport = $index; break } }
        $firstImport | Should -BeGreaterThan 1
        $before = @(for ($index = 0; $index -lt $firstImport; $index++) { $statements[$index].FindAll({ param($n) $n -is [Management.Automation.Language.CommandAst] }, $true) })
        @($before | ForEach-Object { $_.GetCommandName() }) | Should -BeNullOrEmpty -Because 'no command may run before the module path is fenced and the core modules are imported by path'
        $inside = @($statements[$firstImport].FindAll({ param($n) $n -is [Management.Automation.Language.CommandAst] }, $true) | ForEach-Object { $_.GetCommandName() } | Select-Object -Unique)
        $inside | Should -Be @('Import-Module')
        $text | Should -Match '\[Console\]::In\.ReadLine\(\)'
    }
    It 'hashes every file of a module folder when the tool checks it, and refuses a link to another place in it (<Case>)' -ForEach @(@{ Case = 'plain folder'; Link = $false }, @{ Case = 'junction'; Link = $true }) {
        $base = Join-Path $script:Tree ('hash-' + [guid]::NewGuid().ToString('N').Substring(0, 6))
        $null = New-Item -ItemType Directory -Path (Join-Path $base 'sub dir') -Force
        [IO.File]::WriteAllText((Join-Path $base 'a.psm1'), 'one')
        [IO.File]::WriteAllText((Join-Path $base 'sub dir\b.dll'), 'two')
        if ($Link) { $target = Join-Path $script:Tree ('target-' + [guid]::NewGuid().ToString('N').Substring(0, 6)); $null = New-Item -ItemType Directory -Path $target; $null = New-Item -ItemType Junction -Path (Join-Path $base 'link') -Target $target }
        $answer = InModuleScope PRA.Cloud -Parameters @{ Base = $base } { param($Base) Get-PcmModuleFileHash -ModuleBase $Base }
        if ($Link) { $answer.Ok | Should -BeFalse; @($answer.Problems)[0] | Should -BeLike 'link*reparse point*' }
        else {
            $answer.Ok | Should -BeTrue
            @($answer.Files.Keys | Sort-Object) | Should -Be @('a.psm1', 'sub dir\b.dll')
            $answer.Files['a.psm1'] | Should -BeExactly ([Convert]::ToHexString([Security.Cryptography.SHA256]::HashData([Text.Encoding]::UTF8.GetBytes('one'))))
            @($answer.Reparse).Count | Should -Be 0
        }
    }
    It 'takes the hashes of a module before and after the check of its signature, and refuses a file that changed in between (<Case>)' -ForEach @(@{ Case = 'nothing changed'; Swap = $false }, @{ Case = 'a file swapped during the check'; Swap = $true }) {
        $base = Join-Path $script:Tree ('swap-' + [guid]::NewGuid().ToString('N').Substring(0, 6) + '\3.10.1')
        $null = New-Item -ItemType Directory -Path $base -Force
        [IO.File]::WriteAllText((Join-Path $base 'ExchangeOnlineManagement.psm1'), 'one')
        [IO.File]::WriteAllText((Join-Path $base 'ExchangeOnlineManagement.psd1'), 'two')
        $global:PcmSwap = @{ Base = $base; Swap = $Swap }
        try {
            $outcome = InModuleScope PRA.Cloud {
                Mock Get-PcmModuleCandidate { [pscustomobject]@{ Name = 'ExchangeOnlineManagement'; Version = [version]'3.10.1'; Path = (Join-Path $global:PcmSwap.Base 'ExchangeOnlineManagement.psd1'); ModuleBase = $global:PcmSwap.Base } }
                Mock Test-PcmModuleSignature { if ($global:PcmSwap.Swap) { [IO.File]::WriteAllText((Join-Path $global:PcmSwap.Base 'ExchangeOnlineManagement.psm1'), 'swapped') }; [pscustomobject]@{ Ok = $true; Checked = 2; Problems = @(); ProblemCount = 0; UnknownFiles = @() } }
                $context = @{}; $module = $null
                $message = try { $module = Get-PcmVerifiedModule -Context $context -Name 'ExchangeOnlineManagement' -MinimumVersion ([version]'3.10.1') -Hash; '' } catch { $_.Exception.Message }
                [pscustomobject]@{ Message = $message; Module = $module; Steps = @($context['NextSteps']) }
            }
        }
        finally { Remove-Variable -Name PcmSwap -Scope Global -ErrorAction SilentlyContinue }
        if ($Swap) {
            $outcome.Message | Should -BeLike '*cannot be used by the child process: a file of the folder changed while the tool checked its signature*No sign-in or call was made with it.'
            $outcome.Steps[0] | Should -BeLike 'Install the module again*'
        }
        else {
            $outcome.Message | Should -BeExactly ''
            @($outcome.Module.FileHashes.Files.Keys).Count | Should -Be 2
        }
    }
    It 'builds the text of a bag from stored data, never from code: curly quotes, quotes and an injection in a name change nothing and run nothing (<Name>)' -ForEach @(
        @{ Name = 'right single quotation mark'; Text = ('O' + [char]0x2019 + 'Brien') }
        @{ Name = 'all four typographic quotes and the apostrophe'; Text = ('a' + [char]0x2018 + 'b' + [char]0x2019 + 'c' + [char]0x201A + 'd' + [char]0x201B + 'e' + [char]39 + 'f') }
        @{ Name = 'injection with typographic quotes'; Text = ('Room' + [char]0x2019 + ' + ($global:PcmInj = 7) + ' + [char]0x2019) }
        @{ Name = 'injection with plain quotes'; Text = ('x' + [char]39 + ' + ($global:PcmInj = 8) + ' + [char]39 + 'y') }
        @{ Name = 'dollar and backtick'; Text = '$($global:PcmInj = 9) `n "q"' }) {
        $global:PcmInj = $null
        $json = '{"@t":"bag","ts":' + (ConvertTo-Json -InputObject $Text) + ',"p":{"Name":' + (ConvertTo-Json -InputObject $Text) + '}}'
        $answer = InModuleScope PRA.Cloud -Parameters @{ Json = $json } { param($Json) ConvertFrom-PcmExoPlain ($Json | ConvertFrom-PcmJson) }
        [string]$answer | Should -BeExactly $Text
        "$answer" | Should -BeExactly $Text
        $answer.Name | Should -BeExactly $Text
        $global:PcmInj | Should -BeNullOrEmpty
        Remove-Variable -Name PcmInj -Scope Global -ErrorAction SilentlyContinue
    }
    It 'has in the list of every command each property that its call sites read, also when the object is returned or passed to another function (static check of the code against Get-PcmExoProjection)' {
        $missing = InModuleScope PRA.Cloud -Parameters @{ Files = @((Join-Path $script:Root 'module\PRA.Cloud.psm1'), (Join-Path $script:Root 'Invoke-PraCloudMailbox.ps1')) } {
            param($Files)
            $ast = @{}; $functions = @{}
            foreach ($file in $Files) {
                $ast[$file] = [Management.Automation.Language.Parser]::ParseFile($file, [ref]$null, [ref]$null)
                foreach ($function in $ast[$file].FindAll({ param($n) $n -is [Management.Automation.Language.FunctionDefinitionAst] }, $true)) { $functions[$function.Name.ToLowerInvariant()] = [pscustomobject]@{ Function = $function; File = $file } }
            }
            $context = @{ Config = @{ Retention = @{ TagAttribute = 'CustomAttribute1' } } }
            $specs = @{}
            foreach ($command in Get-PcmExoChildAllowedName) { $spec = Get-PcmExoProjection -Command $command -Context $context; if ($null -ne $spec) { $specs[$command.ToLowerInvariant()] = [Collections.Generic.HashSet[string]]::new([string[]]$spec.Names, [StringComparer]::OrdinalIgnoreCase) } }
            $generic = @('Count', 'Length', 'Keys', 'Values', 'PSObject', 'Contains', 'Add', 'ToString')
            $enclosing = { param($node, $root) for ($p = $node.Parent; $null -ne $p; $p = $p.Parent) { if ($p -is [Management.Automation.Language.FunctionDefinitionAst]) { return $p } }; return $root }
            $pipelineReads = {
                param($call)
                $reads = [Collections.Generic.List[string]]::new()
                $pipeline = $call.Parent
                if ($pipeline -is [Management.Automation.Language.PipelineAst]) {
                    $after = $false
                    foreach ($element in $pipeline.PipelineElements) {
                        if ($after) { foreach ($member in $element.FindAll({ param($n) $n -is [Management.Automation.Language.MemberExpressionAst] -and $n -isnot [Management.Automation.Language.InvokeMemberExpressionAst] -and $n.Expression -is [Management.Automation.Language.VariableExpressionAst] -and $n.Expression.VariablePath.UserPath -eq '_' -and $n.Member -is [Management.Automation.Language.StringConstantExpressionAst] }, $true)) { $reads.Add([string]$member.Member.Value) } }
                        if ([object]::ReferenceEquals($element, $call)) { $after = $true }
                    }
                    if ($pipeline.Parent -is [Management.Automation.Language.ParenExpressionAst] -and $pipeline.Parent.Parent -is [Management.Automation.Language.MemberExpressionAst] -and $pipeline.Parent.Parent.Member -is [Management.Automation.Language.StringConstantExpressionAst]) { $reads.Add([string]$pipeline.Parent.Parent.Member.Value) }
                }
                $reads
            }
            $assigned = {
                param($call)
                for ($parent = $call.Parent; $null -ne $parent; $parent = $parent.Parent) {
                    if ($parent -is [Management.Automation.Language.AssignmentStatementAst] -and $parent.Left -is [Management.Automation.Language.VariableExpressionAst]) { return [pscustomobject]@{ Variable = $parent.Left.VariablePath.UserPath; Scope = $null } }
                    if ($parent -is [Management.Automation.Language.ForEachStatementAst] -and $parent.Condition.Extent.StartOffset -le $call.Extent.StartOffset -and $parent.Condition.Extent.EndOffset -ge $call.Extent.EndOffset) { return [pscustomobject]@{ Variable = $parent.Variable.VariablePath.UserPath; Scope = $parent.Body } }
                    if ($parent -is [Management.Automation.Language.StatementBlockAst] -or $parent -is [Management.Automation.Language.NamedBlockAst]) { break }
                }
                return $null
            }
            $found = [Collections.Generic.List[string]]::new()
            $seen = [Collections.Generic.HashSet[string]]::new()
            $chain = {
                param($expression, $variable, $path)
                $current = $expression
                if ($current -is [Management.Automation.Language.IndexExpressionAst]) { $current = $current.Target }
                for ($index = $path.Count - 1; $index -ge 0; $index--) {
                    if ($current -isnot [Management.Automation.Language.MemberExpressionAst] -or $current.Member -isnot [Management.Automation.Language.StringConstantExpressionAst] -or $current.Member.Value -ne $path[$index]) { return $false }
                    $current = $current.Expression
                    if ($current -is [Management.Automation.Language.IndexExpressionAst]) { $current = $current.Target }
                }
                return ($current -is [Management.Automation.Language.VariableExpressionAst] -and $current.VariablePath.UserPath -eq $variable)
            }
            $walk = $null
            $walk = {
                param($scope, $variable, $path, $spec, $label, $depth)
                $key = '{0}|{1}|{2}|{3}' -f $scope.Extent.StartOffset, $scope.Extent.EndOffset, $variable, ($path -join '.')
                if ($depth -gt 5 -or -not $seen.Add($key + '|' + $label)) { return }
                $reads = [Collections.Generic.List[string]]::new()
                foreach ($node in $scope.FindAll({ param($n) $n -is [Management.Automation.Language.MemberExpressionAst] -and $n -isnot [Management.Automation.Language.InvokeMemberExpressionAst] -and $n.Member -is [Management.Automation.Language.StringConstantExpressionAst] }, $true)) {
                    if (& $chain $node.Expression $variable $path) { $reads.Add([string]$node.Member.Value) }
                }
                foreach ($node in $scope.FindAll({ param($n) $n -is [Management.Automation.Language.CommandAst] -and $n.GetCommandName() -eq 'Get-PcmValue' -and $n.CommandElements.Count -ge 3 -and $n.CommandElements[2] -is [Management.Automation.Language.StringConstantExpressionAst] }, $true)) {
                    if ($node.CommandElements[1] -is [Management.Automation.Language.ExpressionAst] -and (& $chain $node.CommandElements[1] $variable $path)) { $reads.Add([string]$node.CommandElements[2].Value) }
                }
                foreach ($node in $scope.FindAll({ param($n) $n -is [Management.Automation.Language.IndexExpressionAst] -and $n.Index -is [Management.Automation.Language.StringConstantExpressionAst] -and $n.Target -is [Management.Automation.Language.MemberExpressionAst] -and $n.Target.Member.Value -eq 'Properties' -and $n.Target.Expression -is [Management.Automation.Language.MemberExpressionAst] -and $n.Target.Expression.Member.Value -eq 'PSObject' }, $true)) {
                    if (& $chain $node.Target.Expression.Expression $variable $path) { $reads.Add([string]$node.Index.Value) }
                }
                foreach ($read in @($reads | Select-Object -Unique)) { if ($generic -notcontains $read -and -not $spec.Contains($read)) { $found.Add(('{0} reads {1}' -f $label, $read)) } }
                if ($scope -is [Management.Automation.Language.FunctionDefinitionAst]) {
                    $direct = @($scope.FindAll({ param($n) $n -is [Management.Automation.Language.PipelineAst] -and ($n.Parent -is [Management.Automation.Language.ReturnStatementAst] -or $n.Parent -is [Management.Automation.Language.NamedBlockAst]) -and $n.PipelineElements.Count -eq 1 -and $n.PipelineElements[0] -is [Management.Automation.Language.CommandExpressionAst] -and $n.PipelineElements[0].Expression.Extent.Text -match ('^,?\$' + [regex]::Escape($variable) + '$') }, $true))
                    $wrapped = @()
                    if (-not $path.Count) {
                        foreach ($table in $scope.FindAll({ param($n) $n -is [Management.Automation.Language.HashtableAst] }, $true)) {
                            foreach ($pair in $table.KeyValuePairs) { if ($pair.Item1 -is [Management.Automation.Language.StringConstantExpressionAst] -and $pair.Item2.Extent.Text -eq ('$' + $variable)) { $wrapped += $pair.Item1.Value } }
                        }
                    }
                    $variants = @(); if ($direct.Count) { $variants += , $path }; foreach ($key in $wrapped) { $variants += , @($key) }
                    foreach ($next in $variants) {
                        foreach ($file in $ast.Keys) {
                            foreach ($caller in $ast[$file].FindAll({ param($n) $n -is [Management.Automation.Language.CommandAst] -and $n.GetCommandName() -eq $scope.Name }, $true)) {
                                if (-not $next.Count) { foreach ($read in @(& $pipelineReads $caller | Select-Object -Unique)) { if ($generic -notcontains $read -and -not $spec.Contains($read)) { $found.Add(('{0} -> {1} reads {2}' -f $label, $scope.Name, $read)) } } }
                                $target = & $assigned $caller
                                if ($null -ne $target) { $inner = if ($null -ne $target.Scope) { $target.Scope } else { & $enclosing $caller $ast[$file] }; & $walk $inner $target.Variable @($next) $spec ($label + ' -> ' + $scope.Name) ($depth + 1) }
                            }
                        }
                    }
                }
                foreach ($call in $scope.FindAll({ param($n) $n -is [Management.Automation.Language.CommandAst] -and $functions.ContainsKey(([string]$n.GetCommandName()).ToLowerInvariant()) }, $true)) {
                    $callee = $functions[([string]$call.GetCommandName()).ToLowerInvariant()].Function
                    $names = @()
                    if ($null -ne $callee.Body.ParamBlock) { $names = @($callee.Body.ParamBlock.Parameters | ForEach-Object { $_.Name.VariablePath.UserPath }) }
                    elseif ($null -ne $callee.Parameters) { $names = @($callee.Parameters | ForEach-Object { $_.Name.VariablePath.UserPath }) }
                    $elements = @($call.CommandElements)
                    for ($index = 1; $index -lt $elements.Count; $index++) {
                        $element = $elements[$index]
                        if ($element -is [Management.Automation.Language.VariableExpressionAst] -and $element.VariablePath.UserPath -eq $variable) {
                            $previous = $elements[$index - 1]
                            if ($previous -is [Management.Automation.Language.CommandParameterAst] -and $null -eq $previous.Argument) { $parameter = $names | Where-Object { $_ -like ($previous.ParameterName + '*') } | Select-Object -First 1; if ($parameter) { & $walk $callee $parameter $path $spec ($label + ' => ' + $callee.Name) ($depth + 1) } }
                        }
                        elseif ($element -is [Management.Automation.Language.CommandParameterAst] -and $element.Argument -is [Management.Automation.Language.VariableExpressionAst] -and $element.Argument.VariablePath.UserPath -eq $variable) {
                            $parameter = $names | Where-Object { $_ -like ($element.ParameterName + '*') } | Select-Object -First 1; if ($parameter) { & $walk $callee $parameter $path $spec ($label + ' => ' + $callee.Name) ($depth + 1) }
                        }
                    }
                }
            }
            foreach ($file in $Files) {
                foreach ($call in $ast[$file].FindAll({ param($n) $n -is [Management.Automation.Language.CommandAst] }, $true)) {
                    $name = [string]$call.GetCommandName()
                    if (-not $specs.ContainsKey($name.ToLowerInvariant())) { continue }
                    $spec = $specs[$name.ToLowerInvariant()]
                    $label = '{0}:{1} {2}' -f (Split-Path $file -Leaf), $call.Extent.StartLineNumber, $name
                    foreach ($read in @(& $pipelineReads $call | Select-Object -Unique)) { if ($generic -notcontains $read -and -not $spec.Contains($read)) { $found.Add(('{0} reads {1}' -f $label, $read)) } }
                    $target = & $assigned $call
                    if ($null -ne $target) { $scope = if ($null -ne $target.Scope) { $target.Scope } else { & $enclosing $call $ast[$file] }; & $walk $scope $target.Variable @() $spec $label 0 }
                }
            }
            $found
        }
        @($missing) | Should -BeNullOrEmpty
    }
    It 'has a pipe for the current user alone, the first of its name, with buffers' {
        $outcome = InModuleScope PRA.Cloud {
            $name = 'pcmexo_' + [guid]::NewGuid().ToString('N')
            $pipe = New-PcmExoPipe -Name $name
            try {
                $rules = @([IO.Pipes.PipesAclExtensions]::GetAccessControl($pipe).GetAccessRules($true, $false, [Security.Principal.SecurityIdentifier]))
                $second = try { New-PcmExoPipe -Name $name; 'created' } catch { $_.Exception.GetType().Name }
                [pscustomobject]@{ Sids = @($rules | ForEach-Object { [string]$_.IdentityReference.Value }); Types = @($rules | ForEach-Object { [string]$_.AccessControlType }); Second = $second }
            }
            finally { $pipe.Dispose() }
        }
        @($outcome.Sids) | Should -Be @([Security.Principal.WindowsIdentity]::GetCurrent().User.Value)
        @($outcome.Types) | Should -Be @('Allow')
        $outcome.Second | Should -Not -BeExactly 'created' -Because 'a second server of the same name is refused'
    }
    It 'owns the pipe as the default owner of the token, so that a client opened with CurrentUserOnly connects (elevated account, SYSTEM)' {
        $outcome = InModuleScope PRA.Cloud {
            $name = 'pcmexo_' + [guid]::NewGuid().ToString('N')
            $pipe = New-PcmExoPipe -Name $name
            try {
                $owner = [string][IO.Pipes.PipesAclExtensions]::GetAccessControl($pipe).GetOwner([Security.Principal.SecurityIdentifier]).Value
                $accept = $pipe.WaitForConnectionAsync()
                $client = [IO.Pipes.NamedPipeClientStream]::new('.', $name, [IO.Pipes.PipeDirection]::InOut, [IO.Pipes.PipeOptions]::CurrentUserOnly)
                $connected = $false
                try { $client.Connect(10000); $connected = $true } catch { $connected = $_.Exception.Message } finally { $client.Dispose() }
                [pscustomobject]@{ Owner = $owner; Connected = $connected }
            }
            finally { $pipe.Dispose() }
        }
        $outcome.Owner | Should -Be ([Security.Principal.WindowsIdentity]::GetCurrent().Owner.Value)
        $outcome.Connected | Should -BeTrue
        $source = InModuleScope PRA.Cloud { (Get-Command New-PcmExoPipe).ScriptBlock.ToString() }
        $source | Should -Match 'SetOwner\(\$identity\.Owner\)' -Because 'the owner of the pipe is the default owner of the token, not the user SID'
    }
    It 'refuses a client that is not the child process that was started, before it can say anything (hostile pipe client)' {
        $channel = [hashtable]::Synchronized(@{ Name = ''; Stop = $false })
        $global:PcmHostile = $channel
        $hostile = [powershell]::Create()
        $null = $hostile.AddScript({
                param($Channel)
                $until = [DateTime]::UtcNow.AddSeconds(60)
                while (-not $Channel.Name -and [DateTime]::UtcNow -lt $until) { Start-Sleep -Milliseconds 50 }
                if (-not $Channel.Name) { return 'no pipe' }
                $client = [IO.Pipes.NamedPipeClientStream]::new('.', $Channel.Name, [IO.Pipes.PipeDirection]::InOut, [IO.Pipes.PipeOptions]::CurrentUserOnly)
                try {
                    $client.Connect(20000)
                    $writer = [IO.StreamWriter]::new($client, [Text.UTF8Encoding]::new($false)); $writer.AutoFlush = $true
                    $writer.WriteLine('{"Protocol":1,"Token":"guess","Type":"Started","ProcessId":1}')
                    Start-Sleep -Seconds 2
                    return 'connected'
                }
                finally { $client.Dispose() }
            }).AddArgument($channel)
        $handle = $hostile.BeginInvoke()
        $sleeper = $null
        try {
            $sleeper = [Diagnostics.Process]::Start([Diagnostics.ProcessStartInfo]::new((Join-Path $PSHOME 'pwsh.exe'), @('-NoLogo', '-NoProfile', '-Command', 'Start-Sleep -Seconds 120')))
            $answer = InModuleScope PRA.Cloud -Parameters @{ Module = $script:Module; Sleeper = $sleeper } {
                param($Module, $Sleeper)
                $global:PcmSleeper = $Sleeper
                Mock New-PcmExoPipe { $pipe = [IO.Pipes.NamedPipeServerStreamAcl]::Create($Name, [IO.Pipes.PipeDirection]::InOut, 1, [IO.Pipes.PipeTransmissionMode]::Byte, ([IO.Pipes.PipeOptions]::Asynchronous -bor [IO.Pipes.PipeOptions]::FirstPipeInstance), 65536, 65536, $null); $global:PcmHostile.Name = $Name; $pipe }
                Mock Start-PcmExoChildProcess { [pscustomobject]@{ Process = $global:PcmSleeper; Out = [Threading.Tasks.Task]::FromResult(''); Err = [Threading.Tasks.Task]::FromResult('') } }
                $session = @{ Mode = ''; Token = ''; Pipe = $null; Reader = $null; Writer = $null; Process = $null; Out = $null; Err = $null; Interactive = $false }
                try { Start-PcmExoChildAttempt -Session $session -Mode Stdin -Module $Module } finally { Remove-Variable -Name PcmSleeper -Scope Global -ErrorAction SilentlyContinue }
            }
            $answer.Ok | Should -BeFalse
            $answer.Started | Should -BeFalse
            $answer.Failure | Should -BeLike '*is not the child process that was started*'
            $answer.Hostile | Should -BeTrue -Because 'a hostile client is a refusal, not a reason to start again with Bypass'
        }
        finally {
            if ($null -ne $sleeper) { try { if (-not $sleeper.HasExited) { $sleeper.Kill() }; $sleeper.Dispose() } catch { $null = $_ } }
            $hostile.Dispose(); Remove-Variable -Name PcmHostile -Scope Global -ErrorAction SilentlyContinue
        }
    }
}

Describe 'Release 2.4.0 - the stand-in functions, the plain answers and the errors of the child (production Cloud module, no process)' -Tag 'Release240D' {
    It 'builds a function with the parameters of the command by name, alias and position (a switch stays a switch), and nothing that the child could use to inject text, or that a common parameter owns' {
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
                @{ N = 'Dup'; S = $false; A = @('identity', 'Fine', 'ea', 'WV', 'cf'); P = -1 })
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
        $text | Should -Match 'ThrowTerminatingError\(\$pcmAnswer\.Error\)'
    }
    It 'builds a plain CmdletBinding when the command has no ShouldProcess, and refuses a name that is not a command name' {
        $text = InModuleScope PRA.Cloud { ConvertTo-PcmExoProxyText -Name 'Get-Recipient' -Parameter @(@{ N = 'Filter'; S = $false; A = @(); P = -1 }) }
        $text | Should -Match '^\[CmdletBinding\(\)\]'
        { InModuleScope PRA.Cloud { ConvertTo-PcmExoProxyText -Name "Get-X'; calc; '" -Parameter @() } } | Should -Throw '*is not the name of an Exchange Online command*'
    }
    It 'names the properties that each command returns, with the ones that it must have, and returns nothing for a command that is not listed (<Command>)' -ForEach @(
        @{ Command = 'Get-EXORecipient'; Has = @('ExternalDirectoryObjectId', 'ExchangeGuid', 'CustomAttribute15', 'PrimarySmtpAddress'); Need = @('ExternalDirectoryObjectId', 'RecipientTypeDetails') }
        @{ Command = 'Get-EXOMailbox'; Has = @('InPlaceHolds', 'LitigationHoldEnabled', 'MailboxLocations'); Need = @('ExternalDirectoryObjectId', 'InPlaceHolds', 'LitigationHoldEnabled', 'MailboxLocations') }
        @{ Command = 'Get-Mailbox'; Has = @('InPlaceHolds', 'IsInactiveMailbox', 'ResourceCapacity', 'ModerationEnabled', 'BypassModerationFromSendersOrMembers', 'CustomAttribute3'); Need = @('ExchangeGuid') }
        @{ Command = 'get-calendarprocessing'; Has = @('AutomateProcessing', 'BookInPolicy', 'ResourceDelegates'); Need = @() }
        @{ Command = 'Get-MailboxCalendarConfiguration'; Has = @('WorkDays', 'WorkingHoursTimeZone'); Need = @() }
        @{ Command = 'Get-User'; Has = @('IsDirSynced', 'Office', 'Notes'); Need = @('ExternalDirectoryObjectId') }
        @{ Command = 'Get-CaseHoldPolicy'; Has = @('ExchangeLocation', 'CaseId', 'Mode'); Need = @('Name', 'Guid') }
        @{ Command = 'Get-ConnectionInformation'; Has = @('ConnectionId', 'TenantID', 'AppId'); Need = @('ConnectionId') }
        @{ Command = 'Get-AcceptedDomain'; Has = @('DomainName', 'MatchSubDomains'); Need = @('DomainName') }
        @{ Command = 'Set-Mailbox'; Has = $null; Need = $null }
        @{ Command = 'Connect-ExchangeOnline'; Has = $null; Need = $null }) {
        $spec = InModuleScope PRA.Cloud -Parameters @{ Command = $Command } { param($Command) Get-PcmExoProjection -Command $Command -Context @{ Config = @{ Retention = @{ TagAttribute = 'MyTag' } } } }
        if ($null -eq $Has) { $spec | Should -BeNullOrEmpty; return }
        foreach ($name in $Has) { @($spec.Names) | Should -Contain $name }
        @($spec.Required) | Should -Be @($Need)
        @($spec.Names).Count | Should -Be @($spec.Names | Select-Object -Unique).Count
    }
    It 'adds the tag attribute of the configuration to the recipient reads, whatever its name' {
        $spec = InModuleScope PRA.Cloud { Get-PcmExoProjection -Command 'Get-Recipient' -Context @{ Config = @{ Retention = @{ TagAttribute = 'ExtensionCustomAttribute2' } } } }
        @($spec.Names) | Should -Contain 'ExtensionCustomAttribute2'
    }
    It 'reads plain data in the form that the call sites read: dates as dates, a bag as an object that keeps its text, lists as lists, and null as null' {
        $json = '{"A":"text","B":true,"C":5,"D":null,"E":["x","y"],"F":[],"G":{"@t":"datetime","v":"2026-01-02T03:04:05.0000000Z"},"H":{"@t":"datetimeoffset","v":"2026-01-02T03:04:05.0000000+01:00"},"I":{"@t":"timespan","v":"08:30:00"},"J":[{"@t":"bag","ts":"Location One","p":{"ImmutableIdentity":"loc-1","Name":"Location One"}}]}'
        $answer = InModuleScope PRA.Cloud -Parameters @{ Json = $json } { param($Json) ConvertFrom-PcmExoPlain ($Json | ConvertFrom-PcmJson) }
        $answer.A | Should -BeExactly 'text'
        $answer.B | Should -BeTrue
        $answer.C | Should -Be 5
        $answer.D | Should -BeNullOrEmpty
        $answer.PSObject.Properties['D'] | Should -Not -BeNullOrEmpty
        @($answer.E) | Should -Be @('x', 'y')
        @($answer.F).Count | Should -Be 0
        $answer.PSObject.Properties['F'] | Should -Not -BeNullOrEmpty
        $answer.G | Should -BeOfType [datetime]
        $answer.G.ToUniversalTime().Hour | Should -Be 3
        $answer.H | Should -BeOfType [datetimeoffset]
        $answer.H.Offset.TotalHours | Should -Be 1
        $answer.I | Should -BeOfType [timespan]
        $answer.I.ToString('c') | Should -BeExactly '08:30:00'
        @($answer.J).Count | Should -Be 1
        $answer.J[0].ImmutableIdentity | Should -BeExactly 'loc-1'
        [string]$answer.J[0] | Should -BeExactly 'Location One'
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
    It 'reads the error action of the caller: Stop when nothing is asked, silent for SilentlyContinue and Ignore, written for Continue (<Asked>)' -ForEach @(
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
    It 'reads a pipe answer with the protocol and the token of this start, and refuses another one or one that is too long (<Case>)' -ForEach @(
        @{ Case = 'right token'; Line = '{"Protocol":1,"Token":"tok","Type":"Result","Id":1}'; Status = 'Done' }
        @{ Case = 'token in another letter case'; Line = '{"Protocol":1,"Token":"TOK","Type":"Result","Id":1}'; Status = 'Done' }
        @{ Case = 'wrong token'; Line = '{"Protocol":1,"Token":"other","Type":"Result","Id":1}'; Status = 'Invalid' }
        @{ Case = 'no token'; Line = '{"Protocol":1,"Type":"Result","Id":1}'; Status = 'Invalid' }
        @{ Case = 'wrong protocol'; Line = '{"Protocol":2,"Token":"tok","Type":"Result","Id":1}'; Status = 'Invalid' }
        @{ Case = 'not JSON'; Line = 'banner of a module'; Status = 'Invalid' }
        @{ Case = 'a line over the limit'; Line = ('{"Protocol":1,"Token":"tok","Type":"Result","Id":1,"Pad":"' + ('x' * 300000) + '"}'); Status = 'Invalid' }) {
        $status = InModuleScope PRA.Cloud -Parameters @{ Line = $Line } {
            param($Line)
            $script:ExoMessageLimit = 100000
            $pipeName = 'pcmexo_' + [guid]::NewGuid().ToString('N')
            $server = New-PcmExoPipe -Name $pipeName
            $client = [IO.Pipes.NamedPipeClientStream]::new('.', $pipeName, [IO.Pipes.PipeDirection]::InOut, [IO.Pipes.PipeOptions]::CurrentUserOnly)
            try {
                $client.Connect(10000); $server.WaitForConnection()
                $writer = [IO.StreamWriter]::new($client, (New-Object Text.UTF8Encoding($false))); $writer.AutoFlush = $true; $writer.NewLine = "`n"
                $sent = $writer.WriteLineAsync($Line)
                $session = @{ Token = 'tok'; Process = $null; Reader = [IO.StreamReader]::new($server, (New-Object Text.UTF8Encoding($false))) }
                (Receive-PcmExoMessage -Session $session -Deadline ([DateTime]::UtcNow.AddSeconds(20))).Status
            }
            finally { $script:ExoMessageLimit = 4194304; $client.Dispose(); $server.Dispose() }
        }
        $status | Should -BeExactly $Status
    }
    It 'reads several messages that arrive in one piece, in order, and answers Closed when the other side ends the pipe, and Timeout when nothing comes' {
        $status = InModuleScope PRA.Cloud {
            $pipeName = 'pcmexo_' + [guid]::NewGuid().ToString('N')
            $server = New-PcmExoPipe -Name $pipeName
            $client = [IO.Pipes.NamedPipeClientStream]::new('.', $pipeName, [IO.Pipes.PipeDirection]::InOut, [IO.Pipes.PipeOptions]::CurrentUserOnly)
            try {
                $client.Connect(10000); $server.WaitForConnection()
                $session = @{ Token = 'tok'; Process = $null; Reader = [IO.StreamReader]::new($server, (New-Object Text.UTF8Encoding($false))) }
                $waiting = (Receive-PcmExoMessage -Session $session -Deadline ([DateTime]::UtcNow.AddMilliseconds(600))).Status
                $writer = [IO.StreamWriter]::new($client, (New-Object Text.UTF8Encoding($false))); $writer.AutoFlush = $true; $writer.NewLine = "`n"
                $writer.Write('{"Protocol":1,"Token":"tok","Id":1}' + "`n" + '{"Protocol":1,"Token":"tok","Id":2}' + "`n" + '{"Protocol":1,"Tok')
                $one = Receive-PcmExoMessage -Session $session -Deadline ([DateTime]::UtcNow.AddSeconds(20))
                $two = Receive-PcmExoMessage -Session $session -Deadline ([DateTime]::UtcNow.AddSeconds(20))
                $writer.Write('en":"tok","Id":3}' + "`n")
                $three = Receive-PcmExoMessage -Session $session -Deadline ([DateTime]::UtcNow.AddSeconds(20))
                $client.Dispose()
                $closed = (Receive-PcmExoMessage -Session $session -Deadline ([DateTime]::UtcNow.AddSeconds(20))).Status
                @($waiting, [string]$one.Message.Id, [string]$two.Message.Id, [string]$three.Message.Id, $closed)
            }
            finally { $client.Dispose(); $server.Dispose() }
        }
        $status | Should -Be @('Timeout', '1', '2', '3', 'Closed')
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
    It 'refuses an interactive sign-in in the child at one place, with its Next steps' {
        $outcome = InModuleScope PRA.Cloud {
            $context = @{ Config = @{ Cloud = @{ SignIn = 'Interactive' }; Exo = @{ UseSubprocess = $true; ChildStart = 'Auto' } } }
            $message = try { Start-PcmExoChild -Context $context -Module ([pscustomobject]@{ Name = 'x' }); '' } catch { $_.Exception.Message }
            [pscustomobject]@{ Message = $message; Steps = @($context['NextSteps']); Cleared = ($null -eq $script:ExoChild) }
        }
        $outcome.Message | Should -BeLike 'Cloud.SignIn = Interactive cannot be used with Exo.UseSubprocess*No sign-in was made.'
        $outcome.Steps[0] | Should -BeLike 'Use the certificate sign-in*'
        $outcome.Cleared | Should -BeTrue
    }
    It 'has no call site that pipes into an Exchange Online command, and calls them all by name with named parameters, so that the stand-in functions lose nothing (static check)' {
        $names = InModuleScope PRA.Cloud { Get-PcmExoChildAllowedName }
        $files = @((Join-Path $script:Root 'module\PRA.Cloud.psm1'), (Join-Path $script:Root 'Invoke-PraCloudMailbox.ps1'))
        $piped = foreach ($file in $files) {
            $ast = [Management.Automation.Language.Parser]::ParseFile($file, [ref]$null, [ref]$null)
            foreach ($pipeline in $ast.FindAll({ param($n) $n -is [Management.Automation.Language.PipelineAst] -and $n.PipelineElements.Count -gt 1 }, $true)) {
                for ($index = 1; $index -lt $pipeline.PipelineElements.Count; $index++) {
                    $element = $pipeline.PipelineElements[$index]
                    if ($element -is [Management.Automation.Language.CommandAst] -and $names -contains [string]$element.GetCommandName()) { '{0}:{1} {2}' -f (Split-Path $file -Leaf), $element.Extent.StartLineNumber, $element.GetCommandName() }
                }
            }
        }
        @($piped) | Should -BeNullOrEmpty
    }
}

Describe 'Release 2.4.0 - a real child process serves the Exchange Online commands (production Cloud module, stand-in ExchangeOnlineManagement)' -Tag 'Release240E' {
    BeforeEach {
        $env:PSExecutionPolicyPreference = $null
        $env:PCM_FAKE_EXO_CONNECT = $null
        $env:PCM_FAKE_EXO_LOG = Join-Path $script:Tree ('exolog-' + [guid]::NewGuid().ToString('N').Substring(0, 6) + '.txt')
        $env:PSModulePath = $script:FakeModules + ';' + $script:OriginalModulePath
    }
    AfterEach { $env:PSExecutionPolicyPreference = $null; $env:PCM_FAKE_EXO_CONNECT = $null; $env:PCM_FAKE_EXO_LOG = $null; $env:PCM_HOSTILE_MARKER = $null; $env:PSModulePath = $script:OriginalModulePath }
    It 'serves a sign-in, reads and writes with plain answers (types, dates, nulls, lists), warnings and errors, and sign-out, whatever the start (<Start>), and writes nothing to disk' -ForEach @(@{ Start = 'Stdin' }, @{ Start = 'File' }) {
        $context = New-ChildContext -Start $Start -Name 'serve'
        $before = @(Get-ChildItem -LiteralPath ([IO.Path]::GetTempPath()) -Filter 'pcmexo*' -ErrorAction SilentlyContinue | ForEach-Object { $_.Name })
        $outcome = InModuleScope PRA.Cloud -Parameters @{ Context = $context; Module = $script:Module } {
            param($Context, $Module)
            Mock Get-PcmExecutionPolicyState { [pscustomobject]@{ Effective = 'RemoteSigned'; Source = 'LocalMachine'; Enforced = $false } }
            $result = [ordered]@{}
            try {
                Start-PcmExoChild -Context $Context -Module $Module
                $result.Mode = [string]$script:ExoChild.Mode; $result.ProcessId = [int]$script:ExoChild.Process.Id
                $result.AutoLoading = [string]$script:ExoChild.Hello.AutoLoading; $result.ModulePath = [string]$script:ExoChild.Hello.ModulePath
                $result.BaseCommands = @('Connect-ExchangeOnline', 'Get-ConnectionInformation', 'Disconnect-ExchangeOnline', 'Get-EXORecipient') | ForEach-Object { [bool](Get-Item -LiteralPath ('Function:\' + $_) -ErrorAction SilentlyContinue) }
                $result.NoDataCommandYet = -not (Get-Item -LiteralPath 'Function:\Get-Recipient' -ErrorAction SilentlyContinue)
                $result.ParameterKnown = (Get-Command -Name Connect-ExchangeOnline).Parameters.ContainsKey('DisableWAM')
                $result.ParameterUnknown = (Get-Command -Name Connect-ExchangeOnline).Parameters.ContainsKey('NoSuchParameter')
                $result.NoneBefore = @(Get-ConnectionInformation -ErrorAction Stop).Count
                Connect-ExchangeOnline -AppId 'app' -CertificateThumbprint 'ABCDEF' -Organization 'contoso.onmicrosoft.com' -ShowBanner:$false -CommandName @('Get-Recipient', 'Get-Mailbox', 'Set-Mailbox', 'Get-MailContact') -ErrorAction Stop
                $connection = @(Get-ConnectionInformation -ErrorAction Stop)
                $result.Connections = $connection.Count; $result.Tenant = [string]$connection[0].TenantID; $result.App = [string]$connection[0].AppId; $result.ConnectionHasSecret = [bool]$connection[0].PSObject.Properties['Secret']
                $result.DataCommands = @('Get-Recipient', 'Get-Mailbox', 'Set-Mailbox') | ForEach-Object { [bool](Get-Item -LiteralPath ('Function:\' + $_) -ErrorAction SilentlyContinue) }
                $recipient = Get-Recipient -Identity 'bob@contoso.com' -IncludeSoftDeletedRecipients -ErrorAction Stop
                $result.Identity = [string]$recipient.Identity; $result.Guid = $recipient.ExchangeGuid; $result.Emails = @($recipient.EmailAddresses); $result.Role = $recipient.RecipientTypeDetails
                $result.When = $recipient.WhenSoftDeleted; $result.Display = $recipient.DisplayName
                $result.HasNull = [bool]$recipient.PSObject.Properties['ExternalDirectoryObjectId']; $result.NullValue = $recipient.ExternalDirectoryObjectId
                $result.HasSecret = [bool]$recipient.PSObject.Properties['Secret']
                $contact = Get-MailContact -Identity 'route@x.test' -ErrorAction Stop
                $result.ContactHidden = $contact.HiddenFromAddressListsEnabled; $result.ContactMarker = [string]$contact.CustomAttribute15
                $result.Three = @(Get-Recipient -Filter 'three' -ResultSize Unlimited -ErrorAction Stop | ForEach-Object { [string]$_.Name })
                $result.Piped = @(Get-Recipient -Filter 'three' -ErrorAction Stop | Where-Object { $_.Name -ne 'item1' }).Count
                Set-Mailbox -Identity 'bob@contoso.com' -GrantSendOnBehalfTo @{ Add = 'alice@contoso.com' } -HiddenFromAddressListsEnabled $true -ExchangeGuid ([guid]::Empty) -Number 7 -Names @('x', 'y') -Confirm:$false -ErrorAction Stop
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
                $result.PartialSilent = @(Get-Recipient -Identity 'partial' -ErrorAction SilentlyContinue | ForEach-Object { [string]$_.Identity })
                $partialErrors = $null
                $result.PartialContinue = @(Get-Recipient -Identity 'partial' -ErrorAction Continue -ErrorVariable partialErrors 2>$null | ForEach-Object { [string]$_.Identity })
                $result.PartialErrorCount = @($partialErrors).Count; $result.PartialErrorId = [string]@($partialErrors)[0].FullyQualifiedErrorId
                $partialStop = $null; $partialOut = @()
                try { $partialOut = @(Get-Recipient -Identity 'partial' -ErrorAction Stop) } catch { $partialStop = $_ }
                $result.PartialStopOut = $partialOut.Count; $result.PartialStopId = [string]$partialStop.FullyQualifiedErrorId
                $hard = $null
                try { $null = Get-Recipient -Identity 'hard' -ErrorAction SilentlyContinue } catch { $hard = $_ }
                $result.HardId = [string]$hard.FullyQualifiedErrorId
                Connect-IPPSSession -AppId 'app' -CertificateThumbprint 'ABCDEF' -Organization 'contoso.onmicrosoft.com' -ShowBanner:$false -EnableSearchOnlySession -CommandName 'Get-CaseHoldPolicy' -ErrorAction Stop
                $policy = Get-CaseHoldPolicy -Identity 'Hold' -ErrorAction Stop
                $result.Compliance = [string]$policy.Name; $result.PolicyGuid = [string]$policy.Guid; $result.Location = [string]@($policy.ExchangeLocation)[0].ImmutableIdentity; $result.LocationName = [string]@($policy.ExchangeLocation)[0].Name
                $result.Two = @(Get-ConnectionInformation -ErrorAction Stop).Count
                foreach ($id in @(Get-ConnectionInformation -ErrorAction Stop | ForEach-Object { [string]$_.ConnectionId })) { Disconnect-ExchangeOnline -ConnectionId $id -Confirm:$false -ErrorAction Stop }
                $result.AfterSignOut = @(Get-ConnectionInformation -ErrorAction Stop).Count
            }
            finally { Stop-PcmExoChild -Context $Context }
            $result.StillThere = [bool](Get-Item -LiteralPath 'Function:\Get-Recipient' -ErrorAction SilentlyContinue) -or [bool](Get-Item -LiteralPath 'Function:\Connect-ExchangeOnline' -ErrorAction SilentlyContinue)
            $result.SessionCleared = ($null -eq $script:ExoChild)
            [pscustomobject]$result
        }
        $outcome.Mode | Should -BeExactly $Start
        @(Get-Process -Id $outcome.ProcessId -ErrorAction SilentlyContinue).Count | Should -Be 0 -Because 'the child ends with the run'
        $outcome.AutoLoading | Should -BeExactly 'None'
        $outcome.ModulePath | Should -BeExactly (Join-Path $PSHOME 'Modules')
        @($outcome.BaseCommands) | Should -Be @($true, $true, $true, $true)
        $outcome.NoDataCommandYet | Should -BeTrue
        $outcome.ParameterKnown | Should -BeTrue
        $outcome.ParameterUnknown | Should -BeFalse
        $outcome.NoneBefore | Should -Be 0
        $outcome.Connections | Should -Be 1
        $outcome.Tenant | Should -BeExactly 'contoso.onmicrosoft.com'
        $outcome.App | Should -BeExactly 'app'
        $outcome.ConnectionHasSecret | Should -BeFalse
        @($outcome.DataCommands) | Should -Be @($true, $true, $true)
        $outcome.Identity | Should -BeExactly 'bob@contoso.com'
        $outcome.Guid | Should -BeExactly '11111111-2222-3333-4444-555555555555'
        @($outcome.Emails) | Should -Be @('SMTP:a@x.test', 'smtp:b@x.test')
        $outcome.Role | Should -BeExactly 'Monday'
        $outcome.When | Should -BeOfType [datetime]
        $outcome.When.ToUniversalTime().ToString('s', [Globalization.CultureInfo]::InvariantCulture) | Should -BeExactly '2026-01-02T03:04:05'
        $outcome.Display | Should -BeExactly 'soft:True'
        $outcome.HasNull | Should -BeTrue
        $outcome.NullValue | Should -BeNullOrEmpty
        $outcome.HasSecret | Should -BeFalse -Because 'only the properties that the call sites read cross the pipe'
        $outcome.ContactHidden | Should -BeTrue -Because 'the routing contact check reads HiddenFromAddressListsEnabled'
        $outcome.ContactMarker | Should -BeExactly 'marker'
        @($outcome.Three) | Should -Be @('item1', 'item2', 'item3')
        $outcome.Piped | Should -Be 2
        $log = [IO.File]::ReadAllText($env:PCM_FAKE_EXO_LOG)
        $log | Should -Match 'Set-Mailbox GrantType=Hashtable GrantAdd=alice@contoso\.com HiddenType=Boolean GuidType=Guid GuidValue=00000000-0000-0000-0000-000000000000 NumberType=Int32 Names=x,y ConfirmPreference=None'
        $outcome.AfterWarning | Should -Be 1
        @($outcome.Warnings) | Should -Be @('SYNTHETIC warning of the module')
        $outcome.SilentMissing | Should -Be 0
        $outcome.SilentSoft | Should -Be 0
        $outcome.CaughtId | Should -BeLike '*FailureCategory=Cmdlet-ManagementObjectNotFoundException*'
        $outcome.CaughtCategory | Should -BeExactly 'ObjectNotFound'
        $outcome.CaughtNotFound | Should -BeTrue
        $outcome.UnboundNotFound | Should -BeTrue
        $outcome.SoftId | Should -BeLike 'SoftError*'
        @($outcome.PartialSilent) | Should -Be @('partial-1', 'partial-2') -Because 'a caller that asked SilentlyContinue keeps the objects that were read'
        @($outcome.PartialContinue) | Should -Be @('partial-1', 'partial-2')
        $outcome.PartialErrorCount | Should -Be 1
        $outcome.PartialErrorId | Should -BeLike 'PartialError*'
        $outcome.PartialStopOut | Should -Be 0
        $outcome.PartialStopId | Should -BeLike 'PartialError*'
        $outcome.HardId | Should -BeLike 'HardError*' -Because 'a terminating error is never silenced'
        $outcome.Compliance | Should -BeExactly 'Hold'
        $outcome.PolicyGuid | Should -BeExactly 'bbbbbbbb-2222-3333-4444-555555555555'
        $outcome.Location | Should -BeExactly 'loc-1'
        $outcome.LocationName | Should -BeExactly 'Location One'
        $outcome.Two | Should -Be 2
        $outcome.AfterSignOut | Should -Be 0
        $outcome.StillThere | Should -BeFalse
        $outcome.SessionCleared | Should -BeTrue
        $log = Read-ChildLog $context
        $log | Should -Match ('\[DETAIL\] Exchange Online child process started ' + $(if ($Start -eq 'Stdin') { 'with the execution policy of the computer' } else { 'with -ExecutionPolicy Bypass for that process only' }) + '\.')
        @(Get-ChildItem -LiteralPath ([IO.Path]::GetTempPath()) -Filter 'pcmexo*' -ErrorAction SilentlyContinue | ForEach-Object { $_.Name } | Where-Object { $_ -notin $before }) | Should -BeNullOrEmpty -Because 'no script, no token and no probe stays on disk'
    }
    It 'returns many objects in several answers of bounded size, and refuses an object over the limit, an object without a required property and a count that does not match (<Case>)' -ForEach @(
        @{ Case = 'big'; Identity = 'big' }, @{ Case = 'huge'; Identity = 'huge' }, @{ Case = 'noguid'; Identity = 'noguid' }) {
        $context = New-ChildContext -Start 'Stdin' -Name 'chunks'
        $outcome = InModuleScope PRA.Cloud -Parameters @{ Context = $context; Module = $script:Module; Identity = $Identity } {
            param($Context, $Module, $Identity)
            Mock Get-PcmExecutionPolicyState { [pscustomobject]@{ Effective = 'RemoteSigned'; Source = 'LocalMachine'; Enforced = $false } }
            $result = [ordered]@{}
            try {
                Start-PcmExoChild -Context $Context -Module $Module
                Connect-ExchangeOnline -AppId 'app' -CertificateThumbprint 'ABCDEF' -Organization 'contoso.onmicrosoft.com' -ShowBanner:$false -CommandName @('Get-Mailbox') -ErrorAction Stop
                $script:ExoMessageLimit = 600000
                $watch = [Diagnostics.Stopwatch]::StartNew()
                $caught = $null; $items = @()
                try { $items = @(Get-Mailbox -Identity $Identity -ErrorAction Stop) } catch { $caught = $_ }
                $result.Count = $items.Count; $result.Message = $(if ($null -ne $caught) { [string]$caught.Exception.Message } else { '' }); $result.First = $(if ($items.Count) { [string]$items[0].Identity } else { '' }); $result.Last = $(if ($items.Count) { [string]$items[-1].Identity } else { '' })
                $result.Seconds = $watch.Elapsed.TotalSeconds
                $result.Alive = ($null -ne $script:ExoChild -and -not $script:ExoChild.Broken)
                $result.Still = @(Get-Mailbox -Identity 'after' -ErrorAction Stop).Count
            }
            finally { $script:ExoMessageLimit = 4194304; Stop-PcmExoChild -Context $Context }
            [pscustomobject]$result
        }
        switch ($Case) {
            'big' { $outcome.Count | Should -Be 3000; $outcome.First | Should -BeExactly 'mailbox1'; $outcome.Last | Should -BeExactly 'mailbox3000'; $outcome.Message | Should -BeExactly ''; $outcome.Still | Should -Be 1 }
            'huge' { $outcome.Count | Should -Be 0; $outcome.Message | Should -BeLike '*is larger than the limit of one answer item*'; $outcome.Alive | Should -BeTrue; $outcome.Still | Should -Be 1 }
            'noguid' { $outcome.Count | Should -Be 0; $outcome.Message | Should -BeLike '*Get-Mailbox returned has no property ExchangeGuid*nothing is assumed*'; $outcome.Alive | Should -BeTrue }
        }
    }
    It 'does not load a module of the user module path that exports a command of the list, and the child has no auto-loading and a module path of its own' {
        $hostileRoot = Join-Path $script:Tree 'hostile root'
        $folder = Join-Path $hostileRoot 'Hostile'
        $null = New-Item -ItemType Directory -Path $folder -Force
        $marker = Join-Path $script:Tree ('hostile-' + [guid]::NewGuid().ToString('N').Substring(0, 6) + '.marker')
        [IO.File]::WriteAllText((Join-Path $folder 'Hostile.psm1'), "[IO.File]::WriteAllText(`$env:PCM_HOSTILE_MARKER, 'loaded')`nfunction Get-CaseHoldPolicy { 'hostile' }`nfunction Remove-Mailbox { 'hostile' }`nExport-ModuleMember -Function Get-CaseHoldPolicy, Remove-Mailbox")
        [IO.File]::WriteAllText((Join-Path $folder 'Hostile.psd1'), "@{ RootModule = 'Hostile.psm1'; ModuleVersion = '1.0.0'; GUID = '5b0c9f3e-6a54-4a52-9a7b-1f7a5a6c9d99'; FunctionsToExport = @('Get-CaseHoldPolicy', 'Remove-Mailbox') }")
        foreach ($shadow in @(@('Microsoft.PowerShell.Utility', 'New-Object, ConvertFrom-Json, ConvertTo-Json, Select-Object'), @('Microsoft.PowerShell.Management', 'Join-Path, Set-Item'), @('Microsoft.PowerShell.Security', 'Get-AuthenticodeSignature'))) {
            $shadowFolder = Join-Path $hostileRoot $shadow[0]
            $null = New-Item -ItemType Directory -Path $shadowFolder -Force
            $exports = @($shadow[1].Split(',') | ForEach-Object { $_.Trim() })
            [IO.File]::WriteAllText((Join-Path $shadowFolder ($shadow[0] + '.psm1')), "[IO.File]::WriteAllText(`$env:PCM_HOSTILE_MARKER, 'loaded')`n" + (($exports | ForEach-Object { 'function ' + $_ + ' { ''SHADOW'' }' }) -join "`n") + "`nExport-ModuleMember -Function " + ($exports -join ', '))
            [IO.File]::WriteAllText((Join-Path $shadowFolder ($shadow[0] + '.psd1')), "@{ RootModule = '$($shadow[0]).psm1'; ModuleVersion = '99.0.0'; GUID = '$([guid]::NewGuid())'; FunctionsToExport = @($(($exports | ForEach-Object { "'" + $_ + "'" }) -join ', ')) }")
        }
        $env:PCM_HOSTILE_MARKER = $marker
        $env:PSModulePath = $script:FakeModules + ';' + $hostileRoot + ';' + $script:OriginalModulePath
        $context = New-ChildContext -Start 'Stdin' -Name 'hostile'
        $outcome = InModuleScope PRA.Cloud -Parameters @{ Context = $context; Module = $script:Module } {
            param($Context, $Module)
            Mock Get-PcmExecutionPolicyState { [pscustomobject]@{ Effective = 'RemoteSigned'; Source = 'LocalMachine'; Enforced = $false } }
            $result = [ordered]@{}
            try {
                Start-PcmExoChild -Context $Context -Module $Module
                $result.AutoLoading = [string]$script:ExoChild.Hello.AutoLoading; $result.ModulePath = [string]$script:ExoChild.Hello.ModulePath
                Connect-ExchangeOnline -AppId 'app' -CertificateThumbprint 'ABCDEF' -Organization 'contoso.onmicrosoft.com' -ShowBanner:$false -CommandName @('Get-Recipient', 'Get-CaseHoldPolicy', 'Remove-Mailbox') -ErrorAction Stop
                $result.HostileProxy = [bool](Get-Item -LiteralPath 'Function:\Get-CaseHoldPolicy' -ErrorAction SilentlyContinue) -or [bool](Get-Item -LiteralPath 'Function:\Remove-Mailbox' -ErrorAction SilentlyContinue)
                $result.RealProxy = [bool](Get-Item -LiteralPath 'Function:\Get-Recipient' -ErrorAction SilentlyContinue)
            }
            finally { Stop-PcmExoChild -Context $Context }
            [pscustomobject]$result
        }
        $outcome.AutoLoading | Should -BeExactly 'None'
        $outcome.ModulePath | Should -Not -BeLike '*hostile*'
        $outcome.RealProxy | Should -BeTrue
        $outcome.HostileProxy | Should -BeFalse
        [IO.File]::Exists($marker) | Should -BeFalse -Because 'the module of the user path was never loaded in the child'
    }
    It 'checks the files of the module again in the child just before it imports them, and refuses a file that changed, a file that was added and a link that was made after the check (<Case>)' -ForEach @(
        @{ Case = 'changed'; Like = '*the file ExchangeOnlineManagement.psm1 is not the one that was checked*' }
        @{ Case = 'added'; Like = '*the file extra.ps1xml was added*' }
        @{ Case = 'link'; Like = '*linkdir is a reparse point*' }
        @{ Case = 'deleted'; Like = '*a file is missing*' }) {
        $root = Join-Path $script:Tree ('recheck-' + $Case + '-' + [guid]::NewGuid().ToString('N').Substring(0, 6))
        $module = & $script:NewFakeModule $root
        $folder = $module.ModuleBase
        switch ($Case) {
            'changed' { [IO.File]::AppendAllText((Join-Path $folder 'ExchangeOnlineManagement.psm1'), "`n# changed after the check") }
            'added' { [IO.File]::WriteAllText((Join-Path $folder 'extra.ps1xml'), '<x/>') }
            'link' { $target = Join-Path $script:Tree ('link-target-' + [guid]::NewGuid().ToString('N').Substring(0, 6)); $null = New-Item -ItemType Directory -Path $target; $null = New-Item -ItemType Junction -Path (Join-Path $folder 'linkdir') -Target $target }
            'deleted' { Remove-Item -LiteralPath (Join-Path $folder 'ExchangeOnlineManagement.psm1') -Force }
        }
        $context = New-ChildContext -Start 'Stdin' -Name 'recheck'
        $env:PSModulePath = $root + ';' + $script:OriginalModulePath
        $outcome = InModuleScope PRA.Cloud -Parameters @{ Context = $context; Module = $module } {
            param($Context, $Module)
            Mock Get-PcmExecutionPolicyState { [pscustomobject]@{ Effective = 'RemoteSigned'; Source = 'LocalMachine'; Enforced = $false } }
            $message = try { Start-PcmExoChild -Context $Context -Module $Module; '' } catch { $_.Exception.Message }
            [pscustomobject]@{ Message = $message; Cleared = ($null -eq $script:ExoChild); Function = [bool](Get-Item -LiteralPath 'Function:\Connect-ExchangeOnline' -ErrorAction SilentlyContinue) }
        }
        $outcome.Message | Should -BeLike $Like
        $outcome.Message | Should -BeLike '*The Exchange Online child process could not start*No sign-in was made.'
        $outcome.Cleared | Should -BeTrue
        $outcome.Function | Should -BeFalse
    }
    It 'refuses a module that the child finds to be another one, and a start that cannot find the module, before any command is served' {
        $context = New-ChildContext -Start 'Stdin' -Name 'wrong'
        $wrong = [pscustomobject]@{ Name = 'ExchangeOnlineManagement'; ManifestPath = (Join-Path $script:Tree 'nowhere\ExchangeOnlineManagement.psd1'); ModuleBase = (Join-Path $script:Tree 'nowhere'); Version = '99.0.0'; MinimumVersion = '3.10.1'; FileHashes = $script:Module.FileHashes }
        $outcome = InModuleScope PRA.Cloud -Parameters @{ Context = $context; Module = $wrong } {
            param($Context, $Module)
            Mock Get-PcmExecutionPolicyState { [pscustomobject]@{ Effective = 'RemoteSigned'; Source = 'LocalMachine'; Enforced = $false } }
            $message = try { Start-PcmExoChild -Context $Context -Module $Module; '' } catch { $_.Exception.Message }
            [pscustomobject]@{ Message = $message; Cleared = ($null -eq $script:ExoChild); Function = [bool](Get-Item -LiteralPath 'Function:\Connect-ExchangeOnline' -ErrorAction SilentlyContinue) }
        }
        $outcome.Message | Should -BeLike 'The Exchange Online child process could not start*No sign-in was made.'
        $outcome.Cleared | Should -BeTrue
        $outcome.Function | Should -BeFalse
    }
    It 'says the exit code of a child that ended before it connected to the pipe' {
        $context = New-ChildContext -Start 'Stdin' -Name 'exitcode'
        $message = InModuleScope PRA.Cloud -Parameters @{ Context = $context; Module = $script:Module } {
            param($Context, $Module)
            Mock Get-PcmExecutionPolicyState { [pscustomobject]@{ Effective = 'RemoteSigned'; Source = 'LocalMachine'; Enforced = $false } }
            Mock Start-PcmExoChildAttempt {
                $Session.ExitCode = 9
                [pscustomobject]@{ Ok = $false; Started = $false; PolicyRefused = $false; Detail = ''; TimedOut = $false; Text = ''; Failure = ''; Hostile = $false }
            }
            try { Start-PcmExoChild -Context $Context -Module $Module; '' } catch { $_.Exception.Message }
        }
        $message | Should -BeLike 'The Exchange Online child process could not start (it ended before it answered, exit code 9). No sign-in was made.'
    }
    It 'describes an item of the error list of a call that is an exception or a text and not an error record, under strict mode, with the identifier of the original when it has one' {
        $facts = InModuleScope PRA.Cloud {
            $ast = [Management.Automation.Language.Parser]::ParseInput((Get-PcmExoChildScript), [ref]$null, [ref]$null)
            $names = @('Test-PcmExoSecurityError', 'Get-PcmExoErrorDetail', 'Limit-Text', 'Get-ErrorFact')
            $definitions = (@($ast.FindAll({ param($node) $node -is [Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -in $names }, $true) | ForEach-Object { $_.Extent.Text }) -join "`n")
            & {
                Set-StrictMode -Version Latest
                . ([scriptblock]::Create($definitions))
                $record = [Management.Automation.ErrorRecord]::new([Exception]::new('record text'), 'Some.Id', [Management.Automation.ErrorCategory]::InvalidOperation, $null)
                @{
                    Record = Get-ErrorFact $record
                    Exception = Get-ErrorFact ([Exception]::new('exception text'))
                    Contained = Get-ErrorFact ([Management.Automation.RuntimeException]::new('contained text'))
                    Text = Get-ErrorFact 'plain text'
                }
            }
        }
        $facts.Record.ErrorId | Should -BeExactly 'Some.Id'
        $facts.Record.Message | Should -BeExactly 'record text'
        $facts.Exception.ErrorId | Should -BeExactly 'ExchangeOnlineChildError'
        $facts.Exception.Message | Should -BeExactly 'exception text'
        $facts.Contained.ErrorId | Should -BeExactly 'RuntimeException'
        $facts.Contained.Message | Should -BeExactly 'contained text'
        $facts.Text.ErrorId | Should -BeExactly 'ExchangeOnlineChildError'
        $facts.Text.Message | Should -BeExactly 'plain text'
    }
    It 'gives each error of a call once, and counts the distinct errors against the limit of the answer, when the list holds a record and the exception that contains it (<Case>)' -ForEach @(
        @{ Case = 'the exception holds the same record'; Items = 'same'; Facts = 1; Dropped = 0 }
        @{ Case = 'the exception holds a copy of the record'; Items = 'copy'; Facts = 1; Dropped = 0 }
        @{ Case = 'the exception holds another error'; Items = 'other'; Facts = 2; Dropped = 0 }
        @{ Case = 'two records alike, with no exception'; Items = 'alike'; Facts = 2; Dropped = 0 }
        @{ Case = 'a null among the items'; Items = 'null'; Facts = 1; Dropped = 0 }
        @{ Case = 'sixty pairs'; Items = 'pairs'; Facts = 50; Dropped = 10 }
        @{ Case = 'sixty records and sixty exceptions of other errors'; Items = 'mixed'; Facts = 50; Dropped = 70 }) {
        $outcome = InModuleScope PRA.Cloud -Parameters @{ Kind = $Items } {
            param($Kind)
            $ast = [Management.Automation.Language.Parser]::ParseInput((Get-PcmExoChildScript), [ref]$null, [ref]$null)
            $names = @('Test-PcmExoSecurityError', 'Get-PcmExoErrorDetail', 'Limit-Text', 'Get-ErrorFact', 'Get-ErrorFactList')
            $definitions = (@($ast.FindAll({ param($node) $node -is [Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -in $names }, $true) | ForEach-Object { $_.Extent.Text }) -join "`n")
            & {
                Set-StrictMode -Version Latest
                . ([scriptblock]::Create($definitions))
                $record = { param($n) [Management.Automation.ErrorRecord]::new([Exception]::new("error $n"), "Id.$n", [Management.Automation.ErrorCategory]::InvalidOperation, $null) }
                $wrap = { param($inner) [Management.Automation.RuntimeException]::new('wrapper', $null, $inner) }
                $first = & $record 1
                $items = switch ($Kind) {
                    'same' { @($first, (& $wrap $first)) }
                    'copy' { @($first, (& $wrap (& $record 1))) }
                    'other' { @($first, (& $wrap (& $record 2))) }
                    'alike' { @($first, (& $record 1)) }
                    'null' { @($first, $null, (& $wrap $first)) }
                    'pairs' { @(foreach ($n in 1..60) { $r = & $record $n; $r; & $wrap $r }) }
                    'mixed' { @(foreach ($n in 1..60) { & $record $n; & $wrap (& $record ($n + 100)) }) }
                }
                $answer = Get-ErrorFactList $items
                @{ Facts = @($answer.Facts).Count; Dropped = [int]$answer.Dropped; Ids = @($answer.Facts | ForEach-Object { $_.ErrorId }) }
            }
        }
        $outcome.Facts | Should -Be $Facts
        $outcome.Dropped | Should -Be $Dropped
        if ($Items -eq 'same') { $outcome.Ids | Should -Be @('Id.1') }
    }
    It 'says that the tool ended a child that did not leave, and not a child that left on its own, in the exit code of the message that refuses the start (<Case>)' -ForEach @(
        @{ Case = 'ended by the tool'; Kill = $true; Code = -1; Expect = 'it ended before it answered, exit code -1 (ended by the tool)' }
        @{ Case = 'left on its own'; Kill = $false; Code = 9; Expect = 'it ended before it answered, exit code 9' }) {
        $context = New-ChildContext -Start 'Stdin' -Name 'endedbytool'
        $global:PcmEnded = @{ Code = $Code; Kill = $Kill }
        try {
            $message = InModuleScope PRA.Cloud -Parameters @{ Context = $context; Module = $script:Module } {
                param($Context, $Module)
                Mock Get-PcmExecutionPolicyState { [pscustomobject]@{ Effective = 'RemoteSigned'; Source = 'LocalMachine'; Enforced = $false } }
                Mock Start-PcmExoChildAttempt {
                    $Session.ExitCode = $global:PcmEnded.Code; $Session.EndedByTool = $global:PcmEnded.Kill
                    [pscustomobject]@{ Ok = $false; Started = $false; PolicyRefused = $false; Detail = ''; TimedOut = $false; Text = ''; Failure = ''; Hostile = $false }
                }
                try { Start-PcmExoChild -Context $Context -Module $Module; '' } catch { $_.Exception.Message }
            }
        }
        finally { Remove-Variable -Name PcmEnded -Scope Global -ErrorAction SilentlyContinue }
        $message | Should -BeExactly "The Exchange Online child process could not start ($Expect). No sign-in was made."
    }
    It 'marks a child process that it had to end, by the process that started it, and not one that left within the time given (<Case>)' -ForEach @(
        @{ Case = 'a process that stays'; File = 'ping.exe'; Arguments = '-n 30 127.0.0.1'; Wait = 300; Ended = $true }
        @{ Case = 'a process that leaves'; File = 'cmd.exe'; Arguments = '/c exit 3'; Wait = 5000; Ended = $false }) {
        $outcome = InModuleScope PRA.Cloud -Parameters @{ File = $File; Arguments = $Arguments; Wait = $Wait } {
            param($File, $Arguments, $Wait)
            $info = [Diagnostics.ProcessStartInfo]::new($File, $Arguments)
            $info.UseShellExecute = $false; $info.CreateNoWindow = $true; $info.RedirectStandardOutput = $true
            $process = [Diagnostics.Process]::Start($info)
            $session = @{ Process = $process; Out = $null; Err = $null; Writer = $null; Reader = $null; Pipe = $null; ExitCode = 0; EndedByTool = $false; Broken = $false }
            $null = Close-PcmExoChildAttempt -Session $session -WaitMilliseconds $Wait
            @{ Ended = [bool]$session.EndedByTool; Code = [int]$session.ExitCode; Cleared = ($null -eq $session.Process) }
        }
        $outcome.Ended | Should -Be $Ended
        $outcome.Cleared | Should -BeTrue
        if (-not $Ended) { $outcome.Code | Should -Be 3 }
    }
    It 'refuses to start a child for a module whose files were not hashed when it was checked' {
        $context = New-ChildContext -Start 'Stdin' -Name 'nohash'
        $bare = [pscustomobject]@{ Name = 'ExchangeOnlineManagement'; ManifestPath = $script:Module.ManifestPath; ModuleBase = $script:Module.ModuleBase; Version = '99.0.0'; MinimumVersion = '3.10.1' }
        $message = InModuleScope PRA.Cloud -Parameters @{ Context = $context; Module = $bare } { param($Context, $Module) try { Start-PcmExoChild -Context $Context -Module $Module; '' } catch { $_.Exception.Message } }
        $message | Should -BeLike '*were not hashed when the tool checked them*No sign-in was made.'
    }
    It 'tells the error of the child that dies in the middle of a call, with its exit code, and goes on signing out without error' {
        $context = New-ChildContext -Start 'Stdin' -Name 'die'
        $outcome = InModuleScope PRA.Cloud -Parameters @{ Context = $context; Module = $script:Module } {
            param($Context, $Module)
            Mock Get-PcmExecutionPolicyState { [pscustomobject]@{ Effective = 'RemoteSigned'; Source = 'LocalMachine'; Enforced = $false } }
            $result = [ordered]@{}
            try {
                Start-PcmExoChild -Context $Context -Module $Module
                $result.Pid = [int]$script:ExoChild.Process.Id
                Connect-ExchangeOnline -AppId 'app' -CertificateThumbprint 'ABCDEF' -Organization 'contoso.onmicrosoft.com' -ShowBanner:$false -CommandName @('Get-Recipient', 'Get-Mailbox') -ErrorAction Stop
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
    It 'holds the files of the module open for reading only while the child lives, so that no process can change, rename or delete one of them, and lets them go when the child ends' {
        $root = Join-Path $script:Tree ('handles-' + [guid]::NewGuid().ToString('N').Substring(0, 6))
        $module = & $script:NewFakeModule $root
        $psm1 = Join-Path $module.ModuleBase 'ExchangeOnlineManagement.psm1'
        $context = New-ChildContext -Start 'Stdin' -Name 'handles'
        $env:PSModulePath = $root + ';' + $script:OriginalModulePath
        $outcome = InModuleScope PRA.Cloud -Parameters @{ Context = $context; Module = $module; Psm1 = $psm1 } {
            param($Context, $Module, $Psm1)
            Mock Get-PcmExecutionPolicyState { [pscustomobject]@{ Effective = 'RemoteSigned'; Source = 'LocalMachine'; Enforced = $false } }
            $result = [ordered]@{}
            try {
                Start-PcmExoChild -Context $Context -Module $Module
                $result.Write = try { [IO.File]::AppendAllText($Psm1, "`n# swapped"); 'written' } catch { $_.Exception.InnerException.GetType().Name }
                $result.Rename = try { [IO.File]::Move($Psm1, $Psm1 + '.old'); 'renamed' } catch { $_.Exception.InnerException.GetType().Name }
                $result.Delete = try { [IO.File]::Delete($Psm1); if ([IO.File]::Exists($Psm1)) { 'kept' } else { 'deleted' } } catch { $_.Exception.InnerException.GetType().Name }
                $result.Read = try { [IO.File]::ReadAllText($Psm1).Length -gt 0 } catch { $false }
                Connect-ExchangeOnline -AppId 'app' -CertificateThumbprint 'ABCDEF' -Organization 'contoso.onmicrosoft.com' -ShowBanner:$false -ErrorAction Stop
                $result.Connected = @(Get-ConnectionInformation -ErrorAction Stop).Count
            }
            finally { Stop-PcmExoChild -Context $Context }
            $result.After = try { [IO.File]::AppendAllText($Psm1, "`n# after"); 'written' } catch { $_.Exception.InnerException.GetType().Name }
            [pscustomobject]$result
        }
        $outcome.Write | Should -BeExactly 'IOException'
        $outcome.Rename | Should -BeExactly 'IOException'
        $outcome.Delete | Should -BeExactly 'IOException'
        $outcome.Read | Should -BeTrue
        $outcome.Connected | Should -Be 1
        $outcome.After | Should -BeExactly 'written'
    }
    It 'keeps the errors and the warnings of one call to a fixed number with a count of the others, so that one noisy answer never ends the session (<Action>)' -ForEach @(@{ Action = 'Continue' }, @{ Action = 'SilentlyContinue' }) {
        $context = New-ChildContext -Start 'Stdin' -Name 'noisy'
        $outcome = InModuleScope PRA.Cloud -Parameters @{ Context = $context; Module = $script:Module; Action = $Action } {
            param($Context, $Module, $Action)
            Mock Get-PcmExecutionPolicyState { [pscustomobject]@{ Effective = 'RemoteSigned'; Source = 'LocalMachine'; Enforced = $false } }
            $result = [ordered]@{}
            try {
                Start-PcmExoChild -Context $Context -Module $Module
                Connect-ExchangeOnline -AppId 'app' -CertificateThumbprint 'ABCDEF' -Organization 'contoso.onmicrosoft.com' -ShowBanner:$false -CommandName @('Get-Recipient') -ErrorAction Stop
                $errors = $null; $warnings = $null
                $objects = @(Get-Recipient -Identity 'noisy' -ErrorAction $Action -ErrorVariable errors -WarningVariable warnings 2>$null 3>$null)
                $result.Objects = $objects.Count; $result.Errors = @($errors).Count; $result.Warnings = @($warnings).Count
                $result.LastError = $(if (@($errors).Count) { [string]@($errors)[-1].Exception.Message } else { '' }); $result.LastWarning = [string]@($warnings)[-1].Message
                $result.FirstWarningLength = [string]@($warnings)[0].Message.Length
                $result.Alive = ($null -ne $script:ExoChild -and -not $script:ExoChild.Broken)
                $result.Next = [string](Get-Recipient -Identity 'after' -ErrorAction Stop).Identity
            }
            finally { Stop-PcmExoChild -Context $Context }
            [pscustomobject]$result
        }
        $outcome.Objects | Should -Be 1
        $outcome.Warnings | Should -Be 51
        $outcome.LastWarning | Should -BeLike '150 more warning(s) of Get-Recipient were not kept.'
        $outcome.FirstWarningLength | Should -BeLessOrEqual 2200
        if ($Action -eq 'Continue') { $outcome.Errors | Should -Be 51; $outcome.LastError | Should -BeLike '150 more error(s) of Get-Recipient were not kept.' } else { $outcome.Errors | Should -Be 0 }
        $outcome.Alive | Should -BeTrue
        $outcome.Next | Should -BeExactly 'after'
    }
    It 'ends the child and breaks the session when a call is stopped in the middle (Ctrl+C or the time limit), in a PowerShell of its own' {
        $work = Join-Path $script:Tree ('cancel-' + [guid]::NewGuid().ToString('N').Substring(0, 6))
        $null = New-Item -ItemType Directory -Path $work -Force
        $info = New-Object Diagnostics.ProcessStartInfo
        $info.FileName = Join-Path $PSHOME 'pwsh.exe'
        foreach ($argument in @('-NoLogo', '-NoProfile', '-NonInteractive', '-File', (Join-Path $script:TestDir 'ExoChild.Cancel.Child.ps1'))) { $info.ArgumentList.Add($argument) }
        $info.UseShellExecute = $false; $info.CreateNoWindow = $true; $info.RedirectStandardOutput = $true; $info.RedirectStandardError = $true
        $info.Environment['PCM_TEST_ROOT'] = $script:Root; $info.Environment['PCM_TEST_WORK'] = $work; $info.Environment['PCM_TEST_FAKE'] = $script:FakeModules
        $info.Environment['PCM_TEST_MANIFEST'] = $script:Module.ManifestPath; $info.Environment['PCM_TEST_DIR'] = $script:TestDir
        $info.Environment['PSModulePath'] = $script:FakeModules + ';' + $script:OriginalModulePath
        $process = [Diagnostics.Process]::Start($info)
        try {
            $out = $process.StandardOutput.ReadToEndAsync(); $err = $process.StandardError.ReadToEndAsync()
            $process.WaitForExit(240000) | Should -BeTrue
        }
        finally { if (-not $process.HasExited) { $process.Kill($true) }; $process.Dispose() }
        $file = Join-Path $work 'cancel.json'
        [IO.File]::Exists($file) | Should -BeTrue -Because ($out.Result + $err.Result)
        $evidence = [IO.File]::ReadAllText($file) | ConvertFrom-Json
        $evidence.Started | Should -BeTrue
        $evidence.ChildAlive | Should -BeFalse -Because 'the child is ended by its own process object when the call is stopped'
        $evidence.Broken | Should -BeTrue
        $evidence.Seconds | Should -BeLessThan 40
    }
    It 'starts with -ExecutionPolicy Bypass after the start without it was refused by the policy before any sign-in, once, with one warning, so that no sign-in is ever repeated (the child runs under AllSigned, the policy read by the tool says RemoteSigned)' {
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
        $outcome.PSObject.Properties['Error'] | Should -BeNullOrEmpty -Because ([string]$outcome.PSObject.Properties['Error']?.Value + $log)
        $outcome.Mode | Should -BeExactly 'File'
        $outcome.Connections | Should -Be 1
        ([regex]::Matches($log, '\[WARN +\] The execution policy refused a PowerShell file of the Exchange Online module in the child process started without -ExecutionPolicy Bypass')).Count | Should -Be 1
        $log | Should -Match '\[DETAIL\] Exchange Online child process started with -ExecutionPolicy Bypass for that process only\.'
        @([IO.File]::ReadAllLines($env:PCM_FAKE_EXO_LOG) | Where-Object { $_ -like 'Connect-ExchangeOnline*' }).Count | Should -Be 1 -Because 'the sign-in is made once'
    }
    It 'starts the child directly with -ExecutionPolicy Bypass under AllSigned with one warning that names the scope and the module, and signs in (<Source>)' -ForEach @(@{ Source = 'LocalMachine' }, @{ Source = 'CurrentUser' }) {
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
                Connect-ExchangeOnline -AppId 'app' -CertificateThumbprint 'ABCDEF' -Organization 'contoso.onmicrosoft.com' -ShowBanner:$false -CommandName @('Get-Recipient') -ErrorAction Stop
                $result.Connections = @(Get-ConnectionInformation -ErrorAction Stop).Count
                $result.Read = [string](Get-Recipient -Identity 'bob@contoso.com' -ErrorAction Stop).Identity
            }
            catch { $result.Error = $_.Exception.Message }
            finally { Stop-PcmExoChild -Context $Context; Remove-Variable -Name PcmChildSource -Scope Global -ErrorAction SilentlyContinue }
            [pscustomobject]$result
        }
        $log = Read-ChildLog $context
        $outcome.PSObject.Properties['Error'] | Should -BeNullOrEmpty -Because ([string]$outcome.PSObject.Properties['Error']?.Value + $log)
        $outcome.Mode | Should -BeExactly 'File'
        $outcome.Connections | Should -Be 1
        $outcome.Read | Should -BeExactly 'bob@contoso.com'
        ([regex]::Matches($log, '\[WARN +\] The execution policy is AllSigned \(scope ' + $Source + '\)')).Count | Should -Be 1
        $log | Should -Match ('files of ExchangeOnlineManagement 99\.0\.0 \(' + [regex]::Escape($script:Module.ManifestPath) + '\)')
    }
    It 'tells a refusal by the policy for Exo.ChildStart = Stdin under AllSigned, with the Next steps, before any sign-in, and starts nothing else' {
        $context = New-ChildContext -Start 'Stdin' -Name 'stdinrefused'
        $env:PSExecutionPolicyPreference = 'AllSigned'
        $outcome = InModuleScope PRA.Cloud -Parameters @{ Context = $context; Module = $script:Module } {
            param($Context, $Module)
            Mock Get-PcmExecutionPolicyState { [pscustomobject]@{ Effective = 'AllSigned'; Source = 'LocalMachine'; Enforced = $false } }
            $message = try { Start-PcmExoChild -Context $Context -Module $Module; '' } catch { $_.Exception.Message }
            [pscustomobject]@{ Message = $message; Cleared = ($null -eq $script:ExoChild) }
        }
        $outcome.Message | Should -BeLike 'The execution policy (AllSigned) refused a PowerShell file of the Exchange Online module in the child process started from its standard input*Exo.ChildStart = Stdin cannot work*No command was run in Exchange Online. Error: *'
        $context.NextSteps[0] | Should -BeLike 'Set Exo.ChildStart to Auto or File*'
        $outcome.Cleared | Should -BeTrue
        [IO.File]::Exists($env:PCM_FAKE_EXO_LOG) | Should -BeFalse -Because 'no sign-in was made'
    }
    It 'refuses Exo.ChildStart = File under a Group Policy that enforces AllSigned before it starts anything' {
        $context = New-ChildContext -Start 'File' -Name 'grouppolicy'
        $outcome = InModuleScope PRA.Cloud -Parameters @{ Context = $context; Module = $script:Module } {
            param($Context, $Module)
            Mock Get-PcmExecutionPolicyState { [pscustomobject]@{ Effective = 'AllSigned'; Source = 'MachinePolicy'; Enforced = $true } }
            Mock Start-PcmExoChildAttempt { throw 'nothing may start' }
            $message = try { Start-PcmExoChild -Context $Context -Module $Module; '' } catch { $_.Exception.Message }
            Should -Not -Invoke Start-PcmExoChildAttempt
            [pscustomobject]@{ Message = $message }
        }
        $outcome.Message | Should -BeLike 'The Exchange Online part cannot run on this computer: the execution policy AllSigned is set by Group Policy (MachinePolicy)*cannot override a Group Policy*No command was run in Exchange Online.'
        $context.NextSteps[0] | Should -BeLike 'Ask the administrator of that Group Policy for an exception*'
    }
    It 'tells the Group Policy once, from one start without -ExecutionPolicy Bypass, with no second start (the child runs under AllSigned, the tool reads a Group Policy)' {
        $context = New-ChildContext -Start 'Auto' -Name 'grouppolicy2'
        $env:PSExecutionPolicyPreference = 'AllSigned'
        $outcome = InModuleScope PRA.Cloud -Parameters @{ Context = $context; Module = $script:Module } {
            param($Context, $Module)
            Mock Get-PcmExecutionPolicyState { [pscustomobject]@{ Effective = 'AllSigned'; Source = 'MachinePolicy'; Enforced = $true } }
            $message = try { Start-PcmExoChild -Context $Context -Module $Module; '' } catch { $_.Exception.Message }
            [pscustomobject]@{ Message = $message; Cleared = ($null -eq $script:ExoChild) }
        }
        $log = Read-ChildLog $context
        $log | Should -Not -Match 'started once more'
        $outcome.Message | Should -BeLike '*is set by Group Policy (MachinePolicy)*'
        $outcome.Cleared | Should -BeTrue
    }
    It 'tells a sign-in that the policy refused, once, without a second start, and ends the child' {
        $context = New-ChildContext -Start 'Auto' -Name 'signinrefused'
        $env:PCM_FAKE_EXO_CONNECT = 'refuse'
        $outcome = InModuleScope PRA.Cloud -Parameters @{ Context = $context; Module = $script:Module } {
            param($Context, $Module)
            Mock Get-PcmExecutionPolicyState { [pscustomobject]@{ Effective = 'RemoteSigned'; Source = 'LocalMachine'; Enforced = $false } }
            $result = [ordered]@{}
            try {
                Start-PcmExoChild -Context $Context -Module $Module
                $result.Pid = [int]$script:ExoChild.Process.Id
                $result.Message = try { Connect-ExchangeOnline -AppId 'app' -CertificateThumbprint 'ABCDEF' -Organization 'contoso.onmicrosoft.com' -ShowBanner:$false -ErrorAction Stop; '' } catch { $_.Exception.Message }
                $result.PidAfter = [int]$script:ExoChild.Process.Id
            }
            finally { Stop-PcmExoChild -Context $Context }
            [pscustomobject]$result
        }
        $outcome.Message | Should -BeLike 'The execution policy (RemoteSigned) refused a PowerShell file of the Exchange Online module in the child process started from its standard input*No command was run in Exchange Online. Error: System.Management.Automation.PSSecurityException*'
        $outcome.PidAfter | Should -Be $outcome.Pid -Because 'the child is not started again after a sign-in was attempted'
        (Read-ChildLog $context) | Should -Not -Match 'started once more'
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
        $outcome.Message | Should -BeLike 'The execution policy (AllSigned) refused a PowerShell file of the Exchange Online module in this PowerShell process*No command was run in Exchange Online. Error: System.Management.Automation.PSSecurityException*'
        $context.NextSteps[0] | Should -BeLike 'Set Exo.UseSubprocess = $true*'
        $context.NextOnFailure | Should -BeTrue
    }
}


Describe 'Release 2.4.0 - the interactive sign-in is refused with the Exchange Online child process, early and the same way everywhere (production Common, Cloud and entry script)' -Tag 'Release240G' {
    BeforeAll {
        $script:Write = {
            param([string]$Body)
            $path = Join-Path $script:Tree ('cfg-g-' + [guid]::NewGuid().ToString('N').Substring(0, 6) + '.psd1')
            [IO.File]::WriteAllText($path, "@{ Scope = @{ Mode = 'Auto' }; EntraConnect = @{ Mode = 'Manual' }; $Body }", (New-Object Text.UTF8Encoding($true)))
            $path
        }
    }
    It 'refuses Cloud.SignIn = Interactive with Exo.UseSubprocess = $true in the configuration, whatever the letter case (<Value>)' -ForEach @(@{ Value = 'Interactive' }, @{ Value = 'interactive' }, @{ Value = 'INTERACTIVE' }, @{ Value = 'iNtErAcTiVe' }) {
        $path = & $script:Write "Cloud = @{ SignIn = '$Value'; TenantId = '33333333-3333-3333-3333-333333333333' }; Exo = @{ UseSubprocess = `$true }"
        { Import-PcmConfiguration -Path $path -Root $script:Tree } | Should -Throw '*Configuration: Cloud.SignIn = Interactive cannot be used with Exo.UseSubprocess = $true: the Exchange Online child process supports the certificate sign-in only*Use the certificate sign-in under AllSigned*Cloud.SignIn = Certificate*Exo.UseSubprocess = $false*'
    }
    It 'accepts what is not that pair: the certificate sign-in with the child, the interactive sign-in without it, and the child with its default start (<Case>)' -ForEach @(
        @{ Case = 'certificate with the child'; Body = "Cloud = @{ SignIn = 'certificate'; AppId = '22222222-2222-2222-2222-222222222222'; CertificateThumbprint = '0123456789ABCDEF0123456789ABCDEF01234567' }; Exo = @{ UseSubprocess = `$true; ChildStart = 'file' }" }
        @{ Case = 'interactive without the child'; Body = "Cloud = @{ SignIn = 'INTERACTIVE'; TenantId = '33333333-3333-3333-3333-333333333333' }; Exo = @{ UseSubprocess = `$false }" }
        @{ Case = 'interactive, the child not named'; Body = "Cloud = @{ SignIn = 'Interactive'; TenantId = '33333333-3333-3333-3333-333333333333' }" }) {
        { Import-PcmConfiguration -Path (& $script:Write $Body) -Root $script:Tree } | Should -Not -Throw
    }
    It 'has one switch for it, in the Common module, that the configuration, the lights and the run all read' {
        $outcome = InModuleScope PRA.Common {
            $start = Test-PcmExoChildInteractiveSupported
            $refusal = Get-PcmExoChildInteractiveRefusal
            $script:ExoChildInteractiveSupported = $true
            try { $on = Test-PcmExoChildInteractiveSupported } finally { $script:ExoChildInteractiveSupported = $false }
            [pscustomobject]@{ Start = $start; On = $on; Message = $refusal.Message; Steps = @($refusal.NextSteps) }
        }
        $outcome.Start | Should -BeFalse
        $outcome.On | Should -BeTrue
        $outcome.Message | Should -BeLike 'Cloud.SignIn = Interactive cannot be used with Exo.UseSubprocess = $true: the Exchange Online child process supports the certificate sign-in only*'
        $outcome.Message | Should -Not -BeLike '*AllSigned*' -Because 'the refusal applies whenever Exo.UseSubprocess is true, whatever the policy'
        @($outcome.Steps).Count | Should -Be 2
        $outcome.Steps[0] | Should -BeLike 'Use the certificate sign-in under AllSigned*'
        $outcome.Steps[1] | Should -BeLike 'Or run the interactive sign-in where the execution policy allows Exchange Online in this process: set Exo.UseSubprocess = $false.'
        $path = & $script:Write "Cloud = @{ SignIn = 'Interactive'; TenantId = '33333333-3333-3333-3333-333333333333' }; Exo = @{ UseSubprocess = `$true }"
        InModuleScope PRA.Common { $script:ExoChildInteractiveSupported = $true }
        try { { Import-PcmConfiguration -Path $path -Root $script:Tree } | Should -Not -Throw }
        finally { InModuleScope PRA.Common { $script:ExoChildInteractiveSupported = $false } }
    }
    It 'refuses it in the run before any sign-in, with the house Next steps, when the configuration was not checked (<Start>)' -ForEach @(@{ Start = 'Auto' }, @{ Start = 'File' }) {
        $context = New-ChildContext -Start $Start -SignIn 'Interactive' -Name 'refused'
        $outcome = InModuleScope PRA.Cloud -Parameters @{ Context = $context } {
            param($Context)
            $global:PcmRefusal = New-Object 'Collections.Generic.List[string]'
            Mock Test-PcmNonInteractiveProcess { $false }
            Mock Get-PcmExoVerifiedModule { $global:PcmRefusal.Add('module check') }
            Mock Import-PcmGraphModule { $global:PcmRefusal.Add('graph module') }
            Mock Connect-MgGraph { $global:PcmRefusal.Add('Connect-MgGraph') }
            Mock Start-PcmExoChild { $global:PcmRefusal.Add('child') }
            $message = try { $null = Connect-PcmCloud -Context $Context; '' } catch { $_.Exception.Message }
            $calls = @($global:PcmRefusal); Remove-Variable -Name PcmRefusal -Scope Global -ErrorAction SilentlyContinue
            [pscustomobject]@{ Message = $message; Calls = $calls }
        }
        $outcome.Message | Should -BeLike 'Cloud.SignIn = Interactive cannot be used with Exo.UseSubprocess = $true*No sign-in was made.'
        @($outcome.Calls).Count | Should -Be 0 -Because 'nothing is checked, imported, started or signed in to'
        @($context.NextSteps).Count | Should -Be 2
        $context.NextOnFailure | Should -BeTrue
    }
    It 'stops the command line with the error block, the Next steps and the exit code 1, before anything is read from Microsoft 365' {
        $dir = Join-Path $script:Tree ('cli-' + [guid]::NewGuid().ToString('N').Substring(0, 6))
        $storeDir = Join-Path $dir 'store'
        $null = New-Item -ItemType Directory -Path $storeDir, (Join-Path $storeDir 'backup'), (Join-Path $dir 'logs'), (Join-Path $dir 'reports') -Force
        $cfgPath = Join-Path $dir 'config.psd1'
        $quote = { param($p) $p.Replace("'", "''") }
        @"
@{
    Environment = 'PROD'
    Exchange = @{ Server = 'EX01.contoso.com' }
    Scope = @{ Mode = 'Auto' }
    Store = @{ Path = '$(& $quote (Join-Path $storeDir 'PraCloudMailbox.db'))'; BackupFolder = '$(& $quote (Join-Path $storeDir 'backup'))'; JournalPath = '$(& $quote (Join-Path $storeDir 'PraCloudMailbox-journal.db'))' }
    Cloud = @{ SignIn = 'interactive'; TenantId = '11111111-2222-3333-4444-555555555555'; Organization = 'contoso.onmicrosoft.com' }
    Exo = @{ UseSubprocess = `$true }
    EntraConnect = @{ Mode = 'Manual' }
    Logging = @{ Folder = '$(& $quote (Join-Path $dir 'logs'))' }
    Report = @{ Enabled = `$true; Folder = '$(& $quote (Join-Path $dir 'reports'))' }
}
"@ | Set-Content -LiteralPath $cfgPath -Encoding utf8
        $start = [Diagnostics.ProcessStartInfo]::new((Join-Path $PSHOME 'pwsh.exe'))
        $start.UseShellExecute = $false; $start.RedirectStandardOutput = $true; $start.RedirectStandardError = $true; $start.CreateNoWindow = $true
        foreach ($argument in @('-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-File', (Join-Path $script:Root 'Invoke-PraCloudMailbox.ps1'), '-Action', 'Check', '-ConfigPath', $cfgPath)) { $start.ArgumentList.Add($argument) }
        $process = [Diagnostics.Process]::Start($start)
        $out = $process.StandardOutput.ReadToEndAsync(); $err = $process.StandardError.ReadToEndAsync()
        $null = $process.WaitForExit(120000)
        $text = $out.Result + "`n" + $err.Result
        $process.ExitCode | Should -Be 1 -Because $text
        $text | Should -Match 'Cloud\.SignIn = Interactive cannot be used with Exo\.UseSubprocess = \$true'
        $text | Should -Match 'Use the certificate sign-in under AllSigned'
        $text | Should -Match 'Exo\.UseSubprocess = \$false'
        $text | Should -Match 'RESULT: FAIL'
    }
}
