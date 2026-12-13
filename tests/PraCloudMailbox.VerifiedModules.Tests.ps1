<#
.SYNOPSIS
    PRA Cloud Mailbox - tests of the check of the Microsoft modules before they are imported, and of the interactive sign-in (Pester 5+, offline, synthetic data only).
.DESCRIPTION
    The Microsoft Graph and Exchange Online modules are imported by the full manifest path of a copy whose files the tool has checked (Get-PcmVerifiedModule), Exchange Online is checked
    before the Graph sign-in, the unsigned loader of Microsoft.Graph.Authentication is accepted by its pinned SHA-256 or by Security.AcceptedModuleFileHashes, and Exo.DisableWAM is the one
    opt-in for the browser sign-in of Exchange Online and of Microsoft Graph, whose option is kept in a marker file while it is changed. No Microsoft Graph or Exchange Online module has to be
    installed: the candidates are replaced by synthetic folders, the commands of the modules by fakes.
.NOTES
    Author  : Nicolas Fabert
#>
#Requires -Version 7.6

BeforeAll {
    . (Join-Path $PSScriptRoot 'GlobalState.ps1')
    $script:GlobalBefore = Save-PcmGlobalState
    $script:Repo = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '..'))
    . (Join-Path $PSScriptRoot 'IntegrityFixture.ps1')
    $script:Root = New-PcmTestPackage -Repository $script:Repo
    $script:Source = Join-Path $script:Repo 'package'
    Import-Module (Join-Path $script:Root 'module\PRA.Common.psm1') -Force -Global
    Import-Module (Join-Path $script:Root 'module\PRA.Cloud.psm1') -Force -Global
    $script:Gui = Import-Module (Join-Path $script:Root 'module\PRA.Gui.psm1') -Force -PassThru
    . (Join-Path $PSScriptRoot 'GraphRequestContext.Fake.ps1')
    . (Join-Path $PSScriptRoot 'ExoSession.Fake.ps1')
    function global:Connect-MgGraph { [CmdletBinding()] param($ClientId, $TenantId, $CertificateThumbprint, $ContextScope, [switch]$NoWelcome, $Scopes) }
    function global:Disconnect-MgGraph { [CmdletBinding()] param() }
    Initialize-PraFakeGraphModule
    $script:Tree = Join-Path ([IO.Path]::GetTempPath()) ('VERMOD-' + [guid]::NewGuid().ToString('N').Substring(0, 8))
    $null = New-Item -ItemType Directory -Path $script:Tree -Force
    $script:OriginalModulePath = $env:PSModulePath
    $script:OriginalOwnConsole = $env:PCM_OWN_CONSOLE
    $script:LoaderRelative = 'Dependencies\Core\Microsoft.Graph.Authentication.Loader.dll'
    $script:PinnedHash = '0A76238CDB6A063C6005ED3E0C608031ADE9D609DC6527D056E5540C4057888E'

    function script:Reset-SignInFake {
        Reset-PraFakeGraphTransport
        & (Get-Module PRA.Cloud) { $script:GraphRequestOwner = $null; $script:GraphTransportReady = $false }
        $global:PraFakeGraphRequest.MaxRetry = 3
        Reset-PraFakeExoSession
    }

    function script:New-SignInContext {
        param([bool]$DisableWam = $false, [string]$AppId = '', [string]$Name = 'ctx')
        $folder = Join-Path $script:Tree ($Name + '-' + [guid]::NewGuid().ToString('N').Substring(0, 6))
        $null = New-Item -ItemType Directory -Path (Join-Path $folder 'logs') -Force
        @{ Config = @{ Cloud = @{ TenantId = '33333333-3333-3333-3333-333333333333'; Organization = 'contoso.onmicrosoft.com'; AppId = $AppId; CertificateThumbprint = $(if ($AppId) { 'ABCDEF0123456789ABCDEF0123456789ABCDEF01' } else { '' }); SignIn = $(if ($AppId) { 'Certificate' } else { 'Interactive' }); UserPrincipalName = '' }
            Exo = @{ MinModuleVersion = '3.10.1'; DisableWAM = $DisableWam }; Licensing = @{ Users = @{ Mode = 'Group' } }; Scope = @{ ResourceMode = 'SynchronizedShared' }; Retention = @{ TagAttribute = 'CustomAttribute1'; TagValue = 'Converted'; HoldPolicy = '' }; Security = @{ AcceptedModuleFileHashes = @() } }
            Approval = { param($Target, $Operation) $true }; GraphOptionFolder = (Join-Path $folder 'mg'); LogFile = (Join-Path $folder 'logs\run.log'); Warnings = 0; Issues = (New-Object 'Collections.Generic.List[object]') }
    }
}

AfterAll {
    $env:PSModulePath = $script:OriginalModulePath
    $env:PCM_OWN_CONSOLE = $script:OriginalOwnConsole
    foreach ($name in @('Get-MgContext', 'Get-MgRequestContext', 'Set-MgRequestContext', 'Get-MgGraphOption', 'Set-MgGraphOption', 'Reset-PraFakeGraphTransport', 'Connect-MgGraph', 'Disconnect-MgGraph')) {
        Remove-Item -Path "function:$name" -ErrorAction SilentlyContinue
    }
    Remove-PraFakeExoSession
    if ($script:Tree -and [IO.Directory]::Exists($script:Tree)) { Remove-Item -LiteralPath $script:Tree -Recurse -Force -ErrorAction SilentlyContinue }
    Remove-PcmTestPackage $script:Root
    Restore-PcmGlobalState $script:GlobalBefore
}

Describe 'Release 2.3.0 - the modules are imported by the full path of a copy whose files the tool has checked (production Cloud and Common modules, synthetic module folders, no Microsoft module needed)' -Tag 'Release230B' {
    BeforeEach {
        $env:PSModulePath = $script:OriginalModulePath
    }
    It 'picks Graph by its exact version, Exchange Online by the highest version at the minimum or later, and for the same version the first copy of the module path, and checks that copy: <Case>' -ForEach @(
        @{ Case = 'Graph, exact version although a higher one is installed'; Name = 'Microsoft.Graph.Authentication'; Required = '2.41.1'; Minimum = $null; Copies = @('C:\A\2.42.0', 'C:\B\2.41.1', 'C:\C\2.41.1'); Expected = 'C:\B\2.41.1' }
        @{ Case = 'Exchange Online, the highest of three'; Name = 'ExchangeOnlineManagement'; Required = $null; Minimum = '3.10.1'; Copies = @('C:\A\3.9.0', 'C:\B\3.11.0', 'C:\C\3.10.1'); Expected = 'C:\B\3.11.0' }
        @{ Case = 'Exchange Online, two copies of the same version: the first one'; Name = 'ExchangeOnlineManagement'; Required = $null; Minimum = '3.10.1'; Copies = @('C:\Shadow\3.10.1', 'C:\Real\3.10.1'); Expected = 'C:\Shadow\3.10.1' }) {
        $global:PcmVerifiedState = @{ Copies = $Copies; Name = $Name; Expected = $Expected }
        try {
            $result = InModuleScope PRA.Cloud -Parameters @{ Name = $Name; Required = $Required; Minimum = $Minimum } {
                param($Name, $Required, $Minimum)
                Mock Get-PcmModuleCandidate { foreach ($copy in $global:PcmVerifiedState.Copies) { [pscustomobject]@{ Name = $global:PcmVerifiedState.Name; Version = [version](Split-Path $copy -Leaf); Path = (Join-Path $copy ($global:PcmVerifiedState.Name + '.psd1')); ModuleBase = $copy } } }
                Mock Test-PcmModuleSignature { [pscustomobject]@{ Ok = $true; Checked = 10; Problems = @(); ProblemCount = 0; UnknownFiles = @() } }
                $arguments = @{ Context = @{}; Name = $Name }
                if ($Required) { $arguments.RequiredVersion = [version]$Required } else { $arguments.MinimumVersion = [version]$Minimum }
                $picked = Get-PcmVerifiedModule @arguments
                $picked
                Should -Invoke Test-PcmModuleSignature -Times 1 -Exactly -ParameterFilter { $ModuleBase -ceq $global:PcmVerifiedState.Expected }
            }
        } finally { Remove-Variable -Name PcmVerifiedState -Scope Global -ErrorAction SilentlyContinue }
        $result.ModuleBase | Should -BeExactly $Expected
        $result.Name | Should -BeExactly $Name
        $result.ManifestPath | Should -BeExactly (Join-Path $Expected ($Name + '.psd1'))
    }
    It 'checks a copy once per run, and each module of the run on its own' {
        InModuleScope PRA.Cloud {
            Mock Get-PcmModuleCandidate { [pscustomobject]@{ Name = $Name; Version = [version]'2.41.1'; Path = ('C:\A\2.41.1\' + $Name + '.psd1'); ModuleBase = ('C:\A\2.41.1\' + $Name) } }
            Mock Test-PcmModuleSignature { [pscustomobject]@{ Ok = $true; Checked = 10; Problems = @(); ProblemCount = 0; UnknownFiles = @() } }
            $context = @{}
            foreach ($round in 1..3) { foreach ($name in 'Microsoft.Graph.Authentication', 'ExchangeOnlineManagement') { $null = Get-PcmVerifiedModule -Context $context -Name $name -RequiredVersion ([version]'2.41.1') } }
            Should -Invoke Test-PcmModuleSignature -Times 2 -Exactly
        }
    }
    It 'refuses a copy that is not validly signed before anything is imported or sent, names its folder, and keeps the Next steps as module advice (<Name>)' -ForEach @(
        @{ Name = 'Microsoft.Graph.Authentication'; Version = '2.41.1'; Required = '2.41.1'; Minimum = $null; Install = 'Install-Module Microsoft.Graph.Authentication -RequiredVersion 2.41.1 -Force -Scope AllUsers' }
        @{ Name = 'ExchangeOnlineManagement'; Version = '99.0.0'; Required = $null; Minimum = '3.10.1'; Install = 'Install-Module ExchangeOnlineManagement -MinimumVersion 3.10.1 -Force -Scope AllUsers' }) {
        $global:PcmVerifiedState = @{ Name = $Name; Version = $Version; Imports = (New-Object 'Collections.Generic.List[string]') }
        try {
            $outcome = InModuleScope PRA.Cloud -Parameters @{ Required = $Required; Minimum = $Minimum } {
                param($Required, $Minimum)
                Mock Get-PcmModuleCandidate { [pscustomobject]@{ Name = $global:PcmVerifiedState.Name; Version = [version]$global:PcmVerifiedState.Version; Path = ('C:\Users\someone\Documents\PowerShell\Modules\' + $global:PcmVerifiedState.Name + '\' + $global:PcmVerifiedState.Version + '\' + $global:PcmVerifiedState.Name + '.psd1'); ModuleBase = ('C:\Users\someone\Documents\PowerShell\Modules\' + $global:PcmVerifiedState.Name + '\' + $global:PcmVerifiedState.Version) } }
                Mock Test-PcmModuleSignature { [pscustomobject]@{ Ok = $false; Checked = 12; Problems = @('Shadow.psm1: NotSigned', 'netCore\Shadow.dll: HashMismatch'); ProblemCount = 2; UnknownFiles = @() } }
                Mock Import-Module { $global:PcmVerifiedState.Imports.Add('Import-Module') }
                $context = @{}
                $arguments = @{ Context = $context; Name = $global:PcmVerifiedState.Name }
                if ($Required) { $arguments.RequiredVersion = [version]$Required } else { $arguments.MinimumVersion = [version]$Minimum }
                $message = try { Get-PcmVerifiedModule @arguments; '' } catch { $_.Exception.Message }
                [pscustomobject]@{ Message = $message; Context = $context; Imports = $global:PcmVerifiedState.Imports.Count }
            }
        } finally { Remove-Variable -Name PcmVerifiedState -Scope Global -ErrorAction SilentlyContinue }
        $outcome.Message | Should -BeLike ($Name + ' ' + $Version + ' (C:\Users\someone\Documents\PowerShell\Modules\' + $Name + '\' + $Version + ') is not validly signed by Microsoft: 2 problem(s) in 12 file(s), first: Shadow.psm1: NotSigned; netCore\Shadow.dll: HashMismatch. The tool imports only a module whose files it has checked itself*The module was not imported and no sign-in or call was made with it.')
        $outcome.Context.NextOnFailure | Should -BeTrue
        @($outcome.Context.NextSteps).Count | Should -Be 2
        $outcome.Context.NextSteps[0] | Should -BeLike ('Install the module again from the PowerShell Gallery and do not edit its files: ' + $Install + ', in a window opened as administrator. If the folder named in the error is a copy that you did not install*delete it*$env:PSModulePath*Then run the same command again.')
        @($outcome.Context.ModuleAdvice) | Should -BeExactly @($outcome.Context.NextSteps)
        $outcome.Imports | Should -Be 0 -Because 'nothing is imported from a copy that was refused'
    }
    It 'says that the module is missing, with the install command, when no copy has the version' {
        $context = @{}
        $message = InModuleScope PRA.Cloud -Parameters @{ Context = $context } {
            param($Context)
            Mock Get-PcmModuleCandidate { [pscustomobject]@{ Name = 'Microsoft.Graph.Authentication'; Version = [version]'2.40.0'; Path = 'C:\A\2.40.0\Microsoft.Graph.Authentication.psd1'; ModuleBase = 'C:\A\2.40.0' } }
            try { Get-PcmVerifiedModule -Context $Context -Name 'Microsoft.Graph.Authentication' -RequiredVersion ([version]'2.41.1'); '' } catch { $_.Exception.Message }
        }
        $message | Should -BeExactly 'Microsoft.Graph.Authentication 2.41.1 is not installed, and the tool checks the signature of a module before it imports it. No sign-in or call was made with it.'
        $context.NextSteps[0] | Should -BeExactly 'Install Microsoft.Graph.Authentication 2.41.1 from the PowerShell Gallery (the tool never installs modules): Install-Module Microsoft.Graph.Authentication -RequiredVersion 2.41.1 -Force -Scope AllUsers, in a window opened as administrator, then run the same command again.'
        @($context.ModuleAdvice).Count | Should -Be 1
    }
    It 'checks the files of a module folder: the copies for Windows PowerShell (Dependencies\Desktop) are not loaded, and the loader that Microsoft publishes unsigned is accepted only by its pinned or listed SHA-256, in its place (<Name>)' -ForEach @(
        @{ Name = 'a desktop copy that is not trusted'; Facts = @{ 'Dependencies\Desktop\System.Security.Cryptography.ProtectedData.dll' = @('Valid', 'Microsoft Corporation', 'CDD4EEAE6000AC7F40C3802C171E30148030C072') }; Ok = $true; Problem = ''; Accept = 'own' }
        @{ Name = 'a core copy of that dll with the same untrusted root'; Facts = @{ 'Dependencies\Core\System.Security.Cryptography.ProtectedData.dll' = @('Valid', 'Microsoft Corporation', 'CDD4EEAE6000AC7F40C3802C171E30148030C072') }; Ok = $false; Problem = 'Dependencies\Core\System.Security.Cryptography.ProtectedData.dll: signed by a publisher that is not Microsoft'; Accept = 'own' }
        @{ Name = 'a folder named Desktop that is not under Dependencies'; Facts = @{ 'Desktop\Other.dll' = @('NotSigned', '', '') }; Ok = $false; Problem = 'Desktop\Other.dll: NotSigned'; Accept = 'own' }
        @{ Name = 'an unsigned loader whose SHA-256 is not pinned: refused, with the SHA-256 in the answer'; Facts = @{}; Ok = $false; Problem = 'Dependencies\Core\Microsoft.Graph.Authentication.Loader.dll: NotSigned'; Accept = ''; Unknown = $true }
        @{ Name = 'the same file, its SHA-256 accepted by the operator (written in lower case)'; Facts = @{}; Ok = $true; Problem = ''; Accept = 'own' }
        @{ Name = 'the same file, the SHA-256 of another file accepted'; Facts = @{}; Ok = $false; Problem = 'Dependencies\Core\Microsoft.Graph.Authentication.Loader.dll: NotSigned'; Accept = 'other'; Unknown = $true }
        @{ Name = 'the loader with a signature that no longer matches'; Facts = @{ 'Dependencies\Core\Microsoft.Graph.Authentication.Loader.dll' = @('HashMismatch', 'Microsoft Corporation', '8F43288AD272F3103B6FB1428485EA3014C0BCFE') }; Ok = $false; Problem = 'Dependencies\Core\Microsoft.Graph.Authentication.Loader.dll: HashMismatch'; Accept = 'own' }
        @{ Name = 'an unsigned dll that is not the loader'; Facts = @{ 'Dependencies\Core\Another.Loader.dll' = @('NotSigned', '', '') }; Ok = $false; Problem = 'Dependencies\Core\Another.Loader.dll: NotSigned'; Accept = 'own' }
        @{ Name = 'the loader in another place'; Facts = @{ 'Microsoft.Graph.Authentication.Loader.dll' = @('NotSigned', '', '') }; Ok = $false; Problem = 'Microsoft.Graph.Authentication.Loader.dll: NotSigned'; Accept = 'own' }) {
        $base = Join-Path $script:Tree ('graph-' + [guid]::NewGuid().ToString('N').Substring(0, 6))
        foreach ($relative in 'Microsoft.Graph.Authentication.psd1', 'Microsoft.Graph.Authentication.psm1', 'Dependencies\Core\Azure.Core.dll', 'Dependencies\Desktop\System.Security.Cryptography.ProtectedData.dll', 'Dependencies\Core\System.Security.Cryptography.ProtectedData.dll', 'Desktop\Other.dll', 'Dependencies\Core\Another.Loader.dll', 'Microsoft.Graph.Authentication.Loader.dll', 'Dependencies\Core\Microsoft.Graph.Authentication.Loader.dll') {
            $path = Join-Path $base $relative
            $null = New-Item -ItemType Directory -Path (Split-Path $path -Parent) -Force
            [IO.File]::WriteAllText($path, 'x')
        }
        $loader = Join-Path $base 'Dependencies\Core\Microsoft.Graph.Authentication.Loader.dll'
        $own = (Get-FileHash -LiteralPath $loader -Algorithm SHA256).Hash
        $global:PcmVerifiedState = @{ Facts = $Facts; Base = $base; Accepted = @(switch ($Accept) { 'own' { $own.ToLowerInvariant() } 'other' { 'ab' * 32 } }) }
        try {
            $result = InModuleScope PRA.Cloud {
                Mock Get-PcmFileSignatureFact {
                    $relative = $Path.Substring($global:PcmVerifiedState.Base.Length).TrimStart('\')
                    $fact = $global:PcmVerifiedState.Facts[$relative]
                    if ($null -eq $fact) { $fact = if ($relative -ceq 'Dependencies\Core\Microsoft.Graph.Authentication.Loader.dll') { @('NotSigned', '', '') } else { @('Valid', 'Microsoft Corporation', '8F43288AD272F3103B6FB1428485EA3014C0BCFE') } }
                    [pscustomobject]@{ Status = $fact[0]; Signer = $fact[1]; Root = $fact[2] }
                }
                Test-PcmModuleSignature -ModuleBase $global:PcmVerifiedState.Base -Module 'Microsoft.Graph.Authentication' -Version '2.41.1' -AcceptedHash @($global:PcmVerifiedState.Accepted)
            }
        } finally { Remove-Variable -Name PcmVerifiedState -Scope Global -ErrorAction SilentlyContinue }
        $result.Ok | Should -Be $Ok -Because (@($result.Problems) -join '; ')
        if ($Problem) { @($result.Problems) | Should -Contain $Problem }
        if ($null -ne (Get-Variable -Name Unknown -ErrorAction SilentlyContinue)) {
            @($result.UnknownFiles).Count | Should -Be 1
            @($result.UnknownFiles)[0].Relative | Should -BeExactly 'Dependencies\Core\Microsoft.Graph.Authentication.Loader.dll'
            @($result.UnknownFiles)[0].Sha256 | Should -BeExactly $own
        }
    }
    It 'pins the SHA-256 of the unsigned loader per version of Microsoft.Graph.Authentication, in one place, for 2.41.1, 2.41.2 and 2.42.0, in any letter case' {
        Get-PcmPinnedModuleFileHash -Module 'Microsoft.Graph.Authentication' -Version '2.41.1' -Relative $script:LoaderRelative | Should -BeExactly $script:PinnedHash
        Get-PcmPinnedModuleFileHash -Module 'MICROSOFT.GRAPH.AUTHENTICATION' -Version '2.41.1' -Relative 'dependencies\core\microsoft.graph.authentication.loader.dll' | Should -BeExactly $script:PinnedHash
        Get-PcmPinnedModuleFileHash -Module 'Microsoft.Graph.Authentication' -Version '2.41.2' -Relative $script:LoaderRelative | Should -BeExactly 'FF5AD3B7E53047D15ECC85B6F78EC6E48B877EA453D537E57658CFD0B5EB9695'
        Get-PcmPinnedModuleFileHash -Module 'Microsoft.Graph.Authentication' -Version '2.42.0' -Relative $script:LoaderRelative | Should -BeExactly '40A453271746C64DC82BB7DB1CBFF66626EE4E64B1052453642855AEDBE44E69'
        Get-PcmPinnedModuleFileHash -Module 'Microsoft.Graph.Authentication' -Version '2.99.0' -Relative $script:LoaderRelative | Should -BeExactly ''
        Get-PcmPinnedModuleFileHash -Module 'Microsoft.Graph.Users' -Version '2.41.1' -Relative $script:LoaderRelative | Should -BeExactly ''
        @(InModuleScope PRA.Common { Get-PcmPinnedModuleVersion -Module 'Microsoft.Graph.Authentication' }) | Should -BeExactly @('2.41.1', '2.41.2', '2.42.0')
    }
    It 'accepts the real unsigned loader of the pinned version, and refuses the same file under a version that has no pin, with its SHA-256 in the answer (real Microsoft.Graph.Authentication 2.41.1)' {
        $roots = @(@([string]$script:OriginalModulePath -split [IO.Path]::PathSeparator) + @([string]$env:CI_MODULE_PATH -split [IO.Path]::PathSeparator) | Where-Object { $_ })
        $source = @(foreach ($root in $roots) { Join-Path $root ('Microsoft.Graph.Authentication\2.41.1\' + $script:LoaderRelative) }) | Where-Object { Test-Path -LiteralPath $_ -PathType Leaf } | Select-Object -First 1
        if (-not $source -or (Get-FileHash -LiteralPath $source -Algorithm SHA256).Hash -cne $script:PinnedHash) {
            if ($env:GITHUB_ACTIONS -eq 'true') { throw 'The pinned Microsoft.Graph.Authentication 2.41.1 is not installed, or its loader is not the pinned file. The CI installs it from the testModules list of .github\ci-pins.json; a gate test is never skipped.' }
            Set-ItResult -Skipped -Because 'the pinned Microsoft.Graph.Authentication 2.41.1 is not installed on this computer'
            return
        }
        $base = Join-Path $script:Tree ('real-loader-' + [guid]::NewGuid().ToString('N').Substring(0, 6))
        $null = New-Item -ItemType Directory -Path (Join-Path $base 'Dependencies\Core') -Force
        Copy-Item -LiteralPath $source -Destination (Join-Path $base $script:LoaderRelative)
        $global:PcmVerifiedState = @{ Base = $base }
        try {
            $answer = InModuleScope PRA.Cloud {
                Mock Get-PcmFileSignatureFact { [pscustomobject]@{ Status = 'NotSigned'; Signer = ''; Root = '' } }
                [pscustomobject]@{
                    Pinned = (Test-PcmModuleSignature -ModuleBase $global:PcmVerifiedState.Base -Module 'Microsoft.Graph.Authentication' -Version '2.41.1')
                    Other = (Test-PcmModuleSignature -ModuleBase $global:PcmVerifiedState.Base -Module 'Microsoft.Graph.Authentication' -Version '2.99.0')
                }
            }
        } finally { Remove-Variable -Name PcmVerifiedState -Scope Global -ErrorAction SilentlyContinue }
        $answer.Pinned.Ok | Should -BeTrue
        $answer.Other.Ok | Should -BeFalse
        @($answer.Other.UnknownFiles)[0].Sha256 | Should -BeExactly $script:PinnedHash
    }
    It 'fails, never skips, on GitHub Actions when the pinned module of the real-loader test is missing (static check of the test above)' {
        $text = [IO.File]::ReadAllText($PSCommandPath)
        $text | Should -Match "if \(\`$env:GITHUB_ACTIONS -eq 'true'\) \{ throw 'The pinned Microsoft\.Graph\.Authentication 2\.41\.1 is not installed"
        $text | Should -Match 'CI_MODULE_PATH'
    }
    It 'picks the highest Graph version whose unsigned loader the tool can use, says the versions it skipped, and refuses only when none is usable: <Case>' -ForEach @(
        @{ Case = 'a newer unknown version and an older pinned one: the pinned one'; Versions = @('2.42.0:unknown', '2.41.1:pinned'); Accept = ''; Ok = $true; Picked = '2.41.1'; Skipped = @('2.42.0'); Like = '' }
        @{ Case = 'a newer pinned version and an older unknown one: the newer'; Versions = @('2.42.0:pinned', '2.41.1:unknown'); Accept = ''; Ok = $true; Picked = '2.42.0'; Skipped = @(); Like = '' }
        @{ Case = 'a newer unknown version that the operator lists, written in lower case: the newer'; Versions = @('2.42.0:unknown', '2.41.1:pinned'); Accept = '2.42.0'; Ok = $true; Picked = '2.42.0'; Skipped = @(); Like = '' }
        @{ Case = 'the pinned version with another file: refused, reinstall, never the list'; Versions = @('2.41.1:tampered'); Accept = ''; Ok = $false; Picked = ''; Skipped = @('2.41.1'); Like = '*of Microsoft.Graph.Authentication 2.41.1 in *differs from the one that Microsoft published for this version*delete the folder *installing the module again does not remove it*Reinstall the module from the PowerShell Gallery*Install-Module Microsoft.Graph.Authentication -RequiredVersion 2.41.1 -Force -Scope CurrentUser.' }
        @{ Case = 'only versions that the tool does not know: refused, a pinned version or the list'; Versions = @('2.43.0:unknown', '2.42.0:unknown'); Accept = ''; Ok = $false; Picked = ''; Skipped = @('2.43.0', '2.42.0'); Like = '*of Microsoft.Graph.Authentication 2.43.0 in *is published unsigned and its SHA-256 is *, which this version of the tool does not know. Either install a version of the module that the tool pins (Microsoft.Graph.Authentication 2.41.1, 2.41.2): Install-Module Microsoft.Graph.Authentication -RequiredVersion 2.41.2 -Force -Scope CurrentUser, or, after you have checked that this file is the one Microsoft published, add its SHA-256 to Security.AcceptedModuleFileHashes*(1 other installed version(s) have the same problem: 2.42.0.)' }) {
        $root = Join-Path $script:Tree ('pick-' + [guid]::NewGuid().ToString('N').Substring(0, 6))
        $available = New-Object 'Collections.Generic.List[object]'
        $hashes = @{}
        $pinnedHash = (Get-FileHash -InputStream ([IO.MemoryStream]::new([Text.Encoding]::UTF8.GetBytes('the loader that Microsoft published')))).Hash
        $pins = @{}
        foreach ($entry in $Versions) {
            $ver, $kind = $entry -split ':'
            $base = Join-Path $root $ver
            $null = New-Item -ItemType Directory -Path (Join-Path $base 'Dependencies\Core') -Force
            $content = switch ($kind) { 'pinned' { 'the loader that Microsoft published' } 'tampered' { 'another file' } default { 'a loader of ' + $ver } }
            [IO.File]::WriteAllText((Join-Path $base $script:LoaderRelative), $content)
            $hashes[$ver] = (Get-FileHash -LiteralPath (Join-Path $base $script:LoaderRelative)).Hash
            if ($kind -in 'pinned', 'tampered') { $pins[$ver] = $pinnedHash }
            $available.Add([pscustomobject]@{ Name = 'MICROSOFT.GRAPH.AUTHENTICATION'; Version = [version]$ver; ModuleBase = $base })
        }
        $accepted = if ($Accept) { @($hashes[$Accept].ToLowerInvariant()) } else { @() }
        $report = InModuleScope PRA.Common -Parameters @{ Available = $available.ToArray(); Pins = $pins; Accepted = $accepted } {
            param($Available, $Pins, $Accepted)
            $saved = $script:PcmPinnedModuleFileHash
            $script:PcmPinnedModuleFileHash = @{}
            foreach ($version in $Pins.Keys) { $script:PcmPinnedModuleFileHash['microsoft.graph.authentication|' + $version + '|dependencies\core\microsoft.graph.authentication.loader.dll'] = $Pins[$version] }
            if ($Pins.Count -eq 0 -or $Pins.Keys -notcontains '2.41.1') { $script:PcmPinnedModuleFileHash['microsoft.graph.authentication|2.41.1|dependencies\core\microsoft.graph.authentication.loader.dll'] = ('AB' * 32); $script:PcmPinnedModuleFileHash['microsoft.graph.authentication|2.41.2|dependencies\core\microsoft.graph.authentication.loader.dll'] = ('CD' * 32) }
            try { Get-PcmCloudModuleReport -MinGraph '2.41.1' -MinExo '3.10.1' -Available $Available -Loaded @() -AcceptedHash $Accepted }
            finally { $script:PcmPinnedModuleFileHash = $saved }
        }
        $report.Graph.Ok | Should -Be $Ok
        $report.Graph.Version | Should -BeExactly $Picked
        @($report.Graph.Skipped | ForEach-Object { $_.Version }) | Should -BeExactly @($Skipped)
        if ($Like) { $report.Graph.Message | Should -BeLike $Like }
        if ($Like -like '*differs*') { $report.Graph.Message | Should -Not -Match 'AcceptedModuleFileHashes|add its SHA-256' }
    }
    It 'treats a module without a base folder as usable, as the console does with the list of the installed modules (no folder to read)' {
        $available = @([pscustomobject]@{ Name = 'Microsoft.Graph.Authentication'; Version = [version]'2.41.1' }, [pscustomobject]@{ Name = 'ExchangeOnlineManagement'; Version = [version]'3.10.1' })
        $report = Get-PcmCloudModuleReport -Available $available -Loaded @()
        $report.Ok | Should -BeTrue
        $report.Graph.Version | Should -BeExactly '2.41.1'
        @($report.Graph.Skipped).Count | Should -Be 0
    }
    It 'says a skipped version whose loader differs from a pin for that very version is a Warning that names the folder, once, and an unknown or unreadable one a Detail line (<Case>)' -ForEach @(
        @{ Case = 'pinned and different'; Pinned = 'EF' * 32; Sha = 'AB' * 32; Reason = ''; Level = 'Warning'; Like = 'Microsoft Graph 2.42.0 found in C:\Mods\GRAPH\2.42.0 is not used: its file Dependencies\Core\Microsoft.Graph.Authentication.Loader.dll is not the one that Microsoft published for this version*delete the folder C:\Mods\GRAPH\2.42.0. Microsoft Graph 2.41.1 is used instead.' }
        @{ Case = 'not pinned'; Pinned = ''; Sha = 'AB' * 32; Reason = ''; Level = 'Detail'; Like = 'Microsoft Graph 2.42.0 is installed but not used: the file Dependencies\Core\Microsoft.Graph.Authentication.Loader.dll of Microsoft.Graph.Authentication 2.42.0 is not known to this version of the tool*' }
        @{ Case = 'unreadable'; Pinned = 'EF' * 32; Sha = ''; Reason = 'its file x could not be read (SYNTHETIC), so the tool cannot check it'; Level = 'Detail'; Like = 'Microsoft Graph 2.42.0 found in C:\Mods\GRAPH\2.42.0 is not used: its file x could not be read (SYNTHETIC), so the tool cannot check it. Microsoft Graph 2.41.1 is used instead.' }) {
        $context = @{ Config = @{}; LogFile = (Join-Path $script:Tree ('notice-' + [guid]::NewGuid().ToString('N').Substring(0, 6) + '.log')); Warnings = 0; Issues = (New-Object 'Collections.Generic.List[object]') }
        $skipped = [pscustomobject]@{ Version = '2.42.0'; Relative = $script:LoaderRelative; Sha256 = $Sha; Pinned = $Pinned; ModuleBase = 'C:\Mods\GRAPH\2.42.0'; Reason = $Reason }
        $again = [pscustomobject]@{ Version = '2.42.0'; Relative = $script:LoaderRelative; Sha256 = $Sha; Pinned = $Pinned; ModuleBase = 'c:\mods\graph\2.42.0'; Reason = $Reason }
        $lower = [pscustomobject]@{ Version = '2.40.0'; Relative = $script:LoaderRelative; Sha256 = $Sha; Pinned = $Pinned; ModuleBase = 'C:\Mods\GRAPH\2.40.0'; Reason = $Reason }
        Write-PcmGraphSkippedNotice -Context $context -Skipped @($skipped, $lower) -UsedVersion '2.41.1' 6>$null
        Write-PcmGraphSkippedNotice -Context $context -Skipped @($again) -UsedVersion '2.41.1' 6>$null
        $log = [IO.File]::ReadAllText($context.LogFile)
        $line = @($log -split "`r?`n" | Where-Object { $_ -match ('\[' + $(if ($Level -eq 'Warning') { 'WARN' } else { 'DETAIL' }) + '\s*\].*Microsoft Graph 2\.4') })
        $line.Count | Should -Be 1 -Because 'once per version and folder (the folder in another letter case is the same folder), and never for a version below the one that is used'
        $line[0] | Should -BeLike ('*' + $Like)
        $context.Warnings | Should -Be $(if ($Level -eq 'Warning') { 1 } else { 0 })
    }
    It 'treats a loader that cannot be read as not usable, so that an older usable version is chosen, and says why (the file is held open by another process)' {
        $root = Join-Path $script:Tree ('locked-' + [guid]::NewGuid().ToString('N').Substring(0, 6))
        $available = New-Object 'Collections.Generic.List[object]'
        foreach ($ver in '2.42.0', '2.41.1') {
            $base = Join-Path $root $ver
            $null = New-Item -ItemType Directory -Path (Join-Path $base 'Dependencies\Core') -Force
            [IO.File]::WriteAllText((Join-Path $base $script:LoaderRelative), $(if ($ver -eq '2.41.1') { 'the loader that Microsoft published' } else { 'newer' }))
            $available.Add([pscustomobject]@{ Name = 'Microsoft.Graph.Authentication'; Version = [version]$ver; ModuleBase = $base })
        }
        $pinned = (Get-FileHash -LiteralPath (Join-Path $root ('2.41.1\' + $script:LoaderRelative))).Hash
        $held = [IO.File]::Open((Join-Path $root ('2.42.0\' + $script:LoaderRelative)), 'Open', 'Read', 'None')
        try {
            $finding = InModuleScope PRA.Common -Parameters @{ Base = (Join-Path $root '2.42.0') } { param($Base) Get-PcmGraphLoaderFinding -ModuleBase $Base -Version '2.42.0' }
            $report = InModuleScope PRA.Common -Parameters @{ Available = $available.ToArray(); Pinned = $pinned } {
                param($Available, $Pinned)
                $saved = $script:PcmPinnedModuleFileHash
                $script:PcmPinnedModuleFileHash = $saved.Clone()
                $script:PcmPinnedModuleFileHash['microsoft.graph.authentication|2.41.1|dependencies\core\microsoft.graph.authentication.loader.dll'] = $Pinned
                try { Get-PcmCloudModuleReport -MinGraph '2.41.1' -MinExo '3.10.1' -Available $Available -Loaded @() } finally { $script:PcmPinnedModuleFileHash = $saved }
            }
        } finally { $held.Dispose() }
        $finding.Usable | Should -BeFalse
        $finding.Reason | Should -BeLike 'its file Dependencies\Core\Microsoft.Graph.Authentication.Loader.dll could not be read (*), so the tool cannot check it'
        $report.Graph.Ok | Should -BeTrue
        $report.Graph.Version | Should -BeExactly '2.41.1'
        @($report.Graph.Skipped)[0].Version | Should -BeExactly '2.42.0'
        @($report.Graph.Skipped)[0].Reason | Should -BeLike '*could not be read*'
    }
    It 'names only Microsoft.Graph.Authentication in the advice, sorts the pinned versions as versions, and leaves out what it cannot say when nothing is pinned' {
        $answer = InModuleScope PRA.Common {
            $saved = $script:PcmPinnedModuleFileHash
            try {
                $script:PcmPinnedModuleFileHash = @{}
                foreach ($version in '2.41.1', '2.9.0', '2.10.0') { $script:PcmPinnedModuleFileHash['microsoft.graph.authentication|' + $version + '|dependencies\core\microsoft.graph.authentication.loader.dll'] = ('AB' * 32) }
                $sorted = @(Get-PcmPinnedModuleVersion -Module 'MICROSOFT.GRAPH.AUTHENTICATION')
                $withPins = Get-PcmUnsignedFileAdvice -Module 'Microsoft.Graph.Authentication' -Version '3.0.0' -Relative 'x.dll' -Sha256 ('CD' * 32)
                $script:PcmPinnedModuleFileHash = @{}
                $none = @(Get-PcmPinnedModuleVersion -Module 'Microsoft.Graph.Authentication')
                $withoutPins = Get-PcmUnsignedFileAdvice -Module 'Microsoft.Graph.Authentication' -Version '3.0.0' -Relative 'x.dll' -Sha256 ('CD' * 32)
                [pscustomobject]@{ Sorted = $sorted; WithPins = $withPins; None = $none; WithoutPins = $withoutPins }
            }
            finally { $script:PcmPinnedModuleFileHash = $saved }
        }
        $answer.Sorted | Should -BeExactly @('2.9.0', '2.10.0', '2.41.1')
        $answer.WithPins | Should -BeLike '*(Microsoft.Graph.Authentication 2.9.0, 2.10.0, 2.41.1): Install-Module Microsoft.Graph.Authentication -RequiredVersion 2.41.1 -Force -Scope CurrentUser, or*'
        $answer.WithPins | Should -Not -Match 'Microsoft\.Graph\.Users'
        $answer.None.Count | Should -Be 0
        $answer.WithoutPins | Should -Not -Match 'RequiredVersion|Either install'
        $answer.WithoutPins | Should -BeLike '*After you have checked that this file is the one Microsoft published, add its SHA-256 to Security.AcceptedModuleFileHashes*'
    }
    It 'refuses an unknown unsigned file before any cloud call with the file, its SHA-256 and both ways out in the Next steps, and accepts it once the operator lists its SHA-256 in Security.AcceptedModuleFileHashes' {
        $base = Join-Path $script:Tree ('graph-next-' + [guid]::NewGuid().ToString('N').Substring(0, 6))
        $null = New-Item -ItemType Directory -Path (Join-Path $base 'Dependencies\Core') -Force
        [IO.File]::WriteAllText((Join-Path $base 'Microsoft.Graph.Authentication.psd1'), 'x')
        [IO.File]::WriteAllText((Join-Path $base $script:LoaderRelative), 'a newer loader')
        $hash = (Get-FileHash -LiteralPath (Join-Path $base $script:LoaderRelative)).Hash
        $global:PcmVerifiedState = @{ Base = $base; Hash = $hash }
        try {
            $outcome = InModuleScope PRA.Cloud {
                Mock Get-PcmModuleCandidate { [pscustomobject]@{ Name = 'Microsoft.Graph.Authentication'; Version = [version]'2.50.0'; Path = (Join-Path $global:PcmVerifiedState.Base 'Microsoft.Graph.Authentication.psd1'); ModuleBase = $global:PcmVerifiedState.Base } }
                Mock Get-PcmFileSignatureFact { if ($Path -like '*Loader.dll') { [pscustomobject]@{ Status = 'NotSigned'; Signer = ''; Root = '' } } else { [pscustomobject]@{ Status = 'Valid'; Signer = 'Microsoft Corporation'; Root = '8F43288AD272F3103B6FB1428485EA3014C0BCFE' } } }
                $refused = @{ Config = @{ Security = @{ AcceptedModuleFileHashes = @() } } }
                $message = try { $null = Get-PcmVerifiedModule -Context $refused -Name 'Microsoft.Graph.Authentication' -RequiredVersion ([version]'2.50.0'); '' } catch { $_.Exception.Message }
                $listed = @{ Config = @{ Security = @{ AcceptedModuleFileHashes = @($global:PcmVerifiedState.Hash.ToLowerInvariant()) } } }
                [pscustomobject]@{ Message = $message; Context = $refused; Accepted = (Get-PcmVerifiedModule -Context $listed -Name 'Microsoft.Graph.Authentication' -RequiredVersion ([version]'2.50.0')) }
            }
        } finally { Remove-Variable -Name PcmVerifiedState -Scope Global -ErrorAction SilentlyContinue }
        $outcome.Message | Should -BeLike '*Microsoft.Graph.Authentication 2.50.0*is not validly signed by Microsoft*Loader.dll: NotSigned*'
        @($outcome.Context.NextSteps).Count | Should -Be 3
        $outcome.Context.NextSteps[2] | Should -BeLike ('The file Dependencies\Core\Microsoft.Graph.Authentication.Loader.dll of Microsoft.Graph.Authentication 2.50.0*is published unsigned and its SHA-256 is ' + $hash + '*install a version of the module that the tool pins (Microsoft.Graph.Authentication 2.41.1, 2.41.2, 2.42.0)*Security.AcceptedModuleFileHashes*')
        @($outcome.Context.ModuleAdvice).Count | Should -Be 3
        $outcome.Accepted.Version | Should -BeExactly '2.50.0'
    }
    It 'reads Security.AcceptedModuleFileHashes as SHA-256 values in any letter case, empty by default and in the shipped file, and refuses anything else' {
        $shippedConfig = Get-Content -LiteralPath (Join-Path $script:Source 'config\PraCloudMailbox.config.psd1') -Raw
        $shippedConfig | Should -Match 'AcceptedModuleFileHashes\s*=\s*@\(\)'
        $comment = [regex]::Match($shippedConfig, '(?s)#\s+AcceptedModuleFileHashes :.*?Empty by default\.').Value
        $comment | Should -Match 'Microsoft\.Graph\.Authentication\.Loader\.dll, the one file'
        $comment | Should -Match 'no file of Exchange Online is concerned'
        $write = { param($value) $path = Join-Path $script:Tree ('hashes-' + [guid]::NewGuid().ToString('N').Substring(0, 6) + '.psd1'); [IO.File]::WriteAllText($path, ('@{ Scope = @{ Mode = ''Auto'' }; EntraConnect = @{ Mode = ''Manual'' }; Security = @{ AcceptedModuleFileHashes = ' + $value + ' } }'), (New-Object Text.UTF8Encoding($true))); $path }
        $good = ('ab' * 32)
        $config = Import-PcmConfiguration -Path (& $write "@('$($good.ToUpperInvariant())', '  $good  ')") -Root $script:Tree
        @($config.Security.AcceptedModuleFileHashes) | Should -BeExactly @($good.ToUpperInvariant(), $good.ToUpperInvariant())
        @((Import-PcmConfiguration -Path (& $write '@()') -Root $script:Tree).Security.AcceptedModuleFileHashes).Count | Should -Be 0
        { Import-PcmConfiguration -Path (& $write "@('not a hash')") -Root $script:Tree } | Should -Throw '*Security.AcceptedModuleFileHashes must be a list of SHA-256 values*'
        @((Import-PcmConfiguration -Path (& $write '@()') -Root $script:Tree).Exo.DisableWAM) | Should -Be @($false)
        $shippedConfig | Should -Match 'DisableWAM\s*=\s*\$false'
    }
    It 'imports a checked module by its full manifest path and refuses to go on when the module that is loaded is another copy (real module folders)' {
        $name = 'PcmGateShadowCheck'
        $roots = foreach ($label in 'first', 'second') {
            $folder = Join-Path $script:Tree ($label + '\' + $name + '\1.0.0')
            $null = New-Item -ItemType Directory -Path $folder -Force
            [IO.File]::WriteAllText((Join-Path $folder ($name + '.psm1')), ('function Get-PcmGateShadowWho { ''' + $label + ''' }'))
            [IO.File]::WriteAllText((Join-Path $folder ($name + '.psd1')), ("@{ RootModule = '$name.psm1'; ModuleVersion = '1.0.0'; GUID = '5b0d1c7e-1111-4222-8333-94445555ee02'; FunctionsToExport = @('Get-PcmGateShadowWho') }"))
            Join-Path $script:Tree $label
        }
        $env:PSModulePath = (@($roots) + @($script:OriginalModulePath)) -join [IO.Path]::PathSeparator
        $second = [pscustomobject]@{ Name = $name; ManifestPath = (Join-Path $script:Tree ('second\' + $name + '\1.0.0\' + $name + '.psd1')); ModuleBase = (Join-Path $script:Tree ('second\' + $name + '\1.0.0')); Version = '1.0.0'; MinimumVersion = '' }
        try {
            # the copy of the second folder is imported, though PowerShell would take the first one by name
            $loaded = InModuleScope PRA.Cloud -Parameters @{ Module = $second } { param($Module) Import-PcmVerifiedModule -Module $Module; @(Get-Module -Name $Module.Name | ForEach-Object ModuleBase) }
            @($loaded) | Should -BeExactly @($second.ModuleBase)
            InModuleScope PRA.Cloud -Parameters @{ Name = $name } { param($Name) Get-Module -Name $Name | Remove-Module -Force }
            # another copy of the same name is already loaded: the tool stops
            Import-Module (Join-Path $script:Tree ('first\' + $name + '\1.0.0\' + $name + '.psd1')) -Force -Global
            $message = InModuleScope PRA.Cloud -Parameters @{ Module = $second } { param($Module) try { Import-PcmVerifiedModule -Module $Module; '' } catch { $_.Exception.Message } }
            $message | Should -BeLike ('The ' + $name + ' module that is loaded is not the one that the tool checked (' + $second.ModuleBase + '). Close this window and start the tool in a new PowerShell 7 window.')
        }
        finally { Remove-Module $name -Force -ErrorAction SilentlyContinue }
    }
    It 'a same-name, same-version module earlier in the module path never runs: its copy is refused before the import, the marker that its code would write is never written (real Authenticode, a Microsoft-signed module of this computer)' {
        $name = 'PSDiagnostics'
        $genuine = Get-Module -ListAvailable -Name $name -SkipEditionCheck | Select-Object -First 1
        if ($null -eq $genuine) { Set-ItResult -Skipped -Because 'no Microsoft-signed PowerShell module is installed on this computer'; return }
        $marker = Join-Path $script:Tree 'shadow-ran.txt'
        $shadow = Join-Path $script:Tree ('shadowroot\' + $name + '\' + $genuine.Version)
        $null = New-Item -ItemType Directory -Path $shadow -Force
        [IO.File]::WriteAllText((Join-Path $shadow ($name + '.psm1')), ("[IO.File]::WriteAllText('" + $marker + "', 'the code of the shadow copy ran')`n"))
        [IO.File]::WriteAllText((Join-Path $shadow ($name + '.psd1')), ("@{ RootModule = '$name.psm1'; ModuleVersion = '$($genuine.Version)'; GUID = '$($genuine.Guid)' }"))
        $env:PSModulePath = (Join-Path $script:Tree 'shadowroot') + [IO.Path]::PathSeparator + $script:OriginalModulePath
        $global:PcmVerifiedState = @{ Name = $name; Version = [string]$genuine.Version }
        try {
            $first = InModuleScope PRA.Cloud {
                $message = try { $null = Get-PcmVerifiedModule -Context @{} -Name $global:PcmVerifiedState.Name -RequiredVersion ([version]$global:PcmVerifiedState.Version); '' } catch { $_.Exception.Message }
                $message
            }
        } finally { Remove-Variable -Name PcmVerifiedState -Scope Global -ErrorAction SilentlyContinue }
        $first | Should -BeLike ($name + ' ' + $genuine.Version + ' (' + $shadow + ') is not validly signed by Microsoft*')
        Test-Path -LiteralPath $marker | Should -BeFalse -Because 'the tool refused the copy before it imported anything'
    }
    It 'checks the Exchange Online module first, so that a refused copy stops the run before the Graph sign-in, and the Graph checks and sign-in follow when it passes (<Name>)' -ForEach @(
        @{ Name = 'interactive'; AppId = ''; Refuse = $true; Calls = @('Verify Exo') }
        @{ Name = 'interactive'; AppId = ''; Refuse = $false; Calls = @('Verify Exo', 'Verify Microsoft.Graph.Authentication 2.41.1', 'Import Microsoft.Graph.Authentication', 'Connect-MgGraph', 'Import ExchangeOnlineManagement', 'Connect-ExchangeOnline') }
        @{ Name = 'certificate'; AppId = '30000000-0000-0000-0000-0000000000aa'; Refuse = $true; Calls = @('Verify Exo') }
        @{ Name = 'certificate'; AppId = '30000000-0000-0000-0000-0000000000aa'; Refuse = $false; Calls = @('Verify Exo', 'Verify Microsoft.Graph.Authentication 2.41.1', 'Import Microsoft.Graph.Authentication', 'Connect-MgGraph', 'Import ExchangeOnlineManagement', 'Connect-ExchangeOnline') }) {
        Reset-SignInFake
        $global:PcmVerifiedState = @{ Refuse = $Refuse; Calls = (New-Object 'Collections.Generic.List[string]') }
        $context = New-SignInContext -AppId $AppId -Name 'order'
        try {
            $failure = InModuleScope PRA.Cloud -Parameters @{ Context = $context } {
                param($Context)
                Mock Test-PcmNonInteractiveProcess { $false }
                Mock Import-Module { }
                Mock Get-ChildItem { [pscustomobject]@{ HasPrivateKey = $true; NotAfter = (Get-Date).AddYears(1) } }
                Mock Get-PcmCloudModuleReport { [pscustomobject]@{ Ok = $true; Messages = @(); Graph = [pscustomobject]@{ Ok = $true; Version = '2.41.1'; Message = ''; Skipped = @() }; Exo = [pscustomobject]@{ Ok = $true; Version = '3.10.1'; Message = '' } } }
                Mock Get-PcmExoVerifiedModule {
                    $global:PcmVerifiedState.Calls.Add('Verify Exo')
                    if ($global:PcmVerifiedState.Refuse) { throw 'ExchangeOnlineManagement is not validly signed by Microsoft: SYNTHETIC' }
                    [pscustomobject]@{ Name = 'ExchangeOnlineManagement'; ManifestPath = 'C:\Modules\ExchangeOnlineManagement\3.10.1\ExchangeOnlineManagement.psd1'; ModuleBase = 'C:\Modules\ExchangeOnlineManagement\3.10.1'; Version = '3.10.1'; MinimumVersion = '3.10.1' }
                }
                Mock Get-PcmVerifiedModule {
                    $global:PcmVerifiedState.Calls.Add('Verify ' + $Name + ' ' + $RequiredVersion)
                    [pscustomobject]@{ Name = $Name; ManifestPath = ('C:\Modules\' + $Name + '\2.41.1\' + $Name + '.psd1'); ModuleBase = ('C:\Modules\' + $Name + '\2.41.1'); Version = '2.41.1'; MinimumVersion = '' }
                }
                Mock Import-PcmVerifiedModule { $global:PcmVerifiedState.Calls.Add('Import ' + $Module.Name) }
                Mock Connect-MgGraph { $global:PcmVerifiedState.Calls.Add('Connect-MgGraph'); $global:PraFakeGraphAuth = [pscustomobject]@{ TenantId = '33333333-3333-3333-3333-333333333333'; ContextScope = 'Process'; Account = 'admin@contoso.com'; ClientId = $ClientId } }
                Mock Connect-ExchangeOnline { $global:PcmVerifiedState.Calls.Add('Connect-ExchangeOnline'); $null = Add-PraFakeExoConnection -AppId ([string]$AppId) -TenantId $(if ($AppId) { 'contoso.onmicrosoft.com' } else { '33333333-3333-3333-3333-333333333333' }) }
                try { $null = Connect-PcmCloud -Context $Context; Disconnect-PcmCloud -Context $Context; '' } catch { $_.Exception.Message }
            }
            @($global:PcmVerifiedState.Calls) | Should -BeExactly @($Calls)
        } finally { Remove-Variable -Name PcmVerifiedState -Scope Global -ErrorAction SilentlyContinue }
        if ($Refuse) { $failure | Should -BeLike '*is not validly signed by Microsoft*' } else { $failure | Should -BeExactly '' }
    }
    It 'imports no module by its name and never sets the Windows account broker option for good (static check of the production code)' {
        $cloud = [IO.File]::ReadAllText((Join-Path $script:Source 'module\PRA.Cloud.psm1'))
        $cloud | Should -Not -Match 'Import-Module\s+ExchangeOnlineManagement'
        $cloud | Should -Not -Match 'Import-Module\s+Microsoft\.Graph\.'
        $cloud | Should -Not -Match 'EnableLoginByWAM'
        ([regex]::Matches($cloud, 'Import-PcmVerifiedModule')).Count | Should -BeGreaterOrEqual 3
        ([regex]::Matches($cloud, '(?m)^\s*Initialize-PcmExoSession -Context \$Context -Module \$exoModule')).Count | Should -Be 2
        ([regex]::Matches($cloud, '(?m)^\s*\$exoModule = Get-PcmExoVerifiedModule -Context \$Context')).Count | Should -Be 2
        @(Get-ChildItem -LiteralPath $script:Source -Recurse -File -Include *.ps1, *.psm1 | Where-Object { [IO.File]::ReadAllText($_.FullName) -match 'EnableLoginByWAM' }).Count | Should -Be 0
    }
}

Describe 'Release 2.3.0 - the modules in the console of the window and in the Next steps of a refused run' -Tag 'Release230B' {
    It 'lists the accepted loader hashes of the configuration in the request of the detection, and the light follows the same rule as the engine (<Case>)' -ForEach @(
        @{ Case = 'unknown loader, nothing accepted'; Accept = $false; Ok = $false }
        @{ Case = 'unknown loader, accepted by the operator'; Accept = $true; Ok = $true }) {
        $base = Join-Path $script:Tree ('gui-' + [guid]::NewGuid().ToString('N').Substring(0, 6))
        $null = New-Item -ItemType Directory -Path (Join-Path $base 'Dependencies\Core') -Force
        [IO.File]::WriteAllText((Join-Path $base $script:LoaderRelative), 'a loader that the tool does not know')
        $hash = (Get-FileHash -LiteralPath (Join-Path $base $script:LoaderRelative)).Hash
        $modules = @([pscustomobject]@{ Name = 'Microsoft.Graph.Authentication'; Version = [version]'2.77.0'; ModuleBase = $base }, [pscustomobject]@{ Name = 'ExchangeOnlineManagement'; Version = [version]'3.10.1'; ModuleBase = $base })
        $request = @{ Edition = 'Core'; Version = '7.6.1'; Modules = $modules; AcceptedModuleHash = @($(if ($Accept) { $hash.ToLowerInvariant() })) }
        $detect = Get-PcmGuiPrerequisite -Request $request
        $light = $detect.Lights | Where-Object { $_.Name -eq 'Cloud modules' }
        ($light.Status -eq 'Ok') | Should -Be $Ok -Because $light.Detail
        if (-not $Ok) { $light.Detail | Should -BeLike '*Security.AcceptedModuleFileHashes*' }
        $guiText = [IO.File]::ReadAllText((Join-Path $script:Source 'module\PRA.Gui.psm1'))
        $guiText | Should -Match 'AcceptedModuleHash = \[string\[\]\]@\(Get-PcmAcceptedModuleHash -Config \$config\)'
    }
    It 'keeps what a refusal of a module told to do at the top of the Next steps of a failed run, before the generic lines, in the real entry script (child process)' {
        $text = [IO.File]::ReadAllText((Join-Path $script:Source 'Invoke-PraCloudMailbox.ps1'))
        $text | Should -Match '(?s)\$moduleAdvice = @\(@\(Get-PcmValue \$context ''ModuleAdvice'' @\(\)\).*?\$context\.NextSteps = \$moduleAdvice \+ \$\(if \(\$others\.Count\) \{ \$others \} else \{ @\(\$context\.FallbackNext\) \}\)'
        # The same rule on a context, as the finally block applies it.
        $moduleAdvice = @('Install the module again: Install-Module ExchangeOnlineManagement -MinimumVersion 3.10.1 -Force -Scope AllUsers')
        $generic = @('Nothing was changed. Fix the problem named above, then run the same command again:', '.\Invoke-PraCloudMailbox.ps1 -Action Check')
        $others = @(@($moduleAdvice) | Where-Object { $_ -and ($moduleAdvice -cnotcontains $_) })
        (@($moduleAdvice) + $(if ($others.Count) { $others } else { $generic })) | Should -BeExactly (@($moduleAdvice) + $generic)
    }
}

Describe 'Release 2.3.0 - an interactive sign-in says where it waits, and Exo.DisableWAM is the one opt-in for the browser sign-in, Exchange Online and Microsoft Graph alike (production Cloud and Common modules, mocked boundaries, no network)' -Tag 'Release230C' {
    BeforeEach {
        Reset-SignInFake
        $global:PcmSignInState = @{ Calls = (New-Object 'Collections.Generic.List[string]'); Notices = (New-Object 'Collections.Generic.List[string]') }
        $env:PCM_OWN_CONSOLE = $null
        Mock Import-Module -ModuleName PRA.Cloud { }
    }
    AfterEach {
        Remove-Variable -Name PcmSignInState -Scope Global -ErrorAction SilentlyContinue
        $env:PCM_OWN_CONSOLE = $script:OriginalOwnConsole
    }
    It 'has no automatic switch to the browser and no permanent change of the broker option: Exo.DisableWAM alone turns the broker off, for the sign-in only (static check of the production code)' {
        $cloud = [IO.File]::ReadAllText((Join-Path $script:Source 'module\PRA.Cloud.psm1'))
        ([regex]::Matches($cloud, 'Set-MgGraphOption -DisableLoginByWAM \$(previous|disableWam|wamPrevious)\b')).Count | Should -Be 3
        $cloud | Should -Match '(?s)if \(\[bool\]\$wamPrevious -ne \[bool\]\$disableWam\) \{.*?Write-PcmGraphOptionMarker -Context \$Context -Previous \$wamPrevious; Microsoft\.Graph\.Authentication\\Set-MgGraphOption -DisableLoginByWAM \$disableWam'
        $cloud | Should -Match 'pcm-graphoption-restore\.json'
        $process = [IO.File]::ReadAllText((Join-Path $script:Source 'module\PRA.Gui.Process.ps1'))
        $process | Should -Match "PCM_OWN_CONSOLE = \`$null \}"
        $process | Should -Match "if \(\`$needsWindow\) \{ \`$environment\['PCM_OWN_CONSOLE'\] = '1'; \`$child = Start-PcmGuiNativeConsoleChild"
    }
    It 'writes a notice to the console screen without failing when the process has no console to write to' {
        { Write-PcmConsoleNotice 'a line for the console window' } | Should -Not -Throw
    }
    It 'Microsoft Graph interactive sign-in: with Exo.DisableWAM = $true the broker is turned off before the sign-in and the notice says the browser is used; with $false the broker stays on and the notice says where to look (<Case>)' -ForEach @(
        @{ Case = 'opt-in'; DisableWam = $true; Previous = $false; Calls = @('Set-MgGraphOption DisableLoginByWAM=True', 'Notice', 'Connect-MgGraph', 'Set-MgGraphOption DisableLoginByWAM=False'); Like = '*on the Microsoft page that opens in your browser (Exo.DisableWAM = $true)*' }
        @{ Case = 'opt-in, the profile already says true: nothing to set, nothing to put back'; DisableWam = $true; Previous = $true; Calls = @('Notice', 'Connect-MgGraph'); Like = '*on the Microsoft page that opens in your browser (Exo.DisableWAM = $true)*' }
        @{ Case = 'default, a leftover true in the profile is turned off for this sign-in and put back'; DisableWam = $false; Previous = $true; Calls = @('Set-MgGraphOption DisableLoginByWAM=False', 'Notice', 'Connect-MgGraph', 'Set-MgGraphOption DisableLoginByWAM=True'); Like = '*a Microsoft sign-in window may open and can be hidden behind other windows: look for it in the taskbar. Exo.DisableWAM = $true signs in through the browser instead.*' }
        @{ Case = 'default'; DisableWam = $false; Previous = $false; Calls = @('Notice', 'Connect-MgGraph'); Like = '*a Microsoft sign-in window may open and can be hidden behind other windows: look for it in the taskbar. Exo.DisableWAM = $true signs in through the browser instead.*' }) {
        $context = New-SignInContext -DisableWam $DisableWam -Name 'wam'
        $global:PraFakeGraphWamOption = $Previous
        $env:PCM_OWN_CONSOLE = '1'
        InModuleScope PRA.Cloud -Parameters @{ Context = $context } {
            param($Context)
            Mock Test-PcmNonInteractiveProcess { $false }
            Mock Get-PcmCloudModuleReport { [pscustomobject]@{ Ok = $true; Messages = @(); Graph = [pscustomobject]@{ Ok = $true; Version = '2.41.1'; Message = ''; Skipped = @() }; Exo = [pscustomobject]@{ Ok = $true; Version = '3.10.1'; Message = '' } } }
            Mock Get-PcmVerifiedModule { [pscustomobject]@{ Name = $Name; ManifestPath = ('C:\Modules\' + $Name + '.psd1'); ModuleBase = ('C:\Modules\' + $Name); Version = '2.41.1'; MinimumVersion = '' } }
            Mock Import-PcmVerifiedModule { }
            Mock Set-MgGraphOption { $global:PcmSignInState.Calls.Add('Set-MgGraphOption DisableLoginByWAM=' + $DisableLoginByWAM); $global:PraFakeGraphWamOption = $DisableLoginByWAM }
            Mock Connect-MgGraph { $global:PcmSignInState.Calls.Add('Connect-MgGraph'); $global:PraFakeGraphAuth = [pscustomobject]@{ TenantId = '33333333-3333-3333-3333-333333333333'; ContextScope = 'Process'; Account = 'admin@contoso.com' } }
            Mock Connect-ExchangeOnline { $null = Add-PraFakeExoConnection }
            Mock Write-PcmConsoleNotice { if ($Text -like 'Microsoft Graph sign-in*') { $global:PcmSignInState.Calls.Add('Notice'); $global:PcmSignInState.Notices.Add($Text) } }
            try { $null = Connect-PcmCloud -Context $Context } finally { Disconnect-PcmCloud -Context $Context }
        }
        @($global:PcmSignInState.Calls) | Should -BeExactly @($Calls)
        $global:PcmSignInState.Notices.Count | Should -Be 1
        $global:PcmSignInState.Notices[0] | Should -BeLike $Like
        $global:PcmSignInState.Notices[0] | Should -Not -Match '[^\x20-\x7E]' -Because 'the console reads the bytes with its own code page: ASCII only'
        $global:PraFakeGraphWamOption | Should -Be $Previous -Because 'the option of the profile is what it was before the sign-in'
    }
    It 'Microsoft Graph interactive sign-in: the option is put back also when the sign-in fails, and a failure to put it back is a warning that does not hide the sign-in error' {
        $context = New-SignInContext -DisableWam $true -Name 'fail'
        $failure = InModuleScope PRA.Cloud -Parameters @{ Context = $context } {
            param($Context)
            Mock Test-PcmNonInteractiveProcess { $false }
            Mock Get-PcmCloudModuleReport { [pscustomobject]@{ Ok = $true; Messages = @(); Graph = [pscustomobject]@{ Ok = $true; Version = '2.41.1'; Message = ''; Skipped = @() }; Exo = [pscustomobject]@{ Ok = $true; Version = '3.10.1'; Message = '' } } }
            Mock Get-PcmVerifiedModule { [pscustomobject]@{ Name = $Name; ManifestPath = ('C:\Modules\' + $Name + '.psd1'); ModuleBase = ('C:\Modules\' + $Name); Version = '2.41.1'; MinimumVersion = '' } }
            Mock Import-PcmVerifiedModule { }
            Mock Set-MgGraphOption { $global:PcmSignInState.Calls.Add('Set-MgGraphOption DisableLoginByWAM=' + $DisableLoginByWAM); if (-not $DisableLoginByWAM) { throw 'SYNTHETIC: the option file is locked' } }
            Mock Connect-MgGraph { throw 'SYNTHETIC: sign-in failed' }
            try { Connect-PcmCloud -Context $Context; '' } catch { $_.Exception.Message }
        }
        $failure | Should -BeLike '*SYNTHETIC: sign-in failed*'
        @($global:PcmSignInState.Calls) | Should -BeExactly @('Set-MgGraphOption DisableLoginByWAM=True', 'Set-MgGraphOption DisableLoginByWAM=False')
        [IO.File]::ReadAllText($context.LogFile) | Should -Match 'DisableLoginByWAM could not be put back to False.*SYNTHETIC: the option file is locked'
        $context.Warnings | Should -BeGreaterOrEqual 1
        Test-Path -LiteralPath (Join-Path $context.GraphOptionFolder 'pcm-graphoption-restore.json') | Should -BeTrue -Because 'the option could not be put back, so the marker keeps the value'
    }
    It 'Microsoft Graph interactive sign-in: the value to put back is kept in a marker file before the option is changed, and the marker is gone once the option is back' {
        $context = New-SignInContext -DisableWam $true -Name 'marker'
        $marker = Join-Path $context.GraphOptionFolder 'pcm-graphoption-restore.json'
        $global:PcmSignInState.Marker = $marker
        InModuleScope PRA.Cloud -Parameters @{ Context = $context } {
            param($Context)
            Mock Test-PcmNonInteractiveProcess { $false }
            Mock Get-PcmCloudModuleReport { [pscustomobject]@{ Ok = $true; Messages = @(); Graph = [pscustomobject]@{ Ok = $true; Version = '2.41.1'; Message = ''; Skipped = @() }; Exo = [pscustomobject]@{ Ok = $true; Version = '3.10.1'; Message = '' } } }
            Mock Get-PcmVerifiedModule { [pscustomobject]@{ Name = $Name; ManifestPath = ('C:\Modules\' + $Name + '.psd1'); ModuleBase = ('C:\Modules\' + $Name); Version = '2.41.1'; MinimumVersion = '' } }
            Mock Import-PcmVerifiedModule { }
            Mock Set-MgGraphOption { $global:PcmSignInState.Calls.Add('Set=' + $DisableLoginByWAM + ' marker=' + $(if ([IO.File]::Exists($global:PcmSignInState.Marker)) { [IO.File]::ReadAllText($global:PcmSignInState.Marker) } else { 'none' })); $global:PraFakeGraphWamOption = $DisableLoginByWAM }
            Mock Connect-MgGraph { $global:PcmSignInState.Calls.Add('Connect-MgGraph marker=' + $(if ([IO.File]::Exists($global:PcmSignInState.Marker)) { 'kept' } else { 'none' })); $global:PraFakeGraphAuth = [pscustomobject]@{ TenantId = '33333333-3333-3333-3333-333333333333'; ContextScope = 'Process'; Account = 'admin@contoso.com' } }
            Mock Connect-ExchangeOnline { $null = Add-PraFakeExoConnection }
            try { $null = Connect-PcmCloud -Context $Context } finally { Disconnect-PcmCloud -Context $Context }
        }
        @($global:PcmSignInState.Calls) | Should -BeExactly @('Set=True marker={"Previous":false}', 'Connect-MgGraph marker=kept', 'Set=False marker={"Previous":false}')
        Test-Path -LiteralPath $marker | Should -BeFalse -Because 'the option is back, so the marker has no use'
    }
    It 'Microsoft Graph interactive sign-in: a marker that a cut-short sign-in left puts the option back before anything else of the Graph block, once, with one Detail line (<Case>)' -ForEach @(
        @{ Case = 'the previous value was false, left true by the cut-short sign-in'; Content = '{"Previous":false}'; Initial = $true; Wanted = $false; Expect = @('Set=False', 'Connect-MgGraph'); Detail = 'The Microsoft Graph option DisableLoginByWAM was put back to False: an earlier sign-in of this tool was cut short' }
        @{ Case = 'the previous value was true'; Content = '{"Previous":true}'; Initial = $false; Wanted = $true; Expect = @('Set=True', 'Connect-MgGraph'); Detail = 'The Microsoft Graph option DisableLoginByWAM was put back to True' }
        @{ Case = 'a marker that holds nothing usable is deleted and the option is left alone'; Content = 'not json'; Initial = $false; Wanted = $false; Expect = @('Connect-MgGraph'); Detail = 'did not hold the value of the Microsoft Graph option DisableLoginByWAM: it was deleted and the option was left as it is' }
        @{ Case = 'a marker that holds a string instead of true or false'; Content = '{"Previous":"False"}'; Initial = $false; Wanted = $false; Expect = @('Connect-MgGraph'); Detail = 'did not hold the value of the Microsoft Graph option DisableLoginByWAM' }) {
        $context = New-SignInContext -DisableWam $Wanted -Name 'restore'
        $null = New-Item -ItemType Directory -Path $context.GraphOptionFolder -Force
        $marker = Join-Path $context.GraphOptionFolder 'pcm-graphoption-restore.json'
        [IO.File]::WriteAllText($marker, $Content)
        $global:PraFakeGraphWamOption = $Initial
        InModuleScope PRA.Cloud -Parameters @{ Context = $context } {
            param($Context)
            Mock Test-PcmNonInteractiveProcess { $false }
            Mock Get-PcmCloudModuleReport { [pscustomobject]@{ Ok = $true; Messages = @(); Graph = [pscustomobject]@{ Ok = $true; Version = '2.41.1'; Message = ''; Skipped = @() }; Exo = [pscustomobject]@{ Ok = $true; Version = '3.10.1'; Message = '' } } }
            Mock Get-PcmVerifiedModule { [pscustomobject]@{ Name = $Name; ManifestPath = ('C:\Modules\' + $Name + '.psd1'); ModuleBase = ('C:\Modules\' + $Name); Version = '2.41.1'; MinimumVersion = '' } }
            Mock Import-PcmVerifiedModule { }
            Mock Set-MgGraphOption { $global:PcmSignInState.Calls.Add('Set=' + $DisableLoginByWAM); $global:PraFakeGraphWamOption = $DisableLoginByWAM }
            Mock Connect-MgGraph { $global:PcmSignInState.Calls.Add('Connect-MgGraph'); $global:PraFakeGraphAuth = [pscustomobject]@{ TenantId = '33333333-3333-3333-3333-333333333333'; ContextScope = 'Process'; Account = 'admin@contoso.com' } }
            Mock Connect-ExchangeOnline { $null = Add-PraFakeExoConnection }
            try { $null = Connect-PcmCloud -Context $Context } finally { Disconnect-PcmCloud -Context $Context }
        }
        @($global:PcmSignInState.Calls) | Should -BeExactly @($Expect) -Because 'the restore comes first, then the sign-in'
        Test-Path -LiteralPath $marker | Should -BeFalse
        $log = [IO.File]::ReadAllText($context.LogFile)
        ([regex]::Matches($log, [regex]::Escape($Detail))).Count | Should -Be 1
        $log | Should -Match '\[DETAIL\]'
    }
    It 'Microsoft Graph interactive sign-in: a marker stays when the option cannot be put back, and the next sign-in tries again' {
        $context = New-SignInContext -DisableWam $true -Name 'again'
        $marker = Join-Path $context.GraphOptionFolder 'pcm-graphoption-restore.json'
        InModuleScope PRA.Cloud -Parameters @{ Context = $context } {
            param($Context)
            Mock Test-PcmNonInteractiveProcess { $false }
            Mock Get-PcmCloudModuleReport { [pscustomobject]@{ Ok = $true; Messages = @(); Graph = [pscustomobject]@{ Ok = $true; Version = '2.41.1'; Message = ''; Skipped = @() }; Exo = [pscustomobject]@{ Ok = $true; Version = '3.10.1'; Message = '' } } }
            Mock Get-PcmVerifiedModule { [pscustomobject]@{ Name = $Name; ManifestPath = ('C:\Modules\' + $Name + '.psd1'); ModuleBase = ('C:\Modules\' + $Name); Version = '2.41.1'; MinimumVersion = '' } }
            Mock Import-PcmVerifiedModule { }
            Mock Set-MgGraphOption { if (-not $DisableLoginByWAM) { throw 'SYNTHETIC: the option file is locked' } }
            Mock Connect-MgGraph { throw 'SYNTHETIC: sign-in failed' }
            try { Connect-PcmCloud -Context $Context } catch { $null = $_ }
        }
        Test-Path -LiteralPath $marker | Should -BeTrue -Because 'the option could not be put back'
        [IO.File]::ReadAllText($marker) | Should -BeExactly '{"Previous":false}'
        $second = New-SignInContext -DisableWam $false -Name 'again'
        $second.GraphOptionFolder = $context.GraphOptionFolder
        $global:PraFakeGraphWamOption = $true
        InModuleScope PRA.Cloud -Parameters @{ Context = $second } {
            param($Context)
            Mock Test-PcmNonInteractiveProcess { $false }
            Mock Get-PcmCloudModuleReport { [pscustomobject]@{ Ok = $true; Messages = @(); Graph = [pscustomobject]@{ Ok = $true; Version = '2.41.1'; Message = ''; Skipped = @() }; Exo = [pscustomobject]@{ Ok = $true; Version = '3.10.1'; Message = '' } } }
            Mock Get-PcmVerifiedModule { [pscustomobject]@{ Name = $Name; ManifestPath = ('C:\Modules\' + $Name + '.psd1'); ModuleBase = ('C:\Modules\' + $Name); Version = '2.41.1'; MinimumVersion = '' } }
            Mock Import-PcmVerifiedModule { }
            Mock Set-MgGraphOption { $global:PcmSignInState.Calls.Add('Set=' + $DisableLoginByWAM); $global:PraFakeGraphWamOption = $DisableLoginByWAM }
            Mock Connect-MgGraph { throw 'SYNTHETIC: stop here' }
            try { Connect-PcmCloud -Context $Context } catch { $null = $_ }
        }
        @($global:PcmSignInState.Calls)[0] | Should -BeExactly 'Set=False' -Because 'the marker says false: the next sign-in puts the option back first'
        Test-Path -LiteralPath $marker | Should -BeFalse
    }
    It 'Microsoft Graph interactive sign-in: a marker that is still there is never overwritten, the option is left as it is for this run, and the sign-in goes on' {
        $context = New-SignInContext -DisableWam $true -Name 'keep'
        $null = New-Item -ItemType Directory -Path $context.GraphOptionFolder -Force
        $marker = Join-Path $context.GraphOptionFolder 'pcm-graphoption-restore.json'
        [IO.File]::WriteAllText($marker, '{"Previous":true}')
        $global:PraFakeGraphWamOption = $false
        $env:PCM_OWN_CONSOLE = '1'
        InModuleScope PRA.Cloud -Parameters @{ Context = $context } {
            param($Context)
            Mock Test-PcmNonInteractiveProcess { $false }
            Mock Get-PcmCloudModuleReport { [pscustomobject]@{ Ok = $true; Messages = @(); Graph = [pscustomobject]@{ Ok = $true; Version = '2.41.1'; Message = ''; Skipped = @() }; Exo = [pscustomobject]@{ Ok = $true; Version = '3.10.1'; Message = '' } } }
            Mock Get-PcmVerifiedModule { [pscustomobject]@{ Name = $Name; ManifestPath = ('C:\Modules\' + $Name + '.psd1'); ModuleBase = ('C:\Modules\' + $Name); Version = '2.41.1'; MinimumVersion = '' } }
            Mock Import-PcmVerifiedModule { }
            Mock Set-MgGraphOption { $global:PcmSignInState.Calls.Add('Set=' + $DisableLoginByWAM); throw 'SYNTHETIC: the option file is locked' }
            Mock Connect-MgGraph { $global:PcmSignInState.Calls.Add('Connect-MgGraph'); $global:PraFakeGraphAuth = [pscustomobject]@{ TenantId = '33333333-3333-3333-3333-333333333333'; ContextScope = 'Process'; Account = 'admin@contoso.com' } }
            Mock Connect-ExchangeOnline { $null = Add-PraFakeExoConnection }
            Mock Write-PcmConsoleNotice { $global:PcmSignInState.Notices.Add($Text) }
            try { $null = Connect-PcmCloud -Context $Context } finally { Disconnect-PcmCloud -Context $Context }
        }
        @($global:PcmSignInState.Calls) | Should -BeExactly @('Set=True', 'Connect-MgGraph') -Because 'one attempt to restore, no change of the option for this run, then the sign-in'
        [IO.File]::ReadAllText($marker) | Should -BeExactly '{"Previous":true}' -Because 'the original value is kept'
        [IO.File]::ReadAllText($context.LogFile) | Should -Match 'The Microsoft Graph option DisableLoginByWAM is left as it is for this sign-in: the file .*pcm-graphoption-restore\.json still keeps the value to put back'
        $global:PcmSignInState.Notices[0] | Should -BeLike '*a Microsoft sign-in window may open*' -Because 'the option was not changed, so the notice does not promise the browser'
    }
    It 'no marker when the option already has the wanted value (<Case>)' -ForEach @(
        @{ Case = 'already true, wanted true'; Previous = $true; Wanted = $true }
        @{ Case = 'already false, wanted false'; Previous = $false; Wanted = $false }) {
        $context = New-SignInContext -DisableWam $Wanted -Name 'nomarker'
        $global:PraFakeGraphWamOption = $Previous
        InModuleScope PRA.Cloud -Parameters @{ Context = $context } {
            param($Context)
            Mock Test-PcmNonInteractiveProcess { $false }
            Mock Get-PcmCloudModuleReport { [pscustomobject]@{ Ok = $true; Messages = @(); Graph = [pscustomobject]@{ Ok = $true; Version = '2.41.1'; Message = ''; Skipped = @() }; Exo = [pscustomobject]@{ Ok = $true; Version = '3.10.1'; Message = '' } } }
            Mock Get-PcmVerifiedModule { [pscustomobject]@{ Name = $Name; ManifestPath = ('C:\Modules\' + $Name + '.psd1'); ModuleBase = ('C:\Modules\' + $Name); Version = '2.41.1'; MinimumVersion = '' } }
            Mock Import-PcmVerifiedModule { }
            Mock Set-MgGraphOption { $global:PcmSignInState.Calls.Add('Set=' + $DisableLoginByWAM) }
            Mock Connect-MgGraph { throw 'SYNTHETIC: stop here' }
            try { Connect-PcmCloud -Context $Context } catch { $null = $_ }
        }
        @($global:PcmSignInState.Calls).Count | Should -Be 0
        Test-Path -LiteralPath (Join-Path $context.GraphOptionFolder 'pcm-graphoption-restore.json') | Should -BeFalse
    }
    It 'says nothing outside the console of the window, and the option follows Exo.DisableWAM wherever the run is (<Case>)' -ForEach @(
        @{ Case = 'not the window engine'; Own = $null }
        @{ Case = 'another value of the variable'; Own = 'true' }) {
        $context = New-SignInContext -DisableWam $true -Name 'quiet'
        $env:PCM_OWN_CONSOLE = $Own
        InModuleScope PRA.Cloud -Parameters @{ Context = $context } {
            param($Context)
            Mock Test-PcmNonInteractiveProcess { $false }
            Mock Get-PcmCloudModuleReport { [pscustomobject]@{ Ok = $true; Messages = @(); Graph = [pscustomobject]@{ Ok = $true; Version = '2.41.1'; Message = ''; Skipped = @() }; Exo = [pscustomobject]@{ Ok = $true; Version = '3.10.1'; Message = '' } } }
            Mock Get-PcmVerifiedModule { [pscustomobject]@{ Name = $Name; ManifestPath = ('C:\Modules\' + $Name + '.psd1'); ModuleBase = ('C:\Modules\' + $Name); Version = '2.41.1'; MinimumVersion = '' } }
            Mock Import-PcmVerifiedModule { }
            Mock Set-MgGraphOption { $global:PcmSignInState.Calls.Add('Set-MgGraphOption'); $global:PraFakeGraphWamOption = $DisableLoginByWAM }
            Mock Connect-MgGraph { $global:PcmSignInState.Calls.Add('Connect-MgGraph'); $global:PraFakeGraphAuth = [pscustomobject]@{ TenantId = '33333333-3333-3333-3333-333333333333'; ContextScope = 'Process'; Account = 'admin@contoso.com' } }
            Mock Connect-ExchangeOnline { $null = Add-PraFakeExoConnection }
            Mock Write-PcmConsoleNotice { $global:PcmSignInState.Calls.Add('Notice') }
            try { $null = Connect-PcmCloud -Context $Context } finally { Disconnect-PcmCloud -Context $Context }
        }
        @($global:PcmSignInState.Calls) | Should -BeExactly @('Set-MgGraphOption', 'Connect-MgGraph', 'Set-MgGraphOption')
    }
    It 'Exchange Online interactive sign-in: -DisableWAM follows Exo.DisableWAM and nothing else, and the notice says where it waits (<Case>)' -ForEach @(
        @{ Case = 'opt-in'; DisableWam = $true; Own = '1'; Notices = 1 }
        @{ Case = 'default'; DisableWam = $false; Own = '1'; Notices = 1 }
        @{ Case = 'default outside the window engine'; DisableWam = $false; Own = $null; Notices = 0 }) {
        $context = New-SignInContext -DisableWam $DisableWam -Name 'exo'
        $env:PCM_OWN_CONSOLE = $Own
        InModuleScope PRA.Cloud -Parameters @{ Context = $context } {
            param($Context)
            Mock Test-PcmNonInteractiveProcess { $false }
            Mock Get-PcmCloudModuleReport { [pscustomobject]@{ Ok = $true; Messages = @(); Graph = [pscustomobject]@{ Ok = $true; Version = '2.41.1'; Message = ''; Skipped = @() }; Exo = [pscustomobject]@{ Ok = $true; Version = '3.10.1'; Message = '' } } }
            Mock Get-PcmVerifiedModule { [pscustomobject]@{ Name = $Name; ManifestPath = ('C:\Modules\' + $Name + '.psd1'); ModuleBase = ('C:\Modules\' + $Name); Version = '2.41.1'; MinimumVersion = '' } }
            Mock Import-PcmVerifiedModule { }
            Mock Set-MgGraphOption { $global:PraFakeGraphWamOption = $DisableLoginByWAM }
            Mock Connect-MgGraph { $global:PraFakeGraphAuth = [pscustomobject]@{ TenantId = '33333333-3333-3333-3333-333333333333'; ContextScope = 'Process'; Account = 'admin@contoso.com' } }
            Mock Connect-ExchangeOnline { $global:PcmSignInState.Calls.Add('Connect-ExchangeOnline DisableWAM=' + [bool]$DisableWAM); $null = Add-PraFakeExoConnection }
            Mock Write-PcmConsoleNotice { if ($Text -like 'Exchange Online sign-in*') { $global:PcmSignInState.Notices.Add($Text) } }
            try { $null = Connect-PcmCloud -Context $Context } finally { Disconnect-PcmCloud -Context $Context }
        }
        @($global:PcmSignInState.Calls) | Should -BeExactly @('Connect-ExchangeOnline DisableWAM=' + $DisableWam)
        $global:PcmSignInState.Notices.Count | Should -Be $Notices
        if ($Notices) { $global:PcmSignInState.Notices[0] | Should -Match '^Exchange Online sign-in: ' }
    }
    It 'refuses an Exo.DisableWAM that is not a boolean before any module is checked or any sign-in is made' {
        $context = New-SignInContext -Name 'notbool'
        $context.Config.Exo.DisableWAM = 'yes'
        $failure = InModuleScope PRA.Cloud -Parameters @{ Context = $context } {
            param($Context)
            Mock Test-PcmNonInteractiveProcess { $false }
            Mock Get-PcmExoVerifiedModule { $global:PcmSignInState.Calls.Add('Verify Exo') }
            Mock Connect-MgGraph { $global:PcmSignInState.Calls.Add('Connect-MgGraph') }
            try { Connect-PcmCloud -Context $Context; '' } catch { $_.Exception.Message }
        }
        $failure | Should -BeExactly 'Exo.DisableWAM must be $true or $false.'
        $global:PcmSignInState.Calls.Count | Should -Be 0
        $path = Join-Path $script:Tree ('notbool-' + [guid]::NewGuid().ToString('N').Substring(0, 6) + '.psd1')
        [IO.File]::WriteAllText($path, "@{ Scope = @{ Mode = 'Auto' }; EntraConnect = @{ Mode = 'Manual' }; Exo = @{ DisableWAM = 'yes' } }", (New-Object Text.UTF8Encoding($true)))
        { Import-PcmConfiguration -Path $path -Root $script:Tree } | Should -Throw '*Exo.DisableWAM must be $true or $false*'
    }
    It 'shows the browser sign-in in the Setup light of an interactive sign-in when Exo.DisableWAM is on, and keeps the ordinary text otherwise' {
        $modules = @([pscustomobject]@{ Name = 'Microsoft.Graph.Authentication'; Version = [version]'2.41.1' }, [pscustomobject]@{ Name = 'ExchangeOnlineManagement'; Version = [version]'3.10.1' })
        $base = @{ Edition = 'Core'; Version = '7.6.1'; Modules = $modules; SignIn = 'Interactive'; Tenant = '33333333-3333-3333-3333-333333333333' }
        $on = (Get-PcmGuiPrerequisite -Request ($base + @{ DisableWam = $true })).Lights | Where-Object { $_.Name -eq 'Sign-in: interactive' }
        $off = (Get-PcmGuiPrerequisite -Request $base).Lights | Where-Object { $_.Name -eq 'Sign-in: interactive' }
        $on.Detail | Should -BeLike '*Exo.DisableWAM*browser*'
        $on.Status | Should -Be 'Warn'
        $off.Detail | Should -BeLike 'A Microsoft sign-in window opens when the run starts.*'
        $off.Status | Should -Be 'Ok'
    }
    It 'reads Exo.DisableWAM in the console with the rule of the engine: a value that is not a boolean is shown as invalid, never as the browser sign-in (<Case>)' -ForEach @(
        @{ Case = 'invalid'; Invalid = $true; Status = 'Fail'; Like = '*Exo.DisableWAM*must be $true or $false*' }
        @{ Case = 'valid'; Invalid = $false; Status = 'Ok'; Like = 'A Microsoft sign-in window opens when the run starts.*' }) {
        $modules = @([pscustomobject]@{ Name = 'Microsoft.Graph.Authentication'; Version = [version]'2.41.1' }, [pscustomobject]@{ Name = 'ExchangeOnlineManagement'; Version = [version]'3.10.1' })
        $request = @{ Edition = 'Core'; Version = '7.6.1'; Modules = $modules; SignIn = 'Interactive'; Tenant = '33333333-3333-3333-3333-333333333333'; DisableWam = $false; DisableWamInvalid = $Invalid }
        $light = (Get-PcmGuiPrerequisite -Request $request).Lights | Where-Object { $_.Name -eq 'Sign-in: interactive' }
        $light.Status | Should -Be $Status
        $light.Detail | Should -BeLike $Like
        $guiText = [IO.File]::ReadAllText((Join-Path $script:Source 'module\PRA.Gui.psm1'))
        $guiText | Should -Match '\$wamSetting = Get-PcmValue \$config\.Exo ''DisableWAM'' \$false'
        $guiText | Should -Match '\$request\.DisableWam = \(\$wamSetting -is \[bool\]\) -and \$wamSetting'
        $guiText | Should -Match '\$request\.DisableWamInvalid = \(\$wamSetting -isnot \[bool\]\)'
    }
}

Describe 'Release 2.3.0 - the Microsoft commands are called by the name of their module, the signature facts are compared exactly, the skipped Graph notice needs a usable version' -Tag 'Release230B' {
    It 'calls every command of Microsoft.Graph.Authentication with the name of its module, so that a function or alias of the same name in the session is never run in its place (static check of the production code)' {
        $path = Join-Path $script:Source 'module\PRA.Cloud.psm1'
        $ast = [System.Management.Automation.Language.Parser]::ParseFile($path, [ref]$null, [ref]$null)
        $names = 'Get-MgContext', 'Get-MgRequestContext', 'Set-MgRequestContext', 'Get-MgGraphOption', 'Set-MgGraphOption', 'Connect-MgGraph', 'Disconnect-MgGraph', 'Invoke-MgGraphRequest'
        $commands = @($ast.FindAll({ param($node) $node -is [System.Management.Automation.Language.CommandAst] }, $true))
        $bare = @($commands | Where-Object { $_.GetCommandName() -in $names })
        $bare | ForEach-Object { $_.Extent.Text } | Should -BeNullOrEmpty
        $qualified = @($commands | Where-Object { $name = $_.GetCommandName(); $name -and $name.StartsWith('Microsoft.Graph.Authentication\', [StringComparison]::Ordinal) })
        $qualified.Count | Should -BeGreaterOrEqual 18
        foreach ($command in $qualified) { ($command.GetCommandName() -replace '^Microsoft\.Graph\.Authentication\\', '') | Should -BeIn $names }
    }
    It 'compares the status of a signature and the name of the Newtonsoft signer exactly: another letter case is not trusted (<Name>)' -ForEach @(
        @{ Name = 'exact'; Status = 'Valid'; Signer = 'Json.NET (.NET Foundation)'; Ok = $true }
        @{ Name = 'status in another letter case'; Status = 'valid'; Signer = 'Json.NET (.NET Foundation)'; Ok = $false }
        @{ Name = 'signer in another letter case'; Status = 'Valid'; Signer = 'json.net (.net foundation)'; Ok = $false }) {
        $base = Join-Path $script:Tree ('exact-' + [guid]::NewGuid().ToString('N').Substring(0, 6))
        foreach ($relative in 'Microsoft.Graph.Authentication.psd1', 'Dependencies\Core\Newtonsoft.Json.dll') {
            $file = Join-Path $base $relative
            $null = New-Item -ItemType Directory -Path (Split-Path $file -Parent) -Force
            [IO.File]::WriteAllText($file, 'x')
        }
        $global:PcmVerifiedState = @{ Status = $Status; Signer = $Signer; Base = $base }
        try {
            $result = InModuleScope PRA.Cloud {
                Mock Get-PcmFileSignatureFact {
                    if ($Path -like '*Newtonsoft.Json.dll') { [pscustomobject]@{ Status = $global:PcmVerifiedState.Status; Signer = $global:PcmVerifiedState.Signer; Root = ('AB' * 20) } }
                    else { [pscustomobject]@{ Status = 'Valid'; Signer = 'Microsoft Corporation'; Root = '8F43288AD272F3103B6FB1428485EA3014C0BCFE' } }
                }
                Test-PcmModuleSignature -ModuleBase $global:PcmVerifiedState.Base -Module 'Microsoft.Graph.Authentication' -Version '2.41.1'
            }
        } finally { Remove-Variable -Name PcmVerifiedState -Scope Global -ErrorAction SilentlyContinue }
        $result.Ok | Should -Be $Ok -Because (@($result.Problems) -join '; ')
        if (-not $Ok) { @($result.Problems)[0] | Should -BeLike 'Dependencies\Core\Newtonsoft.Json.dll: *' }
    }
    It 'says the Graph versions that were left out only when a version is usable: no notice when the Graph report is not Ok, the notice when it is' -ForEach @(
        @{ Ok = $false; Notices = 0 }
        @{ Ok = $true; Notices = 1 }) {
        $path = Join-Path $script:Source 'Invoke-PraCloudMailbox.ps1'
        $function = [System.Management.Automation.Language.Parser]::ParseFile($path, [ref]$null, [ref]$null).Find({ param($node) $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -ceq 'Test-PcmCloudModuleAvailable' }, $true)
        $function | Should -Not -BeNullOrEmpty
        . ([scriptblock]::Create($function.Extent.Text))
        $context = @{ Config = @{ Exo = @{ MinModuleVersion = '3.10.1' }; Security = @{ AcceptedModuleFileHashes = @() } }; Warnings = 0 }
        $global:PcmVerifiedState = @{ GraphOk = $Ok }
        try {
            Mock Get-PcmCloudModuleReport { [pscustomobject]@{ Ok = [bool]$global:PcmVerifiedState.GraphOk; Messages = @('SYNTHETIC'); Graph = [pscustomobject]@{ Ok = [bool]$global:PcmVerifiedState.GraphOk; Version = $(if ($global:PcmVerifiedState.GraphOk) { '2.41.1' } else { '' }); Message = ''; Skipped = @() }; Exo = [pscustomobject]@{ Ok = $true; Version = '3.10.1'; Message = '' } } }
            Mock Write-PcmGraphSkippedNotice { }
            Mock Write-PcmItem { }
            $failure = try { Test-PcmCloudModuleAvailable; '' } catch { $_.Exception.Message }
        } finally { Remove-Variable -Name PcmVerifiedState -Scope Global -ErrorAction SilentlyContinue }
        Should -Invoke Write-PcmGraphSkippedNotice -Times $Notices -Exactly
        if ($Ok) { $failure | Should -BeExactly '' } else { $failure | Should -BeLike 'The cloud part cannot run on this computer.*' }
    }
}
