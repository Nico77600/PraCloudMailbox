<#
.SYNOPSIS
    PRA Cloud Mailbox - host topology, configuration shape warnings, Collect coverage guard and Schedule logging warning tests. Pester 5+, offline.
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
    Import-Module (Join-Path $script:Root 'module\PRA.Common.psm1') -Force
    Import-Module (Join-Path $script:Root 'module\PRA.Store.psm1') -Force
    Import-Module (Join-Path $script:Root 'module\PRA.Collect.psm1') -Force
    Import-Module (Join-Path $script:Root 'module\PRA.Cloud.psm1') -Force
    Import-Module (Join-Path $script:Root 'module\PRA.Gui.psm1') -Force
    $script:Entry = Join-Path $script:Root 'Invoke-PraCloudMailbox.ps1'
    $ast = [System.Management.Automation.Language.Parser]::ParseFile($script:Entry, [ref]$null, [ref]$null)
    foreach ($function in @($ast.EndBlock.Statements | Where-Object { $_ -is [System.Management.Automation.Language.FunctionDefinitionAst] -and
                $_.Name -eq 'Get-PcmCollectCoverageWarning' })) {
        . ([scriptblock]::Create($function.Extent.Text))
    }
}

AfterAll {
    Restore-PcmGlobalState $script:GlobalBefore
}

Describe 'Host topology warning and configuration' {
    It 'defaults Security.AcceptedHostTopology to $false and accepts $true in any letter case' {
        $shipped = Import-PcmConfiguration -Path (Join-Path $script:Root 'config\PraCloudMailbox.config.psd1') -Root $script:Root
        $shipped.Security.AcceptedHostTopology | Should -BeFalse

        $cfgPath = Join-Path $TestDrive 'topo.psd1'
        Set-Content -LiteralPath $cfgPath -Encoding UTF8 -Value "@{ Scope = @{ Mode = 'Auto' }; EntraConnect = @{ Mode = 'Manual' }; security = @{ acceptedhosttopology = `$true } }"
        (Import-PcmConfiguration -Path $cfgPath -Root $TestDrive).Security.AcceptedHostTopology | Should -BeTrue
    }

    It 'warns when domain-joined with private-key application certificate and never refuses' {
        $cfg = @{
            Cloud    = @{ SignIn = 'Certificate'; CertificateThumbprint = '0123456789ABCDEF0123456789ABCDEF01234567' }
            Security = @{ AcceptedHostTopology = $false }
        }
        $warn = Get-PcmHostTopologyWarning -Config $cfg -PartOfDomain $true -HasPrivateCert $true
        $warn | Should -Match 'joined to Active Directory'
        $warn | Should -Match 'Security\.AcceptedHostTopology'

        (Get-PcmHostTopologyWarning -Config $cfg -PartOfDomain $false -HasPrivateCert $true) | Should -BeNullOrEmpty
        (Get-PcmHostTopologyWarning -Config $cfg -PartOfDomain $true -HasPrivateCert $false) | Should -BeNullOrEmpty

        $cfg.Cloud.SignIn = 'Interactive'
        (Get-PcmHostTopologyWarning -Config $cfg -PartOfDomain $true -HasPrivateCert $true) | Should -BeNullOrEmpty

        $cfg.Cloud.SignIn = 'Certificate'
        $cfg.Security.AcceptedHostTopology = $true
        (Get-PcmHostTopologyWarning -Config $cfg -PartOfDomain $true -HasPrivateCert $true) | Should -BeNullOrEmpty
    }

    It 'marks the Setup certificate light Warn on a domain-joined host without blocking CanCloudBase' {
        $modules = @([pscustomobject]@{ Name = 'Microsoft.Graph.Authentication'; Version = [version]'2.41.1' }, [pscustomobject]@{ Name = 'ExchangeOnlineManagement'; Version = [version]'3.10.1' })
        $cert = [pscustomobject]@{ Store = 'CurrentUser'; Certificate = [pscustomobject]@{ Subject = 'CN=PRA'; HasPrivateKey = $true; NotAfter = [datetime]::Now.AddDays(180) } }
        $baseReq = @{
            Edition = 'Core'; Version = '7.6.0'; Modules = $modules; SignIn = 'Certificate'
            Thumbprint = '0123456789ABCDEF0123456789ABCDEF01234567'; AppId = '11111111-1111-1111-1111-111111111111'
            Tenant = '33333333-3333-3333-3333-333333333333'; Certificate = $cert; Task = [pscustomobject]@{ Found = $false; Text = '' }
        }
        $joined = Get-PcmGuiPrerequisite -Request ($baseReq + @{ PartOfDomain = $true; AcceptedHostTopology = $false })
        $joined.CanCloudBase | Should -BeTrue
        $light = @($joined.Lights | Where-Object { $_.Name -eq 'Sign-in: certificate' })[0]
        $light.Status | Should -Be 'Warn'
        $light.Detail | Should -Match 'domain-joined'

        $accepted = Get-PcmGuiPrerequisite -Request ($baseReq + @{ PartOfDomain = $true; AcceptedHostTopology = $true })
        (@($accepted.Lights | Where-Object { $_.Name -eq 'Sign-in: certificate' })[0]).Status | Should -Be 'Ok'

        $standalone = Get-PcmGuiPrerequisite -Request ($baseReq + @{ PartOfDomain = $false; AcceptedHostTopology = $false })
        (@($standalone.Lights | Where-Object { $_.Name -eq 'Sign-in: certificate' })[0]).Status | Should -Be 'Ok'
    }
}

Describe 'Configuration shape warnings' {
    It 'warns on unusual CertificateThumbprint length and IP or short EntraConnect.Server, and stays quiet on valid values' {
        $bad = @{
            Cloud        = @{ SignIn = 'Certificate'; CertificateThumbprint = 'SHORT123' }
            EntraConnect = @{ Mode = 'Remoting'; Server = '10.0.0.5' }
        }
        $w = @(Get-PcmConfigurationWarning -Config $bad -Action 'Recover')
        $w.Count | Should -Be 2
        ($w -join ' ') | Should -Match '40 hexadecimal'
        ($w -join ' ') | Should -Match 'IP address'

        $shortName = @{
            Cloud        = @{ SignIn = 'Certificate'; CertificateThumbprint = ('A' * 40) }
            EntraConnect = @{ Mode = 'Script'; Server = 'aadc01' }
        }
        $w2 = @(Get-PcmConfigurationWarning -Config $shortName -Action 'Recover')
        $w2.Count | Should -Be 1
        $w2[0] | Should -Match 'fully qualified domain name'

        $good = @{
            Cloud        = @{ SignIn = 'Certificate'; CertificateThumbprint = ('b' * 64) }
            EntraConnect = @{ Mode = 'Remoting'; Server = 'aadc01.contoso.com' }
        }
        @(Get-PcmConfigurationWarning -Config $good -Action 'Recover').Count | Should -Be 0

        $manual = @{
            Cloud        = @{ SignIn = 'Interactive'; CertificateThumbprint = 'SHORT' }
            EntraConnect = @{ Mode = 'Manual'; Server = 'aadc01' }
        }
        @(Get-PcmConfigurationWarning -Config $manual -Action 'Recover').Count | Should -Be 0
    }
}

Describe 'Collect coverage guard' {
    BeforeEach {
        $script:db = Join-Path $TestDrive ('cov-' + [guid]::NewGuid().ToString('N').Substring(0, 8) + '.db')
        $cn = Open-PcmStore -Path $script:db -Root $script:Root
        try {
            $scope1 = @{ Mode = 'Auto'; SearchBase = ''; GroupDN = ''; CsvPath = ''; Identity = ''; Filter = 'All'; IncludeUsers = $true; IncludeShared = $true; IncludeRoom = $false; IncludeEquipment = $false } | ConvertTo-Json -Compress
            $id = New-PcmSnapshot $cn @{ RunId = 'run-1'; Environment = 'TEST'; Account = 'CONTOSO\a'; ToolVersion = '2.2.0'; ExchangeServer = 'EX01'; ScopeJson = $scope1 }
            $rows = @(1..15 | ForEach-Object { [ordered]@{ object_guid = ('00000000-0000-0000-0000-{0:D12}' -f $_); kind = 'User'; primary_smtp_address = "u$_@contoso.com" } })
            $rows += @(16..20 | ForEach-Object { [ordered]@{ object_guid = ('00000000-0000-0000-0000-{0:D12}' -f $_); kind = 'Shared'; primary_smtp_address = "s$_@contoso.com" } })
            $null = Add-PcmRow $cn mailbox $id $rows
            Set-PcmSnapshotStatus $cn $id Complete @{ mailbox = 20 }
        } finally { Close-PcmStore $cn }
        $script:context = @{ Root = $script:Root; Config = @{ Store = @{ Path = $script:db; RefuseForeignObjects = $true }; Collect = @{ MaxDropPercent = 50 } } }
    }

    It 'warns when Collect scope changes compared to the previous complete snapshot' {
        $context = $script:context
        $newScope = @{ Mode = 'OU'; SearchBase = 'OU=Paris,DC=contoso,DC=com'; GroupDN = ''; CsvPath = ''; Identity = ''; Filter = 'All'; IncludeUsers = $true; IncludeShared = $true; IncludeRoom = $false; IncludeEquipment = $false } | ConvertTo-Json -Compress
        $w = @(Get-PcmCollectCoverageWarning -Count 20 -ByKind @{ User = 15; Shared = 5 } -ScopeJson $newScope)
        $w.Count | Should -Be 1
        $w[0] | Should -Match 'Collect scope changed since snapshot 1'
        $w[0] | Should -Match 'Mode: Auto -> OU'
    }

    It 'warns on a drop above 10 percent below MaxDropPercent and on a per-kind disappearance, and stays quiet on small changes' {
        $context = $script:context
        $sameScope = @{ Mode = 'Auto'; SearchBase = ''; GroupDN = ''; CsvPath = ''; Identity = ''; Filter = 'All'; IncludeUsers = $true; IncludeShared = $true; IncludeRoom = $false; IncludeEquipment = $false } | ConvertTo-Json -Compress
        @(Get-PcmCollectCoverageWarning -Count 19 -ByKind @{ User = 14; Shared = 5 } -ScopeJson $sameScope).Count | Should -Be 0

        $dropWarn = @(Get-PcmCollectCoverageWarning -Count 16 -ByKind @{ User = 12; Shared = 4 } -ScopeJson $sameScope)
        ($dropWarn -join ' ') | Should -Match '20% fewer than snapshot 1'
        ($dropWarn -join ' ') | Should -Match '12 user mailbox\(es\)'

        $zeroKind = @(Get-PcmCollectCoverageWarning -Count 15 -ByKind @{ User = 15 } -ScopeJson $sameScope)
        ($zeroKind -join ' ') | Should -Match '0 shared mailbox\(es\)'

        $oneObjScope = @{ Mode = 'Auto'; Identity = 'u1@contoso.com' } | ConvertTo-Json -Compress
        @(Get-PcmCollectCoverageWarning -Count 1 -ByKind @{ User = 1 } -ScopeJson $oneObjScope).Count | Should -Be 0
    }
}

Describe 'Schedule PowerShell logging warning' {
    It 'warns when ModuleLogging or Transcription policy is enabled and stays quiet when both are off' {
        (Get-PcmPowerShellLoggingWarning -Policies @{ ModuleLogging = $false; Transcription = $false }) | Should -BeNullOrEmpty
        (Get-PcmPowerShellLoggingWarning -Policies @{ ModuleLogging = $true; Transcription = $false }) | Should -Match 'ModuleLogging.*4103'
        (Get-PcmPowerShellLoggingWarning -Policies @{ ModuleLogging = $false; Transcription = $true }) | Should -Match 'Transcription'
        (Get-PcmPowerShellLoggingWarning -Policies @{ ModuleLogging = $true; Transcription = $true }) | Should -Match 'ModuleLogging and Transcription'
    }
}
