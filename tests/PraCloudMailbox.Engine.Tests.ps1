<#
.SYNOPSIS
    PRA Cloud Mailbox - PowerShell 7.6 floor, pre-bootstrap refusal, engine report and task engine availability signal tests (Pester 5+, offline).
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
    Import-Module (Join-Path $script:Root 'module\PRA.Gui.psm1') -Force
}

AfterAll {
    if ($script:Root -and (Test-Path -LiteralPath $script:Root)) { Remove-Item -LiteralPath $script:Root -Recurse -Force -ErrorAction SilentlyContinue }
    Restore-PcmGlobalState $script:GlobalBefore
}

Describe 'PowerShell 7.6 floor and pre-bootstrap refusal' {
    It 'keeps #Requires -Version 7.5 only on the entry script and places the coded 7.6 refusal before the integrity bootstrap' {
        $entryPath = Join-Path $script:Repo 'package\Invoke-PraCloudMailbox.ps1'
        $entryText = [IO.File]::ReadAllText($entryPath, [Text.Encoding]::UTF8)
        $entryText | Should -Match '(?m)^#Requires -Version 7\.5\r?$'
        $checkPos = $entryText.IndexOf('$PSVersionTable.PSVersion -lt [version]''7.6''')
        $bootPos = $entryText.IndexOf('# >>> PRA package integrity bootstrap')
        $checkPos | Should -BeGreaterThan 0
        $bootPos | Should -BeGreaterThan $checkPos
        $entryText.Substring($checkPos, $bootPos - $checkPos) | Should -Match 'PraCloudMailbox-engine\.log'
    }

    It 'requires PowerShell 7.6 in every other runtime file and the module manifest' {
        $otherFiles = @(
            'package\PraCloudMailbox.psm1',
            'package\module\Test-PackageIntegrity.ps1',
            'package\module\PRA.Common.psm1',
            'package\module\PRA.Store.psm1',
            'package\module\PRA.Collect.psm1',
            'package\module\PRA.Cloud.psm1',
            'package\module\PRA.Gui.psm1',
            'package\config\EntraConnect.sample.ps1'
        )
        foreach ($rel in $otherFiles) {
            $text = [IO.File]::ReadAllText((Join-Path $script:Repo $rel), [Text.Encoding]::UTF8)
            $text | Should -Match '(?m)^#Requires -Version 7\.6\r?$' -Because $rel
        }
        $manifest = Import-PowerShellDataFile (Join-Path $script:Repo 'package\PraCloudMailbox.psd1')
        $manifest.PowerShellVersion | Should -Be '7.6'
    }
}

Describe 'Runtime engine report' {
    It 'reports pwsh version, path and .NET runtime, omits cloud modules when asked, and flags 7.6.0-7.6.7 patch range' {
        $r10 = Get-PcmEngineReport -IncludeCloudModules:$false -VersionOverride ([version]'7.6.10') -PathOverride 'C:\Program Files\PowerShell\7\pwsh.exe'
        $r10.PwshVersion | Should -Be ([version]'7.6.10')
        $r10.Summary | Should -Match 'PowerShell 7\.6\.10'
        $r10.Summary | Should -Match 'pwsh\.exe'
        $r10.Modules.Count | Should -Be 0
        $r10.PatchWarning | Should -BeNullOrEmpty

        $r7 = Get-PcmEngineReport -IncludeCloudModules:$false -VersionOverride ([version]'7.6.7') -PathOverride 'C:\Program Files\PowerShell\7\pwsh.exe'
        $r7.PatchWarning | Should -Match 'older than 7\.6\.8'
    }
}

Describe 'Daily Collect task engine availability signal' {
    It 'turns the Daily Collect light red when the task engine is below 7.6 and amber when LastTaskResult is non-zero' {
        $mods = @([pscustomobject]@{ Name = 'Microsoft.Graph.Authentication'; Version = [version]'2.41.1' }, [pscustomobject]@{ Name = 'ExchangeOnlineManagement'; Version = [version]'3.10.1' })
        $cert = [pscustomobject]@{ Certificate = [pscustomobject]@{ Subject = 'CN=PRA'; NotAfter = [datetime]::Now.AddDays(90); HasPrivateKey = $true }; Store = 'CurrentUser' }

        $oldTask = [pscustomobject]@{ Found = $true; Text = 'Scheduled task "PraCloudMailbox Collect" found.'; EngineVersion = [version]'7.5.13'; LastTaskResult = 0 }
        $dOld = Get-PcmGuiPrerequisite -Request @{ Edition = 'Core'; Version = '7.6.10'; Modules = $mods; Certificate = $cert; Thumbprint = 'AA'; AppId = 'id'; ExchangeServer = 'EX01.contoso.com'; Task = $oldTask }
        $lightOld = $dOld.Lights | Where-Object { $_.Name -eq 'Daily Collect' }
        $lightOld.Status | Should -Be 'Fail'
        $lightOld.Detail | Should -Match 'below 7\.6'

        $errTask = [pscustomobject]@{ Found = $true; Text = 'Scheduled task "PraCloudMailbox Collect" found. Last run 2026-11-28 02:00: result code 1.'; EngineVersion = [version]'7.6.10'; LastTaskResult = 1 }
        $dErr = Get-PcmGuiPrerequisite -Request @{ Edition = 'Core'; Version = '7.6.10'; Modules = $mods; Certificate = $cert; Thumbprint = 'AA'; AppId = 'id'; ExchangeServer = 'EX01.contoso.com'; Task = $errTask }
        ($dErr.Lights | Where-Object { $_.Name -eq 'Daily Collect' }).Status | Should -Be 'Warn'

        $okTask = [pscustomobject]@{ Found = $true; Text = 'Scheduled task "PraCloudMailbox Collect" found.'; EngineVersion = [version]'7.6.10'; LastTaskResult = 0 }
        $dOk = Get-PcmGuiPrerequisite -Request @{ Edition = 'Core'; Version = '7.6.10'; Modules = $mods; Certificate = $cert; Thumbprint = 'AA'; AppId = 'id'; ExchangeServer = 'EX01.contoso.com'; Task = $okTask }
        ($dOk.Lights | Where-Object { $_.Name -eq 'Daily Collect' }).Status | Should -Be 'Ok'
    }
}
