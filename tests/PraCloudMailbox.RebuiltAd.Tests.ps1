<#
.SYNOPSIS
    PRA Cloud Mailbox - rebuilt-AD gate (Recover.RequireAdVerified / -AdVerified) and post-sync attribute comparison (POST_SYNC_DIFF) tests. Pester 5+, offline.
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
    Import-Module (Join-Path $script:Root 'module\PRA.Cloud.psm1') -Force
    $script:Entry = Join-Path $script:Root 'Invoke-PraCloudMailbox.ps1'
    $ast = [System.Management.Automation.Language.Parser]::ParseFile($script:Entry, [ref]$null, [ref]$null)
    foreach ($function in @($ast.EndBlock.Statements | Where-Object { $_ -is [System.Management.Automation.Language.FunctionDefinitionAst] -and
                $_.Name -in @('Confirm-PcmAdVerified', 'Write-PcmPostSyncFinding', 'Test-PcmRunOption', 'Get-PcmCommandLine', 'ConvertTo-PcmLiteral') })) {
        . ([scriptblock]::Create($function.Extent.Text))
    }
}

AfterAll {
    Restore-PcmGlobalState $script:GlobalBefore
}

Describe 'Rebuilt AD: Recover.RequireAdVerified configuration and gate' {
    It 'defaults Recover.RequireAdVerified to $false and accepts $true in any letter case' {
        $shipped = Import-PcmConfiguration -Path (Join-Path $script:Root 'config\PraCloudMailbox.config.psd1') -Root $script:Root
        $shipped.Recover.RequireAdVerified | Should -BeFalse

        $cfgPath = Join-Path $TestDrive 'ad-verified.psd1'
        Set-Content -LiteralPath $cfgPath -Encoding UTF8 -Value "@{ Scope = @{ Mode = 'Auto' }; EntraConnect = @{ Mode = 'Manual' }; recover = @{ requireadverified = `$true } }"
        $loaded = Import-PcmConfiguration -Path $cfgPath -Root $TestDrive
        $loaded.Recover.RequireAdVerified | Should -BeTrue
    }

    It 'does nothing when Recover.RequireAdVerified is $false' {
        $context = @{ Config = @{ Recover = @{ RequireAdVerified = $false } }; AdVerified = $false; RunOverrides = @(); Cancelled = $false; NoChangeMade = $false }
        { Confirm-PcmAdVerified } | Should -Not -Throw
        @($context.RunOverrides).Count | Should -Be 0
    }

    It 'records operator and UTC timestamp in RunOverrides when -AdVerified is passed' {
        Mock Write-PcmItem { }
        $context = @{ Config = @{ Recover = @{ RequireAdVerified = $true } }; AdVerified = $true; RunOverrides = @(); Cancelled = $false; NoChangeMade = $false }
        Confirm-PcmAdVerified
        @($context.RunOverrides).Count | Should -Be 1
        $context.RunOverrides[0] | Should -Match 'Recover\.RequireAdVerified = true: AD verified confirmed by .+ at \d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2} UTC \(-AdVerified\)'
    }

    It 'accepts typed AD VERIFIED in any letter case with surrounding spaces and records it' {
        Mock Test-PcmNonInteractiveProcess { $false }
        Mock Write-Host { }
        Mock Write-PcmItem { }
        Mock Read-Host { '  ad Verified  ' }
        $context = @{ Config = @{ Recover = @{ RequireAdVerified = $true } }; AdVerified = $false; RunOverrides = @(); Cancelled = $false; NoChangeMade = $false }
        Confirm-PcmAdVerified
        @($context.RunOverrides).Count | Should -Be 1
        $context.RunOverrides[0] | Should -Match 'typed AD VERIFIED'
    }

    It 'refuses wrong phrase or invisible character and sets Cancelled and NoChangeMade (<Case>)' -TestCases @(
        @{ Case = 'empty'; Typed = '' }
        @{ Case = 'wrong words'; Typed = 'YES' }
        @{ Case = 'zero-width space'; Typed = ('AD VERIFIED' + [char]0x200B) }
    ) {
        param($Case, $Typed)
        Mock Test-PcmNonInteractiveProcess { $false }
        Mock Write-Host { }
        $script:typedValue = $Typed
        Mock Read-Host { $script:typedValue }
        $context = @{ Config = @{ Recover = @{ RequireAdVerified = $true } }; AdVerified = $false; RunOverrides = @(); Cancelled = $false; NoChangeMade = $false }
        { Confirm-PcmAdVerified } | Should -Throw '*AD VERIFIED*not entered*nothing was changed*'
        $context.Cancelled | Should -BeTrue
        $context.NoChangeMade | Should -BeTrue
        @($context.RunOverrides).Count | Should -Be 0
    }

    It 'refuses in -NonInteractive mode when -AdVerified was not passed' {
        Mock Test-PcmNonInteractiveProcess { $true }
        $context = @{ Config = @{ Recover = @{ RequireAdVerified = $true } }; AdVerified = $false; RunOverrides = @(); Cancelled = $false; NoChangeMade = $false }
        { Confirm-PcmAdVerified } | Should -Throw '*-NonInteractive*AD VERIFIED*'
        $context.NoChangeMade | Should -BeTrue
    }

    It 'allows -AdVerified only on Recover and preserves it in Recover next-step command lines' {
        $Identity = ''; $CsvPath = ''; $SearchBase = ''; $Group = ''; $MaxObjects = 0; $Scope = 'All'; $Snapshot = [long]0; $Batch = 'abcd1234'; $Expect = ''; $Once = $false; $ResolveOnly = $false; $At = ''; $BaseConfigPath = ''; $ConfigPath = 'C:\x.psd1'
        $script:ConfigPathBound = $false
        $script:BoundOptions = @('Action', 'AdVerified')
        $Action = 'Convert'
        $context = @{ Root = 'C:\Tools'; AdVerified = $true; NoChangeMade = $false }
        { Test-PcmRunOption } | Should -Throw '*-AdVerified is for Recover*'
        $Action = 'Recover'
        { Test-PcmRunOption } | Should -Not -Throw
        (Get-PcmCommandLine -ActionName 'Recover' -ModeName 'Apply' -BatchId 'abcd1234' -KeepFilters) | Should -Match ' -AdVerified$'
        (Get-PcmCommandLine -ActionName 'Check' -BatchId 'abcd1234' -KeepFilters) | Should -Not -Match '-AdVerified'
    }
}

Describe 'Rebuilt AD: post-sync attribute comparison (POST_SYNC_DIFF)' {
    BeforeAll {
        $script:record = [pscustomobject]@{
            object_guid = 'a0000000-0000-0000-0000-000000000001'
            user_principal_name = 'alice@contoso.com'
            primary_smtp_address = 'alice.smith@contoso.com'
            email_addresses_json = (@('SMTP:alice.smith@contoso.com', 'smtp:alice@contoso.com', 'x500:/o=Contoso/ou=First/cn=alice') | ConvertTo-Json -Compress)
        }
    }

    It 'returns no finding when cloud MailUser matches snapshot (ignoring case) or omits attributes' {
        $same = [pscustomobject]@{
            UserPrincipalName = 'ALICE@CONTOSO.COM'
            PrimarySmtpAddress = 'Alice.Smith@Contoso.com'
            EmailAddresses = @('smtp:ALICE@contoso.com', 'SMTP:alice.smith@contoso.com', 'X500:/o=Contoso/ou=First/cn=alice')
        }
        @(Get-PcmPostSyncDifference -Record $script:record -State $same).Count | Should -Be 0

        $minimal = [pscustomobject]@{ Type = 'MailUser'; ExchangeGuid = '11111111-1111-1111-1111-111111111111' }
        @(Get-PcmPostSyncDifference -Record $script:record -State $minimal).Count | Should -Be 0
    }

    It 'warns with POST_SYNC_DIFF when UPN, PrimarySmtpAddress or proxy addresses differ and neutralises control/bidi characters' {
        $hostile = "evil`e[31m" + [char]0x202E + "@contoso.com"
        $changed = [pscustomobject]@{
            UserPrincipalName = $hostile
            PrimarySmtpAddress = 'other@contoso.com'
            EmailAddresses = @('SMTP:other@contoso.com', 'smtp:injected@contoso.com', 'x500:/o=Contoso/ou=First/cn=alice')
        }
        $diffs = @(Get-PcmPostSyncDifference -Record $script:record -State $changed)
        $diffs.Count | Should -Be 3
        ($diffs | ForEach-Object { $_.Code } | Select-Object -Unique) | Should -Be @('POST_SYNC_DIFF')
        $upnDiff = $diffs | Where-Object { $_.Attribute -eq 'UserPrincipalName' } | Select-Object -First 1
        $upnDiff.Message | Should -Match 'POST_SYNC_DIFF: UserPrincipalName'
        $upnDiff.Message | Should -Not -Match "`e|\u202E"
        $smtpDiff = $diffs | Where-Object { $_.Attribute -eq 'PrimarySmtpAddress' } | Select-Object -First 1
        $smtpDiff.Message | Should -Match 'other@contoso\.com'
        $smtpDiff.Message | Should -Match 'alice\.smith@contoso\.com'
        $proxyDiff = $diffs | Where-Object { $_.Attribute -eq 'EmailAddresses' } | Select-Object -First 1
        $proxyDiff.Message | Should -Match 'missing from cloud:'
        $proxyDiff.Message | Should -Match 'added after sync:.*smtp:injected@contoso\.com'
    }

    It 'records POST_SYNC_DIFF in row Warnings, run log and journal via Write-PcmPostSyncFinding' {
        $script:journalCalls = [System.Collections.Generic.List[object]]::new()
        $script:logCalls = [System.Collections.Generic.List[string]]::new()
        function script:Write-PcmJournal { param($ObjectGuid, $Step, $Outcome, $Detail) [void]$script:journalCalls.Add([pscustomobject]@{ ObjectGuid = $ObjectGuid; Step = $Step; Outcome = $Outcome; Detail = $Detail }) }
        Mock Write-PcmLog { [void]$script:logCalls.Add($Message) }
        $context = @{ CurrentIdentity = '' }
        $entry = [pscustomobject]@{
            Item = [pscustomobject]@{ object_guid = $script:record.object_guid }
            Record = $script:record
            Row = [ordered]@{ Identity = 'alice@contoso.com'; Warnings = '' }
        }
        $state = [pscustomobject]@{ UserPrincipalName = 'renamed@contoso.com'; PrimarySmtpAddress = 'alice.smith@contoso.com'; EmailAddresses = @() }
        Write-PcmPostSyncFinding -Entry $entry -State $state
        $entry.Row.Warnings | Should -Match 'POST_SYNC_DIFF: UserPrincipalName'
        $script:logCalls.Count | Should -Be 1
        $script:journalCalls.Count | Should -Be 1
        $script:journalCalls[0].Step | Should -BeExactly 'PostSyncDiff'
        $script:journalCalls[0].Outcome | Should -BeExactly 'Info'
    }
}
