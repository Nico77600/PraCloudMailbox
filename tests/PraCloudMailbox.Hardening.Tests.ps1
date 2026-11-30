<#
.SYNOPSIS
    PRA Cloud Mailbox - HTML CSP hashes, IPC nonce/owner guard, built-in SID exclusion, Deny ACE warnings, UTC offset, operator SID and typed consents tests (Pester 5+, offline).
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
    Import-Module (Join-Path $script:Root 'module\PRA.Collect.psm1') -Force
    Mock ConvertTo-PcmAccountSid -ModuleName PRA.Collect { '' }
    $script:EntryScript = Join-Path $script:Root 'Invoke-PraCloudMailbox.ps1'
    $script:HostExe = (Get-Process -Id $PID).Path
    $script:FakeModules = Join-Path ([IO.Path]::GetTempPath()) ('PCM-HardMods-' + [guid]::NewGuid().ToString('N').Substring(0, 8))
    foreach ($spec in @(@{ Name = 'Microsoft.Graph.Authentication'; Version = '2.41.1' }, @{ Name = 'ExchangeOnlineManagement'; Version = '3.10.1' })) {
        $modDir = Join-Path $script:FakeModules "$($spec.Name)\$($spec.Version)"
        $null = New-Item -ItemType Directory -Path $modDir -Force
        [IO.File]::WriteAllText((Join-Path $modDir "$($spec.Name).psd1"), "@{ ModuleVersion = '$($spec.Version)'; RootModule = '$($spec.Name).psm1' }`n", [Text.UTF8Encoding]::new($false))
        [IO.File]::WriteAllText((Join-Path $modDir "$($spec.Name).psm1"), "# stub`n", [Text.UTF8Encoding]::new($false))
    }
}

AfterAll {
    if ($script:FakeModules -and (Test-Path -LiteralPath $script:FakeModules)) { Remove-Item -LiteralPath $script:FakeModules -Recurse -Force -ErrorAction SilentlyContinue }
    if ($script:Root -and (Test-Path -LiteralPath $script:Root)) { Remove-Item -LiteralPath $script:Root -Recurse -Force -ErrorAction SilentlyContinue }
    Restore-PcmGlobalState $script:GlobalBefore
}

Describe 'HTML report Content-Security-Policy meta and SHA-256 hashes' {
    It 'matches every inline script and style SHA-256 hash in <Template>' -ForEach @(
        @{ Template = 'package\templates\Report.template.html' }
        @{ Template = 'package\templates\GlobalReport.template.html' }
    ) {
        $raw = [IO.File]::ReadAllText((Join-Path $script:Repo $Template), [Text.Encoding]::UTF8)
        $meta = [regex]::Match($raw, '<meta\s+http-equiv="Content-Security-Policy"\s+content="([^"]+)">')
        $meta.Success | Should -BeTrue -Because $Template
        $csp = $meta.Groups[1].Value
        $csp | Should -Match "default-src 'none'"
        $csp | Should -Match "base-uri 'none'"
        $csp | Should -Match "form-action 'none'"
        $utf8 = New-Object Text.UTF8Encoding($false)
        foreach ($m in [regex]::Matches($raw, '<script(?![^>]*\btype=)[^>]*>([\s\S]*?)</script>')) {
            $lf = $m.Groups[1].Value -replace "`r`n", "`n"
            $h = [Convert]::ToBase64String([Security.Cryptography.SHA256]::HashData($utf8.GetBytes($lf)))
            $csp | Should -Match ([regex]::Escape("'sha256-$h'")) -Because "$Template inline script hash"
        }
        foreach ($m in [regex]::Matches($raw, '<style[^>]*>([\s\S]*?)</style>')) {
            $lf = $m.Groups[1].Value -replace "`r`n", "`n"
            $h = [Convert]::ToBase64String([Security.Cryptography.SHA256]::HashData($utf8.GetBytes($lf)))
            $csp | Should -Match ([regex]::Escape("'sha256-$h'")) -Because "$Template inline style hash"
        }
    }
}

Describe 'Operator identity SID and optional log UTC offset' {
    It 'formats operator identity with the Windows SID next to the account name' {
        $id = Get-PcmOperatorIdentity
        $id | Should -Match '\(S-1-\d+(?:-\d+)+\)\z'
    }

    It 'appends the local UTC offset to log timestamps only when Logging.TimestampOffset is true' {
        $dir = Join-Path $TestDrive 'log-offset'
        $null = New-Item -ItemType Directory -Path $dir -Force
        $logOff = Join-Path $dir 'off.log'
        $logOn = Join-Path $dir 'on.log'
        [IO.File]::WriteAllText($logOff, '')
        [IO.File]::WriteAllText($logOn, '')

        Write-PcmLog -Context @{ LogFile = $logOff; Config = @{ Logging = @{ TimestampOffset = $false } }; Warnings = 0; Issues = [Collections.Generic.List[object]]::new(); WarningList = [Collections.Generic.List[object]]::new() } -Message 'plain timestamp' -Level Detail
        Write-PcmLog -Context @{ LogFile = $logOn; Config = @{ Logging = @{ TimestampOffset = $true } }; Warnings = 0; Issues = [Collections.Generic.List[object]]::new(); WarningList = [Collections.Generic.List[object]]::new() } -Message 'offset timestamp' -Level Detail

        [IO.File]::ReadAllText($logOff) | Should -Match '^\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}\.\d{3} \[DETAIL\] plain timestamp'
        [IO.File]::ReadAllText($logOn) | Should -Match '^\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}\.\d{3} [+-]\d{2}:\d{2} \[DETAIL\] offset timestamp'
    }
}

Describe 'Console stop file nonce and owner verification' {
    It 'accepts a stop file owned by the current user with matching nonce and rejects wrong nonce' {
        $dir = Join-Path $TestDrive 'stop-nonce'
        $null = New-Item -ItemType Directory -Path $dir -Force
        $stopFile = Join-Path $dir 'run.stop'
        $prevStop = $env:PRA_STOP_FILE
        $prevNonce = $env:PRA_GUI_NONCE
        try {
            $env:PRA_STOP_FILE = $stopFile
            $env:PRA_GUI_NONCE = 'deadbeef12345678'
            [IO.File]::WriteAllText($stopFile, 'wrongnonce 2026-11-28T00:00:00Z')
            Test-PcmStopRequest | Should -BeFalse

            [IO.File]::WriteAllText($stopFile, 'deadbeef12345678 2026-11-28T00:00:00Z')
            Test-PcmStopRequest | Should -BeTrue
        } finally {
            $env:PRA_STOP_FILE = $prevStop
            $env:PRA_GUI_NONCE = $prevNonce
        }
    }
}

Describe 'Built-in trustee exclusion by SID and Deny ACE warnings' {
    It 'recognises well-known built-in and domain admin SIDs/RIDs and leaves normal user SIDs alone' {
        Test-PcmBuiltInSid -Sid 'S-1-5-18' | Should -BeTrue
        Test-PcmBuiltInSid -Sid 'S-1-5-10' | Should -BeTrue
        Test-PcmBuiltInSid -Sid 'S-1-5-32-544' | Should -BeTrue
        Test-PcmBuiltInSid -Sid 'S-1-5-21-1000-2000-3000-512' | Should -BeTrue
        Test-PcmBuiltInSid -Sid 'S-1-5-21-1000-2000-3000-519' | Should -BeTrue
        Test-PcmBuiltInSid -Sid 'S-1-5-21-1000-2000-3000-1105' | Should -BeFalse
    }

    It 'excludes built-in SIDs only when Collect.ExcludeBuiltInBySid is true' {
        $ctxOff = @{ Config = @{ Collect = @{ ExcludeTrustees = @(); ExcludeBuiltInBySid = $false } } }
        $ctxOn  = @{ Config = @{ Collect = @{ ExcludeTrustees = @(); ExcludeBuiltInBySid = $true } } }
        Test-PcmExcludedTrustee -Context $ctxOff -Trustee 'CONTOSO\CustomAdminAlias' -TrusteeSid 'S-1-5-21-1000-2000-3000-512' | Should -BeFalse
        Test-PcmExcludedTrustee -Context $ctxOn  -Trustee 'CONTOSO\CustomAdminAlias' -TrusteeSid 'S-1-5-21-1000-2000-3000-512' | Should -BeTrue
        Test-PcmExcludedTrustee -Context $ctxOn  -Trustee 'CONTOSO\Alice' -TrusteeSid 'S-1-5-21-1000-2000-3000-1105' | Should -BeFalse
    }
}

Describe 'Built-in and privileged accounts are excluded by SID, in any language' {
    BeforeAll {
        function script:Use-Culture([string]$Name, [scriptblock]$Body) {
            $before = [Threading.Thread]::CurrentThread.CurrentCulture
            try { [Threading.Thread]::CurrentThread.CurrentCulture = [Globalization.CultureInfo]::GetCultureInfo($Name); & $Body }
            finally { [Threading.Thread]::CurrentThread.CurrentCulture = $before }
        }
        function script:New-ExclusionContext($BuiltIn, [string[]]$Trustees = @()) {
            $collect = @{ ExpandGroupTrustees = $true; ExcludeTrustees = $Trustees; SharedPermissions = $true; TargetGroups = @('CN=G1') }
            if ($null -ne $BuiltIn) { $collect.ExcludeBuiltInBySid = $BuiltIn }
            @{ Config = @{ Exchange = @{ DomainController = '' }; Collect = $collect; Scope = @{ Mode = 'Auto'; GroupDN = '' } }
                Issues = (New-Object 'Collections.Generic.List[object]'); Excluded = (New-Object 'Collections.Generic.List[string]'); Server = '' }
        }
        $script:Domain = 'S-1-5-21-1000-2000-3000'
        function global:Get-MailboxPermission { param($Identity, $DomainController) }
        function global:Get-ADPermission { param($Identity, $DomainController) }
        function global:Get-Group { param($Identity, $DomainController) }
        function global:Get-Recipient { param($Identity, $DomainController) }
    }
    AfterAll { foreach ($name in 'Get-MailboxPermission', 'Get-ADPermission', 'Get-Group', 'Get-Recipient') { Remove-Item -LiteralPath "Function:\$name" -Force -ErrorAction SilentlyContinue } }

    It 'lists the privileged domain RIDs and built-in groups, whatever the letter case and the culture (<Culture>)' -ForEach @(@{ Culture = 'en-US' }, @{ Culture = 'fr-FR' }) {
        Use-Culture $Culture {
            foreach ($rid in 500, 502, 512, 516, 518, 519, 520, 521, 526, 527) {
                Test-PcmBuiltInSid -Sid ('{0}-{1}' -f $script:Domain, $rid) | Should -BeTrue -Because "RID $rid"
                Test-PcmBuiltInSid -Sid ('{0}-{1}' -f $script:Domain.ToLowerInvariant(), $rid) | Should -BeTrue -Because "RID $rid in lower case"
            }
            foreach ($builtin in 544, 548, 549, 550, 551) { Test-PcmBuiltInSid -Sid "S-1-5-32-$builtin" | Should -BeTrue -Because "S-1-5-32-$builtin" }
            foreach ($rid in 501, 513, 515, 1000, 1105, 5000) { Test-PcmBuiltInSid -Sid ('{0}-{1}' -f $script:Domain, $rid) | Should -BeFalse -Because "RID $rid" }
            Test-PcmBuiltInSid -Sid ('{0}-4-500' -f $script:Domain) | Should -BeFalse
            Test-PcmBuiltInSid -Sid 'not a sid' | Should -BeFalse
            Test-PcmBuiltInSid -Sid '' | Should -BeFalse
        }
    }

    It 'is on by default: in the default configuration, in the shipped configuration and when the key is absent, and it can be turned off' {
        (& (Get-Module PRA.Common) { Get-PcmDefaultConfiguration }).Collect.ExcludeBuiltInBySid | Should -BeTrue
        $shipped = Import-PcmConfiguration -Path (Join-Path $script:Root 'config\PraCloudMailbox.config.psd1') -Root $script:Root
        $shipped.Collect.ExcludeBuiltInBySid | Should -BeTrue
        @($shipped.Collect.ExcludeTrustees).Count | Should -Be 0
        Test-PcmExcludedTrustee -Context (New-ExclusionContext $null) -Trustee 'CONTOSO\Someone' -TrusteeSid "$script:Domain-500" | Should -BeTrue
        Test-PcmExcludedTrustee -Context (New-ExclusionContext $false) -Trustee 'CONTOSO\Someone' -TrusteeSid "$script:Domain-500" | Should -BeFalse
    }

    It 'excludes the built-in Administrator whatever the name of the account in this Windows language (<Name>, culture <Culture>)' -ForEach @(
        foreach ($culture in 'en-US', 'fr-FR') { foreach ($name in 'CONTOSO\Administrator', 'CONTOSO\Administrateur', 'contoso\ADMINISTRATEUR', 'CONTOSO\Administrador') { @{ Culture = $culture; Name = $name } } }
    ) {
        Use-Culture $Culture {
            $context = New-ExclusionContext $null
            Test-PcmExcludedTrustee -Context $context -Trustee $Name -TrusteeSid "$script:Domain-500" | Should -BeTrue
            Test-PcmExcludedTrustee -Context $context -Trustee $Name -TrusteeSid "$($script:Domain.ToLowerInvariant())-500" | Should -BeTrue
            Test-PcmExcludedTrustee -Context $context -Trustee $Name -TrusteeSid "$script:Domain-1105" | Should -BeFalse -Because 'a user called like the administrator but with an ordinary SID is kept'
        }
    }

    It 'leaves the privileged members out of an expanded group trustee and keeps the others, also when a member has no SID (<Case>)' -ForEach @(
        @{ Case = 'default'; BuiltIn = $null; Expected = @('boss', 'legacy') }
        @{ Case = 'turned off'; BuiltIn = $false; Expected = @('admin', 'boss', 'legacy') }
    ) {
        $shared = [pscustomobject]@{ Guid = 's1'; PrimarySmtpAddress = 'compta@contoso.com'; DistinguishedName = 'CN=compta,OU=PRA,DC=contoso,DC=com'; GrantSendOnBehalfTo = @() }
        Mock Get-MailboxPermission -ModuleName PRA.Collect { @([pscustomobject]@{ User = 'CONTOSO\Team'; AccessRights = @('FullAccess'); IsInherited = $false; Deny = $false }) }
        Mock Get-ADPermission -ModuleName PRA.Collect { @() }
        Mock Get-PcmDelegateListLink -ModuleName PRA.Collect { @() }
        Mock Get-PcmGroupMemberDn -ModuleName PRA.Collect { @('CN=admin', 'CN=boss', 'CN=legacy') }
        Mock Resolve-PcmTrustee -ModuleName PRA.Collect {
            $base = @{ Resolved = $true; Kind = 'User'; Upn = ($Trustee -replace '^CN=', '') + '@contoso.com'; Smtp = ($Trustee -replace '^CN=', '') + '@contoso.com'; Name = ($Trustee -replace '^CN=', ''); Dn = $Trustee; Note = '' }
            switch ($Trustee) {
                'CONTOSO\Team' { [pscustomobject]@{ Resolved = $true; Guid = 'g1'; Kind = 'Group'; Upn = $null; Smtp = 'team@contoso.com'; Name = 'Team'; Dn = 'CN=Team'; Note = ''; Sid = '' } }
                'CN=admin' { [pscustomobject]($base + @{ Guid = 'm1'; Sid = 'S-1-5-21-1000-2000-3000-500' }) }
                'CN=boss' { [pscustomobject]($base + @{ Guid = 'm2'; Sid = 'S-1-5-21-1000-2000-3000-1105' }) }
                default { [pscustomobject]($base + @{ Guid = 'm3' }) }
            }
        }
        $result = Get-PcmSharedPermission -Context (New-ExclusionContext $BuiltIn) -Mailbox $shared
        @($result.Permissions).Count | Should -Be 1
        $result.Permissions[0].trustee | Should -BeExactly 'CONTOSO\Team'
        @($result.Members | ForEach-Object { [string]$_.member_name } | Sort-Object) | Should -Be $Expected
    }

    It 'leaves the privileged members out of a target group and keeps the others (<Case>)' -ForEach @(
        @{ Case = 'default'; BuiltIn = $null; Expected = @('boss') }
        @{ Case = 'turned off'; BuiltIn = $false; Expected = @('admin', 'boss', 'domain-admin') }
    ) {
        Mock Get-Group -ModuleName PRA.Collect { [pscustomobject]@{ Name = 'G1'; SamAccountName = 'g1'; DistinguishedName = 'CN=G1'; DisplayName = 'G1'; Guid = '11111111-aaaa-4aaa-8aaa-000000000001'; Members = @('CN=admin', 'CN=boss', 'CN=domain-admin') } }
        Mock Get-Recipient -ModuleName PRA.Collect { throw 'not found' }
        Mock Get-PcmDirectoryObject -ModuleName PRA.Collect {
            $rid = @{ 'CN=admin' = 500; 'CN=boss' = 1105; 'CN=domain-admin' = 512 }[$DistinguishedName]
            $name = $DistinguishedName -replace '^CN=', ''
            [pscustomobject]@{ Class = 'User'; Name = $name; Sam = ''; Upn = "$name@contoso.com"; Smtp = "$name@contoso.com"; DisplayName = ''; Dn = $DistinguishedName
                Guid = ('aaaaaaaa-0000-4000-8000-{0:D12}' -f $rid); Sid = ('S-1-5-21-1000-2000-3000-{0}' -f $rid) }
        }
        $result = Get-PcmTargetGroup -Context (New-ExclusionContext $BuiltIn)
        @($result.Groups).Count | Should -Be 1
        @($result.Members | ForEach-Object { [string]$_.member_name } | Sort-Object) | Should -Be $Expected
        @($result.Warnings).Count | Should -Be 0
    }

    It 'leaves a built-in SendOnBehalf, SendAs or FullAccess trustee out by its SID and keeps an ordinary user (<Case>)' -ForEach @(
        @{ Case = 'default'; BuiltIn = $null; Expected = @('CN=boss', 'CONTOSO\boss-fa', 'CONTOSO\boss-sa') }
        @{ Case = 'turned off'; BuiltIn = $false; Expected = @('CN=admin', 'CN=boss', 'CONTOSO\admin-fa', 'CONTOSO\admin-sa', 'CONTOSO\boss-fa', 'CONTOSO\boss-sa') }
    ) {
        $shared = [pscustomobject]@{ Guid = 's1'; PrimarySmtpAddress = 'compta@contoso.com'; DistinguishedName = 'CN=compta,OU=PRA,DC=contoso,DC=com'; GrantSendOnBehalfTo = @('CN=admin', 'CN=boss') }
        Mock Get-MailboxPermission -ModuleName PRA.Collect {
            @('CONTOSO\admin-fa', 'CONTOSO\boss-fa') | ForEach-Object { [pscustomobject]@{ User = $_; AccessRights = @('FullAccess'); IsInherited = $false; Deny = $false } }
        }
        Mock Get-ADPermission -ModuleName PRA.Collect {
            @('CONTOSO\admin-sa', 'CONTOSO\boss-sa') | ForEach-Object { [pscustomobject]@{ User = $_; ExtendedRights = @('Send-As'); IsInherited = $false; Deny = $false } }
        }
        Mock Get-PcmDelegateListLink -ModuleName PRA.Collect { @() }
        Mock ConvertTo-PcmAccountSid -ModuleName PRA.Collect { '' }
        Mock Resolve-PcmTrustee -ModuleName PRA.Collect {
            $short = ($Trustee -replace '^CN=', '') -replace '^CONTOSO\\', ''
            $rid = if ($short -like 'admin*') { 500 } else { 1105 }
            [pscustomobject]@{ Resolved = $true; Guid = "guid-$short"; Kind = 'User'; Upn = "$short@contoso.com"; Smtp = "$short@contoso.com"; Name = $short; Dn = "CN=$short"; Note = ''; Sid = ('S-1-5-21-1000-2000-3000-{0}' -f $rid) }
        }
        $result = Get-PcmSharedPermission -Context (New-ExclusionContext $BuiltIn) -Mailbox $shared
        @($result.Permissions | ForEach-Object { [string]$_.trustee } | Sort-Object) | Should -Be $Expected
    }

    It 'does not ask Windows to translate a distinguished name, and translates a name once per run (<Culture>)' -ForEach @(@{ Culture = 'en-US' }, @{ Culture = 'fr-FR' }) {
        Use-Culture $Culture {
            Mock ConvertTo-PcmAccountSid -ModuleName PRA.Collect { 'S-1-5-21-1000-2000-3000-1105' }
            $context = New-ExclusionContext $null
            Test-PcmExcludedTrustee -Context $context -Trustee 'CN=Alice,OU=Users,DC=contoso,DC=com' | Should -BeFalse
            Should -Invoke ConvertTo-PcmAccountSid -ModuleName PRA.Collect -Times 0 -Exactly
            Test-PcmExcludedTrustee -Context $context -Trustee 'CONTOSO\Alice' | Should -BeFalse
            Test-PcmExcludedTrustee -Context $context -Trustee 'contoso\ALICE' | Should -BeFalse
            Should -Invoke ConvertTo-PcmAccountSid -ModuleName PRA.Collect -Times 1 -Exactly
        }
    }

    It 'counts the built-in members of a target group, logs one line and warns once when a skipped account has a mailbox' {
        Mock Get-Group -ModuleName PRA.Collect { [pscustomobject]@{ Name = 'G1'; SamAccountName = 'g1'; DistinguishedName = 'CN=G1'; DisplayName = 'G1'; Guid = '11111111-aaaa-4aaa-8aaa-000000000001'; Members = @('CN=admin', 'CN=boss', 'CN=domain-admins') } }
        Mock Get-Recipient -ModuleName PRA.Collect {
            if ($Identity -eq 'CN=admin') { [pscustomobject]@{ RecipientTypeDetails = 'UserMailbox'; PrimarySmtpAddress = 'admin@contoso.com' } } else { throw 'not found' }
        }
        Mock Get-PcmDirectoryObject -ModuleName PRA.Collect {
            $rid = @{ 'CN=admin' = 500; 'CN=boss' = 1105; 'CN=domain-admins' = 512 }[$DistinguishedName]
            $name = $DistinguishedName -replace '^CN=', ''
            [pscustomobject]@{ Class = $(if ($name -eq 'domain-admins') { 'Group' } else { 'User' }); Name = $name; Sam = ''; Upn = "$name@contoso.com"; Smtp = "$name@contoso.com"; DisplayName = ''; Dn = $DistinguishedName
                Guid = ('aaaaaaaa-0000-4000-8000-{0:D12}' -f $rid); Sid = ('S-1-5-21-1000-2000-3000-{0}' -f $rid) }
        }
        Mock Write-PcmLog -ModuleName PRA.Collect { }
        $result = Get-PcmTargetGroup -Context (New-ExclusionContext $null)
        @($result.Members | ForEach-Object { [string]$_.member_name }) | Should -Be @('boss')
        @($result.Warnings).Count | Should -Be 1
        $result.Warnings[0] | Should -Match '1 built-in or privileged account\(s\) with a mailbox are skipped.*admin@contoso\.com'
        Should -Invoke Write-PcmLog -ModuleName PRA.Collect -Times 1 -Exactly -ParameterFilter { $Level -eq 'Detail' -and $Message -match '2 built-in or privileged member\(s\) skipped.*1 of them with a mailbox' }
    }

    It 'tells an object that does not exist by its HRESULT, whatever the language of the message (<Culture>)' -ForEach @(@{ Culture = 'en-US' }, @{ Culture = 'fr-FR' }) {
        Use-Culture $Culture {
            $hresult = [int]0x80072030
            $french = "Il n'y a pas d'objet de ce type sur le serveur."
            $direct = try { throw [System.Runtime.InteropServices.COMException]::new($french, $hresult) } catch { $_ }
            Test-PcmNotFoundError -ErrorRecord $direct | Should -BeTrue
            $inner = try { throw [System.InvalidOperationException]::new('Echec de la lecture.', [System.Runtime.InteropServices.COMException]::new($french, $hresult)) } catch { $_ }
            Test-PcmNotFoundError -ErrorRecord $inner | Should -BeTrue
            $other = try { throw [System.Runtime.InteropServices.COMException]::new("Le serveur n'est pas operationnel.", [int]0x8007203A) } catch { $_ }
            Test-PcmNotFoundError -ErrorRecord $other | Should -BeFalse
            $script:adsiException = [System.Runtime.InteropServices.COMException]::new($french, $hresult)
            Mock New-Object -ModuleName PRA.Collect -ParameterFilter { $TypeName -eq 'System.DirectoryServices.DirectoryEntry' } { throw $script:adsiException }
            $context = New-ExclusionContext $null
            Get-PcmDirectoryObject -Context $context -DistinguishedName 'CN=gone,DC=contoso,DC=com' -Strict | Should -BeNullOrEmpty
            @(Get-PcmUnreadableObjectWarning -Context $context).Count | Should -Be 0
        }
    }

    It 'warns once, with the count, about the mailboxes of accounts with adminCount = 1, and keeps every mailbox' {
        Mock Find-PcmAdminCountGuid -ModuleName PRA.Collect { @('GUID-ONE', 'guid-three') }
        $boxes = @('one', 'two', 'three') | ForEach-Object { [pscustomobject]@{ Guid = "guid-$_"; PrimarySmtpAddress = "$_@contoso.com"; SamAccountName = $_ } }
        $warning = @(Get-PcmPrivilegedMailboxWarning -Context (New-ExclusionContext $null) -Mailbox $boxes)
        $warning.Count | Should -Be 1
        $warning[0] | Should -Match '^2 mailbox\(es\) belong to accounts with adminCount = 1'
        $warning[0] | Should -Match 'one@contoso\.com; three@contoso\.com'
        $warning[0] | Should -Not -Match 'two@contoso\.com'
        @(Get-PcmPrivilegedMailboxWarning -Context (New-ExclusionContext $false) -Mailbox $boxes).Count | Should -Be 0
        Mock Find-PcmAdminCountGuid -ModuleName PRA.Collect { @() }
        @(Get-PcmPrivilegedMailboxWarning -Context (New-ExclusionContext $null) -Mailbox $boxes).Count | Should -Be 0
    }

    It 'says that the accounts with adminCount = 1 could not be listed, instead of failing' {
        Mock Find-PcmAdminCountGuid -ModuleName PRA.Collect { throw 'The server is not operational.' }
        $boxes = @([pscustomobject]@{ Guid = 'g1'; PrimarySmtpAddress = 'one@contoso.com'; SamAccountName = 'one' })
        $warning = @(Get-PcmPrivilegedMailboxWarning -Context (New-ExclusionContext $null) -Mailbox $boxes)
        $warning.Count | Should -Be 1
        $warning[0] | Should -Match 'could not be listed \(The server is not operational\.\).*kept in the snapshot'
    }

    It 'counts the directory objects that cannot be read in one warning, and does not count an object that does not exist' {
        $script:adsiFault = 'Access is denied.'
        Mock New-Object -ModuleName PRA.Collect -ParameterFilter { $TypeName -eq 'System.DirectoryServices.DirectoryEntry' } { throw $script:adsiFault }
        $context = New-ExclusionContext $null
        Get-PcmDirectoryObject -Context $context -DistinguishedName 'CN=a,OU=Protected,DC=contoso,DC=com' | Should -BeNullOrEmpty
        { Get-PcmDirectoryObject -Context $context -DistinguishedName 'CN=b,OU=Protected,DC=contoso,DC=com' -Strict } | Should -Throw '*Access is denied*'
        Get-PcmDirectoryObject -Context $context -DistinguishedName 'CN=a,OU=Protected,DC=contoso,DC=com' | Should -BeNullOrEmpty
        $script:adsiFault = 'There is no such object on the server.'
        Get-PcmDirectoryObject -Context $context -DistinguishedName 'CN=gone,DC=contoso,DC=com' | Should -BeNullOrEmpty
        $warning = @(Get-PcmUnreadableObjectWarning -Context $context)
        $warning.Count | Should -Be 1
        $warning[0] | Should -Match '^2 Active Directory object\(s\) could not be read by the account of this Collect'
        $warning[0] | Should -Match 'CN=a,OU=Protected,DC=contoso,DC=com; CN=b,OU=Protected,DC=contoso,DC=com'
        $warning[0] | Should -Not -Match 'CN=gone'
        @(Get-PcmUnreadableObjectWarning -Context (New-ExclusionContext $null)).Count | Should -Be 0
    }
}

Describe 'Typed consents enforcement for -AcceptUnverifiedSnapshot' {
    It 'refuses -AcceptUnverifiedSnapshot in Apply mode when Security.TypedConsents is true and process is non-interactive' {
        $dir = Join-Path $TestDrive 'typed-consents'
        $storeDir = Join-Path $dir 'store'
        $null = New-Item -ItemType Directory -Path $storeDir, (Join-Path $storeDir 'backup'), (Join-Path $dir 'logs'), (Join-Path $dir 'reports') -Force
        $cfgPath = Join-Path $dir 'config.psd1'
        @"
@{
    Environment = 'PROD'
    Exchange = @{ Server = 'EX01.contoso.com' }
    Scope = @{ Mode = 'Auto' }
    Store = @{
        Path = '$((Join-Path $storeDir 'PraCloudMailbox.db').Replace("'","''"))'
        BackupFolder = '$((Join-Path $storeDir 'backup').Replace("'","''"))'
        JournalPath = '$((Join-Path $storeDir 'PraCloudMailbox-journal.db').Replace("'","''"))'
    }
    Cloud = @{ TenantId = '11111111-2222-3333-4444-555555555555'; Organization = 'contoso.onmicrosoft.com'; AppId = '22222222-2222-2222-2222-222222222222'; CertificateThumbprint = '0123456789ABCDEF0123456789ABCDEF01234567' }
    EntraConnect = @{ Mode = 'Manual' }
    Security = @{ TypedConsents = `$true }
    Logging = @{ Folder = '$((Join-Path $dir 'logs').Replace("'","''"))' }
    Report = @{ Enabled = `$true; Folder = '$((Join-Path $dir 'reports').Replace("'","''"))' }
}
"@ | Set-Content -LiteralPath $cfgPath -Encoding utf8

        $start = [Diagnostics.ProcessStartInfo]::new($script:HostExe)
        $start.UseShellExecute = $false; $start.RedirectStandardOutput = $true; $start.RedirectStandardError = $true; $start.CreateNoWindow = $true
        $start.Environment['PSModulePath'] = $script:FakeModules + [IO.Path]::PathSeparator + $env:PSModulePath
        $argsList = @('-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-File', $script:EntryScript, '-Action', 'Convert', '-Mode', 'Apply', '-AcceptUnverifiedSnapshot', '-Force', '-ConfigPath', $cfgPath)
        $start.Arguments = ($argsList | ForEach-Object { if ($_ -match '[\s"]') { '"' + ($_ -replace '"', '\"') + '"' } else { $_ } }) -join ' '
        $proc = [Diagnostics.Process]::Start($start)
        $out = $proc.StandardOutput.ReadToEndAsync(); $err = $proc.StandardError.ReadToEndAsync()
        $null = $proc.WaitForExit(60000)
        $text = $out.Result + "`n" + $err.Result
        $proc.ExitCode | Should -Be 1 -Because $text
        $text | Should -Match 'Security\.TypedConsents'
    }
}
