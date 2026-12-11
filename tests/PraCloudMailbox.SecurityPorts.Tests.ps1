<#
.SYNOPSIS
    Offline tests for folder ACL exposure (including Entra Connect script/credential), certificate key exposure,
    opt-in Windows Application events, console/log control-character escaping, CSV leading-space/bidi formula guard,
    GUI physical path enforcement and Console.NetworkProbes = Off.
.NOTES
    Author  : Nicolas Fabert
    Version : 2.2.0
#>
#Requires -Version 7.6

BeforeAll {
    . (Join-Path $PSScriptRoot 'GlobalState.ps1')
    $script:GlobalBefore = Save-PcmGlobalState
    $script:Repo = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '..'))
    . (Join-Path $PSScriptRoot 'IntegrityFixture.ps1')
    $script:Root = New-PcmTestPackage -Repository $script:Repo
    Import-Module (Join-Path $script:Root 'module\PRA.Common.psm1') -Force
    $script:Gui = Import-Module (Join-Path $script:Root 'module\PRA.Gui.psm1') -Force -PassThru
    $script:Work = Join-Path ([IO.Path]::GetTempPath()) ('SECPORT-' + [guid]::NewGuid().ToString('N').Substring(0, 8))
    $null = New-Item -ItemType Directory -Path $script:Work -Force
}

AfterAll {
    if ($script:Work -and [IO.Directory]::Exists($script:Work)) {
        Get-ChildItem -LiteralPath $script:Work -Recurse -Force -Directory -ErrorAction SilentlyContinue |
            Where-Object { $_.Attributes -band [IO.FileAttributes]::ReparsePoint } | ForEach-Object { [IO.Directory]::Delete($_.FullName) }
        Remove-Item -LiteralPath $script:Work -Recurse -Force -ErrorAction SilentlyContinue
    }
    Remove-PcmTestPackage $script:Root
    Restore-PcmGlobalState $script:GlobalBefore
}

Describe 'Console, log and CSV sanitisation' {
    It 'neutralises ESC, C0/C1 controls and bidirectional marks to hex markers in console and log while keeping single-line log structure' {
        $log = Join-Path $script:Work 'safe.log'
        $hostile = "Alice" + [char]27 + "[31mRED" + [char]0x202E + "live`r`nINJECTED"
        $console = & { Write-PcmLog -Context @{ LogFile = $log } -Message $hostile -Level Info } 6>&1 | ForEach-Object { [string]$_.MessageData.Message } | Out-String -NoNewline
        $console.Contains([string][char]27) | Should -BeFalse
        $console.Contains([string][char]0x202E) | Should -BeFalse
        $console | Should -Match '<0x1B>\[31mRED<0x202E>live \| INJECTED'

        $fileText = [IO.File]::ReadAllText($log)
        $fileText.Contains([string][char]27) | Should -BeFalse
        $fileText.Contains([string][char]0x202E) | Should -BeFalse
        @($fileText -split "`r`n" | Where-Object { $_ }).Count | Should -Be 1
        $fileText | Should -Match '<0x1B>\[31mRED<0x202E>live \| INJECTED'
    }

    It 'guards spreadsheet formulas after leading spaces, tabs or bidirectional marks' {
        ConvertTo-PcmCsvCell '=1+1' | Should -BeExactly "'=1+1"
        ConvertTo-PcmCsvCell '@SUM(A1)' | Should -BeExactly "'@SUM(A1)"
        ConvertTo-PcmCsvCell ' =1+1' | Should -BeExactly "' =1+1"
        ConvertTo-PcmCsvCell "   @SUM(A1)" | Should -BeExactly "'   @SUM(A1)"
        ConvertTo-PcmCsvCell ([string][char]0x202E + '=1+1') | Should -BeExactly '<0x202E>=1+1'
        ConvertTo-PcmCsvCell ([string][char]0xFEFF + '=1+1') | Should -BeExactly ("'" + [string][char]0xFEFF + '=1+1')
        ConvertTo-PcmCsvCell 'normal text' | Should -BeExactly 'normal text'
    }
}

Describe 'Release 2.3.0 - the CSV files show a control character as its placeholder, and keep the guard against a formula (production Common module)' -Tag 'Release230A' {
    It 'shows every control character and bidirectional mark of a cell as a hexadecimal placeholder, as the console and the log do: <Name>' -ForEach @(
        @{ Name = 'escape sequence'; Text = ('Alice' + [char]27 + '[31mRED'); Expected = 'Alice<0x1B>[31mRED' }
        @{ Name = 'bell and backspace'; Text = ('a' + [char]7 + 'b' + [char]8 + 'c'); Expected = 'a<0x07>b<0x08>c' }
        @{ Name = 'line breaks'; Text = ("first`r`nsecond`nthird"); Expected = 'first<0x0D><0x0A>second<0x0A>third' }
        @{ Name = 'C1 range'; Text = ('x' + [char]0x85 + 'y'); Expected = 'x<0x85>y' }
        @{ Name = 'bidirectional override in the middle'; Text = ('live' + [char]0x202E + 'txt'); Expected = 'live<0x202E>txt' }
        @{ Name = 'a tab inside is kept'; Text = "a`tb"; Expected = "a`tb" }
        @{ Name = 'a cell longer than the length of a console line is not cut'; Text = ('x' * 400); Expected = ('x' * 400) }) {
        ConvertTo-PcmCsvCell $Text | Should -BeExactly $Expected
    }
    It 'applies the placeholder before the formula guard, so that a control character in front of a formula does not hide it' {
        ConvertTo-PcmCsvCell ([string][char]13 + '=1+1') | Should -BeExactly '<0x0D>=1+1'
        ConvertTo-PcmCsvCell ([string][char]27 + '@SUM(A1)') | Should -BeExactly '<0x1B>@SUM(A1)'
        ConvertTo-PcmCsvCell "`t=1+1" | Should -BeExactly "'`t=1+1"
        ConvertTo-PcmCsvCell $null | Should -BeNullOrEmpty
        ConvertTo-PcmCsvCell '' | Should -BeExactly ''
    }
    It 'writes the placeholders in the per-run CSV file and in the global CSV files, one cell, no raw control character' {
        $csv = Join-Path $script:Work 'placeholders.csv'
        $context = @{ Action = 'Check'; Mode = 'Preview'; ExitCode = 0; CloudConnectFailed = $false; ResultStatus = ''
            Issues = (New-Object 'Collections.Generic.List[object]'); Rows = (New-Object 'Collections.Generic.List[object]'); SkippedMembers = @() }
        [void]$context.Rows.Add([ordered]@{ Identity = ('Bob' + [char]27 + '[2J' + [char]0x202E + 'cod.exe'); Kind = 'User'; ObjectGuid = 'g1'; Action = 'Check'; FinalStatus = 'Success'; Detail = "line one`r`nline two" })
        InModuleScope PRA.Common -Parameters @{ Context = $context; Csv = $csv } -ScriptBlock { param($Context, $Csv) Write-PcmReport -Context $Context -Reports @{ Csv = $Csv; Html = ''; CsvFailed = $false; HtmlFailed = $false } }
        $text = [IO.File]::ReadAllText($csv)
        $text | Should -Match 'Bob<0x1B>\[2J<0x202E>cod\.exe'
        $text | Should -Match 'line one<0x0D><0x0A>line two'
        $text.Contains([string][char]27) | Should -BeFalse
        $text.Contains([string][char]0x202E) | Should -BeFalse
        @($text -split "`r`n" | Where-Object { $_ }).Count | Should -Be 2 -Because 'a header and one row: a line break in a cell does not make a new line'
    }
}

Describe 'Release 2.3.0 - a batch ID that PowerShell would read as a number is quoted in the printed commands (production Common module)' -Tag 'Release230A' {
    It 'leaves bare only an ID that starts with a letter of a hexadecimal word, and quotes every other value so that PowerShell reads back the exact text: <Id>' -ForEach @(
        @{ Id = 'abcd1234'; Expected = 'abcd1234' }
        @{ Id = 'ABCD1234'; Expected = 'ABCD1234' }
        @{ Id = 'e4f5a6b7'; Expected = 'e4f5a6b7' }
        @{ Id = '96829e48'; Expected = "'96829e48'" }
        @{ Id = '00123456'; Expected = "'00123456'" }
        @{ Id = '1a2b3c4d'; Expected = "'1a2b3c4d'" }
        @{ Id = '12345678'; Expected = "'12345678'" }
        @{ Id = ''; Expected = "''" }
        @{ Id = "o'brien"; Expected = "'o''brien'" }
        @{ Id = ([string][char]0x2019 + 'x'); Expected = ("'" + [char]0x2019 + [char]0x2019 + "x'") }
        @{ Id = 'a b'; Expected = "'a b'" }) {
        $argument = ConvertTo-PcmBatchArgument $Id
        $argument | Should -BeExactly $Expected
        $round = & ([scriptblock]::Create('function Read-Batch { param([string]$Batch) $Batch }; Read-Batch -Batch ' + $argument))
        [string]$round | Should -BeExactly $Id
    }
    It 'is exported by the manifest, and used by every command line of the entry script and of the window' {
        (Get-Command ConvertTo-PcmBatchArgument -ErrorAction Stop).ModuleName | Should -Not -BeNullOrEmpty
        $entry = [IO.File]::ReadAllText((Join-Path $script:Repo 'package\Invoke-PraCloudMailbox.ps1'))
        $entry | Should -Match ([regex]::Escape("`$parts += '-Batch ' + (ConvertTo-PcmBatchArgument `$BatchId)"))
        $entry | Should -Not -Match '\$BatchId -match'
        $entry | Should -Not -Match 'Convert -Batch \$\(\$context\.BatchId\)'
        $entry | Should -Not -Match 'Recover -Batch \$Batch '
        $data = [IO.File]::ReadAllText((Join-Path $script:Repo 'package\module\PRA.Gui.Data.ps1'))
        $data | Should -Match 'ConvertTo-PcmBatchArgument \$options\[\$i\]'
        $cloud = [IO.File]::ReadAllText((Join-Path $script:Repo 'package\module\PRA.Cloud.psm1'))
        $cloud | Should -Match 'ConvertTo-PcmBatchArgument \$batch'
    }
}

Describe 'Folder exposure check and Entra Connect script/credential targets' {
    It 'reports non-trusted write and data-read SIDs with *SID icacls fix, and silences Security.AcceptedWriterSids' {
        $caseDir = Join-Path $script:Work 'exp-case'
        $null = New-Item -ItemType Directory -Path (Join-Path $caseDir 'data'), (Join-Path $caseDir 'logs'), (Join-Path $caseDir 'reports'), (Join-Path $caseDir 'scripts') -Force
        $ecScript = Join-Path $caseDir 'scripts\sync.ps1'
        $ecCred = Join-Path $caseDir 'scripts\sync.cred.xml'
        [IO.File]::WriteAllText($ecScript, '# script')
        [IO.File]::WriteAllText($ecCred, '<Objs/>')
        $cfgPath = Join-Path $caseDir 'cfg.psd1'
        [IO.File]::WriteAllText($cfgPath, "@{ Scope = @{ Mode = 'Auto' }; EntraConnect = @{ Mode = 'Script'; ScriptPath = '$ecScript'; CredentialPath = '$ecCred' }; Store = @{ Path = '$caseDir\data\s.db'; JournalPath = '$caseDir\data\j.db'; BackupFolder = '$caseDir\data' }; Logging = @{ Folder = '$caseDir\logs' }; Report = @{ Folder = '$caseDir\reports' } }")
        $cfg = Import-PcmConfiguration -Path $cfgPath -Root $caseDir

        $fakeAcl = {
            param($p)
            if ($p -eq $ecScript) {
                return @(
                    [pscustomobject]@{ Sid = 'S-1-5-18'; Allow = $true; Rights = [int64]0x1F01FF; Inherited = $false; InheritOnly = $false }
                    [pscustomobject]@{ Sid = 'S-1-5-32-545'; Allow = $true; Rights = [int64]0x2; Inherited = $true; InheritOnly = $false }
                )
            }
            if ($p -eq $ecCred) {
                return @(
                    [pscustomobject]@{ Sid = 'S-1-5-18'; Allow = $true; Rights = [int64]0x1F01FF; Inherited = $false; InheritOnly = $false }
                    [pscustomobject]@{ Sid = 'S-1-5-11'; Allow = $true; Rights = [int64]1; Inherited = $true; InheritOnly = $false }
                )
            }
            return @([pscustomobject]@{ Sid = 'S-1-5-18'; Allow = $true; Rights = [int64]0x1F01FF; Inherited = $false; InheritOnly = $false })
        }
        $fakeOwner = { param($p) 'S-1-5-32-544' }

        $res = Get-PcmFolderExposure -Root $caseDir -Config $cfg -CurrentSid 'S-1-5-21-1-2-3-1001' -ReadAcl $fakeAcl -ReadOwner $fakeOwner -PowerShellHome $caseDir
        $res.Findings.Count | Should -Be 2
        ($res.Findings | Where-Object { $_.Path -eq $ecScript }).Kind | Should -BeExactly 'Write'
        ($res.Findings | Where-Object { $_.Path -eq $ecScript }).Fix | Should -Match '\*S-1-5-32-545'
        ($res.Findings | Where-Object { $_.Path -eq $ecCred }).Kind | Should -BeExactly 'Read'
        ($res.Findings | Where-Object { $_.Path -eq $ecCred }).Fix | Should -Match '\*S-1-5-11'
        $res.Blocking.Count | Should -Be 2
        (Format-PcmExposureRefusal -Result $res) | Should -Match 'Security\.RequireProtectedFolders'

        # Accepting both SIDs silences both findings.
        $cfg.Security.AcceptedWriterSids = @('S-1-5-32-545', 'S-1-5-11')
        $silenced = Get-PcmFolderExposure -Root $caseDir -Config $cfg -CurrentSid 'S-1-5-21-1-2-3-1001' -ReadAcl $fakeAcl -ReadOwner $fakeOwner -PowerShellHome $caseDir
        $silenced.Findings.Count | Should -Be 0
    }
}

Describe 'Windows Application events (opt-in, off by default)' {
    It 'plans Off by default, Write when source exists, Register when elevated, and Warn when non-elevated' {
        Get-PcmWindowsEventPlan -Mode 'Off' -SourceExists $false -Elevated $true | Should -BeExactly 'Off'
        Get-PcmWindowsEventPlan -Mode 'Auto' -SourceExists $true -Elevated $false | Should -BeExactly 'Write'
        Get-PcmWindowsEventPlan -Mode 'Auto' -SourceExists $false -Elevated $true | Should -BeExactly 'Register'
        Get-PcmWindowsEventPlan -Mode 'Auto' -SourceExists $false -Elevated $false | Should -BeExactly 'Warn'
    }

    It 'writes events 5100, 5200, 5101 via sink without PII, and stays silent when Logging.WindowsEvents is Off' {
        $captured = [Collections.Generic.List[object]]::new()
        $ctx = @{
            RunId = '20261129-100000'; Action = 'Convert'; Mode = 'Apply'; Version = '2.2.0'; BatchId = 'b1'
            LogFile = (Join-Path $script:Work 'ev.log'); Warnings = 0; Issues = [Collections.Generic.List[object]]::new()
            Config = @{ Logging = @{ WindowsEvents = 'Auto' } }
            WindowsEventSink = { param($Id, $Type, $Text) [void]$captured.Add([pscustomobject]@{ Id = $Id; Type = $Type; Text = $Text }) }
        }
        Initialize-PcmWindowsEvent -Context $ctx -SourceExists $true -Elevated $false
        $ctx.WindowsEventState | Should -BeExactly 'Ready'
        Add-PcmOverride -Context $ctx -Id 'Force' -Text '-Force' -Origin 'command line'
        Write-PcmApplyStarted -Context $ctx
        Write-PcmApplyEnded -Context $ctx -Result ([pscustomobject]@{ Status = 'Success'; ExitCode = 0; SuccessCount = 2; ErrorCount = 0; PendingCount = 0; SkippedCount = 0; WarningCount = 0; Issues = @() })

        @($captured | ForEach-Object Id) | Should -Be @(5100, 5200, 5101)
        ($captured[0].Text) | Should -Match 'Run=20261129-100000'
        ($captured[1].Text) | Should -Match 'Override=Force'
        ($captured[2].Text) | Should -Match 'Status=Success'

        # Default Off writes nothing and warns nothing.
        $captured.Clear()
        $ctxOff = @{
            RunId = 'r2'; Action = 'Convert'; Mode = 'Apply'; Version = '2.2.0'; LogFile = ''
            Config = @{ Logging = @{ WindowsEvents = 'Off' } }
            WindowsEventSink = { param($Id, $Type, $Text) [void]$captured.Add($Id) }
        }
        Initialize-PcmWindowsEvent -Context $ctxOff -SourceExists $false -Elevated $false
        $ctxOff.WindowsEventState | Should -BeExactly 'Off'
        Write-PcmApplyStarted -Context $ctxOff
        $captured.Count | Should -Be 0
    }
}

Describe 'GUI physical path enforcement and Console.NetworkProbes = Off' {
    It 'refuses a junction escaping the configured report folder in Assert-PcmGuiUnder' {
        $reports = Join-Path $script:Work 'gui-reports'
        $outside = Join-Path $script:Work 'gui-outside'
        $null = New-Item -ItemType Directory -Path $reports, $outside -Force
        $secret = Join-Path $outside 'escape.html'
        [IO.File]::WriteAllText($secret, '<html></html>')
        $junction = Join-Path $reports 'link'
        $null = New-Item -ItemType Junction -Path $junction -Target $outside
        $escapedPath = Join-Path $junction 'escape.html'

        $inside = Join-Path $reports 'legit.html'
        [IO.File]::WriteAllText($inside, '<html></html>')

        $resolved = InModuleScope -ModuleName PRA.Gui -Parameters @{ P = $inside; F = $reports } -ScriptBlock { param($P, $F) Assert-PcmGuiUnder -Path $P -Folder $F }
        $resolved | Should -BeLike '*legit.html'

        { InModuleScope -ModuleName PRA.Gui -Parameters @{ P = $escapedPath; F = $reports } -ScriptBlock { param($P, $F) Assert-PcmGuiUnder -Path $P -Folder $F } } | Should -Throw '*Refused:*not inside*'
    }

    It 'accepts Console.NetworkProbes and Logging.WindowsEvents in any letter case' {
        $cfgPath = Join-Path $script:Work 'case-sec.psd1'
        [IO.File]::WriteAllText($cfgPath, "@{ Scope = @{ Mode = 'Auto' }; EntraConnect = @{ Mode = 'Manual' }; Logging = @{ WindowsEvents = 'auto' }; Console = @{ NetworkProbes = 'off' }; Security = @{ RequireProtectedFolders = `$true; AcceptedWriterSids = @('S-1-5-21-1-2-3-1001') } }")
        $cfg = Import-PcmConfiguration -Path $cfgPath -Root $script:Work
        $cfg.Logging.WindowsEvents | Should -BeExactly 'Auto'
        $cfg.Console.NetworkProbes | Should -BeExactly 'Off'
        $cfg.Security.RequireProtectedFolders | Should -BeTrue
        $cfg.Security.AcceptedWriterSids | Should -Be @('S-1-5-21-1-2-3-1001')
    }
}

Describe 'Certificate private key exposure' {
    It 'returns an empty Sids array when only trusted SIDs can access the key file, and reports non-trusted SIDs when present' {
        $cert = New-SelfSignedCertificate -Subject 'CN=PCM-Unit-KeyExposure-Test' -CertStoreLocation 'Cert:\CurrentUser\My' -KeyExportPolicy NonExportable -KeySpec Signature -NotAfter (Get-Date).AddDays(1)
        try {
            $cleanAcl = { param($p) @([pscustomobject]@{ Sid = 'S-1-5-18'; Allow = $true; Rights = [int64]0x1F01FF; Inherited = $false; InheritOnly = $false }) }
            $resClean = Get-PcmCertificateKeyExposure -Thumbprint $cert.Thumbprint -StoreLocation 'CurrentUser' -ReadAcl $cleanAcl
            $resClean.Found | Should -BeTrue
            $resClean.Exportable | Should -BeFalse
            ($null -ne $resClean.Sids) | Should -BeTrue
            $resClean.Sids.Count | Should -Be 0
            $ctxCert = @{ Warnings = 0; LogFile = ''; Issues = [Collections.Generic.List[object]]::new() }
            { Write-PcmCertificateWarning -Context $ctxCert -Thumbprint $cert.Thumbprint } | Should -Not -Throw
            $ctxCert.Warnings | Should -Be 0

            $exposedAcl = {
                param($p)
                @(
                    [pscustomobject]@{ Sid = 'S-1-5-18'; Allow = $true; Rights = [int64]0x1F01FF; Inherited = $false; InheritOnly = $false }
                    [pscustomobject]@{ Sid = 'S-1-5-32-545'; Allow = $true; Rights = [int64]0x120089; Inherited = $false; InheritOnly = $false }
                )
            }
            $resExposed = Get-PcmCertificateKeyExposure -Thumbprint $cert.Thumbprint -StoreLocation 'CurrentUser' -ReadAcl $exposedAcl
            $resExposed.Sids | Should -Contain 'S-1-5-32-545'
            $resExposed.Sids.Count | Should -Be 1
        } finally {
            Remove-Item -LiteralPath ("Cert:\CurrentUser\My\" + $cert.Thumbprint) -Force -ErrorAction SilentlyContinue
        }
    }
}
