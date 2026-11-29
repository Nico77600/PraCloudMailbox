<#
.SYNOPSIS
    Offline tests for package integrity reparse-tag rules, case-insensitive generated folders, cloud read errors and chain-only signature verification.
.NOTES
    Author  : Nicolas Fabert
    Version : 2.2.0
#>
#Requires -Version 7.6

BeforeAll {
    . (Join-Path $PSScriptRoot 'GlobalState.ps1')
    $script:GlobalBefore = Save-PcmGlobalState
    . (Join-Path $PSScriptRoot 'IntegrityFixture.ps1')
    $script:Repo = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '..'))
    $script:Source = Join-Path $script:Repo 'package'
    $script:VerifierPath = Join-Path $script:Source 'module\Test-PackageIntegrity.ps1'

    # Load only the helper function definitions from Test-PackageIntegrity.ps1 into this test scope.
    $ast = [Management.Automation.Language.Parser]::ParseFile($script:VerifierPath, [ref]$null, [ref]$null)
    foreach ($fn in $ast.FindAll({ param($n) $n -is [Management.Automation.Language.FunctionDefinitionAst] }, $true)) {
        if ($fn.Name -in @('Test-Ordinal', 'Test-OrdinalIn', 'Test-OrdinalIgnoreCaseIn', 'Test-ReparseTagAllowed', 'Get-ReadFailureCode', 'Test-ChainOnlySignature')) {
            Invoke-Expression $fn.Extent.Text
        }
    }

    $script:Work = Join-Path ([IO.Path]::GetTempPath()) ('PIPORT-' + [guid]::NewGuid().ToString('N').Substring(0, 8))
    $null = New-Item -ItemType Directory -Path $script:Work -Force
    $script:Fixture = Join-Path $script:Work 'fixture'
    New-PcmIntegrityFixture -SourcePackage $script:Source -Destination $script:Fixture -Changelog (Join-Path $script:Repo 'CHANGELOG.md') -IncludeChangelog
    $script:Pwsh = Join-Path $PSHOME 'pwsh.exe'
}

AfterAll {
    if ($script:Work -and [IO.Directory]::Exists($script:Work)) {
        Remove-Item -LiteralPath $script:Work -Recurse -Force -ErrorAction SilentlyContinue
    }
    Restore-PcmGlobalState $script:GlobalBefore
}

Describe 'Reparse-point tag allow-list' {
    It 'accepts non-redirecting cloud, dedup and WOF tags (<Label>)' -ForEach @(
        @{ Label = 'OneDrive base'; Tag = 0x9000001AL }
        @{ Label = 'OneDrive variant 1'; Tag = 0x9000101AL }
        @{ Label = 'OneDrive variant F'; Tag = 0x9000F01AL }
        @{ Label = 'Data deduplication'; Tag = 0x80000013L }
        @{ Label = 'WOF'; Tag = 0x80000017L }
    ) {
        Test-ReparseTagAllowed $Tag | Should -BeTrue
    }

    It 'refuses redirecting, name-surrogate and unknown tags (<Label>)' -ForEach @(
        @{ Label = 'Symbolic link'; Tag = 0xA000000CL }
        @{ Label = 'Mount point / junction'; Tag = 0xA0000003L }
        @{ Label = 'OneDrive with name-surrogate bit'; Tag = 0xB000001AL }
        @{ Label = 'AppExecLink'; Tag = 0x8000001BL }
        @{ Label = 'Unknown tag'; Tag = 0x80000099L }
    ) {
        Test-ReparseTagAllowed $Tag | Should -BeFalse
    }
}

Describe 'Generated folders and read failure codes' {
    It 'accepts generated folders at the package root regardless of letter case' {
        $case = Join-Path $script:Work 'case-gen'
        Copy-Item -LiteralPath $script:Fixture -Destination $case -Recurse
        foreach ($folder in 'DATA', 'Logs', 'RePoRtS') {
            $null = New-Item -ItemType Directory -Path (Join-Path $case $folder) -Force
            [IO.File]::WriteAllText((Join-Path $case "$folder\item.tmp"), 'generated')
        }
        $output = & $script:Pwsh -NoLogo -NoProfile -NonInteractive -File (Join-Path $case 'module\Test-PackageIntegrity.ps1') -Root $case -Distribution 2>&1
        $LASTEXITCODE | Should -Be 0 -Because ($output -join "`n")
    }

    It 'extracts Win32 error codes from Win32Exception and 0x8007xxxx HRESULT exceptions' {
        Get-ReadFailureCode ([ComponentModel.Win32Exception]::new(362)) | Should -Be 362
        $io = [IO.IOException]::new('cloud placeholder', [int]0x80070182)
        Get-ReadFailureCode $io | Should -Be 386
        Get-ReadFailureCode ([InvalidOperationException]::new('other')) | Should -Be 0
    }
}

Describe 'Chain-only signature verification fail-closed guards' {
    It 'refuses non-UnknownError status, wrong thumbprint, missing timestamp and malformed files' {
        $thumb = $global:PcmIntegrity.Signer
        $file = Join-Path $script:Work 'sample.ps1'
        [IO.File]::WriteAllBytes($file, [byte[]](0xEF, 0xBB, 0xBF) + [Text.Encoding]::UTF8.GetBytes("Write-Output 'hi'`r`n"))

        $validSig = [pscustomobject]@{ Status = 'HashMismatch'; SignerCertificate = [pscustomobject]@{ Thumbprint = $thumb }; TimeStamperCertificate = [pscustomobject]@{ Subject = 'TSA' } }
        Test-ChainOnlySignature -Signature $validSig -Path $file -Thumbprint $thumb | Should -BeFalse

        $wrongThumb = [pscustomobject]@{ Status = 'UnknownError'; SignerCertificate = [pscustomobject]@{ Thumbprint = '1111111111111111111111111111111111111111' }; TimeStamperCertificate = [pscustomobject]@{ Subject = 'TSA' } }
        Test-ChainOnlySignature -Signature $wrongThumb -Path $file -Thumbprint $thumb | Should -BeFalse

        $noStamp = [pscustomobject]@{ Status = 'UnknownError'; SignerCertificate = [pscustomobject]@{ Thumbprint = $thumb }; TimeStamperCertificate = $null }
        Test-ChainOnlySignature -Signature $noStamp -Path $file -Thumbprint $thumb | Should -BeFalse

        $unknownUnsigned = [pscustomobject]@{ Status = 'UnknownError'; SignerCertificate = [pscustomobject]@{ Thumbprint = $thumb }; TimeStamperCertificate = [pscustomobject]@{ Subject = 'TSA' } }
        Test-ChainOnlySignature -Signature $unknownUnsigned -Path $file -Thumbprint $thumb | Should -BeFalse
    }
}
