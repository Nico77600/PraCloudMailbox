<#
.SYNOPSIS
    SQLite library of the package: System.Data.SQLite 2.0.5 with the official SQLite 3.55.0 engine (offline; synthetic data only).
.DESCRIPTION
    Checks the files of lib\sqlite against the hashes of THIRD-PARTY-NOTICES.md, the engine and the wrapper that a process really loads, the loader (the engine is loaded by its
    full path; another System.Data.SQLite or engine is accepted only when identical), foreign keys after every open, and the read-only and missing-file semantics of Open-PcmStore. The stores of the frozen 2.1.1
    fixtures are the data. Every test works on a copy.
.NOTES
    Author  : Nicolas Fabert
    Version : 2.1.1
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
    $script:Source = Join-Path $script:Repo 'package'
    $script:Frozen = Join-Path $PSScriptRoot 'fixtures\frozen-2.1.1'
    $script:Work = Join-Path ([IO.Path]::GetTempPath()) ('PS-' + [guid]::NewGuid().ToString('N').Substring(0, 8))
    $null = New-Item -ItemType Directory -Path $script:Work -Force
    $script:Pwsh = Join-Path $PSHOME 'pwsh.exe'
    function script:Copy-Store([string]$Relative) {
        $folder = Join-Path $script:Work ([guid]::NewGuid().ToString('N').Substring(0, 6))
        $null = New-Item -ItemType Directory -Path $folder -Force
        $target = Join-Path $folder (Split-Path $Relative -Leaf)
        Copy-Item -LiteralPath (Join-Path $script:Frozen $Relative.Replace('/', '\')) -Destination $target
        $target
    }
    function script:Invoke-Child([string]$Body, [string[]]$Arguments) {
        $script = Join-Path $script:Work ('child-' + [guid]::NewGuid().ToString('N').Substring(0, 6) + '.ps1')
        [IO.File]::WriteAllText($script, "param(`$Root, `$Work)`nSet-StrictMode -Version Latest`n`$ErrorActionPreference = 'Stop'`n" +
            "Import-Module (Join-Path `$Root 'module\PRA.Common.psm1')`nImport-Module (Join-Path `$Root 'module\PRA.Store.psm1')`n" + $Body, [Text.UTF8Encoding]::new($true))
        $output = & $script:Pwsh -NoProfile -NonInteractive -File $script $script:Root $script:Work 2>&1
        [pscustomobject]@{ Code = $LASTEXITCODE; Text = (@($output) -join "`n") }
    }
    function script:Get-NativeModule {
        @([Diagnostics.Process]::GetCurrentProcess().Modules | Where-Object { $_.ModuleName -ieq 'e_sqlite3.dll' })
    }
    function script:Get-NoticeHash([string]$Text, [string]$FileName) {
        $line = @($Text -split "`r?`n" | Where-Object { $_.StartsWith('| `' + $FileName + '`', [StringComparison]::Ordinal) })
        $line.Count | Should -Be 1 -Because $FileName
        [regex]::Match($line[0], '`([0-9A-F]{64})`').Groups[1].Value
    }
}

AfterAll {
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    Remove-Item -LiteralPath $script:Work -Recurse -Force -ErrorAction SilentlyContinue
    Remove-PcmTestPackage $script:Root
    Restore-PcmGlobalState $script:GlobalBefore
}

Describe 'Release 2.2.0 - the SQLite files of the package' -Tag 'Release220Sqlite' {
    It 'holds the wrapper, its native engine and the README, and no SQLite.Interop.dll' {
        $library = Join-Path $script:Source 'lib\sqlite'
        @(Get-ChildItem -LiteralPath $library -Recurse -File | ForEach-Object { $_.FullName.Substring($library.Length + 1) } | Sort-Object) -join '|' |
            Should -BeExactly 'netstandard2.0\System.Data.SQLite.dll|netstandard2.0\x64\e_sqlite3.dll|README.txt'
    }
    It 'carries the versions of System.Data.SQLite 2.0.5 and SQLite 3.55.0 in the file properties' {
        $managed = Get-Item -LiteralPath (Join-Path $script:Source 'lib\sqlite\netstandard2.0\System.Data.SQLite.dll')
        $managed.VersionInfo.FileVersion | Should -BeExactly '2.0.5.0'
        [Reflection.AssemblyName]::GetAssemblyName($managed.FullName).Version | Should -Be ([version]'2.0.5.0')
        (Get-Item -LiteralPath (Join-Path $script:Source 'lib\sqlite\netstandard2.0\x64\e_sqlite3.dll')).VersionInfo.FileVersion | Should -BeExactly '3.55.0'
    }
    It 'matches the SHA-256 that THIRD-PARTY-NOTICES.md and the README of the folder publish' -ForEach @(
        @{ Notice = 'netstandard2.0\System.Data.SQLite.dll'; Relative = 'lib\sqlite\netstandard2.0\System.Data.SQLite.dll' }
        @{ Notice = 'netstandard2.0\x64\e_sqlite3.dll'; Relative = 'lib\sqlite\netstandard2.0\x64\e_sqlite3.dll' }
    ) {
        $actual = (Get-FileHash -LiteralPath (Join-Path $script:Source $Relative) -Algorithm SHA256).Hash
        Get-NoticeHash ([IO.File]::ReadAllText((Join-Path $script:Source 'THIRD-PARTY-NOTICES.md'))) $Notice | Should -BeExactly $actual
        [IO.File]::ReadAllText((Join-Path $script:Source 'lib\sqlite\README.txt')) | Should -Match ([regex]::Escape($actual))
    }
    It 'names the sources of both files and the SHA3-256 that sqlite.org publishes for the engine archive' {
        $notice = [IO.File]::ReadAllText((Join-Path $script:Source 'THIRD-PARTY-NOTICES.md'))
        foreach ($text in 'System.Data.SQLite 2.0.5', 'SQLite 3.55.0', 'sqlite-dll-win-x64-3550000.zip', '5f7a30b2c16df8173222e9f2d32713ee894c0b8bc71e378d5880043ed3820a14',
            '9D4AA5149A80D215FC2D1BEDFA7936E5AAFF96ECB9D55270D9C4D6109B0D7C90', 'https://www.nuget.org/packages/System.Data.SQLite/2.0.5', 'https://www.sqlite.org/download.html') {
            $notice | Should -Match ([regex]::Escape($text))
        }
        $notice | Should -Not -Match 'SQLite\.Interop|1\.0\.119'
    }
}

Describe 'Release 2.2.0 - the engine and the wrapper that the process loads' -Tag 'Release220Sqlite' {
    It 'reports SQLite 3.55.0, wrapper 2.0.5, and loads the engine of the package from its x64 folder' {
        $cn = Open-PcmStore -Path (Join-Path $script:Work 'engine.db') -Root $script:Root
        try {
            Invoke-PcmSql $cn 'SELECT sqlite_version()' -As Scalar | Should -BeExactly '3.55.0'
            $assembly = [AppDomain]::CurrentDomain.GetAssemblies() | Where-Object { $_.GetName().Name -eq 'System.Data.SQLite' }
            @($assembly).Count | Should -Be 1
            @($assembly)[0].GetName().Version | Should -Be ([version]'2.0.5.0')
            $native = @(Get-NativeModule)
            $native.Count | Should -Be 1
            [IO.Path]::GetFileName([IO.Path]::GetDirectoryName($native[0].FileName)) | Should -BeExactly 'x64'
            Invoke-PcmSql $cn 'PRAGMA integrity_check' -As Scalar | Should -BeExactly 'ok'
        } finally { Close-PcmStore $cn }
    }
    It 'can be called again without effect' {
        { Import-PcmSqlite -Root $script:Root; Import-PcmSqlite -Root (Join-Path $script:Work 'nowhere') } | Should -Not -Throw
        @(Get-NativeModule).Count | Should -Be 1
    }
    It 'refuses a System.Data.SQLite of another version that the process already holds, with a message that says what to do' {
        $result = Invoke-Child @'
$name = [Reflection.AssemblyName]::new('System.Data.SQLite')
$name.Version = [version]'1.0.119.0'
$null = [Reflection.Emit.AssemblyBuilder]::DefineDynamicAssembly($name, [Reflection.Emit.AssemblyBuilderAccess]::Run)
try { Import-PcmSqlite -Root $Root; 'NO-ERROR' } catch { 'ERROR: ' + $_.Exception.Message }
'@
        $result.Text | Should -Match 'ERROR: Another System\.Data\.SQLite \(1\.0\.119\.0'
        $result.Text | Should -Match 'new one'
    }
    It 'accepts a System.Data.SQLite 2.0.5 that the process already holds from another folder when the file is identical, and works with it' {
        $result = Invoke-Child @'
$other = Join-Path $Work 'same-wrapper'
$null = New-Item -ItemType Directory -Path $other -Force
$copy = Join-Path $other 'System.Data.SQLite.dll'
Copy-Item -LiteralPath (Join-Path $Root 'lib\sqlite\netstandard2.0\System.Data.SQLite.dll') -Destination $copy
Add-Type -LiteralPath $copy
try { Import-PcmSqlite -Root $Root; 'NO-ERROR' } catch { 'ERROR: ' + $_.Exception.Message }
$cn = New-Object System.Data.SQLite.SQLiteConnection('Data Source=:memory:')
$cn.Open()
$command = $cn.CreateCommand(); $command.CommandText = 'SELECT sqlite_version()'
$version = $command.ExecuteScalar()
$cn.Dispose()
$assembly = @([AppDomain]::CurrentDomain.GetAssemblies() | Where-Object { $_.GetName().Name -eq 'System.Data.SQLite' })
('RESULT|{0}|{1}|{2}' -f $version, $assembly.Count, $assembly[0].Location)
'@
        $result.Text | Should -Match 'NO-ERROR'
        $line = @($result.Text -split "`r?`n" | Where-Object { $_ -like 'RESULT|*' })
        $line.Count | Should -Be 1 -Because $result.Text
        $part = $line[0].Split('|')
        $part[1] | Should -BeExactly '3.55.0'
        $part[2] | Should -Be '1'
        $part[3] | Should -BeLike '*\same-wrapper\System.Data.SQLite.dll'
    }
    It 'refuses a System.Data.SQLite 2.0.5 that the process already holds from another folder when the bytes differ, and names both paths' {
        $result = Invoke-Child @'
$other = Join-Path $Work 'other-wrapper'
$null = New-Item -ItemType Directory -Path $other -Force
$foreign = Join-Path $other 'System.Data.SQLite.dll'
Copy-Item -LiteralPath (Join-Path $Root 'lib\sqlite\netstandard2.0\System.Data.SQLite.dll') -Destination $foreign
$stream = [IO.File]::Open($foreign, [IO.FileMode]::Append); $stream.WriteByte(0); $stream.Dispose()
Add-Type -LiteralPath $foreign
try { Import-PcmSqlite -Root $Root; 'NO-ERROR' } catch { 'ERROR: ' + $_.Exception.Message }
'FOREIGN|' + $foreign
'TOOL|' + [IO.Path]::GetFullPath((Join-Path $Root 'lib\sqlite\netstandard2.0\System.Data.SQLite.dll'))
'@
        $lines = @($result.Text -split "`r?`n")
        $foreign = @($lines | Where-Object { $_ -like 'FOREIGN|*' })[0].Substring(8)
        $tool = @($lines | Where-Object { $_ -like 'TOOL|*' })[0].Substring(5)
        $result.Text | Should -Match 'ERROR: Another copy of System\.Data\.SQLite'
        $result.Text | Should -Match ([regex]::Escape("($foreign)"))
        $result.Text | Should -Match ([regex]::Escape("($tool)"))
        $result.Text | Should -Match 'new one'
    }
    It 'accepts an identical SQLite engine that the process already holds from another folder, and uses it' {
        $result = Invoke-Child @'
$other = Join-Path $Work 'same-engine'
$null = New-Item -ItemType Directory -Path $other -Force
$copy = Join-Path $other 'e_sqlite3.dll'
Copy-Item -LiteralPath (Join-Path $Root 'lib\sqlite\netstandard2.0\x64\e_sqlite3.dll') -Destination $copy
$null = [Runtime.InteropServices.NativeLibrary]::Load($copy)
try { Import-PcmSqlite -Root $Root; 'NO-ERROR' } catch { 'ERROR: ' + $_.Exception.Message }
$cn = New-Object System.Data.SQLite.SQLiteConnection('Data Source=:memory:')
$cn.Open()
$command = $cn.CreateCommand(); $command.CommandText = 'SELECT sqlite_version()'
$version = $command.ExecuteScalar()
$cn.Dispose()
$module = @([Diagnostics.Process]::GetCurrentProcess().Modules | Where-Object { $_.ModuleName -ieq 'e_sqlite3.dll' })
('RESULT|{0}|{1}|{2}' -f $version, $module.Count, (@($module | ForEach-Object { $_.FileName }) -join ';'))
'@
        $result.Text | Should -Match 'NO-ERROR'
        $line = @($result.Text -split "`r?`n" | Where-Object { $_ -like 'RESULT|*' })
        $line.Count | Should -Be 1 -Because $result.Text
        $part = $line[0].Split('|')
        $part[1] | Should -BeExactly '3.55.0'
        $expected = (Get-FileHash -LiteralPath (Join-Path $script:Root 'lib\sqlite\netstandard2.0\x64\e_sqlite3.dll') -Algorithm SHA256).Hash
        $files = @($part[3].Split(';'))
        @($files | Where-Object { $_ -like '*\same-engine\e_sqlite3.dll' }).Count | Should -Be 1
        foreach ($file in $files) { (Get-FileHash -LiteralPath $file -Algorithm SHA256).Hash | Should -BeExactly $expected }
    }
    It 'refuses a SQLite engine that the process already holds when its bytes differ from the engine of the tool, even when no System.Data.SQLite is loaded yet, and names both paths' {
        $result = Invoke-Child @'
$other = Join-Path $Work 'other-engine'
$null = New-Item -ItemType Directory -Path $other -Force
$foreign = Join-Path $other 'e_sqlite3.dll'
Copy-Item -LiteralPath (Join-Path $Root 'lib\sqlite\netstandard2.0\x64\e_sqlite3.dll') -Destination $foreign
$stream = [IO.File]::Open($foreign, [IO.FileMode]::Append); $stream.WriteByte(0); $stream.Dispose()
$null = [Runtime.InteropServices.NativeLibrary]::Load($foreign)
try { Import-PcmSqlite -Root $Root; 'NO-ERROR' } catch { 'ERROR: ' + $_.Exception.Message }
'TOOL|' + [IO.Path]::GetFullPath((Join-Path $Root 'lib\sqlite\netstandard2.0\x64\e_sqlite3.dll'))
'@
        $tool = @(@($result.Text -split "`r?`n") | Where-Object { $_ -like 'TOOL|*' })[0].Substring(5)
        $result.Text | Should -Match 'ERROR: Another SQLite engine \(.*other-engine.*e_sqlite3\.dll\) is already loaded'
        $result.Text | Should -Match ([regex]::Escape("($tool)"))
        $result.Text | Should -Match 'new one'
    }
    It 'refuses a file named e_sqlite3.dll that is another native library, and reports an unreadable file as no hash' {
        $result = Invoke-Child @'
$other = Join-Path $Work 'renamed-engine'
$null = New-Item -ItemType Directory -Path $other -Force
$foreign = Join-Path $other 'e_sqlite3.dll'
Copy-Item -LiteralPath (Join-Path $env:SystemRoot 'System32\version.dll') -Destination $foreign
$null = [Runtime.InteropServices.NativeLibrary]::Load($foreign)
try { Import-PcmSqlite -Root $Root; 'NO-ERROR' } catch { 'ERROR: ' + $_.Exception.Message }
$hash = & (Get-Module PRA.Store) { Get-PcmSqliteFileHash -Path (Join-Path $env:TEMP 'no-such-folder\e_sqlite3.dll') }
'UNREADABLE|' + [bool]$hash
'@
        $result.Text | Should -Match 'ERROR: Another SQLite engine \(.*renamed-engine.*e_sqlite3\.dll\) is already loaded'
        $result.Text | Should -Match 'UNREADABLE\|False'
    }
    It 'accepts a second copy of the same release in one session, and refuses it when the copy holds other bytes' {
        $result = Invoke-Child @'
Import-PcmSqlite -Root $Root
$same = Join-Path $Work 'second-root'
$null = New-Item -ItemType Directory -Path $same -Force
Copy-Item -LiteralPath (Join-Path $Root 'lib') -Destination $same -Recurse
$changed = Join-Path $Work 'changed-root'
$null = New-Item -ItemType Directory -Path $changed -Force
Copy-Item -LiteralPath (Join-Path $Root 'lib') -Destination $changed -Recurse
$stream = [IO.File]::Open((Join-Path $changed 'lib\sqlite\netstandard2.0\System.Data.SQLite.dll'), [IO.FileMode]::Append); $stream.WriteByte(0); $stream.Dispose()
$store = Get-Module PRA.Store
& $store { $script:SqliteLoaded = $false }
try { Import-PcmSqlite -Root $same; 'SAME|NO-ERROR' } catch { 'SAME|ERROR: ' + $_.Exception.Message }
& $store { $script:SqliteLoaded = $false }
try { Import-PcmSqlite -Root $changed; 'CHANGED|NO-ERROR' } catch { 'CHANGED|ERROR: ' + $_.Exception.Message }
'@
        $result.Text | Should -Match 'SAME\|NO-ERROR'
        $result.Text | Should -Match 'CHANGED\|ERROR: Another copy of System\.Data\.SQLite'
    }
    It 'refuses a process that is not x64, with a message that says which PowerShell to run' {
        InModuleScope 'PRA.Store' { $script:SqliteLoaded = $false }
        try {
            Mock -ModuleName 'PRA.Store' Get-PcmProcessArchitecture { 'Arm64' }
            { Import-PcmSqlite -Root $script:Root } | Should -Throw -ExpectedMessage 'The SQLite engine of the tool is x64: run the x64 PowerShell (an ARM64 PowerShell cannot load it).'
            Mock -ModuleName 'PRA.Store' Get-PcmProcessArchitecture { 'X64' }
            { Import-PcmSqlite -Root $script:Root } | Should -Not -Throw
        } finally { InModuleScope 'PRA.Store' { $script:SqliteLoaded = $true } }
    }
    It 'reports the architecture of the running process' {
        InModuleScope 'PRA.Store' { Get-PcmProcessArchitecture } | Should -BeExactly ([Runtime.InteropServices.RuntimeInformation]::ProcessArchitecture.ToString())
    }
    It 'loads the engine by its full path: a file of the same name in the current folder or the PATH is never used (the integrity verifier guards the library folder)' {
        $result = Invoke-Child @'
$copy = Join-Path $Work 'decoy-root'
$null = New-Item -ItemType Directory -Path $copy -Force
Copy-Item -LiteralPath (Join-Path $Root 'lib') -Destination $copy -Recurse
$cwd = Join-Path $Work 'decoy-cwd'
$null = New-Item -ItemType Directory -Path $cwd -Force
foreach ($folder in (Join-Path $copy 'lib\sqlite\netstandard2.0'), (Join-Path $copy 'lib\sqlite'), $cwd) { [IO.File]::WriteAllBytes((Join-Path $folder 'e_sqlite3.dll'), [byte[]](1..64)) }
Set-Location $cwd
$env:PATH = $cwd + ';' + $env:PATH
Import-PcmSqlite -Root $copy
$cn = New-Object System.Data.SQLite.SQLiteConnection('Data Source=:memory:')
$cn.Open()
$command = $cn.CreateCommand(); $command.CommandText = 'SELECT sqlite_version()'
$version = $command.ExecuteScalar()
$cn.Dispose()
$module = @([Diagnostics.Process]::GetCurrentProcess().Modules | Where-Object { $_.ModuleName -ieq 'e_sqlite3.dll' })
('RESULT|{0}|{1}|{2}' -f $version, $module.Count, $module[0].FileName)
'@
        $result.Code | Should -Be 0 -Because $result.Text
        $line = @($result.Text -split "`r?`n" | Where-Object { $_ -like 'RESULT|*' })
        $line.Count | Should -Be 1 -Because $result.Text
        $part = $line[0].Split('|')
        $part[1] | Should -BeExactly '3.55.0'
        $part[2] | Should -Be '1'
        $part[3] | Should -BeLike '*\decoy-root\lib\sqlite\netstandard2.0\x64\e_sqlite3.dll'
    }
    It 'says what is wrong when the engine file is missing' {
        $result = Invoke-Child @'
$copy = Join-Path $Work 'missing-root'
$null = New-Item -ItemType Directory -Path $copy -Force
Copy-Item -LiteralPath (Join-Path $Root 'lib') -Destination $copy -Recurse
Remove-Item -LiteralPath (Join-Path $copy 'lib\sqlite\netstandard2.0\x64\e_sqlite3.dll')
try { Import-PcmSqlite -Root $copy; 'NO-ERROR' } catch { 'ERROR: ' + $_.Exception.Message }
'@
        $result.Text | Should -Match 'ERROR: SQLite library missing: .*e_sqlite3\.dll \(copy the whole lib folder of the tool\)\.'
    }
}

Describe 'Release 2.2.0 - foreign keys are on after every open' -Tag 'Release220Sqlite' {
    It 'is on for a new snapshot database, a new journal and a read-only open of an existing database' {
        $new = Open-PcmStore -Path (Join-Path $script:Work 'fk-new.db') -Root $script:Root
        $journal = Open-PcmStore -Path (Join-Path $script:Work 'fk-journal.db') -Root $script:Root -Kind Journal
        $readOnly = Open-PcmStore -Path (Copy-Store 'store/PraCloudMailbox.db') -Root $script:Root -ReadOnly
        try {
            foreach ($cn in $new, $journal, $readOnly) { [int64](Invoke-PcmSql $cn 'PRAGMA foreign_keys' -As Scalar) | Should -Be 1 }
        } finally { Close-PcmStore $new; Close-PcmStore $journal; Close-PcmStore $readOnly }
    }
    It 'is on for each of several connections opened in turn on the same file' {
        $path = Copy-Store 'store/PraCloudMailbox.db'
        foreach ($round in 1..3) {
            $cn = Open-PcmStore -Path $path -Root $script:Root
            try { [int64](Invoke-PcmSql $cn 'PRAGMA foreign_keys' -As Scalar) | Should -Be 1 } finally { Close-PcmStore $cn }
        }
    }
    It 'refuses a row that points to nothing and cascades a delete to the child rows' {
        $cn = Open-PcmStore -Path (Copy-Store 'store/PraCloudMailbox.db') -Root $script:Root
        try {
            $null = Invoke-PcmSql $cn 'CREATE TABLE parent_probe (id INTEGER PRIMARY KEY)'
            $null = Invoke-PcmSql $cn 'CREATE TABLE child_probe (id INTEGER PRIMARY KEY, parent_id INTEGER NOT NULL REFERENCES parent_probe(id) ON DELETE CASCADE)'
            { Invoke-PcmSql $cn 'INSERT INTO child_probe (id, parent_id) VALUES (1, 99)' } | Should -Throw
            $null = Invoke-PcmSql $cn 'INSERT INTO parent_probe (id) VALUES (7)'
            $null = Invoke-PcmSql $cn 'INSERT INTO child_probe (id, parent_id) VALUES (1, 7)'
            $null = Invoke-PcmSql $cn 'DELETE FROM parent_probe WHERE id = 7'
            Invoke-PcmSql $cn 'SELECT count(*) FROM child_probe' -As Scalar | Should -Be 0
            $before = [int64](Invoke-PcmSql $cn 'SELECT count(*) FROM mailbox WHERE snapshot_id = 1' -As Scalar)
            $before | Should -BeGreaterThan 0
            $null = Invoke-PcmSql $cn 'DELETE FROM snapshot WHERE id = 1'
            Invoke-PcmSql $cn 'SELECT count(*) FROM mailbox WHERE snapshot_id = 1' -As Scalar | Should -Be 0
            Invoke-PcmSql $cn 'SELECT count(*) FROM permission WHERE snapshot_id = 1' -As Scalar | Should -Be 0
            Invoke-PcmSql $cn 'SELECT count(*) FROM mailbox WHERE snapshot_id = 2' -As Scalar | Should -BeGreaterThan 0
        } finally { Close-PcmStore $cn }
    }
}

Describe 'Release 2.2.0 - read-only and missing-file opens keep their meaning' -Tag 'Release220Sqlite' {
    It 'opens read-only and refuses every write, and leaves the file as it was' {
        $path = Copy-Store 'store/PraCloudMailbox.db'
        $hash = (Get-FileHash -LiteralPath $path -Algorithm SHA256).Hash
        $cn = Open-PcmStore -Path $path -Root $script:Root -ReadOnly
        try {
            Invoke-PcmSql $cn 'SELECT count(*) FROM mailbox' -As Scalar | Should -BeGreaterThan 0
            { Invoke-PcmSql $cn "INSERT INTO meta (key, value) VALUES ('probe', 'x')" } | Should -Throw
            { Invoke-PcmSql $cn 'DELETE FROM mailbox' } | Should -Throw
            { Invoke-PcmSql $cn 'CREATE TABLE probe (x INTEGER)' } | Should -Throw
        } finally { Close-PcmStore $cn }
        (Get-FileHash -LiteralPath $path -Algorithm SHA256).Hash | Should -BeExactly $hash
    }
    It 'gives the tool error for a missing database and a missing journal in read-only mode, and creates nothing' {
        $snapshot = Join-Path $script:Work 'absent-snapshot.db'
        $journal = Join-Path $script:Work 'absent-journal.db'
        { Open-PcmStore -Path $snapshot -Root $script:Root -ReadOnly } | Should -Throw -ExpectedMessage 'Database not found: *Run -Action Collect -Mode Apply first*'
        { Open-PcmStore -Path $journal -Root $script:Root -Kind Journal -ReadOnly } | Should -Throw -ExpectedMessage 'Journal not found: * (it is written by Convert).'
        Test-Path -LiteralPath $snapshot | Should -BeFalse
        Test-Path -LiteralPath $journal | Should -BeFalse
    }
    It 'makes the wrapper itself refuse a missing file when FailIfMissing is set, and create it when it is not' {
        $missing = Join-Path $script:Work 'fail-if-missing.db'
        $builder = New-Object System.Data.SQLite.SQLiteConnectionStringBuilder
        $builder.DataSource = [string]$missing
        $builder.FailIfMissing = $true
        $cn = New-Object System.Data.SQLite.SQLiteConnection($builder.ToString())
        try { { $cn.Open() } | Should -Throw } finally { $cn.Dispose() }
        Test-Path -LiteralPath $missing | Should -BeFalse
        $builder.FailIfMissing = $false
        $cn = New-Object System.Data.SQLite.SQLiteConnection($builder.ToString())
        try { $cn.Open(); $cn.State.ToString() | Should -BeExactly 'Open' } finally { $cn.Dispose() }
        Test-Path -LiteralPath $missing | Should -BeTrue
    }
    It 'creates the database when it is opened for writing, and reads it back read-only' {
        $path = Join-Path $script:Work 'created.db'
        $cn = Open-PcmStore -Path $path -Root $script:Root
        Close-PcmStore $cn
        Test-Path -LiteralPath $path | Should -BeTrue
        $cn = Open-PcmStore -Path $path -Root $script:Root -ReadOnly
        try { Invoke-PcmSql $cn "SELECT value FROM meta WHERE key = 'schema_version'" -As Scalar | Should -Be '3' } finally { Close-PcmStore $cn }
    }
    It 'refuses a file that is not a database and leaves it free to delete' {
        $path = Join-Path $script:Work 'not-a-database.db'
        [IO.File]::WriteAllBytes($path, [byte[]](1..200))
        { Open-PcmStore -Path $path -Root $script:Root -ReadOnly } | Should -Throw
        { [IO.File]::Delete($path) } | Should -Not -Throw
    }
}

Describe 'Release 2.2.0 - SQLite open hardening: foreign objects, inert switches and pruning cascade' -Tag 'Release220Sqlite' {
    BeforeAll {
        $null = Import-PcmSqlite -Root $script:Root
        function script:Invoke-RawSqlite {
            param([Parameter(Mandatory)][string]$Path, [Parameter(Mandatory)][string]$Sql)
            $b = New-Object System.Data.SQLite.SQLiteConnectionStringBuilder
            $b.DataSource = $Path
            $raw = New-Object System.Data.SQLite.SQLiteConnection($b.ToString())
            $raw.Open()
            try {
                $cmd = $raw.CreateCommand()
                try { $cmd.CommandText = $Sql; $null = $cmd.ExecuteNonQuery() } finally { $cmd.Dispose() }
            } finally { $raw.Close(); $raw.Dispose() }
        }
        function script:Get-Digest($Connection, [long]$Id) {
            Get-PcmSnapshotDigest -Mailbox @(Read-PcmTable $Connection mailbox $Id) -Permission @(Read-PcmTable $Connection permission $Id) -Member @(Read-PcmTable $Connection group_member $Id)
        }
    }

    It 'refuses a snapshot database carrying a planted trigger by default and leaves the file bytes untouched' {
        $path = Copy-Store 'store/PraCloudMailbox.db'
        Invoke-RawSqlite -Path $path -Sql "CREATE TRIGGER planted_snap AFTER INSERT ON snapshot BEGIN UPDATE mailbox SET kind = 'Shared' WHERE snapshot_id < NEW.id; END"
        $before = (Get-FileHash -LiteralPath $path -Algorithm SHA256).Hash
        { Open-PcmStore -Path $path -Root $script:Root } | Should -Throw -ExpectedMessage "*trigger 'planted_snap'*Store.RefuseForeignObjects*"
        { Open-PcmStore -Path $path -Root $script:Root -ReadOnly } | Should -Throw -ExpectedMessage "*trigger 'planted_snap'*"
        (Get-FileHash -LiteralPath $path -Algorithm SHA256).Hash | Should -BeExactly $before
    }

    It 'keeps a planted snapshot trigger inert even when Store.RefuseForeignObjects is false, and reports it in Findings' {
        $path = Copy-Store 'store/PraCloudMailbox.db'
        Invoke-RawSqlite -Path $path -Sql "CREATE TRIGGER planted_snap AFTER INSERT ON snapshot BEGIN UPDATE mailbox SET kind = 'Shared' WHERE snapshot_id < NEW.id AND sam_account_name = 'adele.vance'; END"
        $findings = @()
        $cn = Open-PcmStore -Path $path -Root $script:Root -RefuseForeignObjects $false -Findings ([ref]$findings)
        try {
            @($findings | Where-Object { $_.Code -eq 'FOREIGN_TRIGGER' -and $_.Name -eq 'planted_snap' }).Count | Should -Be 1
            [int64](Invoke-PcmSql $cn 'PRAGMA trusted_schema' -As Scalar) | Should -Be 0
            $before = (@(Read-PcmTable $cn mailbox 2) | Where-Object sam_account_name -eq 'adele.vance').kind
            $before | Should -BeExactly 'User'
            $id = New-PcmSnapshot $cn @{ RunId = 'run-hardened-0003'; Environment = 'PROD'; Account = 'CONTOSO\pra.operator'; ToolVersion = '2.2.0'; ExchangeServer = 'SRV-EXCH01'; ScopeJson = '{}' }
            $id | Should -BeGreaterThan 2
            (@(Read-PcmTable $cn mailbox 2) | Where-Object sam_account_name -eq 'adele.vance').kind | Should -BeExactly 'User'
        } finally { Close-PcmStore $cn }
    }

    It 'refuses a journal carrying a planted trigger by default and keeps the trigger inert when overridden' {
        $path = Copy-Store 'store/PraCloudMailbox-journal.db'
        $expected = [IO.File]::ReadAllText((Join-Path $script:Frozen 'expected.json')) | ConvertFrom-Json
        Invoke-RawSqlite -Path $path -Sql "CREATE TRIGGER planted_jn AFTER INSERT ON batch_item BEGIN UPDATE batch_item SET entra_id = '90000000-0000-0000-0000-0000000000ff' WHERE batch_id = NEW.batch_id AND object_guid = NEW.object_guid; END"
        $before = (Get-FileHash -LiteralPath $path -Algorithm SHA256).Hash
        { Open-PcmStore -Path $path -Root $script:Root -Kind Journal } | Should -Throw -ExpectedMessage "*trigger 'planted_jn'*"
        (Get-FileHash -LiteralPath $path -Algorithm SHA256).Hash | Should -BeExactly $before
        $findings = @()
        $cn = Open-PcmStore -Path $path -Root $script:Root -Kind Journal -RefuseForeignObjects $false -Findings ([ref]$findings)
        try {
            @($findings | Where-Object { $_.Code -eq 'FOREIGN_TRIGGER' -and $_.Name -eq 'planted_jn' }).Count | Should -Be 1
            $batch = $expected.journal.convertInFlight
            Set-PcmBatchItem $cn $batch 'a0000000-0000-0000-0000-0000000000f1' @{ kind = 'User'; identity = 'new.user@contoso.com'; entra_id = '90000000-0000-0000-0000-000000000099'; status = 'Planned' }
            (Get-PcmBatchItem $cn $batch | Where-Object identity -eq 'new.user@contoso.com').entra_id | Should -BeExactly '90000000-0000-0000-0000-000000000099'
        } finally { Close-PcmStore $cn }
    }

    It 'refuses a journal view replacing a table by default, and disables view reads even when overridden' {
        $path = Copy-Store 'store/PraCloudMailbox-journal.db'
        $expected = [IO.File]::ReadAllText((Join-Path $script:Frozen 'expected.json')) | ConvertFrom-Json
        Invoke-RawSqlite -Path $path -Sql "DROP TABLE tenant_change; CREATE VIEW tenant_change AS SELECT id AS batch_id, 'GroupSoa' AS kind, '80000000-0000-0000-0000-0000000000ff' AS target_id, '{""forged"":true}' AS original_json, 0 AS restored, updated_utc AS updated_utc FROM batch"
        { Open-PcmStore -Path $path -Root $script:Root -Kind Journal } | Should -Throw -ExpectedMessage "*view 'tenant_change'*"
        { Open-PcmStore -Path $path -Root $script:Root -Kind Journal -ReadOnly } | Should -Throw -ExpectedMessage "*view 'tenant_change'*"
        $findings = @()
        $cn = Open-PcmStore -Path $path -Root $script:Root -Kind Journal -ReadOnly -RefuseForeignObjects $false -Findings ([ref]$findings)
        try {
            @($findings | Where-Object { $_.Code -eq 'FOREIGN_VIEW' -and $_.Name -eq 'tenant_change' }).Count | Should -Be 1
            { Get-PcmTenantChange $cn $expected.journal.convertInFlight } | Should -Throw
        } finally { Close-PcmStore $cn }
    }

    It 'refuses a virtual table in a database by default' {
        $path = Copy-Store 'store/PraCloudMailbox.db'
        Invoke-RawSqlite -Path $path -Sql 'CREATE VIRTUAL TABLE planted_vtab USING fts5(body)'
        { Open-PcmStore -Path $path -Root $script:Root } | Should -Throw -ExpectedMessage "*virtual table 'planted_vtab'*"
        { Open-PcmStore -Path $path -Root $script:Root -ReadOnly } | Should -Throw -ExpectedMessage "*virtual table 'planted_vtab'*"
    }

    It 'warns without refusing on an unknown regular table or index, and enables defensive mode on the connection' {
        $path = Copy-Store 'store/PraCloudMailbox.db'
        Invoke-RawSqlite -Path $path -Sql 'CREATE TABLE extra_notes (id INTEGER PRIMARY KEY, note TEXT); CREATE INDEX ix_extra_notes ON extra_notes (note)'
        $findings = @()
        $cn = Open-PcmStore -Path $path -Root $script:Root -ReadOnly -Findings ([ref]$findings) -QuickCheck
        try {
            @($findings | Where-Object { $_.Level -eq 'Warn' -and $_.Code -eq 'UNKNOWN_TABLE' -and $_.Name -eq 'extra_notes' }).Count | Should -Be 1
            @($findings | Where-Object { $_.Level -eq 'Warn' -and $_.Code -eq 'UNKNOWN_INDEX' -and $_.Name -eq 'ix_extra_notes' }).Count | Should -Be 1
            @($findings | Where-Object { $_.Code -eq 'QUICK_CHECK_FAILED' }).Count | Should -Be 0
        } finally { Close-PcmStore $cn }
        $rw = Open-PcmStore -Path $path -Root $script:Root
        try {
            { Invoke-PcmSql $rw "UPDATE sqlite_master SET name = 'x' WHERE name = 'extra_notes'" } | Should -Throw
        } finally { Close-PcmStore $rw }
    }

    It 'accepts legacy schema 1 and 2 fixtures and frozen 2.1.1 stores with zero schema findings and unchanged digests' {
        $legacy = Join-Path $PSScriptRoot 'fixtures\legacy'
        foreach ($case in @(
            @{ File = (Join-Path $legacy 'snapshot-schema1.db'); Kind = 'Snapshot' }
            @{ File = (Join-Path $legacy 'snapshot-schema2.db'); Kind = 'Snapshot' }
            @{ File = (Join-Path $legacy 'journal-schema1.db'); Kind = 'Journal' }
            @{ File = (Join-Path $script:Frozen 'store\PraCloudMailbox.db'); Kind = 'Snapshot' }
            @{ File = (Join-Path $script:Frozen 'store\PraCloudMailbox-journal.db'); Kind = 'Journal' }
        )) {
            $findings = @()
            $cn = Open-PcmStore -Path $case.File -Root $script:Root -Kind $case.Kind -ReadOnly -Findings ([ref]$findings) -QuickCheck
            try { @($findings).Count | Should -Be 0 -Because $case.File } finally { Close-PcmStore $cn }
        }
        $expected = [IO.File]::ReadAllText((Join-Path $script:Frozen 'expected.json')) | ConvertFrom-Json
        $cn = Open-PcmStore -Path (Join-Path $script:Frozen 'store\PraCloudMailbox.db') -Root $script:Root -ReadOnly
        try {
            foreach ($s in @($expected.snapshot.snapshots)) { Get-Digest $cn ([long]$s.id) | Should -BeExactly $s.digest }
        } finally { Close-PcmStore $cn }
    }

    It 'keeps Remove-PcmOldSnapshot cascade deletion working with triggers disabled' {
        $path = Copy-Store 'store/PraCloudMailbox.db'
        $cn = Open-PcmStore -Path $path -Root $script:Root
        try {
            $id3 = New-PcmSnapshot $cn @{ RunId = 'run-cascade-3'; Environment = 'PROD'; ToolVersion = '2.2.0'; ExchangeServer = 'SRV-EXCH01'; ScopeJson = '{}' }
            $null = Add-PcmRow $cn mailbox $id3 @([ordered]@{ object_guid = 'g-c3'; kind = 'User'; user_principal_name = 'c3@contoso.com'; primary_smtp_address = 'c3@contoso.com'; immutable_id = 'CCC=' })
            Set-PcmSnapshotStatus $cn $id3 Complete @{ mailbox = 1 }
            $beforeMailboxes = [int64](Invoke-PcmSql $cn 'SELECT count(*) FROM mailbox WHERE snapshot_id = 1' -As Scalar)
            $beforeMailboxes | Should -BeGreaterThan 0
            $removed = Remove-PcmOldSnapshot $cn 2
            $removed | Should -Be 1
            [int64](Invoke-PcmSql $cn 'SELECT count(*) FROM snapshot WHERE id = 1' -As Scalar) | Should -Be 0
            [int64](Invoke-PcmSql $cn 'SELECT count(*) FROM mailbox WHERE snapshot_id = 1' -As Scalar) | Should -Be 0
            [int64](Invoke-PcmSql $cn 'SELECT count(*) FROM permission WHERE snapshot_id = 1' -As Scalar) | Should -Be 0
            [int64](Invoke-PcmSql $cn 'SELECT count(*) FROM group_member WHERE snapshot_id = 1' -As Scalar) | Should -Be 0
            [int64](Invoke-PcmSql $cn 'SELECT count(*) FROM mailbox WHERE snapshot_id = 2' -As Scalar) | Should -BeGreaterThan 0
        } finally { Close-PcmStore $cn }
    }

    It 'defaults Store.RefuseForeignObjects to true for older configs and accepts false' {
        $dir = Join-Path $script:Work ('cfg-' + [guid]::NewGuid().ToString('N').Substring(0, 6))
        $null = New-Item -ItemType Directory -Path $dir -Force
        $oldCfg = Join-Path $dir 'old.psd1'
        [IO.File]::WriteAllText($oldCfg, "@{ Environment = 'TEST'; Scope = @{ Mode = 'Auto' }; Store = @{ Path = '$dir\db.db'; BackupFolder = '$dir\b'; JournalPath = '$dir\j.db' }; EntraConnect = @{ Mode = 'Manual' }; Logging = @{ Folder = '$dir\l' }; Report = @{ Folder = '$dir\r' } }", [Text.UTF8Encoding]::new($true))
        (Import-PcmConfiguration -Path $oldCfg -Root $script:Root).Store.RefuseForeignObjects | Should -BeTrue
        $offCfg = Join-Path $dir 'off.psd1'
        [IO.File]::WriteAllText($offCfg, "@{ Environment = 'TEST'; Scope = @{ Mode = 'Auto' }; Store = @{ Path = '$dir\db.db'; BackupFolder = '$dir\b'; JournalPath = '$dir\j.db'; RefuseForeignObjects = `$false }; EntraConnect = @{ Mode = 'Manual' }; Logging = @{ Folder = '$dir\l' }; Report = @{ Folder = '$dir\r' } }", [Text.UTF8Encoding]::new($true))
        (Import-PcmConfiguration -Path $offCfg -Root $script:Root).Store.RefuseForeignObjects | Should -BeFalse
    }
}

Describe 'Release 2.2.0 - SQLite load-redirection environment variable warnings' -Tag 'Release220Sqlite' {
    It 'warns on SQLite load-redirection environment variables regardless of letter case and returns nothing when unset' {
        @(Get-PcmSqliteEnvironmentWarning -Environment @{ PATH = 'C:\Windows'; TEMP = 'C:\Temp' }).Count | Should -Be 0
        $found = @(Get-PcmSqliteEnvironmentWarning -Environment @{
            'sqlite_configuredirectory'      = 'C:\other'
            'PRELOADSQLITE_BaseDirectory'    = 'C:\other'
            'PreLoadSQLite_LibraryFileNameOnly' = '1'
            'SQLite_NoPlugins'               = '1'
            'PreLoadSQLite_Empty'            = '   '
        })
        $found.Count | Should -Be 4
        @($found.Name) | Should -Contain 'sqlite_configuredirectory'
        @($found.Name) | Should -Contain 'PRELOADSQLITE_BaseDirectory'
        @($found.Name) | Should -Contain 'PreLoadSQLite_LibraryFileNameOnly'
        @($found.Name) | Should -Contain 'SQLite_NoPlugins'
    }

    It 'reads active variables from the real process environment in a child process' {
        $result = Invoke-Child @'
$env:PreLoadSQLite_BaseDirectory = 'C:\synthetic-path'
try {
    $w = @(Get-PcmSqliteEnvironmentWarning)
    'COUNT=' + $w.Count + ' NAMES=' + (@($w.Name) -join ',')
} finally {
    Remove-Item Env:\PreLoadSQLite_BaseDirectory -ErrorAction SilentlyContinue
}
'@
        $result.Code | Should -Be 0 -Because $result.Text
        $result.Text | Should -Match 'COUNT=1 NAMES=PreLoadSQLite_BaseDirectory'
    }
}

Describe 'Release 2.2.0 - Collect-side SQLite hardening: pre-write trigger refusal and changed .sha256 warning' -Tag 'Release220Sqlite' -Skip:($PSVersionTable.PSEdition -ne 'Core') {
    BeforeAll {
        Import-Module (Join-Path $script:Root 'module\PRA.Collect.psm1') -Force
        $ast = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $script:Root 'Invoke-PraCloudMailbox.ps1'), [ref]$null, [ref]$null)
        foreach ($fn in @($ast.EndBlock.Statements | Where-Object { $_ -is [System.Management.Automation.Language.FunctionDefinitionAst] })) {
            . ([scriptblock]::Create($fn.Extent.Text))
        }
        function script:Invoke-RawCollectSql {
            param([Parameter(Mandatory)][string]$Path, [Parameter(Mandatory)][string]$Sql)
            $b = New-Object System.Data.SQLite.SQLiteConnectionStringBuilder
            $b.DataSource = $Path
            $raw = New-Object System.Data.SQLite.SQLiteConnection($b.ToString())
            $raw.Open()
            try {
                $cmd = $raw.CreateCommand()
                try { $cmd.CommandText = $Sql; $null = $cmd.ExecuteNonQuery() } finally { $cmd.Dispose() }
            } finally { $raw.Close(); $raw.Dispose() }
        }
        function script:Start-CollectTest {
            param([Parameter(Mandatory)][string]$Dir, [Parameter(Mandatory)][string]$DbPath)
            $cfgPath = Join-Path $Dir 'collect.psd1'
            [IO.File]::WriteAllText($cfgPath, @"
@{
    Environment = 'PROD'
    Exchange = @{ Server = 'EX01.contoso.com' }
    Scope = @{ Mode = 'Auto'; IncludeUsers = `$true; IncludeShared = `$false }
    Collect = @{ SharedPermissions = `$false; MaxDropPercent = 100 }
    Store = @{ Path = '$DbPath'; BackupFolder = '$Dir\backup'; JournalPath = '$Dir\journal.db'; KeepSnapshots = 10 }
    EntraConnect = @{ Mode = 'Manual' }
    Logging = @{ Folder = '$Dir\logs' }
    Report = @{ Enabled = `$false; Folder = '$Dir\reports' }
}
"@, [Text.UTF8Encoding]::new($true))
            $cfg = Import-PcmConfiguration -Path $cfgPath -Root $script:Root
            $run = @{
                Root = $script:Root; Version = 'test'; RunId = [guid]::NewGuid().ToString('N'); StartTime = Get-Date
                Action = 'Collect'; Mode = 'Apply'; Phase = ''; CurrentPhase = 'Start'; CurrentOperation = ''; CurrentIdentity = ''
                StepIndex = 0; StepTotal = 5; Warnings = 0; WarningList = [System.Collections.Generic.List[object]]::new()
                Issues = [System.Collections.Generic.List[object]]::new(); Rows = [System.Collections.Generic.List[object]]::new()
                BackupFiles = [System.Collections.Generic.List[string]]::new(); StateFiles = [System.Collections.Generic.List[string]]::new()
                Excluded = [System.Collections.Generic.List[string]]::new(); LogFolder = $cfg.Logging.Folder; ReportFolder = $cfg.Report.Folder
                LogFile = (Join-Path $Dir 'collect.log'); TranscriptPath = ''; TranscriptStarted = $false; NoReport = $true
                Server = 'EX01.contoso.com'; ExitCode = 0; ResultStatus = ''; Config = $cfg; VerboseEnabled = $false
                SnapshotLabel = ''; NextSteps = @(); Journal = $null; NoChangeMade = $false; Cancelled = $false
            }
            foreach ($pair in @{ context = $run; Action = 'Collect'; Mode = 'Apply'; Identity = ''; Scope = 'All'; Force = $true; toolVersion = 'test'; caller = $null; ConfigPath = $cfgPath; BaseConfigPath = ''; CsvPath = ''; SearchBase = ''; Group = ''; MaxObjects = 0 }.GetEnumerator()) {
                Set-Variable -Name $pair.Key -Value $pair.Value -Scope 1
            }
        }
        $script:FakeMailbox = [pscustomobject]@{
            Guid = 'a0000000-0000-0000-0000-000000000099'; RecipientTypeDetails = 'UserMailbox'
            SamAccountName = 'claire.dupont'; UserPrincipalName = 'claire.dupont@contoso.com'
            Name = 'Claire Dupont'; DisplayName = 'Claire Dupont'; Alias = 'claire.dupont'
            DistinguishedName = 'CN=Claire Dupont,OU=Paris,DC=contoso,DC=com'; OrganizationalUnit = 'contoso.com/Paris'
            PrimarySmtpAddress = 'claire.dupont@contoso.com'; WindowsEmailAddress = 'claire.dupont@contoso.com'
            LegacyExchangeDN = '/o=CONTOSO/ou=First/cn=claire'; ExchangeGuid = 'b0000000-0000-0000-0000-000000000099'
            ArchiveGuid = ''; ArchiveStatus = ''; HiddenFromAddressListsEnabled = $false; Database = 'DB01'
            EmailAddresses = @('SMTP:claire.dupont@contoso.com'); GrantSendOnBehalfTo = @()
        }
        $script:FakeRecord = [ordered]@{
            object_guid = 'a0000000-0000-0000-0000-000000000099'; kind = 'User'; recipient_type_details = 'UserMailbox'
            sam_account_name = 'claire.dupont'; user_principal_name = 'claire.dupont@contoso.com'
            name = 'Claire Dupont'; display_name = 'Claire Dupont'; alias = 'claire.dupont'
            distinguished_name = 'CN=Claire Dupont,OU=Paris,DC=contoso,DC=com'; organizational_unit = 'contoso.com/Paris'
            primary_smtp_address = 'claire.dupont@contoso.com'; windows_email_address = 'claire.dupont@contoso.com'
            legacy_exchange_dn = '/o=CONTOSO/ou=First/cn=claire'; exchange_guid = 'b0000000-0000-0000-0000-000000000099'
            archive_guid = $null; archive_status = $null; hidden_from_address_lists = 0; immutable_id = 'AAAAAAAAAAAAAAAAAAAAAA=='
            database = 'DB01'; email_addresses_json = '["SMTP:claire.dupont@contoso.com"]'; custom_attributes_json = '{}'
            grant_send_on_behalf_json = '[]'; item_count = $null; total_item_size_bytes = $null; resource_settings_json = $null
        }
        Mock Connect-PcmExchange { 'EX01.contoso.com (fake)' }
        Mock Get-PcmScopeMailbox { @($script:FakeMailbox) }
        Mock Find-PcmAdminCountGuid -ModuleName PRA.Collect { @() }
        Mock ConvertTo-PcmMailboxRecord { $script:FakeRecord }
        Mock Get-PcmDomainIdentity { [pscustomobject]@{ Sid = 'S-1-5-21-1-2-3'; DnsRoot = 'contoso.com'; Problem = '' } }
        Mock Write-Host -ModuleName PRA.Common { }
    }

    It 'refuses a live Collect database carrying a planted trigger before writing anything, keeping both database and .sha256 intact' {
        $dir = Join-Path $script:Work ('col-trig-' + [guid]::NewGuid().ToString('N').Substring(0, 6))
        $null = New-Item -ItemType Directory -Path $dir -Force
        $db = Join-Path $dir 'PraCloudMailbox.db'
        Copy-Item -LiteralPath (Join-Path $script:Frozen 'store\PraCloudMailbox.db') -Destination $db
        Invoke-RawCollectSql -Path $db -Sql "CREATE TRIGGER planted_col AFTER INSERT ON snapshot BEGIN UPDATE mailbox SET kind = 'Shared'; END"
        $null = Write-PcmHashFile -Path $db
        $dbHashBefore = (Get-FileHash -LiteralPath $db -Algorithm SHA256).Hash
        $shaTextBefore = [IO.File]::ReadAllText($db + '.sha256')
        Start-CollectTest -Dir $dir -DbPath $db
        { Invoke-PcmCollect } | Should -Throw -ExpectedMessage "*trigger 'planted_col'*"
        $context.NoChangeMade | Should -BeTrue
        (Get-FileHash -LiteralPath $db -Algorithm SHA256).Hash | Should -BeExactly $dbHashBefore
        [IO.File]::ReadAllText($db + '.sha256') | Should -BeExactly $shaTextBefore
    }

    It 'warns when the existing database did not match its .sha256 before Collect, records the warning in collect_issue and still writes the new snapshot' {
        $dir = Join-Path $script:Work ('col-hash-' + [guid]::NewGuid().ToString('N').Substring(0, 6))
        $null = New-Item -ItemType Directory -Path $dir -Force
        $db = Join-Path $dir 'PraCloudMailbox.db'
        Copy-Item -LiteralPath (Join-Path $script:Frozen 'store\PraCloudMailbox.db') -Destination $db
        [IO.File]::WriteAllText($db + '.sha256', ('0' * 64) + "  PraCloudMailbox.db`n")
        Start-CollectTest -Dir $dir -DbPath $db
        Invoke-PcmCollect
        $warnings = @($context.WarningList | ForEach-Object { [string]$_.Message })
        @($warnings | Where-Object { $_ -match 'did not match its \.sha256 before this Collect' }).Count | Should -Be 1
        (Test-PcmSnapshotHash -Path $db).State | Should -BeExactly 'Verified'
        $cn = Open-PcmStore -Path $db -Root $script:Root -ReadOnly
        try {
            $latest = Get-PcmSnapshot $cn
            [long]$latest.id | Should -Be 3
            $issues = @(Read-PcmTable $cn collect_issue ([long]$latest.id))
            @($issues | Where-Object { $_.message -match 'did not match its \.sha256 before this Collect' }).Count | Should -Be 1
        } finally { Close-PcmStore $cn }
    }
}
