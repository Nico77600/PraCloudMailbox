<#
.SYNOPSIS
    Child side of PraCloudMailbox.ExoChild.Tests.ps1 (PowerShell 7): a call to Exchange Online that is stopped in the middle, as Ctrl+C or the time limit of the calls stops it.
.DESCRIPTION
    Loads the modules of the test package, starts the Exchange Online child process on a stand-in ExchangeOnlineManagement, signs in, and calls a command that never answers. A second runspace stops the
    pipeline of this script after a few seconds, the way the watchdog does. The finally block writes what is left: the child process, the session and the stand-in functions.
.NOTES
    Author : Nicolas Fabert
#>
$ErrorActionPreference = 'Stop'
$root = $env:PCM_TEST_ROOT; $work = $env:PCM_TEST_WORK; $manifest = $env:PCM_TEST_MANIFEST; $testDir = $env:PCM_TEST_DIR
foreach ($name in 'PRA.Common', 'PRA.Cloud') { Import-Module (Join-Path $root "module\$name.psm1") -Force -Global }
$cloud = Get-Module PRA.Cloud
$context = @{ Config = @{ Cloud = @{ TenantId = '33333333-3333-3333-3333-333333333333'; Organization = 'contoso.onmicrosoft.com'; AppId = 'app'; CertificateThumbprint = 'ABCDEF'; SignIn = 'Certificate' }
        Exo = @{ MinModuleVersion = '3.10.1'; UseSubprocess = $true; ChildStart = 'Stdin' } }; LogFile = (Join-Path $work 'run.log'); Warnings = 0; Issues = (New-Object 'Collections.Generic.List[object]') }
$module = & $cloud {
    param($Manifest)
    $base = Split-Path $Manifest -Parent
    $record = [pscustomobject]@{ Name = 'ExchangeOnlineManagement'; ManifestPath = $Manifest; ModuleBase = $base; Version = '99.0.0'; MinimumVersion = '3.10.1' }
    $record | Add-Member -NotePropertyName FileHashes -NotePropertyValue (Get-PcmModuleFileHash -ModuleBase $base)
    $record
} $manifest
$evidence = [ordered]@{ Started = $false; ChildPid = 0; ChildAlive = $true; Broken = $false; Seconds = 0 }
$stopper = $null
$watch = [Diagnostics.Stopwatch]::StartNew()
try {
    & $cloud { param($Context, $Module) Start-PcmExoChild -Context $Context -Module $Module } $context $module
    $evidence.ChildPid = [int]($cloud.SessionState.PSVariable.GetValue('ExoChild')).Process.Id
    & $cloud { Connect-ExchangeOnline -AppId 'app' -CertificateThumbprint 'ABCDEF' -Organization 'contoso.onmicrosoft.com' -ShowBanner:$false -CommandName @('Get-Mailbox') -ErrorAction Stop }
    $evidence.Started = $true
    $pipeline = Get-PcmRunningPipeline
    $stopper = [powershell]::Create()
    $null = $stopper.AddScript({ param($Pipeline, $Seconds) Start-Sleep -Seconds $Seconds; $Pipeline.StopAsync() }).AddArgument($pipeline).AddArgument(3)
    $null = $stopper.BeginInvoke()
    & $cloud { $null = Get-Mailbox -Identity 'slow' -ErrorAction Stop }
}
finally {
    $evidence.Seconds = $watch.Elapsed.TotalSeconds
    for ($try = 0; $try -lt 20; $try++) {
        try { [void][Diagnostics.Process]::GetProcessById([int]$evidence.ChildPid).Id; $evidence.ChildAlive = $true } catch { $evidence.ChildAlive = $false; break }
        [Threading.Thread]::Sleep(250)
    }
    $session = $cloud.SessionState.PSVariable.GetValue('ExoChild')
    $evidence.Broken = ($null -ne $session -and [bool]$session['Broken'])
    [IO.File]::WriteAllText((Join-Path $work 'cancel.json'), ($evidence | ConvertTo-Json -Compress))
}
