#
#  PRA Cloud Mailbox - module manifest
#  --------------------------------------------------------------------------
#  Author  : Nicolas Fabert
#  Version : see ModuleVersion (single source of the tool version: Get-PcmToolVersion of PRA.Common reads it; a test checks it against the CHANGELOG)
#
#  Imported by Invoke-PraCloudMailbox.ps1 and by the window (PRA.Gui) with: Import-Module <package>\PraCloudMailbox.psd1 -Force
#
#  What the root module (PraCloudMailbox.psm1) loads: PRA.Common and PRA.Store. The other parts keep their on-demand import, on purpose:
#    - module\PRA.Collect.psm1 only for Collect (the Exchange side);
#    - module\PRA.Cloud.psm1 only for the cloud actions (the Microsoft Graph modules load before ExchangeOnlineManagement);
#    - module\PRA.Gui.psm1 only for -Gui.
#
#  Every command of this tool has the noun prefix Pcm (Get-PcmValue, Open-PcmStore...), so that it can be loaded in the same
#  PowerShell session as PraRemoteMailbox, whose commands have the prefix Pra, without either of them replacing the other.
#
#  FunctionsToExport lists the functions of PRA.Common and PRA.Store that the entry script, the window and the other modules call across
#  module boundaries (a test recomputes it from the code). The other functions stay internal.
#
@{
    RootModule            = 'PraCloudMailbox.psm1'
    ModuleVersion         = '2.4.0'
    GUID                  = 'a26c3290-5d5e-4c64-8d21-da399dbc964f'
    Author                = 'Nicolas Fabert'
    Description           = 'PRA Cloud Mailbox: disaster-recovery tool for an Exchange environment whose Active Directory, Exchange and Entra Connect are lost. Collect reads Exchange before the disaster; Convert gives users and shared mailboxes a mailbox in Exchange Online; Recover rolls everything back when the infrastructure is rebuilt.'
    PowerShellVersion     = '7.6'
    CompatiblePSEditions  = @('Core')

    # Functions called by Invoke-PraCloudMailbox.ps1, the window and the other modules. The other functions stay internal.
    FunctionsToExport     = @(
        # Console, log, configuration, reports and shared helpers (PRA.Common)
        'ConvertFrom-PcmJson', 'ConvertTo-PcmBatchArgument', 'Get-PcmAcceptedModuleHash', 'Get-PcmUnsignedFileAdvice', 'Write-PcmGraphSkippedNotice', 'Get-PcmPinnedModuleFileHash', 'Write-PcmConsoleNotice', 'Get-PcmValue', 'Format-PcmDuration', 'Add-PcmIssue', 'Write-PcmLog', 'Write-PcmItem', 'Write-PcmProgress', 'Get-PcmDurationEstimate', 'Get-PcmRecoverWaveSize', 'ConvertTo-PcmSafeText',
        'Write-PcmBanner', 'Write-PcmStep', 'Write-PcmPlan', 'Write-PcmStepState', 'Write-PcmStepCount', 'Write-PcmSummary', 'Write-PcmHost', 'Resolve-PcmPath',
        'Import-PcmConfiguration', 'Get-PcmConfigurationWarning', 'Initialize-PcmAudit', 'Get-PcmOutcome', 'Complete-PcmRun', 'Write-PcmEvent', 'Test-PcmStopRequest', 'Request-PcmOperator',
        'Get-PcmOperatorIdentity', 'Get-PcmToolVersion', 'Get-PcmEngineReport', 'Test-PcmSameText', 'Get-PcmDistinctText', 'Resolve-PcmOfficialValue', 'Test-PcmExoChildInteractiveSupported', 'Get-PcmExoChildInteractiveRefusal', 'Get-PcmCloudModuleReport', 'Get-PcmReportHtml', 'Write-PcmReportHtml',
        'Read-PcmReportData', 'ConvertTo-PcmHtmlText', 'Get-PcmGlobalModel', 'Write-PcmGlobalReport', 'Write-PcmGlobalReportHtml', 'Write-PcmGlobalReportCsv', 'Write-PcmGlobalEventsCsv', 'Read-PcmGlobalReportData', 'Format-PcmUtcText',
        'Get-PcmConfigurationDifference', 'Get-PcmConfigurationFlat', 'ConvertTo-PcmScheduleTime', 'ConvertTo-PcmPlainMessage', 'Test-PcmSystemMailboxName', 'ConvertTo-PcmDnKey', 'ConvertFrom-PcmDnToCanonical', 'Test-PcmInSearchBase',
        'ConvertTo-PcmGuidKey', 'New-PcmRecordIndex', 'Find-PcmRecord',
        'Initialize-PcmPrivateFolder', 'ConvertTo-PcmCsvCell', 'ConvertTo-PcmCsvRow', 'Read-PcmCsvText',
        'Get-PcmPhysicalPath', 'Get-PcmFolderExposure', 'Write-PcmFolderExposure', 'Format-PcmExposureRefusal',
        'Get-PcmCertificateKeyExposure', 'Write-PcmCertificateWarning',
        'Get-PcmWindowsEventPlan', 'Initialize-PcmWindowsEvent', 'Write-PcmWindowsEvent', 'Write-PcmApplyStarted', 'Write-PcmApplyEnded', 'Add-PcmOverride',
        # Snapshot and journal store (PRA.Store)
        'Import-PcmSqlite', 'Get-PcmSqliteEnvironmentWarning', 'Get-PcmStoreSchemaFinding', 'Open-PcmStore', 'Close-PcmStore', 'Invoke-PcmSql', 'New-PcmSnapshot', 'Set-PcmSnapshotStatus', 'Add-PcmRow', 'Get-PcmSnapshot', 'Get-PcmSnapshotList', 'Get-PcmPreviousSnapshot', 'Get-PcmSeenLedgerPath', 'Update-PcmSeenLedger', 'Get-PcmSnapshotChange',
        'Read-PcmTable', 'Test-PcmTable', 'Find-PcmTargetGroup', 'Remove-PcmOldSnapshot', 'Get-PcmSnapshotDigest', 'Get-PcmSnapshotFingerprint', 'Format-PcmFingerprint', 'Test-PcmFingerprintMatch', 'Get-PcmSnapshotInUse', 'Get-PcmCsvDelimiter', 'Backup-PcmStore', 'Get-PcmFileHash', 'Write-PcmHashFile', 'Remove-PcmHashFile', 'Read-PcmHashFile', 'Test-PcmSnapshotHash', 'New-PcmBatch', 'Set-PcmBatch', 'Get-PcmBatch', 'Set-PcmBatchItem',
        'Get-PcmBatchItem', 'Add-PcmBatchEvent', 'Set-PcmTenantChange', 'Get-PcmTenantChange', 'Add-PcmBatchRun', 'Get-PcmBatchHistory',
        'New-PcmAuthKeyFile', 'Read-PcmAuthKey', 'Write-PcmAuthFile', 'Test-PcmAuthFile', 'Set-PcmBatchSeal', 'Test-PcmBatchSeal', 'Test-PcmBatchEventChain',
        'Protect-PcmBackupCopy', 'Unprotect-PcmBackupCopy', 'Get-PcmRestoreTestMarkerPath', 'Read-PcmRestoreTestMarker', 'Write-PcmRestoreTestMarker'
    )
    CmdletsToExport       = @()
    VariablesToExport     = @()
    AliasesToExport       = @()
}
