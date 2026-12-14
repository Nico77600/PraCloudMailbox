#
#  PRA Cloud Mailbox - configuration file
#  --------------------------------------------------------------------------
#  Author  : Nicolas Fabert
#  Version : 2.4.1
#
#  This file is read by Invoke-PraCloudMailbox.ps1. It is a PowerShell data
#  file: text between quotes, $true / $false, numbers, and @( ) for lists.
#  Lines starting with # are comments. An unknown setting is refused
#  (spelling mistakes are detected).
#
#  Relative paths (.\data, .\logs ...) are relative to the tool folder.
#  The same file is used by Collect (before the disaster) and by the cloud
#  actions (Check, Convert, Recover): copy it with the database.
#
@{
    # Label of this environment, used in the backup file names (letters, digits, - _ .).
    Environment      = 'PROD'

    # ---------------------------------------------------------------------
    # Exchange on-premises (Collect only, before the disaster).
    # Collect reads Exchange through a remote session (http://<Server>/PowerShell/, Kerberos): run it from a dedicated
    # domain-joined Windows server. Keep the cloud actions and their application certificate on a separate, non-domain-joined
    # cloud admin server so a domain compromise cannot reach the cloud certificate before a disaster.
    #   Server           : host name of an Exchange server (required to run Collect), e.g. 'EX01.contoso.com'
    #   DomainController : the DC used for every read of a run ('' = chosen by Exchange)
    # ---------------------------------------------------------------------
    Exchange = @{
        Server           = ''
        DomainController = ''
    }

    # ---------------------------------------------------------------------
    # Which mailboxes are collected (Collect without -Identity).
    #   Auto  : every mailbox of the selected types (under SearchBase when set)
    #   OU    : every mailbox under SearchBase (SearchBase required)
    #   Group : members of GroupDN (recursive)
    #   Csv   : the objects listed in CsvPath (column Identity = UPN, SMTP, sAMAccountName, DN or GUID)
    # System mailboxes (HealthMailbox*, SystemMailbox*, DiscoverySearchMailbox* ...) are always excluded.
    # ---------------------------------------------------------------------
    Scope = @{
        Mode                   = 'Auto'         # a pilot: 'OU' with SearchBase, 'Group' or 'Csv'
        SearchBase             = ''             # e.g. 'OU=Users,OU=Paris,DC=contoso,DC=com'
        GroupDN                = ''
        CsvPath                = ''             # e.g. '.\config\Targets.csv'
        IncludeUsers           = $true
        IncludeShared          = $true
        IncludeRoom            = $false        # rooms and equipment are collected when true
        IncludeEquipment       = $false        # Convert still requires ConvertRooms
        ExcludeSamAccountNames = @()
        ConvertRooms           = $false        # resource handling is optional, disabled by default
        ResourceMode           = 'SynchronizedShared' # legacy synced path; 'CloudResource' for native resources EXCLUDED from sync
    }

    # ---------------------------------------------------------------------
    # What Collect reads on top of the mailboxes.
    # ---------------------------------------------------------------------
    Collect = @{
        SharedPermissions            = $true    # FullAccess (+ AutoMapping), SendAs, SendOnBehalf of shared/legacy synced resources; never native CloudResource
        ExpandGroupTrustees          = $true    # groups used as trustees: members stored (recursive), granted one by one at Convert
        ExcludeTrustees              = @()      # sAMAccountName, DOMAIN\sam or wildcard, on top of the built-in accounts below; system accounts are always excluded
        ExcludeBuiltInBySid          = $true    # excludes the built-in and privileged trustees and group members by SID/RID, in any Windows language (Administrator, Domain Admins, ...); $false keeps them
        MailboxStatistics            = $false   # item count and size (slower; useful to size Kiosk mailboxes, 2 GB)
        Contacts                     = $false   # mail contacts (optional)
        ContactsSearchBase           = ''
        DistributionGroups           = $false   # distribution and mail-enabled security groups, with members and settings (optional)
        DistributionGroupsSearchBase = ''
        DynamicDistributionGroups    = $false
        # Groups to keep with ALL their members (nested groups included, computers and contacts too), so that a run after the disaster can
        # take a wave with -Group <name> when Active Directory is gone. A name, a sAMAccountName, a distinguished name or an SMTP address.
        # The group of Scope.GroupDN (Scope.Mode = 'Group') is always kept too. A group that is not found is a warning, not an error.
        TargetGroups                 = @()      # e.g. @('PRA-Wave1', 'PRA-Wave2')
        # A Collect that finds no mailbox, or more than this percentage fewer than the last complete snapshot of the same scope, writes nothing and fails: a snapshot that
        # lost most of its mailboxes would become the last complete one and push the good ones out of Store.KeepSnapshots. 100 accepts any size, an empty snapshot included.
        MaxDropPercent               = 50       # 0 to 100
        # The daily task registered by -Action Schedule (Windows Task Scheduler, root folder).
        Schedule = @{
            TaskName = 'PraCloudMailbox Collect'    # the name of the task (not case sensitive); a task of this name is replaced
            At       = '02:00'                      # the time of day, on 24 hours; -At on the command line takes precedence
        }
    }

    # ---------------------------------------------------------------------
    # SQLite database of the snapshots. Collect writes it; the cloud actions only read it.
    # Copy it to the cloud admin server after each Collect (or replicate BackupFolder).
    # ---------------------------------------------------------------------
    Store = @{
        Path                 = '.\data\PraCloudMailbox.db'
        KeepSnapshots        = 10                 # older complete snapshots are deleted
        BackupFolder         = '.\data\backup'    # a consistent copy after each Collect -Mode Apply
        MaxSnapshotAgeDays   = 7                  # Check warns when the last snapshot is older
        JournalPath          = '.\data\PraCloudMailbox-journal.db'   # cloud side: batches of Convert / Recover (never overwritten by a Collect)
        # RefuseForeignObjects:
        #   $true  (default) refuses a snapshot or journal database that holds a trigger, a view or a virtual table (this tool never creates them);
        #          unknown tables and indexes produce warnings.
        #   $false turns those refusals into warnings (triggers and views remain disabled on the connection). The override is recorded in the banner, log and journal.
        RefuseForeignObjects = $true
    }

    # Optional keyed HMAC-SHA-256 sidecar (.auth) for the snapshot copy channel (off by default).
    # Create the 32-byte key file once with New-PcmAuthKeyFile and copy it manually to the cloud admin server.
    # Because the key resides on the Collect host, .auth detects tampering in transit or backup storage, not on a compromised Collect host.
    Snapshot = @{
        Authenticate          = $false  # Collect writes <file>.auth beside the live file and each backup copy
        RequireAuthentication = $false  # Convert/Recover Apply stop when .auth is missing or invalid (unless -AcceptUnverifiedSnapshot)
        KeyFile               = ''      # path to the 32-byte key file (e.g. '.\data\snapshot.auth.key')
    }

    # Optional journal authenticity controls (cloud admin server, off by default).
    Journal = @{
        Seal        = $false  # Convert stores an HMAC-SHA-256 batch seal in meta (seal:<batch_id>) using KeyFile
        RequireSeal = $false  # Recover Apply stops when the batch seal is missing or invalid
        KeyFile     = ''      # path to the 32-byte key file on the cloud admin server
        ChainEvents = $false  # link new batch_event rows via the nullable prev SHA-256 hash column
    }

    # Optional AES-256-GCM encryption at rest for additional snapshot backup copies (.pcmenc, off by default).
    # Always requires two independent wrappers (primary + offline recovery) and never removes the clear live file or clear backup copy.
    # Run -Action Check -TestRestore after enabling and at least every 30 days to verify decryption end to end.
    Storage = @{
        Protect                       = 'Off'  # 'Off', 'KeyFile' or 'Certificate'
        KeyFile                       = ''     # primary 32-byte key file (KeyFile mode)
        RecoveryKeyFile               = ''     # independent offline recovery 32-byte key file (mandatory in KeyFile mode)
        CertificateThumbprint         = ''     # primary RSA certificate thumbprint (Certificate mode)
        RecoveryCertificateThumbprint = ''     # independent offline recovery RSA certificate thumbprint (mandatory in Certificate mode)
    }

    # History floor for -Action Cleanup (never automatic; Apply requires typing CLEANUP).
    # Values below 10 generations or 90 days are raised to the floor unless -AllowBelowMinimumHistory is passed explicitly.
    Cleanup = @{
        MinGenerations = 10
        MinDays        = 90
    }

    # ---------------------------------------------------------------------
    # Microsoft 365 tenant (cloud actions).
    #   SignIn = Certificate : the app registration signs in with its certificate (nobody has to be present; the default).
    #   SignIn = Interactive : an administrator signs in with a Microsoft 365 account, in a window (not in a scheduled task):
    #                          Microsoft Graph with delegated permissions (an administrator of the tenant consents once),
    #                          Exchange Online and Security & Compliance with the same account. TenantId is required;
    #                          AppId and CertificateThumbprint are not used.
    #   UserPrincipalName    : the administrator to propose at the sign-in (optional, any letter case).
    # ---------------------------------------------------------------------
    Cloud = @{
        SignIn                = 'Certificate'  # 'Certificate' or 'Interactive'
        UserPrincipalName     = ''             # e.g. 'admin@contoso.com' (Interactive: proposed at the sign-in)
        TenantId              = ''             # directory (tenant) ID
        Organization          = ''             # e.g. 'contoso.onmicrosoft.com'
        AppId                 = ''             # application (client) ID of the app registration
        CertificateThumbprint = ''             # certificate of the app, in Cert:\CurrentUser\My or Cert:\LocalMachine\My
        DefaultUsageLocation  = ''             # two letters (e.g. 'FR'), used when a user has no usageLocation (a licence needs one)
    }

    # Exchange Online module of the cloud admin server. The run stops before any change when it is older than this
    # (Microsoft.Graph.Authentication 2.41.1 or later is also required).
    # The modules are checked before they are imported: every file of the copy that the tool imports must have a valid Microsoft signature (see Security.AcceptedModuleFileHashes for the one file
    # of Microsoft.Graph.Authentication that Microsoft publishes unsigned).
    #   UseSubprocess : $false (default) = Exchange Online runs in this PowerShell process. $true = every Exchange Online and Security & Compliance command runs in ONE child PowerShell 7 process of the run
    #                (certificate sign-in only: Cloud.SignIn = Interactive with UseSubprocess = $true is refused; Microsoft Graph stays in this process). Needed under the execution policy AllSigned: ExchangeOnlineManagement writes an unsigned temporary module
    #                when it connects, which that policy refuses in this process.
    #   ChildStart : how the child process starts (Auto, Stdin or File; any letter case; only used when UseSubprocess = $true). The script of the child always goes through its standard input: no script file is
    #                written and nothing is left on disk. Stdin = the execution policy of the computer applies to the child (AllSigned refuses it). File = -ExecutionPolicy Bypass for that child process only (nothing
    #                else of the policy changes). Auto (default) = Stdin, and File when the child cannot import a module that is not signed (what ExchangeOnlineManagement does when it connects), which the child
    #                checks before any sign-in; under AllSigned, File at once. The tool has checked and hashed every file of the module before, and the child checks the files again just before it imports it. A
    #                Group Policy cannot be overridden by the child: the run then stops with a message that says so.
    #   DisableWAM : only for Cloud.SignIn = Interactive. $false (default) = sign-in through the Windows account broker (WAM); $true = sign-in in the browser instead, for Exchange Online
    #                (-DisableWAM) and for Microsoft Graph (its option DisableLoginByWAM, set for the sign-in only and put back after it).
    Exo = @{
        MinModuleVersion = '3.10.1'
        UseSubprocess    = $false        # $true: Exchange Online in a child process of the run (needed under AllSigned)
        ChildStart       = 'Auto'         # 'Auto', 'Stdin' or 'File' (only with UseSubprocess)
        DisableWAM       = $false
    }

    # How long the cloud actions wait (Exchange Online provisioning, Entra Connect, holds) and how often they look.
    # Check -Batch waits the same way: MailboxTimeoutMinutes for -Expect Provisioned, SyncTimeoutMinutes for Deprovisioned, HoldTimeoutMinutes for Retained.
    # CallTimeoutMinutes (1 to 60) is how long the tool waits for ONE answer of Microsoft 365 (every read, every change, every sign-in; an interactive sign-in window
    # gets at least 15 minutes). When Microsoft 365 does not answer in time, the run stops with a plain message (exit code 1) and the next steps give the command to
    # run again; a Convert or Recover batch is continued from its journal. Keep the default unless a very large read legitimately takes longer.
    Polling = @{
        IntervalSeconds       = 20
        MailboxTimeoutMinutes = 30
        SyncTimeoutMinutes    = 30
        HoldTimeoutMinutes    = 30
        CallTimeoutMinutes    = 5
    }

    # ---------------------------------------------------------------------
    # Exchange plan given at Convert.
    #   Users.Mode = Group  : the users are added to GroupId (object ID). A group synchronised from AD is
    #                         switched to cloud management first; a cloud group works as is.
    #   Users.Mode = Kiosk  : the Exchange Kiosk plan of the licence the user already has (e.g. Teams
    #                         Enterprise): no extra unit, 2 GB mailbox, no Outlook desktop.
    #   Users.Mode = Direct : SkuPartNumber assigned directly to each user.
    #   Shared.SkuPartNumber: temporary licence of the shared mailboxes, given back once each one is converted.
    #   Shared.Parallel     : shared mailboxes converted together, in waves (one temporary unit each, at most the
    #                         free units of the SKU at the start of each wave; 1 = one after another).
    #   Shared.KeepFree     : units of Shared.SkuPartNumber that Convert never uses (0 = none kept). Waves are at most
    #                         the free units minus this number. When the users get their Exchange plan from the same
    #                         licence (group or Direct), they must leave these units free too.
    # ---------------------------------------------------------------------
    Licensing = @{
        Users  = @{ Mode = 'Group'; GroupId = ''; SkuPartNumber = '' }     # GroupId: object ID of the licence group
        Shared = @{ SkuPartNumber = ''; Parallel = 100; KeepFree = 0 }     # e.g. 'SPE_E3' or 'EXCHANGESTANDARD'
    }

    # Recover.WaveSize: shared mailboxes rolled back together (1 to 1000). 0 = the same number as
    # Licensing.Shared.Parallel. Recover uses no licence unit: this number is independent from the licence pool.
    # Recover.RequireAnchors: before the first change on an object, Recover compares the cloud object with the snapshot and the journal.
    #   $true  (default) an object that no genuine run can have produced is left untouched with a reason and the rest of the batch goes on:
    #          an identity id that is not a GUID, an Entra object that does not carry the immutable id of the snapshot row (only a row that
    #          Convert matched by immutable id), a shared mailbox that does not carry the tool tag (Retention.TagAttribute = Retention.TagValue).
    #   $false the same findings are warnings and the object proceeds. The override is written in the banner, the log and the journal of the run.
    # Recover.RequireAdVerified: opt-in gate before Recover -Mode Apply starts any change.
    #   $false (default) no extra prompt beyond the normal Apply confirmation.
    #   $true  Apply requires -AdVerified on the command line or typing 'AD VERIFIED' (any letter case; -Force does not bypass it)
    #          and records who confirmed and when in the run log and journal.
    Recover = @{ WaveSize = 0; RequireAnchors = $true; RequireAdVerified = $false }

    # Native rooms/equipment EXCLUDED from Entra sync (Scope.ResourceMode = 'CloudResource').
    # Collect captures their booking settings; Convert creates actual room/equipment mailboxes.
    # Standard resources up to 50 GB need no licence or hold. LicensingGroupId is ONLY for old protected journals.
    # Recover routes via a MailContact to alias@OnPremisesRoutingDomain; verify that address and connector
    # reach the rebuilt resource BEFORE explicitly setting OnPremisesReady = $true.
    Resources = @{
        LicensingGroupId       = ''           # backwards compatibility only; new native resources never use this group
        OnPremisesRoutingDomain = ''          # e.g. 'resources.contoso.com'; must not loop back to the cloud resource
        OnPremisesReady        = $false       # operator assertion: native resources and hybrid mail routing restored
        AllowUnprotectedDeletion = $false     # explicit data-loss consent, reset in packages: no hold/inactive copy or cloud content preservation
        Parallel               = 100
    }

    # ---------------------------------------------------------------------
    # Retention (Recover).
    #   TagAttribute/TagValue: written on the shared mailboxes at Convert so that the retention policy
    #                          (adaptive scope IsInactiveMailbox + tag) keeps them once inactive.
    #   HoldPolicy           : eDiscovery case hold policy used at Recover (users: protect the
    #                          ComponentShared; shared: hold before the identity is deleted).
    #   HoldPolicyLimit      : mailboxes per case hold policy (1000 = Microsoft Purview limit). When the
    #                          policy is full, Recover creates <HoldPolicy>-02, -03... in the same case.
    # ---------------------------------------------------------------------
    Retention = @{
        TagAttribute    = 'CustomAttribute1'
        TagValue        = 'Converted'
        HoldPolicy      = ''                # name of the case hold policy, e.g. 'PRA-Recover-Hold'
        HoldPolicyLimit = 1000
    }

    # ---------------------------------------------------------------------
    # Entra Connect rebuilt after the disaster (Recover: delta cycles; shared mailboxes: scheduler paused).
    #   Mode = Remoting : Invoke-Command to Server with the current account (ADSync cmdlets)
    #   Mode = Script   : ScriptPath -Operation Pause|Resume|Delta (any way to reach the server; exit 0 = done). Server and CredentialPath are given to the script as
    #                     -Server and -CredentialPath when it declares them: the signed sample needs no edit.
    #   Mode = Manual   : the operator does it when the tool asks
    # ---------------------------------------------------------------------
    EntraConnect = @{
        Mode           = 'Manual'
        Server         = ''                 # e.g. 'aadc01.contoso.com' (Remoting, Script)
        ScriptPath     = ''                 # e.g. '.\config\EntraConnect.sample.ps1' (Script)
        CredentialPath = ''                 # e.g. '.\config\EntraConnect.cred.xml' (Script; empty = EntraConnect.cred.xml beside the script)
        MinVersion     = '2.5.76.0'
    }

    # Optional security and topology settings (all non-blocking by default).
    #   AcceptedHostTopology    : $false (default) warns on cloud actions when this computer is joined to Active Directory
    #                             and also holds the private key of Cloud.CertificateThumbprint (two separate hosts are recommended).
    #                             Set to $true only if you intentionally run both roles on one host and accept that risk.
    #   TypedConsents           : $false (default); when $true, Apply runs require typed phrases for native resource consents
    #                             and a typed reason for -AcceptUnverifiedSnapshot (-Force does not bypass them).
    #   RequireProtectedFolders : $false (default) warns when non-trusted SIDs can modify package/config/data/script paths
    #                             or read data/log/report folders; $true refuses Apply runs on exposed package/data paths.
    #   AcceptedWriterSids      : optional list of additional trusted SIDs (e.g. @('S-1-5-21-...-1001')) silenced by the folder check.
    #   AcceptedModuleFileHashes : SHA-256 values (64 hexadecimal characters, any letter case) of Microsoft.Graph.Authentication.Loader.dll, the one file of the Microsoft Graph module
    #                             that Microsoft publishes unsigned (no file of Exchange Online is concerned). The tool pins the one of Microsoft.Graph.Authentication 2.41.1, 2.41.2 and 2.42.0.
    #                             With several Graph versions installed it takes the highest whose file is pinned or listed here. Only when none is, the error names the file and its
    #                             SHA-256: install a pinned version, or, after checking the file, put its SHA-256 here. A pinned version whose file differs is reinstalled, never listed. Empty by default.
    Security = @{
        AcceptedHostTopology     = $false
        TypedConsents            = $false
        RequireProtectedFolders  = $false
        AcceptedWriterSids       = @()
        AcceptedModuleFileHashes = @()
    }

    Logging = @{
        Folder          = '.\logs'           # one log + one transcript per run
        TimestampOffset = $false             # $true appends the local UTC offset (e.g. +01:00) to log line timestamps
        WindowsEvents   = 'Off'              # 'Off' (default) or 'Auto' (Application log, source PraCloudMailbox, IDs 5100-5400)
    }
    Report = @{
        Enabled = $true                      # CSV + HTML report of each run
        Folder  = '.\reports'
    }
    Console = @{
        NetworkProbes = 'Auto'               # 'Auto' (default) or 'Off' (skips startup HTTPS and Exchange probes in -Gui)
    }
}
