---
title: PRA Cloud Mailbox
subtitle: Administrator guide
version: 2.4.2
author: Nicolas Fabert
updated: 2026-12-11
runtime: PowerShell 7.6 (engine and console)
safety: Preview first, snapshot backed up off-site
---

# PRA Cloud Mailbox — Administrator guide

> Exchange disaster recovery, **scenario 2**: Active Directory, Exchange and Entra Connect are lost at the same time. Users and shared mailboxes get a mailbox in **Exchange Online on their existing identities** — the Teams storage of each user becomes their mailbox, so Teams keeps working and nothing is lost — and **everything is rolled back** when the on-premises infrastructure is rebuilt, without losing the mails received in the cloud.

> [!IMPORTANT]
> Files downloaded from the Internet may be blocked by Windows and fail to run. Before using this project, unblock every file in the downloaded folder:
>
> ```powershell
> Get-ChildItem "C:\Chemin\Du\Dossier" -Recurse -File -Force | Unblock-File
> ```
>
> Replace the example path with the folder where you downloaded or extracted this project.

> [!NOTE]
> This is the **administrator guide**: the scenario, the procedure and the states of a mailbox, the prerequisites and the **minimum permissions** derived from the code, the configuration, every action step by step, the reports, the package integrity, the architecture, the databases, the tests and how to evolve the tool. For the everyday path of the operator, with a picture for every step, read the [user guide](PraCloudMailbox-UserGuide.md). It is the file `PraCloudMailbox-UserGuide.html` in the same `docs` folder.

> [!CAUTION]
> **Protect the snapshot.** After the disaster the snapshot file is the **only copy** of the directory data: the mailboxes, their GUIDs and addresses, the permissions of the shared mailboxes. Back it up, **externalise** the backup (off-site, out of reach of the domain that can be compromised: offline, immutable or with separate credentials, several generations), restrict its access list, copy its `.sha256` file with it, and back up the journal during the operations. The rules are in [chapter 7](#7-collect) and in [appendix C](#appendix-c---security-and-data).

```cards
database | Collected before the disaster | `Collect` reads the mailboxes, their addresses and the **shared mailbox permissions** from Exchange into a SQLite snapshot, every day: after the disaster nothing on-premises can be read. The snapshot is verified against its `.sha256` file before it is used.
check | Preview first, then one confirmation | Without `-Mode Apply` nothing is changed. `Check` is always read-only and says, object by object, whether `Convert` can run. `Check -Batch` follows a batch.
refresh | Reversible, journaled | Every change is written to a journal under a **batch ID** with the original state of each object; `Recover -Batch` puts it back and resumes where it stopped. One **global report** follows the batch end to end.
shield | User/shared mail preserved | The Teams storage becomes the cloud mailbox; at `Recover` it stays under an **eDiscovery case hold**, and the shared mailboxes become **inactive mailboxes** under the hold. New unprotected native resources are excluded: their cloud bookings/messages are not preserved.
```

## Quick start

```steps
Verify | Download the release zip and its `.sha256` file, compare the hash, check the signature of `module\Test-PackageIntegrity.ps1` (chapter 5).
Install | Copy the folder on the cloud admin server (and on any other server that runs Collect), unblock the files, install the two PowerShell modules (chapter 5).
Configure | Fill in `config\PraCloudMailbox.config.psd1`: Exchange server, scope, tenant, app registration, licences, case hold policy, Entra Connect (chapter 6).
Open the console | `pwsh -STA -File .\Invoke-PraCloudMailbox.ps1 -Gui` — the usual way: **Setup** (the lights), **Task**, **Verify** (Preview, then the confirmation word), **Run**, **Next steps**. It runs the same actions as the command line, with a preview before every change and a typed confirmation (chapter 13.1).
Or the command line | **Collect every day**: `-Action Schedule -Mode Apply` registers a daily task that runs `pwsh.exe -NoProfile -NonInteractive -File "<full path>\Invoke-PraCloudMailbox.ps1" -Action Collect -Mode Apply -Force`; the snapshot is backed up off-site and copied to the cloud admin server (chapter 7).
Check | `pwsh -File .\Invoke-PraCloudMailbox.ps1 -Action Check` on the cloud admin server: every object must be ready (chapter 8).
Disaster | `-Action Convert`, then `-Mode Apply`: note the batch ID (chapter 9).
Infrastructure rebuilt | `-Action Recover -Batch <ID>`, then `-Mode Apply` (chapter 10).
```

> [!IMPORTANT]
> **A server that cannot check the publisher's certificate** (no Internet, no root certificate or no revocation list, as on a server rebuilt after a disaster): PowerShell may refuse the script, or a PowerShell window opened by the console may stay open on its own while the console waits. Start the console with `pwsh -ExecutionPolicy Bypass -STA -File .\Invoke-PraCloudMailbox.ps1 -Gui`. The process-scope policy is inherited by the windows that the console opens, and the tool still verifies its own signatures and every file at each start ([Package integrity](#package-integrity)). A policy set by Group Policy wins over `-ExecutionPolicy`: see [Execution policy, publisher trust and application control](#execution-policy-publisher-trust-and-application-control).

> [!CAUTION]
> Convert and Recover change production objects in Entra ID and Exchange Online. Run the preview, read the plan, test the whole cycle with your own tenant settings, and keep the journal (`data\PraCloudMailbox-journal.db`) with the logs: it is the record of what was changed.

# Part I · Understand

<!-- icon: target -->
## 1. Purpose

In a hybrid organisation, a mailbox hosted on-premises is only a *mail user* for Exchange Online. **Scenario 1** — the Exchange servers are lost but Active Directory and Entra Connect work — is covered by [PRA Remote Mailbox](https://github.com/Nico77600/PraRemoteMailbox): it rewrites the Exchange attributes in AD and lets Entra Connect provision new cloud mailboxes.

**Scenario 2** is worse: Active Directory, Exchange **and** Entra Connect are lost (ransomware, loss of the site). The users can still sign in to Microsoft 365 — their Entra ID objects and password hashes are in the cloud — and Teams keeps working, but their mailboxes are unreachable and nothing can be written in AD any more. *PRA* stands for *Plan de Reprise d'Activité*, the disaster recovery plan.

PRA Cloud Mailbox gives every user and shared mailbox in scope a mailbox in Exchange Online **on the same identity** (same objectId, same SMTP and X500 addresses), entirely from the cloud, and rolls everything back once AD, Exchange and Entra Connect are rebuilt. No data is migrated: the cloud mailboxes start with what the cloud already holds — for a user, their Teams storage.

Why a snapshot: after the disaster nothing on-premises can be read. The list of the objects, their GUIDs, their X500 addresses and the permissions of the shared mailboxes (FullAccess with AutoMapping, SendAs, SendOnBehalf) must therefore be collected **before**, regularly, and stored in a file that is copied to the cloud admin server.

<!-- icon: flow -->
## 2. How it works

```flow
database | Collect | Exchange server, every day: SQLite snapshot
arrow | copy |
check | Check | cloud admin server: is every object ready?
arrow | disaster |
cloud | Convert | users and shared mailboxes to Exchange Online
arrow | rebuilt |
refresh | Recover | back to AD and the on-premises mailboxes
```

| Action | When | Where | Edition | Writes |
|---|---|---|---|---|
| `Collect` | before the disaster, every day | dedicated domain-joined server that reaches `Exchange.Server` with Kerberos | PowerShell 7.6 | the SQLite snapshot and its `.sha256` file only (never Exchange), `Schedule.TaskName` (the name of the daily task of `-Action Schedule`, default `PraCloudMailbox Collect`) and `Schedule.At` (its time on 24 hours, default `02:00`) |
| `Check` | any time, and before Convert | cloud admin server | PowerShell 7.6 | nothing |
| `Convert` | disaster | cloud admin server | PowerShell 7.6 | Entra ID (source of authority, usageLocation, licences), Exchange Online (shared mailboxes, permissions, tag), the journal |
| `Recover` | infrastructure rebuilt | cloud admin server | PowerShell 7.6 | Entra ID (source of authority back to AD, licences, shared identities deleted), case hold, Entra Connect cycles, the journal |

- **One script, one configuration file**, the same on both sides. The objects of a run are the configured scope, or one source chosen at run time (`-Identity`, `-CsvPath`, `-SearchBase` or `-Group`, chapter 9.1), narrowed by `-Scope UsersOnly | SharedOnly` and `-MaxObjects`.
- **Preview by default.** Without `-Mode Apply` nothing is changed. With `-Mode Apply`, Convert and Recover show the plan and ask **one** confirmation (`-Force` for unattended runs).
- **One batch ID** links Convert and Recover: Convert prints it with the exact next command; `-Action Recover -Batch <ID>` rolls that batch back. Running the same command again resumes what is not finished.
- **Every run** prints a banner, numbered steps and a summary card, and writes a log, a transcript and a CSV + HTML report. Exit codes: `0` done, `1` failed (or an object is not ready), `2` done, next step required.

<!-- icon: checklist -->
## 3. The validated procedure

Validated step by step against a test environment (appendix B). Convert and Recover implement exactly this order; every step checks the current state first, so a step already done is not repeated.

### 3.1 Users

| Step | Action | Result |
|---|---|---|
| Convert 1 | `Set-MailUser -ExchangeGuid` empty | The MailUser no longer points to the on-premises mailbox |
| Convert 2 | Source of authority to the cloud (`onPremisesSyncBehavior.isCloudManaged = true`) | Entra Connect ignores the object (20 to 30 s) |
| Convert 3 | usageLocation set from the cloud when needed | The value synchronised from AD can be refused for a licence right after the transfer |
| Convert 4 | Exchange plan: licence group (cloud, or synchronised group switched to the cloud), Kiosk plan of the Teams licence, or direct licence | The **Teams storage (ComponentShared) becomes the primary mailbox** in 45 s to 2 min. Same objectId, SMTP and X500 addresses; the Teams chats and their compliance copies are kept |
| Recover 1 | Case hold lifted if present, source of authority back to AD, one delta cycle | Still a cloud mailbox (the plan is still there): no address gap |
| Recover 2 | Exchange plan removed (licences put back exactly as before Convert) | MailUser with the on-premises ExchangeGuid in 2 to 70 s; the cloud mailbox goes back to ComponentShared **with its content** |
| Recover 3 | eDiscovery case hold on the user, checked in `InPlaceHolds` | The mails received during the disaster stay protected and searchable (about 90 s) |
| End | Licence group back to AD, once no converted user of any batch is left | |

A hold on the cloud mailbox (eDiscovery, Litigation or retention) **blocks Recover 2**: Exchange refuses to give the mailbox back to the on-premises object. The tool lifts its own case hold for the switch and puts it back right after; any other hold stops the user with a message (remove it first). For the same reason a user never carries the retention tag.

### 3.2 Shared mailboxes

| Step | Action | Result |
|---|---|---|
| Convert 1 | `Set-MailUser -ExchangeGuid` empty, source of authority to the cloud | |
| Convert 2 | usageLocation set from the cloud | |
| Convert 3 | Temporary licence (Exchange plan only) | Mailbox in 25 to 70 s |
| Convert 4 | `Set-Mailbox -Type Shared`, **wait until it is a SharedMailbox**, tag (`CustomAttribute1 = Converted`), the licence put back as before, then the permissions of the snapshot | Removing the licence before the conversion is effective disables the mailbox at once. One unit per shared mailbox converted at the same time (`Licensing.Shared.Parallel`), given back after each wave |
| Recover 1 | eDiscovery case hold, checked in `InPlaceHolds` | About 90 s |
| Recover 2 | Entra Connect scheduler paused, Entra ID identity deleted | **The mailbox becomes inactive** in 16 to 48 s, with its content, the hold and the tag |
| Recover 3 | Identity deleted permanently (Entra ID recycle bin) | Otherwise the next synchronisation **restores** the deleted object (same immutableId) |
| Recover 4 | Scheduler resumed (always, even after an error), one delta cycle | Entra Connect creates a **new object** (same immutableId, new objectId): MailUser with the on-premises GUID, mail flows on-premises |
| Later | The retention policy (adaptive scope `IsInactiveMailbox` + tag) picks up the inactive mailbox; the case hold entry can then be removed | Chapter 11 |

### 3.3 States of a mailbox

| | Before the disaster | After Convert | After Recover |
|---|---|---|---|
| **User** — Active Directory | mailbox on-premises | lost | rebuilt (same objectGUID), mailbox on-premises |
| **User** — Entra ID | synchronised from AD | **cloud-managed** | synchronised from AD again |
| **User** — Exchange Online | MailUser (on-premises GUID) + Teams storage (ComponentShared) | **UserMailbox** = the former Teams storage | MailUser (on-premises GUID) + ComponentShared **with the disaster mails, under the case hold** |
| **User** — mail delivered to | on-premises | Exchange Online | on-premises |
| **Shared** — Active Directory | shared mailbox on-premises | lost | rebuilt, shared mailbox on-premises |
| **Shared** — Entra ID | synchronised from AD | **cloud-managed** | **new object** created by Entra Connect (same immutableId) |
| **Shared** — Exchange Online | MailUser (on-premises GUID) | **SharedMailbox**, tagged, permissions granted | new MailUser (on-premises GUID); the cloud mailbox is **inactive** under the case hold, then under retention |
| **Shared** — mail delivered to | on-premises | Exchange Online | on-premises |

The mails received in the cloud during the disaster are **never deleted**: those of the users stay in their ComponentShared storage under the case hold, those of the shared mailboxes in their inactive mailboxes. They are found with eDiscovery (chapter 11). Copying them back into the on-premises mailboxes is not part of the tool.

### 3.4 What the tool never does

- It never writes to Exchange on-premises or to Active Directory (Collect only reads; everything else happens in the cloud).
- It never deletes a user mailbox, and never runs `Set-User -PermanentlyClearPreviousMailboxInfo` (it empties the mails of the cloud mailbox 3 to 6 hours later).
- It never deletes a shared mailbox identity before the case hold is stamped on the mailbox (`InPlaceHolds`): otherwise the mailbox would be soft-deleted, not inactive, and purged after 30 days.
- It never lifts a hold from an object that is already back on-premises.
- It never handles a room or equipment mailbox unless `Scope.ConvertRooms` is set (`KIND_NOT_SUPPORTED` otherwise). The default `SynchronizedShared` path retains the released shared-mailbox behaviour; `CloudResource` is a separate opt-in lifecycle for native resources excluded from synchronisation (chapter 6.2). Neither path automatically merges cloud reservations into the native calendar.
- It never recreates contacts, distribution groups, mail-enabled security groups, dynamic distribution groups or Microsoft 365 groups. Collect can store contacts, distribution groups (distribution and mail-enabled security) and dynamic distribution groups in the snapshot (`Collect.Contacts`, `Collect.DistributionGroups`, `Collect.DynamicDistributionGroups`), for reference only: Check, Convert and Recover never read them. Microsoft 365 groups are cloud objects: they are not collected and not handled. The members of the groups named in `Collect.TargetGroups` (and of `Scope.GroupDN`) are used for one thing, to choose the objects of a run with `-Group`. The only groups the tool changes are the licence group (its source of authority moves to the cloud, chapter 9) and the room lists of the native resources (chapter 6.2).
- It restores calendar settings (booking policies, work hours, booking delegates) only for the native rooms and equipment of the `CloudResource` mode (chapter 6.2). The calendar of a user or of a shared mailbox is not touched, and no calendar-folder permission is restored.

# Part II · Set up

<!-- icon: checklist -->
## 4. Prerequisites

### 4.1 Collect

| Item | Requirement |
|---|---|
| Computer | A dedicated **domain-joined** Windows server that reaches the Exchange server named in `Exchange.Server` (remote Exchange PowerShell, `http://<server>/PowerShell/`, Kerberos). **Recommended topology: use two separate hosts** — keep Collect on this domain-joined server and run the cloud actions on a separate, non-domain-joined cloud admin server. Running both on one domain-joined host is convenient for a rehearsal only, never recommended for production: a domain compromise reaches any application certificate held on a domain-joined machine |
| PowerShell | **PowerShell 7.6 LTS**, 64-bit (`pwsh.exe`), the only supported PowerShell 7 line; Windows PowerShell 5.1 and PowerShell 7.5 or earlier are refused before any code runs. The Exchange cmdlets come from the remote session, so every object Collect reads is a deserialized copy |
| Account | A domain **user** account, member of the Exchange role group *View-Only Organization Management* (rights in [chapter 4.5](#45-minimum-permissions)). A computer account cannot be used: run as SYSTEM, Collect is refused by Exchange remote PowerShell. The AutoMapping list (`msExchDelegateListLink`) and the members of the target groups are read in AD with the same account |
| Software | Nothing to install: the SQLite engine is in `lib\sqlite` |

### 4.2 Cloud actions (cloud admin server)

| Item | Requirement |
|---|---|
| Computer | A dedicated Windows computer that reaches Microsoft 365 and does **not depend on the on-premises AD** (non-domain-joined, managed as a Tier 0 asset; a company machine, not hosted in the lost domain). Check, Convert and Recover warn (and never refuse) when a domain-joined host holds the private key of `Cloud.CertificateThumbprint`; set `Security.AcceptedHostTopology = $true` only if you intentionally run both roles on one host. Additional hardening options: import the write application certificate only at the time of a disaster (and remove it afterwards), use a separate read-only application registration for routine Check runs (`-ConfigPath`), and restrict the application with Conditional Access for workload identities where your licence supports it |
| PowerShell | **PowerShell 7.6 LTS** (`pwsh.exe`), started **without** `-NonInteractive` when the sign-in is interactive |
| Modules | `Microsoft.Graph.Authentication` 2.41.1 or later and `ExchangeOnlineManagement` 3.10.1 or later (checked before any change, in Preview too; the message gives the `Install-Module` commands, one module per command). If other `Microsoft.Graph.*` modules are loaded, they must all be in one version |
| Sign-in | `Cloud.SignIn = 'Certificate'` (an app registration; the certificate with its private key in `Cert:\CurrentUser\My` or `Cert:\LocalMachine\My`) or `'Interactive'` (an administrator signs in; chapter 4.3) |
| Licences | Group mode: a licence group whose licence includes an Exchange Online plan, and enough free units for the users. Kiosk mode: the Exchange Kiosk plan inside the licence the users already have (e.g. Teams Enterprise). Direct mode: free units of `Licensing.Users.SkuPartNumber`. Shared mailboxes: free units of `Licensing.Shared.SkuPartNumber` (any SKU with an Exchange Online plan): one per shared mailbox of a wave, up to `Licensing.Shared.Parallel` (100 by default), never using the `Licensing.Shared.KeepFree` units; one unit is enough, then they go one after another |
| Holds | An eDiscovery case with a case hold policy (`Retention.HoldPolicy`, chapter 4.4), and a retention policy for the inactive shared mailboxes |
| Entra Connect | Recover only: Entra Connect **2.5.76.0** or later on the rebuilt server (it keeps the cloud source of authority of the objects), reachable as described in chapter 6.1 |
| Snapshot and journal | The snapshot file **and its `.sha256` file** copied from the Collect computer; the journal is created by the first Convert |

**The modules are checked before they are imported.** PowerShell imports a module by name from the first folder of `$env:PSModulePath` that holds that name and that version, and some of those folders are writable by a user: a copy of the same name and version placed there would run inside the tool. Before the first cloud call of a run the tool therefore chooses each module by name and version as before (`ExchangeOnlineManagement` and `Microsoft.Graph.Authentication`), checks that **every script and data file** of its folder (`.psd1`, `.psm1`, `.ps1`, `.ps1xml`) **and every `.dll` that PowerShell 7 loads** has a valid Authenticode signature whose certificate chain ends at a Microsoft root certificate (read by thumbprint, never by display text, so it works in any Windows language), and imports the module by the full path of its manifest, in this process. A copy of the same name that sits earlier in the module path never runs. The folders `ref` (reference assemblies), `netFramework` and `Dependencies\Desktop` (the copies for Windows PowerShell) are not loaded by PowerShell 7 and are not checked. Two files are accepted on another ground, each by its name and in its place: `Newtonsoft.Json.dll` signed by the .NET Foundation, and `Dependencies\Core\Microsoft.Graph.Authentication.Loader.dll`, which Microsoft publishes unsigned: it is accepted only when its SHA-256 is the one that the tool pins for that version of `Microsoft.Graph.Authentication` (2.41.1: `0A76238CDB6A063C6005ED3E0C608031ADE9D609DC6527D056E5540C4057888E`; 2.41.2: `FF5AD3B7E53047D15ECC85B6F78EC6E48B877EA453D537E57658CFD0B5EB9695`; 2.42.0: `40A453271746C64DC82BB7DB1CBFF66626EE4E64B1052453642855AEDBE44E69`) or one that you list in `Security.AcceptedModuleFileHashes`. When several Graph versions are installed, the tool takes the highest one that is at the minimum version or later and whose loader is pinned or listed; a higher version that is not usable is skipped, with one Detail line in the log. When none is usable, the error says why. For a version that the tool does not know it names the file and its SHA-256: install a pinned version, or add that SHA-256 to the list after you have checked the file. For a pinned version whose file differs from the one Microsoft published, it names the folder and asks you to delete that copy if you did not install it (for example a copy placed earlier in `PSModulePath` than the installed one: installing the module again does not remove it), or else to reinstall the module from the PowerShell Gallery; it never asks you to list the file. A higher version that is skipped because its file differs from a pin of that very version is also a **warning** (on screen, counted, in the report) that names the folder; a skipped version that the tool does not know, or whose file cannot be read, is a Detail line of the log. The list holds the loader only: no file of Exchange Online is hash-checked. A copy that is not validly signed stops the run before any cloud call, with an error that names its folder and Next steps (delete a copy that you did not install, or install the module again from the PowerShell Gallery; do not edit its files). The Exchange Online module is checked before the first sign-in of the run, so that a refused copy stops the run before the Graph sign-in too. The check takes a few seconds, and its verdict is kept for the run. If this computer does not trust the Microsoft root certificates, the tool cannot judge a module and says so: fix that first. The Collect host loads no cloud module and is not concerned.

> [!IMPORTANT]
> Recover needs the on-premises objects with **their original objectGUID** (AD restored from a backup, not recreated): the immutableId links each Entra ID object to its AD account.

### 4.3 App registration and interactive sign-in

**Certificate sign-in (the default).** Create an app registration for the tool (Entra admin center › *App registrations* › *New registration*, single tenant), upload the public part of its certificate, then:

| Where | What |
|---|---|
| Microsoft Graph, application permissions | `User.ReadWrite.All`, `User-OnPremisesSyncBehavior.ReadWrite.All`, `LicenseAssignment.ReadWrite.All`, `Organization.Read.All`. Group mode: `GroupMember.ReadWrite.All`, and `Group-OnPremisesSyncBehavior.ReadWrite.All` when the licence group is synchronised from AD. To use `-Group` with a Microsoft Entra group, one group-read permission is also needed (`GroupMember.Read.All`, when the app has no `GroupMember.ReadWrite.All`) |
| Office 365 Exchange Online, application permission | `Exchange.ManageAsApp` |
| Admin consent | *Grant admin consent* for all of them |
| Entra ID role | **Exchange Administrator** assigned to the application |
| Microsoft Purview | The service principal in the **eDiscovery Manager** role group (case hold of Recover) |

Check reads the Graph permissions from the token and names the missing ones (`APP_PERMISSION`). The Purview role group is set once by an administrator, in Security & Compliance PowerShell (the *ObjectId* is the one of the **Enterprise application**, not of the app registration):

```powershell
Connect-IPPSSession -UserPrincipalName admin@contoso.com
New-ServicePrincipal -AppId <application-client-id> -ObjectId <enterprise-application-object-id> -DisplayName 'PRA Cloud Mailbox'
Add-RoleGroupMember -Identity eDiscoveryManager -Member <enterprise-application-object-id>
```

**Interactive sign-in.** Set `Cloud.SignIn = 'Interactive'` (any letter case) and `Cloud.TenantId`; `Cloud.UserPrincipalName` is the administrator proposed at the sign-in. The tool then connects to Microsoft Graph with **delegated permissions** (`Connect-MgGraph -Scopes`, the same names as the application permissions above), to Exchange Online and, for the case hold, to Security & Compliance, all with the administrator's account and the Windows account broker (WAM). An administrator of the tenant consents once. The PowerShell process must have a window where someone can answer: it must **not** be started with `-NonInteractive` (the tool says so in plain words), so it cannot run in a scheduled task. `Cloud.AppId` and `Cloud.CertificateThumbprint` are not used.

**The sign-in window.** By default (`Exo.DisableWAM = $false`) the interactive sign-in goes through the Windows account broker (WAM), for Exchange Online and for Microsoft Graph. The broker needs a **parent window handle**, so the console starts every action in a **console window of its own**, titled *PRA Cloud Mailbox - cloud sign-in*, and never with `-NonInteractive`; from the command line, run the tool in a normal PowerShell 7 window. The Microsoft sign-in window can open **behind other windows**. When the run is in a console window of its own, that window says so in one line before each sign-in (*a Microsoft sign-in window may open and can be hidden behind other windows: look for it in the taskbar*): leave it open, it can be minimised, and look for the Microsoft window in the taskbar. If it never appears, use one of three ways out: set `Exo.DisableWAM = $true` (Exchange Online and Microsoft Graph then sign in through the browser instead of the broker, and the line says so), use the certificate sign-in, or run the tool from the command line.

With `Exo.DisableWAM = $true`, Exchange Online gets `-DisableWAM` and the Microsoft Graph option `DisableLoginByWAM` (kept by the Graph module in `.mg\mg.graphoptions.json` of your profile) is set for the sign-in only and put back to its previous value afterwards. During the sign-in the previous value is also kept in the small file `pcm-graphoption-restore.json` of the same folder: if the window is closed before the sign-in ends, the next cloud sign-in of the tool puts the option back from that file and deletes it (one Detail line in the log). A file that is still there because the option could not be put back is never overwritten: the option is left as it is for the run, with a Detail line. The setting must be `$true` or `$false`: any other value stops the interactive sign-in before it starts, and the Setup page of the console shows it. It has no effect on the certificate sign-in.

**`AllSigned` and Exchange Online: `Exo.UseSubprocess`.** ExchangeOnlineManagement writes an unsigned temporary module (`%TEMP%\tmpEXO_*.psm1`) when it connects, for the certificate sign-in as well as for the interactive one, and the policy `AllSigned` refuses it in the PowerShell process that imported the module. On a computer whose effective policy is `AllSigned` (any scope, `Get-ExecutionPolicy -List`), set `Exo.UseSubprocess = $true` in the configuration file: every Exchange Online and Security & Compliance command of the run then runs in **one child PowerShell 7 process** that the tool starts for the run, and Microsoft Graph stays in the process of the run. With `Exo.ChildStart = 'Auto'` (the default), the tool reads the policy and, under `AllSigned`, starts that child with `-ExecutionPolicy Bypass` **for that child only**: nothing else of the policy changes, and the child ends with the run. The script of the child goes through its standard input as the first line; its request, with a token that only this run knows, is the second line, read as data (the text of a script block can be written to the PowerShell event log, a line of data is not). No script file is written and nothing stays on disk. The tool has already checked the Microsoft signature of every file of ExchangeOnlineManagement and noted the SHA-256 of each file (the check of the modules, [chapter 4.2](#42-cloud-actions-cloud-admin-server)). The tool takes those hashes before and after its signature check and refuses a file that changed in between. Because the child no longer obeys the policy, it checks the files again just before it imports the module, by its full path, and refuses a file that changed, a file that was added or a link made in the folder since; it then keeps every file open for reading only for as long as it lives, so that no process can change, rename or delete one of them, and checks them again before each sign-in. The first statements of the child fence its module path (the modules of PowerShell only) and turn module auto-loading off, before any command runs, and it imports the three core modules of PowerShell by their full path; it loads no other module, and it runs only the Exchange Online commands that the tool uses. The two processes talk through a pipe that only your account can open, created by the tool, whose client must be the child that the tool started. The child answers with plain data (the properties that the tool reads, in answers of bounded size), never with objects. A policy set by Group Policy (`MachinePolicy`, `UserPolicy`) cannot be overridden by a process parameter: the run then stops before any sign-in, with a message that says so and the Next steps. **Under `AllSigned`, PCM supports the certificate sign-in through the child process. The interactive sign-in is not supported there:** `Cloud.SignIn = 'Interactive'` with `Exo.UseSubprocess = $true` is refused when the configuration is read (the console and the command line alike), before any sign-in, with the Next steps: use the certificate sign-in, or set `Exo.UseSubprocess = $false` on a computer whose execution policy allows Exchange Online in the process of the run. Without `Exo.UseSubprocess`, a refusal by the policy at the sign-in is told in the same way, with the Next step that sets it ([Execution policy, publisher trust and application control](#execution-policy-publisher-trust-and-application-control)).

**One Exchange Online session.** The sign-in stops, in plain words, when an Exchange Online session already exists in the PowerShell window (open a new PowerShell 7 window, started with `-NoProfile` if your profile signs in to Exchange Online: the tool never uses or closes a session that it did not open), and when the session that it opens, or the Security & Compliance session of a rollback with the case hold, is not in the tenant of `Cloud.TenantId` (a certificate sign-in is also checked against `Cloud.AppId`). For a wrong tenant the message gives the action that fits the sign-in: check `Cloud.Organization` and `Cloud.TenantId` for the certificate, sign in with an account of the tenant for the interactive sign-in. At the end of the run the tool signs out only its own connections. A sign-out that fails, for Exchange Online, Security & Compliance or Microsoft Graph, is a warning that says to close the PowerShell window: the result and the exit code of the run stay the ones of its work.

### 4.4 Case hold and retention

Created once, before the disaster, by a compliance administrator:

```powershell
Connect-IPPSSession -UserPrincipalName admin@contoso.com

# eDiscovery case hold used by Recover (users and shared mailboxes): Retention.HoldPolicy = 'PRA-Recover-Hold'
New-ComplianceCase -Name 'PRA Recover'
New-CaseHoldPolicy -Name 'PRA-Recover-Hold' -Case 'PRA Recover' -Enabled $true
New-CaseHoldRule -Name 'PRA-Recover-Hold-Rule' -Policy 'PRA-Recover-Hold'      # no query: everything is held

# Retention of the inactive shared mailboxes (tag written by Convert: Retention.TagAttribute / TagValue)
New-AdaptiveScope -Name 'PRA-Converted-Inactive' -LocationType User -RawQuery '(IsInactiveMailbox -eq "True") -and (CustomAttribute1 -eq "Converted")'
New-RetentionCompliancePolicy -Name 'PRA-Converted-Retention' -AdaptiveScopeLocation 'PRA-Converted-Inactive' -Applications 'User:Exchange' -Enabled $true
New-RetentionComplianceRule -Name 'PRA-Converted-Retention-Rule' -Policy 'PRA-Converted-Retention' -RetentionDuration Unlimited -RetentionComplianceAction Keep
```

- The case hold protects at once (about 90 s per object); the adaptive scope needs **up to 5 days** to pick up a new inactive mailbox. The case hold covers the meantime.
- An eDiscovery case hold holds **at most 1,000 mailboxes** (Microsoft Purview limit, `Retention.HoldPolicyLimit`). Recover handles this itself: once `Retention.HoldPolicy` is full, it creates `<HoldPolicy>-02`, `<HoldPolicy>-03`... in the **same case** (with a rule that holds everything) and keeps using them — nothing to configure by hand, one configuration file is enough for the whole volume. A sibling policy being deleted is left out, its number is not used again.
- The adaptive scope never catches a mailbox that is already deleted without a hold: this is why Recover puts the case hold **before** deleting a shared identity.
- Retention policies applied to **every** mailbox of the organisation would also hold the users' cloud mailboxes and block their Recover: Check warns about them (`ORG_HOLD`).

### 4.5 Minimum permissions

The tables below come from the code (`RequiredGraphRoles`, `Get-PcmDelegatedScope`, `Get-PcmRoleNeed`, the cmdlets that each action calls). Give each account **no more** than the row of the actions it runs. A cell marked **to confirm** could not be proved from the code and must be checked once in your tenant before the real day.

**Certificate sign-in (application permissions)**

| Action | Microsoft Graph (application) | Exchange Online | Security & Compliance | Other |
|---|---|---|---|---|
| **Collect** | none | none | none | Exchange **on-premises**: remote PowerShell with Kerberos and a role that allows the Collect cmdlets (table below); read access to AD (ADSI) |
| **Check** | The four base permissions are **read from the token** and must be there (`User.ReadWrite.All`, `User-OnPremisesSyncBehavior.ReadWrite.All`, `LicenseAssignment.ReadWrite.All`, `Organization.Read.All`); with `Licensing.Users.Mode = 'Group'` also `GroupMember.ReadWrite.All`. Reads only: users, subscribed SKUs, organisation, the licence group and its source of authority | `Exchange.ManageAsApp` + **Exchange Administrator**: `Get-Recipient`, `Get-MailUser`, `Get-Mailbox`, `Get-MailboxLocation`, `Get-User`, `Get-OrganizationConfig`, `Get-MailboxPermission`, `Get-RecipientPermission` | `Check -Batch -Expect Retained` only: `Get-CaseHoldPolicy` (eDiscovery Manager) | none |
| **Convert** | The four base permissions; Group mode: `GroupMember.ReadWrite.All`, and `Group-OnPremisesSyncBehavior.ReadWrite.All` if the licence group is synchronised from AD. Writes: `usageLocation`, the source of authority of users and of the licence group, licence assignment, licence group membership | `Exchange.ManageAsApp` + **Exchange Administrator**: `Set-MailUser`, `Set-Mailbox`, `Add-MailboxPermission`, `Add-RecipientPermission` and the reads above | none (native resources of the opt-in lifecycle need no compliance connection) | none |
| **Recover** | The same as Convert, plus the deletion of the shared identities (`User.ReadWrite.All`) | The same as Convert | **eDiscovery Manager** role group: `Get-CaseHoldPolicy`, `Set-CaseHoldPolicy`, `New-CaseHoldPolicy`, `New-CaseHoldRule` | Entra Connect: `Get-ADSyncScheduler`, `Set-ADSyncScheduler`, `Start-ADSyncSyncCycle` in `Remoting` mode (WinRM, account in `ADSyncAdmins`), or what your `Script` does; nothing in `Manual` mode |
| **Native rooms/equipment** (opt-in) | `User.ReadWrite.All` only | The cmdlets of chapter 6.2 (`New-Mailbox`, `Set-CalendarProcessing`, `New-MailContact`, `New-DistributionGroup`, `Get-AcceptedDomain` ...) exposed to the app by Exchange RBAC | none | none |

Permanent deletion of a deleted shared identity (`directory/deletedItems`) is made with `User.ReadWrite.All`; whether another permission is required in your tenant is **to confirm**.

**Interactive sign-in (delegated permissions and Microsoft Entra roles)**

The delegated scopes requested at the sign-in are the same names as the table above, according to the licensing mode and the resources of the configuration: `User.ReadWrite.All`, `User-OnPremisesSyncBehavior.ReadWrite.All`, `LicenseAssignment.ReadWrite.All`, `Organization.Read.All`; in `Group` mode `GroupMember.ReadWrite.All` and `Group-OnPremisesSyncBehavior.ReadWrite.All`; `GroupMember.Read.All` when no `GroupMember.ReadWrite.All` is requested (to read the groups of `-Group`). An administrator of the tenant consents once. The delegated permission is limited by the roles of the account that signs in:

| Action | Entra roles (any one of the roles of each line) | Source |
|---|---|---|
| **Check** | Global Reader, Global Administrator, Exchange Administrator or User Administrator: read users, licences and Exchange Online recipients | `Get-PcmRoleNeed`; Check compares them with what **Convert** needs when the sign-in is interactive |
| **Convert**, **Recover** | Hybrid Identity Administrator or Global Administrator: move the source of authority of users and groups. User Administrator or Global Administrator: usage location, licences, deletion of identities. Exchange Administrator or Global Administrator: mailboxes and mailbox permissions in Exchange Online. Groups Administrator, User Administrator or Global Administrator: membership of the licence group | `Get-PcmRoleNeed` |
| **Recover** (case hold), `Check -Batch -Expect Retained` | Member of the **eDiscovery Manager** role group in Microsoft Purview (not readable from Microsoft Graph) | the Check says it must be checked by hand |

The mapping of the interactive roles to the actions is **to confirm in your tenant**: the code reads the roles of the account and warns when none of a line is held, but only a rehearsal proves that nothing else is refused.

**Collect (Exchange on-premises and Active Directory)**

The Collect account uses the cmdlets that the code imports from the remote session: `Get-Mailbox`, `Get-MailboxStatistics`, `Get-MailboxPermission`, `Get-ADPermission`, `Get-Recipient`, `Get-User`, `Get-Group`, `Get-MailContact`, `Get-DistributionGroup`, `Get-DistributionGroupMember`, `Get-DynamicDistributionGroup`, `Get-ExchangeServer`, `Set-ADServerSettings`, `Get-CalendarProcessing`, `Get-MailboxCalendarConfiguration`. The Exchange role group *View-Only Organization Management* gives all of them, `Get-ADPermission` included (nothing else is needed). The account must be a domain **user** account: Exchange remote PowerShell does not accept a computer account, so a Collect that runs as SYSTEM (or as the computer) stops at step 1 with "couldn't be found". A new member of the role group can be refused for a few minutes ("isn't assigned to any management roles") until the membership reaches the domain controllers that Exchange reads. Collect needs **neither the Exchange management tools nor the Remote Server Administration Tools (RSAT)**: the cmdlets come from the remote session and Active Directory is read with ADSI. The account is a **standard domain user**: it needs no mailbox and no local administrator rights for Collect itself. Only **registering the task** needs an elevated window (administrator rights on the computer that runs it). The account must not be SYSTEM, the computer account or a (group) managed service account such as a gMSA: Exchange refuses them, and `-Action Schedule` refuses them first, with the reason ([Scheduling](#scheduling)). On a domain controller, the account of a scheduled task also needs the right **Log on as a batch job**, and `-Action Schedule` checks it (on a member server the task is registered the same way). The account also reads AD objects with ADSI (`msExchDelegateListLink`, group members, the class of an object): authenticated users can do it by default. Collect never writes to Exchange or to AD.

**File system**

| Where | Right | Who |
|---|---|---|
| `data\` (snapshot, its `.sha256`, `backup\`) | write on the Collect computer; read on the cloud admin server | the Collect account; the operator |
| `data\PraCloudMailbox-journal.db` | read and write on the cloud admin server | the operator of Convert and Recover |
| `logs\`, `reports\` | write | every account that runs the tool |
| `logs\gui\` | write: the console writes its run files, the generated run settings and its wave lists there | the operator of the console |
| `config\PraCloudMailbox.config.psd1` | read; write only to the administrator who edits it | |
| the package folder | read (execute) only | everyone: the integrity check refuses a package that changed |
| the snapshot and its backups | a **restricted** access list, never **Domain Users** | the administrators of the tool and the backup account |

The tool creates the `data`, `logs` and `reports` folders itself when they are missing, **private from the first moment**: no inherited permission, full control for the account that runs it, SYSTEM and the local Administrators only. A folder that already exists is left exactly as you set it. If a folder cannot be created, or cannot be made private, the run stops and says why. The letter case of these folder names does not matter in the configuration (`.\Logs` is the same as `.\logs`).

<!-- icon: download -->
## 5. Installation

1. Download `PraCloudMailbox-<version>.zip` and its `.sha256` file from the release page. Compare the hash of the zip with the one in the `.sha256` file (the file holds `<hash>  <file name>`; the letters can be capital or small):

```powershell
(Get-FileHash .\PraCloudMailbox-2.4.2.zip -Algorithm SHA256).Hash
Get-Content .\PraCloudMailbox-2.4.2.zip.sha256
```

2. Extract it, copy the folder to `C:\PRA\PraCloudMailbox` on the cloud admin server and on any other server that runs Collect, and unblock the files.
3. Check the signature of the verifier (see *Package integrity* below). Do not run a package that fails. If PowerShell itself refuses the entry script, see [Execution policy, publisher trust and application control](#execution-policy-publisher-trust-and-application-control) below.
4. On the cloud admin server, install the modules (an administrator PowerShell 7):

```powershell
Install-Module Microsoft.Graph.Authentication -MinimumVersion 2.41.1 -Scope AllUsers -Force
Install-Module ExchangeOnlineManagement -MinimumVersion 3.10.1 -Scope AllUsers -Force
```

`-Force` also updates or reinstalls a module that is already installed. If an older version still conflicts, close every PowerShell window, open a new one as administrator, run `Uninstall-Module <ModuleName> -AllVersions -Force`, then the `Install-Module` command again.

5. Import the certificate of the app registration (with its private key) in `Cert:\LocalMachine\My` or in `Cert:\CurrentUser\My` of the account that runs the tool (not needed for an interactive sign-in).
6. Fill in the configuration (chapter 6) and copy it to the other side: **the same file** is used by Collect and by the cloud actions.

To upgrade an installed tool, replace the **whole package folder**, `lib` included, with the new one: do not copy the new files over the old ones. The integrity check refuses a leftover file that the new package does not list, for example the `lib\sqlite\netstandard2.0\x64\SQLite.Interop.dll` of an earlier version (`Package integrity: unexpected stable file`). Keep your `config\` file and the `data\`, `logs\` and `reports\` folders by moving them from the old folder to the new one.

**Upgrade order across two hosts.** Upgrade the **cloud admin server first**, then the Collect host:
- Upgrade PowerShell to **7.6 LTS** on every host, then re-register the daily Collect task with `-Action Schedule -Mode Apply` if it still points to a 7.5 `pwsh.exe` (a 7.5 host stops before the integrity bootstrap and logs a timestamped error to `logs\PraCloudMailbox-engine.log`).
- Snapshot schema 3 and journal schema 3 are unchanged: a 2.2.0 cloud admin server reads snapshots written by a 2.1.1 Collect (with warnings only for absent 2.2.0 fields), and a 2.1.1 reader still opens a database written by a 2.2.0 Collect.
- A new snapshot no longer contains the built-in privileged trustees (`Collect.ExcludeBuiltInBySid` is on by default, section 6); a configuration file that sets the key keeps its value.
- Because unknown configuration keys are refused, add new 2.2.0 configuration sections (`Snapshot`, `Journal`, `Storage`, `Cleanup`, `Security`, `Console`) to a shared configuration file **only after the last host is upgraded to 2.2.0**; the same holds for the two optional settings of 2.3.0, `Exo.DisableWAM` and `Security.AcceptedModuleFileHashes`.

| Folder | Content |
|---|---|
| `Invoke-PraCloudMailbox.ps1` | the tool (the only script to run) |
| `PraCloudMailbox.psd1`, `PraCloudMailbox.psm1` | the module manifest (the single source of the tool version) and the root module |
| `PackageIntegrity.psd1` | the signed SHA256 inventory of every stable file |
| `module\` | `PRA.Common` (console, log, configuration, reports), `PRA.Store` (SQLite), `PRA.Collect` (Exchange, remote session), `PRA.Cloud` (Graph, Exchange Online, holds, Entra Connect), `PRA.Gui` and its parts (the console), `Test-PackageIntegrity.ps1` (the verifier) |
| `lib\sqlite\` | System.Data.SQLite 2.0.5 for PowerShell 7 (`netstandard2.0`) and the official SQLite 3.55.0 library (`x64\e_sqlite3.dll`), x64 |
| `config\` | the configuration, `Targets.sample.csv`, `EntraConnect.sample.ps1` (Entra Connect `Script` mode) |
| `templates\` | the HTML report template |
| `docs\` | the two guides (Markdown and HTML) and their pictures |
| `data\`, `logs\`, `reports\` | created at run time: snapshots and journal, logs and transcripts, CSV and HTML reports |

### Package integrity

The tool runs only from a package signed by its owner. `module\Test-PackageIntegrity.ps1` and `PackageIntegrity.psd1` must carry a valid, **timestamped** Authenticode signature of the owner (thumbprint `0F28E442889F17B5F4D251E8F96E7CC6E2C9C6D6`); every PowerShell file of the inventory must be signed by the same owner; every stable file (modules, XAML, template, sample files, SQLite library, README, licence, change log, guides, images) must match the SHA256 of the signed manifest. The entry script and each module run the check first. It stops the tool, before any import, window or operation, on:

| Message | Cause |
|---|---|
| `Package integrity: expected trusted, timestamped owner signature` | a PowerShell file or the manifest is unsigned, signed by someone else, or not timestamped |
| `Package integrity: SHA256 mismatch` | a stable file was changed |
| `Package integrity: missing inventory path` | a file of the inventory is missing |
| `Package integrity: unexpected stable file` | a file that is not in the inventory was added |
| `Package integrity: reparse point` or `reparse-point ancestor` | a link where a plain file or folder must be |
| `Package integrity: invalid, duplicate or unapproved inventory path/hash` | the manifest itself is not valid |

There is no unsigned mode, switch or environment bypass. **Not covered, by design**: `config\PraCloudMailbox.config.psd1`, `config\EntraConnect.cred.xml`, the CSV lists kept in `config\`, and the generated folders `data\`, `logs\` and `reports\` (matched case-insensitively at the package root). A signature detects a change; it does not stop the file system from being written. Non-redirecting reparse tags used by OneDrive cloud files, data deduplication and WOF compression are accepted; redirecting tags (symbolic links, junctions, mount points) and unknown or unreadable tags are refused. On an isolated server without access to the root authority or revocation lists, the verifier accepts the pinned owner thumbprint when the signature value, signed digest and timestamp token verify offline, and prints one warning advising you to install the publisher root certificate. Output folders (`Store.Path`, `Store.BackupFolder`, `Store.JournalPath`, `Logging.Folder`, `Report.Folder`) must be outside the package or the canonical `data`, `logs` and `reports` folder (a sub-folder of its own canonical folder is accepted); any other folder inside the package is refused before a file is written.

### Execution policy, publisher trust and application control

The files of the package are signed and timestamped by the owner. What you see depends on the policy of the server:

| Policy of the server | What you see | What to do |
|---|---|---|
| `RemoteSigned` (the default of Windows Server) | A file downloaded from the Internet carries a mark, and PowerShell asks or refuses. | Unblock **the whole folder** once, every file and not only the scripts (the command is in the first box of this guide and in step 2 of this chapter). |
| `AllSigned` | PowerShell checks the entry script **before** the tool starts and refuses a publisher that it does not trust: the tool cannot do that check for you. | Add the publisher to the Trusted Publishers of the machine, after checking the thumbprint (below). A run without a window where PowerShell can ask (the daily Collect task, an action started by the console, which closes the standard input of its child) cannot answer the question: trust the publisher **before** you register the task or open the console, and trust the publishers of the Microsoft modules that the tool loads too (`Microsoft.Graph.Authentication` and `ExchangeOnlineManagement`), from a window where you can answer the prompt. ExchangeOnlineManagement writes an unsigned temporary module when it connects, and the policy refuses it in the process that imported the module: on the cloud admin server set `Exo.UseSubprocess = $true` (certificate sign-in only), so that the Exchange Online part runs in a child process started with `-ExecutionPolicy Bypass` for itself only (see `Exo.ChildStart`; the tool checks the signature of the module files first), except under a Group Policy, where no start mode can work. Rehearse Collect under your own policy before you rely on it. |
| Application control (WDAC, AppLocker) | It depends on your policy: a script that no rule allows does not run, or runs in Constrained Language mode. | Allow the publisher (its certificate or thumbprint), or the path of the package folder, in your rule. The project has not tested the tool in Constrained Language mode: rehearse under your own policy. |
| The server cannot build the chain of the publisher (no Internet, no root certificate, no revocation list) and the policy checks signatures | PowerShell refuses the entry script, or a PowerShell window that the console opens stays open on its own while the console waits. | Start the console with `pwsh -ExecutionPolicy Bypass -STA -File .\Invoke-PraCloudMailbox.ps1 -Gui` (or the command line with `pwsh -ExecutionPolicy Bypass -File …`). The process scope is inherited by every child process of the console, and changes nothing on the server. The tool's own check of the signatures and of every file still runs at each start, so a changed file is still refused. Under a policy set by Group Policy (`MachinePolicy`, `UserPolicy`), `-ExecutionPolicy` has no effect: trust the publisher, or ask for an exception. A scheduled task cannot answer a question: trust the publisher on that computer (below) instead of adding `-ExecutionPolicy Bypass` to the task. |
| No Internet, or the public root certificate is missing | Windows says that the signature is *not trusted*. | Install the root certificate of the publisher (below), or accept the single warning: see the paragraph on an isolated server in [Package integrity](#package-integrity). |

**Trust the publisher (AllSigned, application control).** On a computer that has the downloaded package:

```powershell
$certificate = (Get-AuthenticodeSignature .\Invoke-PraCloudMailbox.ps1).SignerCertificate
$certificate.Thumbprint          # must be 0F28E442889F17B5F4D251E8F96E7CC6E2C9C6D6: stop if it is not
Export-Certificate -Cert $certificate -FilePath .\pra-publisher.cer
```

On the server, as administrator, after the same thumbprint check on the `.cer` file: `Import-Certificate -FilePath .\pra-publisher.cer -CertStoreLocation Cert:\LocalMachine\TrustedPublisher`.

**Install the root certificate on a server without Internet.** On a computer that can build the chain, list it: `$chain = [Security.Cryptography.X509Certificates.X509Chain]::new(); [void]$chain.Build($certificate); $chain.ChainElements.Certificate | Select-Object Subject, Thumbprint, NotAfter`. Export the last certificate of the list the same way, compare its thumbprint with the one that the certification authority publishes, and import it into `Cert:\LocalMachine\Root` of the server. Without it the tool still starts, on the conditions of the paragraph on an isolated server in [Package integrity](#package-integrity), with one warning.

**What is still open.** Whether the revocation of the signer certificate is checked on an isolated server is not settled: with no revocation list, the isolated acceptance takes an unknown revocation status as it is. A revocation is made known by the release notes and the security advisory of the project; renew the trust when a new signing certificate is announced ([SECURITY.md](https://github.com/Nico77600/PraCloudMailbox/blob/main/SECURITY.md)).

<!-- icon: settings -->
## 6. Configuration

`config\PraCloudMailbox.config.psd1` is a PowerShell data file. An unknown setting is refused (spelling mistakes are detected); relative paths are relative to the tool folder. Every value that an operator types is **case-insensitive** (modes, scopes, names); GUIDs are compared as hex.

| Section | Settings |
|---|---|
| `Environment` | Label used in the backup file names; a snapshot or a batch made for another environment is refused (letter case ignored) |
| `Exchange` | `Server` (host name of an Exchange server, **required by Collect**), `DomainController` (the same DC for every read of a run). `ConnectionMode` of 1.x is gone: `Local` is refused with a migration message, `Remote` is ignored |
| `Scope` | `Mode` (`Auto`, `OU`, `Group`, `Csv`), `SearchBase`, `GroupDN`, `CsvPath` (column `Identity`: UPN, SMTP, sAMAccountName, DN or GUID), `IncludeUsers`, `IncludeShared`, `IncludeRoom`, `IncludeEquipment`, `ExcludeSamAccountNames`, `ConvertRooms` (default `$false`), `ResourceMode` (`SynchronizedShared`, default, or `CloudResource` for unsynchronised native resources) |
| `Collect` | `SharedPermissions`, `ExpandGroupTrustees` (groups used as trustees: members stored and granted one by one), `ExcludeTrustees` (wildcards), `ExcludeBuiltInBySid` (default `$true`; `$false` keeps the built-in and privileged trustees and group members, see below), `MailboxStatistics`, `Contacts`, `ContactsSearchBase`, `DistributionGroups`, `DistributionGroupsSearchBase`, `DynamicDistributionGroups`, `TargetGroups` (groups kept **with all their members**, nested groups, computers and contacts included, so that `-Group` works after the disaster; `Scope.GroupDN` is always kept too; a group that is not found is a warning), `MaxDropPercent` (0 to 100, default 50: a Collect that finds no mailbox, or more than this percentage fewer than the last complete snapshot of the same scope, writes nothing and fails; 100 accepts any size) |
| `Store` | `Path` (snapshots), `KeepSnapshots`, `BackupFolder` (a consistent copy and its `.sha256` after each Collect), `MaxSnapshotAgeDays` (Check warns beyond; set to `2` when Collect runs daily), `JournalPath` (journal of Convert and Recover, cloud side), `RefuseForeignObjects` (default `$true`: refuses a snapshot or journal database that holds a trigger, view or virtual table; `$false` turns those refusals into warnings while keeping triggers and views disabled on the connection) |
| `Snapshot` | `Authenticate` (default `$false`: Collect writes a keyed HMAC-SHA-256 `.auth` sidecar), `RequireAuthentication` (default `$false`: Convert/Recover Apply require valid `.auth`), `KeyFile` (32-byte key created with `New-PcmAuthKeyFile`) |
| `Journal` | `Seal` (default `$false`: HMAC-SHA-256 batch seal in `meta`), `RequireSeal` (default `$false`: Recover Apply requires valid batch seal), `KeyFile`, `ChainEvents` (default `$false`: links new `batch_event` rows by SHA-256) |
| `Storage` | `Protect` (`Off`, `KeyFile` or `Certificate`; default `Off`: writes an additional AES-256-GCM `.pcmenc` backup copy with mandatory primary + offline recovery keys while keeping the clear copy), `KeyFile`, `RecoveryKeyFile`, `CertificateThumbprint`, `RecoveryCertificateThumbprint` |
| `Cleanup` | `MinGenerations` (default 10), `MinDays` (default 90) — minimum history floor enforced by `-Action Cleanup` unless `-AllowBelowMinimumHistory` is given |
| `Cloud` | `SignIn` (`Certificate` or `Interactive`), `UserPrincipalName` (the administrator proposed at an interactive sign-in), `TenantId`, `Organization`, `AppId`, `CertificateThumbprint`, `DefaultUsageLocation` (two letters, for the objects without usageLocation) |
| `Exo` | `MinModuleVersion` (default `3.10.1`, the run stops before any change when the module is older; it cannot go under the built-in minimum), `UseSubprocess` (default `$false`: Exchange Online runs in the process of the run; `$true`: every Exchange Online and Security & Compliance command runs in one child PowerShell 7 process of the run, certificate sign-in only (the interactive sign-in is refused with it), Microsoft Graph stays in the process of the run; needed under the execution policy `AllSigned`, see [chapter 4.2](#42-cloud-actions-cloud-admin-server)), `ChildStart` (only with `UseSubprocess`; `Auto`, `Stdin` or `File`, any letter case, default `Auto`; the script of the child always goes through its standard input and no script file is written: `Stdin` starts the child under the execution policy of the computer, which `AllSigned` refuses; `File` starts it with `-ExecutionPolicy Bypass` for that child only; `Auto` starts it with `Stdin` and, when the child cannot import a module that is not signed (what ExchangeOnlineManagement does when it connects), which it checks before any sign-in, starts it once more with `File`, so that no sign-in is ever repeated; under `AllSigned` `Auto` starts with `File` at once; one warning per run says why; under a Group Policy that enforces `AllSigned` no mode can work and the run stops with a message that says so), `DisableWAM` (default `$false`: the interactive sign-in goes through the Windows account broker (WAM); `$true`: browser sign-in instead, for Exchange Online (`-DisableWAM`) and for Microsoft Graph (`Set-MgGraphOption -DisableLoginByWAM`, set for the sign-in only and put back afterwards); only for `Cloud.SignIn = 'Interactive'`, see [chapter 4.3](#43-app-registration-and-interactive-sign-in)) |
| `Polling` | `IntervalSeconds`, `MailboxTimeoutMinutes`, `SyncTimeoutMinutes`, `HoldTimeoutMinutes` (`Check -Batch` waits with the same values: `MailboxTimeoutMinutes` for `Provisioned`, `SyncTimeoutMinutes` for `Deprovisioned`, `HoldTimeoutMinutes` for `Retained`), `CallTimeoutMinutes` (1 to 60, default 5: the time the tool waits for **one** answer of Microsoft 365; see the paragraph **When Microsoft 365 does not answer** below) |
| `Licensing` | `Users.Mode` (`Group`, `Kiosk`, `Direct`), `Users.GroupId` (object ID of the licence group), `Users.SkuPartNumber` (Direct), `Shared.SkuPartNumber` (temporary licence), `Shared.Parallel` (shared mailboxes converted together, 1 to 1000, default 100), `Shared.KeepFree` (units of the shared mailbox licence that Convert never uses, default 0; the users who draw from the same licence leave them free too) |
| `Recover` | `WaveSize` (shared mailboxes rolled back together, 1 to 1000; 0 or absent = the value of `Licensing.Shared.Parallel`; Recover uses no licence unit), `RequireAnchors` (default `$true`: an object that the cloud contradicts is left untouched; `$false` turns those refusals into warnings, chapter 10), `RequireAdVerified` (default `$false`; `$true` requires `-AdVerified` or typing `AD VERIFIED` before Recover Apply) |
| `Retention` | `TagAttribute`, `TagValue` (written on the shared mailboxes), `HoldPolicy` (case hold policy of Recover), `HoldPolicyLimit` (mailboxes per policy before a sibling is created, 1 to 1000, default 1000) |
| `Resources` | `LicensingGroupId` (old protected native journals only; unused for new resources), `OnPremisesRoutingDomain` (destination domain of the rebuilt native resources), `OnPremisesReady` (explicit operator assertion, default `$false`), `AllowUnprotectedDeletion` (explicit cloud-bookings/messages loss acknowledgement, default `$false`), `Parallel` (native resource waves, 1 to 1000, default 100) |
| `EntraConnect` | `Mode` (`Remoting`, `Script`, `Manual`), `Server`, `ScriptPath`, `CredentialPath` (`Script` mode: the credential file given to the script), `MinVersion` (chapter 6.1) |
| `Security` | `AcceptedHostTopology` (default `$false`: warns when a domain-joined host holds the cloud certificate key), `TypedConsents` (default `$false`: requires typed phrases for native resource consents and `-AcceptUnverifiedSnapshot`), `RequireProtectedFolders` (default `$false`: warns on exposed folder/script ACLs; `$true` refuses Apply on exposed package/data paths), `AcceptedWriterSids` (additional trusted SIDs), `AcceptedModuleFileHashes` (default empty: list of SHA-256 values, 64 hexadecimal characters in any letter case, of the unsigned loader file of the Microsoft Graph module when the tool does not pin it yet; see **The modules are checked before they are imported** in [chapter 4.2](#42-cloud-actions-cloud-admin-server)) |
| `Logging`, `Report` | Folders; `Logging.TimestampOffset` (default `$false`: appends UTC offset to log lines); `Logging.WindowsEvents` (`Off` default, or `Auto`); `Report.Enabled` |
| `Console` | `NetworkProbes` (`Auto` default, or `Off` to skip startup HTTPS and Exchange probes in `-Gui`) |

System mailboxes (HealthMailbox, SystemMailbox, DiscoverySearchMailbox...) and system or administration trustees (NT AUTHORITY, SIDs, Exchange and domain admin groups) are always excluded.

**Built-in and privileged accounts (`Collect.ExcludeBuiltInBySid`, default `$true`).** Collect does not store the privileged built-in accounts and groups as trustees of a shared mailbox, as members of an expanded group or as members of a target group. They are recognised by SID, never by name, so a French *Administrateur* or *Admins du domaine* is excluded like its English twin: the well-known SIDs (Everyone, SYSTEM, Authenticated Users, Network Service...), every built-in group `S-1-5-32-*` (Administrators `-544`, Account Operators `-548`, Server Operators `-549`, Print Operators `-550`, Backup Operators `-551`...) and these domain RIDs: `500` Administrator, `502` krbtgt, `512` Domain Admins, `516` Domain Controllers, `518` Schema Admins, `519` Enterprise Admins, `520` Group Policy Creator Owners, `521` Read-only Domain Controllers, `526` Key Admins, `527` Enterprise Key Admins. The snapshots written before 2.2.2 are read unchanged; the permission rows of a new snapshot no longer contain these trustees (set the key to `$false` to keep them). FullAccess, SendAs and SendOnBehalf trustees are checked by the SID of the account that Active Directory returns for them, like group members. For a target group, Collect counts the built-in or privileged members it skips (a privileged nested group is skipped with its members), writes one line per group in the log and gives **one warning** when a skipped account has a mailbox. A mailbox is never dropped for this reason: an account with `adminCount = 1` that has a mailbox stays in the snapshot and Collect lists those mailboxes in **one warning** (check that each is a mailbox a Convert should move; an account that left a protected group can keep `adminCount = 1`). The `adminCount` check covers the domain of the default naming context of the Collect account only: in a forest with several domains, run Collect for each domain or check the child domains by hand. An Active Directory object that the Collect account cannot read gives **one warning with the count** and the first names, never a failure and never silence: give the account read access to them, or accept the gap.

**When Microsoft 365 does not answer.** During a service incident a call can stay pending for ever. The cloud actions (Check, Convert, Recover) therefore wait for **one** answer of Microsoft 365 at most `Polling.CallTimeoutMinutes` (default 5): every read and every change of Microsoft Graph, Exchange Online and Security & Compliance, and every sign-in (an interactive sign-in window gets at least 15 minutes, because a person answers it). The limit does not cut the waits that are meant to be long (`MailboxTimeoutMinutes`, `SyncTimeoutMinutes`, `HoldTimeoutMinutes`: each of their polls is a call of its own). When a call does not answer in time, the run stops like it does for any other error: the message says that Microsoft 365 did not answer within N minutes during which step, with the link https://status.cloud.microsoft; the summary ends with `RESULT: FAIL`, exit code 1, and the next steps give the command to run again (the command with `-Batch` for a Convert or Recover batch). Nothing is written to the journal that did not happen: an object whose change did not answer keeps the last step that was confirmed, and the next run reads the state of the object again before it does anything (a change that Microsoft 365 had applied anyway is seen, not repeated). In a scheduled task, test the exit code. How it works: the Exchange Online and Graph sessions belong to the PowerShell of the run, so no call is moved to another one; a watchdog only watches a deadline and, when it is reached, stops the run the way Ctrl+C does (the cleanups run: Entra Connect scheduler resumed, journal closed, report and summary written). If a call does not react to the stop, the watchdog ends the process after 30 seconds, with the same message and the next steps on the console and in the log (the summary and the report are then not written; after a Recover, check that the Entra Connect scheduler is running). Not covered: the Entra Connect server (remoting or script) and the remote session of Collect to Exchange on-premises.

**Run-only settings.** The console never writes the configuration file. It writes the settings that the operator changed to a generated copy (`logs\gui\run-<id>\effective.config.psd1`), passes it as `-ConfigPath` and gives the original file as `-BaseConfigPath`. The settings that differ are listed in the banner, the log, the summary and the report, and the next steps show the original file.

**Choosing `Licensing.Users.Mode`**

| Mode | What Convert does | When |
|---|---|---|
| `Group` | adds the user to `GroupId`. A group synchronised from AD is switched to cloud management first, once; it goes back to AD with the last user of the journal | a licence group already exists (the usual case) |
| `Kiosk` | enables the Exchange Kiosk plan inside the licence the user already has (no extra unit; 2 GB mailbox, no Outlook desktop) | users with Teams Enterprise or another licence that carries `EXCHANGE_S_DESKLESS` |
| `Direct` | assigns `SkuPartNumber` to the user, or enables its Exchange plan when the user already holds the SKU with Exchange disabled (typical hybrid user: no new unit) | no licence group |

In every mode Recover puts the licences back **exactly** as they were (direct assignments and disabled plans are recorded by Convert).

### 6.1 Entra Connect

Recover needs, on the rebuilt Entra Connect server: delta cycles, the scheduler paused while shared identities are deleted (a cycle at the wrong moment restores a deleted object), and, only when a delta cycle does not recreate a deleted identity, the synchronisation of that one object.

| `EntraConnect.Mode` | How | Requirements |
|---|---|---|
| `Remoting` | `Invoke-Command -ComputerName <Server>` with the current account, ADSync cmdlets (for one object: `Invoke-ADSyncSingleObjectSync`, from Entra Connect 2.x, then a full synchronisation of the Active Directory connector with `Set-ADSyncSchedulerConnectorOverride`) | WinRM to the server, account in `ADSyncAdmins` |
| `Script` | `<ScriptPath> -Operation Pause \| Resume \| Delta \| SyncObject` (`SyncObject` also gets `-ObjectDn <distinguished name>`, one call per object), plus `-Server <EntraConnect.Server>` and `-CredentialPath <EntraConnect.CredentialPath>` when the script declares those parameters | any access path (another account, a jump host, Azure Run Command...). Output: one line of state, logged. `exit 0` = done, any other exit code or an exception = failed |
| `Manual` | the tool asks the operator, who confirms; for one object it gives the exact `Invoke-ADSyncSingleObjectSync -DistinguishedName '<dn>' -NoHtmlReport` command and the connector full synchronisation to use when it fails | interactive console (not with `-Force`) |

`config\EntraConnect.sample.ps1` implements the `Script` contract with PowerShell remoting and a credential saved with `Export-Clixml`. It is signed and **runs as it is**: do not edit it, because an edited file no longer matches the package inventory and the tool refuses it (so does a copy of it in `config\`). Set the configuration instead:

```powershell
EntraConnect = @{
    Mode           = 'Script'
    ScriptPath     = '.\config\EntraConnect.sample.ps1'
    Server         = 'aadc01.contoso.com'                 # given to the script as -Server
    CredentialPath = '.\config\EntraConnect.cred.xml'     # given as -CredentialPath; empty = EntraConnect.cred.xml beside the script
}
```

Create the credential file once, with the account that runs the tool: `Get-Credential CONTOSO\svc-pra-sync | Export-Clixml .\config\EntraConnect.cred.xml` (only that Windows account, on that computer, can read it back). A script of your own, outside the package, receives `-Server` and `-CredentialPath` only when it declares them; one that does not declare them is called with `-Operation` alone, as before.

**The Entra Connect server is checked before the first change.** When `EntraConnect.Mode` is `Remoting` and the rollback has users or shared mailboxes to bring back, Recover makes an authenticated, read-only call to the ADSync module of `EntraConnect.Server` with the account of the run (a remote job that is waited for 30 seconds at most) before the confirmation. A Recover in Apply mode that cannot reach it stops with *Nothing was changed.* and says what to fix (the account, the server name, the firewall) or to set `EntraConnect.Mode = 'Manual'`; a Preview shows the same message as a warning, and its first next step says to fix it before the Apply command. In `Script` mode nothing is checked before the run: the script of the administrator is how the server is reached (a jump host, Azure Run Command), and the log says so. `Manual` mode is not checked either.

### 6.2 Unsynchronised native resource lifecycle

This lifecycle is new in 2.0.0 and is **off by default**: the synchronised shared-mailbox path is unchanged.

| Phase | Native Exchange | Exchange Online |
|---|---|---|
| Collect | Room/Equipment, excluded from Entra sync; identities, addresses, descriptive/location properties, room lists and portable booking/work-hours settings read | No resource recipient required |
| Convert | Native object untouched, infrastructure unavailable during the disaster | Missing true cloud RoomLists created first, then RoomMailbox/EquipmentMailbox with independent GUID, disabled sign-in, captured properties, visibility and booking restrictions, then selected room-list memberships; no general mailbox rights |
| Recover | Rebuilt native resource and hybrid routing verified by the operator; cloud bookings/messages exported/reconciled separately | New journals: explicitly acknowledged unprotected deletion, exact deleted/soft-deleted proof and foreign collision checks, then an Exchange-validated routing MailContact attempt; NO hold/NO inactive copy. Old protected journals retain case-hold/inactive verification |

Set `Scope.ResourceMode = 'CloudResource'`, `Scope.ConvertRooms = $true` and include the required resource types. Collect must run again before the disaster: schema-1 databases, snapshots collected in legacy mode and resource JSON schema 1 lack the complete resource metadata. Resource JSON schema 2 stores Office, StreetAddress, City, StateOrProvince, PostalCode, CountryOrRegion, Phone and Notes in `Directory`, and room-list identity/membership metadata in `RoomLists`, alongside capacity/custom properties and booking/work-hours settings. Empty descriptive values are recorded explicitly, not guessed. Collect fails explicitly if descriptive properties, room-list membership, mandatory booking controls, calendar configuration or booking trustees cannot be read/resolved.

SMTP identities replace AD DNs in booking lists. Native PCA resources **do not collect or replay FullAccess, SendAs or SendOnBehalf**, even if earlier snapshot permission rows exist. `HiddenFromAddressListsEnabled` and the supported BookInPolicy/RequestInPolicy/RequestOutOfPolicy restrictions and booking delegates are preserved. This is directory visibility and booking control, not a general permission migration: per-user address-book segmentation and calendar-folder viewing ACLs are not recreated. Existing calendar items and other mailbox contents are not imported.

`Delivery` also preserves invitation delivery restrictions: RequireSenderAuthenticationEnabled, AcceptMessagesOnlyFromSendersOrMembers, RejectMessagesFromSendersOrMembers, ModerationEnabled, ModeratedBy, BypassModerationFromSendersOrMembers and SendModerationNotifications. Recipient/group references are stored as SMTP addresses, resolved before creation and read back after restoration. This avoids accidentally opening a room whose booking restrictions were enforced at message-delivery level; it does not grant mailbox access. Moderation requires explicit resolvable moderators.

Room-list identities/memberships are captured for rooms even when `Collect.DistributionGroups = $false`. Each referenced `RoomLists` entry includes metadata schema 1, source GUID/name, display name, alias, original SMTP/X500 addresses and LegacyExchangeDN, visibility, delivery controls and membership join/depart restrictions. Run a new Collect if earlier snapshots lack these creation properties. Only lists referenced by the **selected native rooms** are in the Convert plan: it does not recreate every group, empty/unreferenced list or unselected room from AD.

**Convert order: lists, rooms, membership.** Missing groups are created as real cloud-only **RoomLists** with `New-DistributionGroup -RoomList`; lists shared by multiple rooms are deduplicated and incompatible snapshot definitions/aliases/addresses are refused before changes. List intent and an unpredictable technical Name/token are recorded before creation. The returned Exchange GUID is pinned immediately, before further reads, the ownership marker (CustomAttribute15) or configuration. Exchange-only RoomLists need no Entra group: `ExternalDirectoryObjectId` is pinned only when Exchange exposes it, but once pinned it must remain present and unchanged. No matching Graph group is guessed or adopted. The user-visible display name, alias, addresses, visibility, delivery and membership controls are restored and read back before dependent rooms start. The original source Name remains in the snapshot; the temporary technical Name is retained as an ownership proof. Lists are created without room members; only successfully provisioned selected rooms are added later and membership is read back.

A compatible existing cloud-only RoomList with the same primary SMTP, alias and visibility may be **reused**, with its Exchange GUID and any exposed directory ID journaled. Its configuration and other members are not overwritten. The tool never converts an ordinary group, modifies a synchronised list, replaces a journal-owned list or adopts a conflicting address/alias. Creation/configuration failures block dependent rooms and leave an explicit partial/resumable batch. Resume uses the same token/name and immutable IDs, avoiding duplicate groups even after an interruption between the Exchange operation and the journal update. If creation was attempted but its exact object cannot be verified, no second create is issued. Equipment is never added to room lists.

**Restrictive initialization before descriptive writes.** New resource mailboxes can start with broad AutoAccept defaults. Immediately after journaling their returned IDs, Convert sets `AutomateProcessing = None`, disables all three all-book/all-request flags, clears booking/request/delegate arrays, disables forwarding/external processing and hides the unfinished mailbox. Configuration is staged under that restriction. Source visibility is restored and verified only after all required metadata/work-hours/delivery readbacks, final identity/sign-in/protection checks, collision inventory and room-list membership succeed. Source booking policy activation/readback is the last cloud write/proof, so no later mandatory metadata failure leaves booking open. Failures attempt verified booking-disable/hidden cleanup and remain Partial, with any cleanup failure explicitly reported for immediate operator review. Already Done resources are excluded from resume; no unowned object is adopted or disabled. This changes no user/shared or legacy protected resource final configuration and grants no new privileges.

Descriptive `Set-User` failures are blockers, not a reason to skip Notes or substitute Graph writes. The strict duplicate Graph identity consistency guard also remains mandatory: default and advanced query indexes can propagate differently, but an inconsistent result must be investigated/retried, never accepted as proof of absence.

Native mailbox creation similarly pins the returned directory ID and independent ExchangeGuid before further reads or sign-in changes. Older interrupted intents without IDs can resume only through their exact journaled technical name/token, compatible type, empty or matching marker and verified cloud-only source identity; the recovered IDs are persisted before mutations. Disabled sign-in is verified by bounded polling using `Polling.MailboxTimeoutMinutes` and `Polling.IntervalSeconds`. Only an explicitly boolean `accountEnabled = true` may wait for propagation; missing/malformed account data, changed identity, synchronisation or an unexpected source anchor fail immediately. Null cloud-only sync/anchor fields are valid, not evidence of an absent directory identity.

`New-DistributionGroup`, `Set-DistributionGroup`, room-list membership cmdlets and `Set-User` must be exposed to the app with appropriate Exchange RBAC (including naming-policy and group-manager bypass parameters). Check and Convert preview remain read-only: a missing non-conflicting list is a planned creation rather than a manual prerequisite; unsupported commands, conflicting groups and unresolved controls remain blocking.

The location fields above are native Exchange `Get-User` properties. Cloud-only Places building/floor hierarchies are not inferred from arbitrary custom attributes. Resource `ResourceCustom` and CustomAttribute1-15 retain their existing treatment; the ownership marker reserves one custom attribute. Exchange Online reads a text in the ISO 8601 form of a date and time with seconds (for example `2025-01-31T00:00:00Z`) as a date and keeps it as month/day/year in UTC (`01/31/2025 00:00:00`). That happens to the location fields and to CustomAttribute1-15 of a resource: Convert accepts the date form that Exchange Online gives back for a location field, and names each such value in a warning. Any other text is restored as it is.

**New native journals persist `protectionMode = 'None'`.** Microsoft states that standard resource mailboxes [up to 50 GB require no licence](https://learn.microsoft.com/en-us/office365/servicedescriptions/exchange-online-service-description/exchange-online-limits#mailbox-storage-limits). No licence is assigned, no licensing group is joined, and usageLocation is not set for licensing. Native-only Check/Preview/Convert/Recover skip subscribed-SKU/group/capacity prerequisites and do not connect to Security & Compliance. Mixed scopes retain all user/shared prerequisites. The app still needs `User.ReadWrite.All` for disabled sign-in, cloud/deleted identity inspection and owned account deletion, plus the Exchange resource/directory/RoomList RBAC. Unreadable organisation holds fail closed; active organisation holds block new unprotected provisioning. Larger mailboxes, archives and other licensed features are outside this lifecycle.

**Backward compatibility is journal-based, not configuration-based.** A native journal lacking `protectionMode` is treated as `CaseHold`; explicit `CaseHold` is also preserved on Convert/Recover resume. Such journals continue using their recorded cloud-only enterprise-plan licence group, licensing usageLocation and case hold; capacity remains one unit per active protected resource, not a recycled shared pool. They require Compliance and exact held inactive-copy verification. No journal is automatically downgraded and no licence/hold is removed. Microsoft requires appropriate licensing for that old inactive-mailbox procedure; see [Create and manage inactive mailboxes](https://learn.microsoft.com/en-us/purview/create-and-manage-inactive-mailboxes).

Readiness checks both directory identities and Exchange recipients/addresses, including aliases, proxies and legacy X500. Existing cloud resources are refused, not adopted. **A resource key with an apostrophe** (an address or an alias such as `o'brien@contoso.com`) cannot go through an Exchange Online filter, which refuses a quote: the tool reads it through the identity of the recipient, soft-deleted recipients included, and keeps only a recipient that really carries the key (letter case ignored). When the identity matches several recipients, the tool cannot tell which one carries the key and does not guess: absence is not verified and that resource is not converted. The message names the key and gives the command that lists the recipients; remove the duplicate address or object so that one recipient carries it, then run the command again. An address of another type than SMTP, alias or X500 that holds an apostrophe stops that resource the same way: remove it from the resource on premises (or write it without the apostrophe) and collect again. Each owned creation and its IDs are journaled so that resume cannot mistake an unrelated mailbox for the temporary resource. Recover follows the journaled lifecycle, not a later configuration-mode change; legacy resource batches keep their original behaviour.

**Accepted domains.** Exchange Online refuses an address whose domain is not an accepted domain of the tenant, and the tool sets every collected SMTP address of the resource as it is: it drops and rewrites none. Check, the Preview of Convert and the start of the Apply of Convert, before the first change, read the accepted domains once (`Get-AcceptedDomain`) and refuse a native resource, or a room list of it, that has an SMTP address in another domain. The refusal names the resource and the domain, nothing is created for it, and the Next steps say to add and verify the domain in Microsoft 365 or to leave the resource out. The letter case is ignored. A subdomain is accepted only when the accepted domain has `MatchSubDomains` (mail can be sent by and received from any subdomain of it); without it, only the domain itself is accepted. X500 addresses have no domain to check. When the accepted domains cannot be read, every native resource is refused the same way: the Exchange role of the app must allow `Get-AcceptedDomain`.

For Recover, configure `Resources.OnPremisesRoutingDomain` and verify each resource accepts mail at `alias@<domain>` through your restored connector. Only then set `Resources.OnPremisesReady = $true`. A domain that loops to the original cloud address is invalid. The flag does not perform an on-premises reachability or reservation reconciliation test.

**Unprotected Recover requires `Resources.AllowUnprotectedDeletion = $true`**, a Boolean acknowledgement of loss after export/reconciliation; the shipped and merged configuration default is `$false`. This is independent of `OnPremisesReady`. Preview and the single Apply confirmation warn of **NO hold, NO inactive copy and cloud-created bookings/messages NOT retained or merged**. `-Force` bypasses only the interactive question, never the deletion guard. The guard and ownership/disabled cloud-only identity checks run before mutation. Assigned licences, active mailbox holds (including delay/compliance-tag holds) or organisation-wide holds are refused, never revoked or cleared.

Deletion intent is journaled before deleting only the exact owned cloud ID. Recover waits for that ID in deletedItems and the exact independent cloud GUID in a non-inactive soft-deleted mailbox, then checks all addresses/aliases, including soft-deleted Exchange recipients, before contact creation. For this unprotected Recover check only, a freshly reverified journal-owned tombstone is excluded when both ExternalDirectoryObjectId and ExchangeGuid match the recorded cloud IDs, RecipientTypeDetails matches the recorded source resource type, and an actual nonempty valid WhenSoftDeleted is exposed. Durable deletion progress must be Verified; missing/legacy protected modes never qualify. A name prefix alone proves nothing. Retained proxies on this exact tombstone alone do not prove a service uniqueness conflict or require waiting for normal retention to expire.

The deleted identity and tombstone proxies remain untouched; no permanent-delete/purge shortcut is used. Foreign active/soft-deleted recipients, mismatched ID/GUID pairs and competing Graph source anchors still block. Missing proof or foreign claims produce `ResourceDeletionPending` / `ResourceAddressReleasePending` and a Pending row; changed proof fails closed. Passing these checks authorises only a contact attempt: actual New-MailContact/Set-MailContact uniqueness errors remain explicit Errors in a Partial batch, never Done. Contact creation intent is saved first and a returned contact GUID is pinned immediately before reads/configuration; a failed configuration resumes that same journal-owned contact. Resolve safely and resume the same Recover batch. A missing active identity alone is not deletion proof, and changed journal ownership/protection mode is refused. If normal retention removes the deleted proof before completion, stop for manual reconciliation rather than guessing ownership.

The durable deletion stages are `Intent` (before the request), `Issuing` (persisted immediately before sending), `Issued` (the DELETE returned) and `Verified` (exact deleted identity/soft-deleted mailbox proven). Unprotected DELETE requests are never automatically retried after network/gateway ambiguity. Only a definite rejection can return to `Intent`. A legacy attempted flag without progress is treated as ambiguous, not authorisation to delete again. If the immutable identity is still or again active after `Issuing`, `Issued` or `Verified`, Recover refuses another DELETE and routing; wait for deletion evidence or investigate a restore. The active ID is rechecked after address inventory before creating/configuring the contact. Packaged configurations always reset both native-resource consents to `$false`.

Old protected native journals still apply and verify the specific tool hold while enterprise licensing is active, then verify the exact inactive mailbox before contact creation. Both paths retain journal-owned routing contacts for crash-safe resume and never use source-of-authority transfer or Entra Connect.

Cloud room lists are **retained on Recover**, including those created by Convert, to avoid deleting groups/members used by other rooms or batches. Routing MailContacts are not inserted into RoomLists (they are not room mailboxes). Review cloud room discovery and any later cleanup/reuse separately with the owner; list provenance remains in the Convert journal under `tenant_change.kind = 'NativeRoomList'`. A retained list is not evidence that the rebuilt native rooms are discoverable through Room Finder.

New resource creation does **not** restore native mailbox contents or historic reservations. New unprotected Recover offers **no inactive archive and no preservation of cloud bookings/messages**; export/reconcile them separately before deletion. Only old protected journals retain their held inactive copy, still without automatic calendar merge. Native booking settings remain authoritative on-premises.

# Part III · Use

<!-- icon: database -->
## 7. Collect

```powershell
# PowerShell 7.6 on a domain-joined server
pwsh -File .\Invoke-PraCloudMailbox.ps1 -Action Collect                            # preview: what would be collected
pwsh -File .\Invoke-PraCloudMailbox.ps1 -Action Collect -Mode Apply -Force         # writes a snapshot and its .sha256 file
pwsh -File .\Invoke-PraCloudMailbox.ps1 -Action Collect -Identity compta@contoso.com   # one object (preview)
```

Steps: Exchange on-premises connection, mailboxes in scope, shared mailbox permissions, contacts and distribution groups, target groups, saving the snapshot. Collect reads Exchange through a **remote session** (`New-PSSession -ConfigurationName Microsoft.Exchange -ConnectionUri http://<Exchange.Server>/PowerShell/ -Authentication Kerberos`, then `Import-PSSession` of the cmdlets it uses): every object is a deserialized copy, and the code reads sizes, multi-valued properties, AD identifiers and enums accordingly. A snapshot is written with the status *Running* and marked *Complete* at the end: an interrupted Collect never replaces the last good snapshot. A snapshot of one object (`-Identity -Mode Apply`) asks for a confirmation, because it becomes the last snapshot.

**SendAs holders that come only from inheritance.** The snapshot keeps the SendAs entries of the shared mailbox object itself, and Convert grants those. A holder that comes only from an **inherited** entry of the security descriptor of the object (for example a right granted on its organizational unit) is not collected as a permission, so Convert does not reproduce it. Collect says so while the on-premises ACL can still be read: one warning per shared mailbox gives the number of such holders and says what to do, which is to grant SendAs in Exchange Online after the conversion to the ones that must keep it (`Add-RecipientPermission -Identity <mailbox> -Trustee <user> -AccessRights SendAs`). The list of the holders is in the log, on the line `PERMISSIONS INHERITED SENDAS` of the mailbox; an inherited entry that cannot be resolved is counted in the warning and written on a line `PERMISSIONS INHERITED SENDAS UNRESOLVED`. The warning never stops Collect.

**A Collect that lost its mailboxes is refused.** A Collect that finds no mailbox, or more than `Collect.MaxDropPercent` (default 50) percent fewer than the last complete snapshot of the same scope, writes nothing and ends with `RESULT: FAIL` (exit code 1): the last good snapshot stays the last complete one and is never pushed out by `Store.KeepSnapshots`. A Preview shows the same refusal as a warning. When the drop is expected (mailboxes moved, scope narrowed), raise `Collect.MaxDropPercent` for the run (100 accepts any size). Collect also warns (and records in `collect_issue` and the report, without stopping) when the Collect scope changed since the previous complete snapshot, or when total or per-kind mailbox counts dropped by more than 10 percent while remaining below `Collect.MaxDropPercent`. Collect also stops when it cannot set `ViewEntireForest` on the Exchange session (without it only the home domain would be read), and when a read of Exchange fails in the middle of a group (a member that cannot be read is never taken for a member without mailbox). A group member that does not exist any more in Active Directory is kept as *Unknown*, counted as a warning of the Collect and listed in the issues of the snapshot.

**Which snapshots are kept.** After a successful Collect the oldest snapshots beyond `Store.KeepSnapshots` are deleted, **except** the snapshot of a Convert batch that is not rolled back yet (when the journal `Store.JournalPath` is on the same computer): the run says which ones it kept. If the journal cannot be read, nothing is deleted. A computer that collects without the journal cannot know: keep `Store.KeepSnapshots` high enough, and remember that `Store.BackupFolder` keeps a copy of every snapshot written.

**Target groups.** Groups named in `Collect.TargetGroups` (a name, a sAMAccountName, a distinguished name or an SMTP address) and the group of `Scope.GroupDN` are stored with **every member**: nested groups are followed (a cycle is safe), and users, computers, contacts and groups are all kept with their class (tables `target_group` and `target_member`). After the disaster this is what lets `-Group` select a wave when AD is gone, and tells **why** a member is skipped. A configured group that is not found is a warning; the rest of the Collect goes on. With `Scope.Mode = 'Group'`, the members that are not mailboxes are reported as excluded, with their reason.

### Scheduling

One command registers the daily task. Open **PowerShell 7 as administrator** on the computer that runs Collect, in the folder of the tool. Preview first, then apply:

```powershell
.\Invoke-PraCloudMailbox.ps1 -Action Schedule -Credential (Get-Credential)      # Preview: checks the account and Exchange, registers nothing
.\Invoke-PraCloudMailbox.ps1 -Action Schedule -Mode Apply                       # asks for the account and its password, checks them, registers the task
.\Invoke-PraCloudMailbox.ps1 -Action Schedule -Mode Apply -At 03:30 -Credential $credential -Force   # no question at all (a script)
```

The task is named `PraCloudMailbox Collect` (`Collect.Schedule.TaskName`), in the root folder of the Task Scheduler, and runs every day at `02:00` (`Collect.Schedule.At`; `-At` takes precedence). Names, times and values are not case sensitive. The five steps of the run:

| Step | What it does | When it fails |
|---|---|---|
| 1 Configuration | `Exchange.Server` is set; the window is elevated (a Preview only warns, an Apply stops) | Set `Exchange.Server`; open PowerShell with *Run as administrator* |
| 2 Account | The account (`-Credential`, or the question of the Apply) is a **domain user** found in Active Directory. Refused, with the reason: SYSTEM, LOCAL SERVICE, NETWORK SERVICE and every service identity (SIDs `S-1-5-18`, `S-1-5-19`, `S-1-5-20`, `S-1-5-80-…`), local accounts, **computer** accounts, **managed service accounts** and **gMSA**: Exchange remote PowerShell refuses all of them | Use a standard domain user account |
| 3 Exchange access | Opens the remote session `New-PSSession -ConfigurationName Microsoft.Exchange -ConnectionUri http://<Exchange.Server>/PowerShell/ -Authentication Kerberos -Credential`, reads one recipient with `Get-Recipient -ResultSize 1`, closes the session: the proof that the account is in the role group *View-Only Organization Management* | "isn't assigned to any management roles": add the account to the role group, wait a few minutes for the replication. "couldn't be found": Exchange does not know it as a user (a computer account, SYSTEM) |
| 4 Batch logon right | **Domain controller only** (`Win32_ComputerSystem.DomainRole` 4 or 5): best effort, reads `SeBatchLogonRight` and `SeDenyBatchLogonRight` (`secedit /export /areas USER_RIGHTS`) to a temporary file in `logs\`, deleted at once, and looks for the account and its groups. A right that cannot be read is a warning | Give *Log on as a batch job* in the *Default Domain Controllers Policy*, then `gpupdate /force` |
| 5 Scheduled task | Registers the task, replaces a task of the same name, reads it back | Read the message: elevation, password, account |

A Preview without `-Credential` does not test the account or Exchange (the lines say *Not tested*: information, not a failure). With `-Credential` it runs steps 2 to 4 for real and registers nothing. If a task of this name exists, the Preview shows its account, its time and its command and says it will be replaced. An Apply asks one confirmation (none with `-Force`), then registers.

What the task is: **`pwsh.exe`** (the PowerShell that runs the command; never `powershell.exe`) with `-NoProfile -NonInteractive -File "<package folder>\Invoke-PraCloudMailbox.ps1" -Action Collect -Mode Apply -Force` (plus `-ConfigPath` when the configuration file is not the default one), the package folder as working folder, one daily trigger, the account with its password stored by Windows (logon type *Password*, so that it gets a Kerberos ticket) and standard rights (run level *Limited*), started as soon as possible when the computer was off, one run at a time (a second start is ignored), stopped after 4 hours. Without `-Credential` an Apply needs a window to ask in: with `-NonInteractive` it stops and tells you to give `-Credential`.

The password is read from the credential for one call. It is never written to the console, the log, the transcript, the report or the result object, and a message that could repeat it is cleaned first. If Windows PowerShell or PowerShell 7 ModuleLogging or Transcription policy is enabled on the computer, Schedule warns that `Register-ScheduledTask -Password` receives the task password and that OS PowerShell logs (event 4103 or transcripts) should have restricted access. The summary card shows the task, the account, the time, the command, the proof from Exchange and the batch right; the next steps are `Start-ScheduledTask -TaskName 'PraCloudMailbox Collect'` to run it once now, then `-Action Check` and the light **Daily Collect** of the console. The verdict is `RESULT: PASS` (exit code 0), `RESULT: FAIL` (1) or `RESULT: CANCELLED` (1: nothing was given or you answered no). In the console, the button **Schedule the daily Collect** of the Collect page runs the same action.

**By hand.** If your tasks are managed by a group policy or by your own tools, create the task yourself with the same account and command:

```powershell
$action = New-ScheduledTaskAction -Execute 'pwsh.exe' -Argument '-NoProfile -NonInteractive -File "C:\PRA\PraCloudMailbox\Invoke-PraCloudMailbox.ps1" -Action Collect -Mode Apply -Force' -WorkingDirectory 'C:\PRA\PraCloudMailbox'
$trigger = New-ScheduledTaskTrigger -Daily -At 2am
$trigger.StartBoundary = (Get-Date -Hour 2 -Minute 0 -Second 0).ToString('s')   # local time, without Z: the task stays at 02:00 when the clock changes
Register-ScheduledTask -TaskName 'PRA Collect' -Action $action -Trigger $trigger -User 'CONTOSO\svc-pra-collect' -Password '<password>'
```

In PowerShell 7 New-ScheduledTaskTrigger writes the start in UTC, so without the second line the task would move by one hour at each change of the clock; the line sets the local time. The package integrity check refuses a package that changed, so the task needs no `-ExecutionPolicy Bypass`; do not add one to clear an error. A missing `-Action` ends at once with exit code 1 and the usage, so a task never waits for an answer. The console recognises the task (the light **Daily Collect**) by the script name in its arguments. Check warns when the last snapshot is older than `Store.MaxSnapshotAgeDays`.

### Protect the snapshot

> [!CAUTION]
> **The snapshot is the only copy of the directory data after the disaster.** The rules below are mandatory.

| Rule | How |
|---|---|
| **Back it up** | Every Collect writes a consistent copy in `Store.BackupFolder` (`data\backup` by default). Back up that folder and `data\PraCloudMailbox.db`, every day |
| **Externalise the backup** | Off-site, **out of reach of the compromised domain**: offline, immutable (WORM) or on storage with separate credentials, in **several generations**. A backup that the domain can reach is lost with the domain |
| **Restrict access** | The snapshot holds names, addresses, GUIDs and permissions of the whole organisation. A restricted access list on the folder, the backups and the cloud admin server: the administrators of the tool and the backup account. No share open to *Domain Users* |
| **Copy the `.sha256` with the file** | Format `<hex>  <file name>`, beside the live file and beside each backup copy |
| **Respect the verification** | Before Check, Convert and Recover read a snapshot, the tool compares its SHA-256 with the `.sha256` beside it (the letters of the hash can be capital or small) |
| **Back up the journal too** | `data\PraCloudMailbox-journal.db` is written by Convert and Recover themselves, so no hash covers it; it is the record of every change and the only input of the rollback. Copy it off-site **during** the operations |

What the verification does:

| State | Meaning | What the tool does |
|---|---|---|
| **Verified** | the hash of the file is the one of the `.sha256` | goes on: *Snapshot file verified: it matches the .sha256 written by Collect.* |
| **Not verifiable** | no `.sha256` beside the file (an old snapshot, or a copy made without it) | a Preview and a Check only **warn**; a **Convert or a Recover in Apply mode stops, nothing changed**: the tool cannot prove the file is the one written by Collect. Copy the `.sha256` with the file, or give `-AcceptUnverifiedSnapshot` when you know the file is the right one |
| **Changed** | the hash differs, or the `.sha256` holds no hash | **stops, nothing changed**: restore the snapshot from the external backup |

With `-AcceptUnverifiedSnapshot` (Check, Convert, Recover) the run goes on although the snapshot changed or has no `.sha256`. Use it only when you know why and accept the file as it is. The run says so in the banner, the log, the summary and the report, and the next steps keep the switch. The console shows the light **Snapshot** as Verified, Not verifiable or Changed (red). Collect keeps the previous `.sha256` until the new one is written, and writes it again for the database as it is when a Collect fails after it opened the database, so a failed Collect does not leave the good snapshot without its hash.

**A batch is tied to its snapshot.** Convert records, in the journal, the run of Collect and a digest of the content (mailboxes, permissions, group members) of the snapshot it was made from; Recover and `Check -Batch` use the same snapshot, found by its run and not by its number, and **stop, nothing changed**, when the snapshot is missing or its content is not the one the batch was made from (`-AcceptUnverifiedSnapshot` accepts a different content). When it is missing, the message points to `Store.BackupFolder`: every Collect writes a copy named `PraCloudMailbox_<Environment>_snapshot<number>_<date>.db` there, which is never deleted; copy it over `Store.Path` with its `.sha256` and run the command again. A batch made before this version has no record: the tool uses the number written in the journal and warns that it cannot prove the snapshot.

**A snapshot and a batch are tied to their environment and their tenant.** Check, Convert, Recover and `Check -Batch` refuse, changing nothing, a snapshot or a batch made for another `Environment` than the one of the configuration (letter case ignored): the message names both. Convert also records `Cloud.TenantId` in the batch, and a batch made in another tenant is refused the same way. A batch made by an earlier version holds no tenant and is accepted.

**The `.sha256` proves that the file was not damaged, not who wrote it.** Whoever can replace the snapshot can replace its `.sha256` too. Three checks that need no key make a replacement visible on the cloud admin server:

- **Content fingerprint and off-site record.** Every Collect prints a 20-character content fingerprint (`7F3A-91C2-0B5D-E8A4-6C17`) computed over the full content of that snapshot (every table, independent of file layout or snapshot number, so the live database and its `Store.BackupFolder` copy have the exact same fingerprint; the full 64-character SHA-256 is written to the log and the report). Copy that fingerprint, with the Collect run ID and date, to a record kept **off the Collect host and off the domain** (a ticket, a signed e-mail to a named recipient, or a printed page in the disaster binder). After the disaster, pass `-ExpectedFingerprint <value>` to Check, Convert or Recover (letter case, spaces and dashes are ignored): a mismatch refuses the run with nothing changed, and a match is recorded as confirmed in the output, log and report. Without `-ExpectedFingerprint`, Check, Convert and Recover print the fingerprint for manual comparison. A snapshot written by a version before 2.2.0 is still fingerprinted and accepted with a warning that no printed record existed when it was collected. The fingerprint stops a swap on the copy path or in backup storage once compared with the off-site record; it does not stop an attacker who already controlled the Collect host before the record was taken.
- **First-seen ledger.** Every Check, Convert and Recover notes the snapshot it reads (Collect run, content digest, time, file, Environment, account) in the text file `PraCloudMailbox-seen.txt`, in the folder of the journal (`Store.JournalPath`), one line per run, never rewritten. It is written in a Preview too: it is not the journal. When a Collect run that the host already knows comes back with **another content**, the run warns and gives both digests: compare the file with the copy in `Store.BackupFolder` and with the off-site copy before you go on. A Collect run that the host never read, more than a day after the last one it read or for another Environment, is reported once. A missing, empty or corrupt ledger never stops a run (one warning; delete the file to start it again). The ledger lives on the cloud admin server only: it does not help against someone who already owns that server, and a first forged snapshot is simply the first one seen. Where the journal folder does not exist yet, nothing is created: the first Convert Apply creates the folder and notes the snapshot.
- **Domain of the snapshot.** Collect records the SID and the DNS root of its domain in two columns of the snapshot row (`domain_sid`, `domain_dns_root`; they are not part of the content digest). Check, Convert and Recover warn when the snapshot before it in the same file, or the batch, was made in another domain, and when a snapshot holds none (written by an earlier version: the next Collect records it). When the two records hold different halves of a domain identity (the SID on one side and the DNS name on the other), they have nothing in common to compare: the warning says that the two domains cannot be compared and tells you to compare the files with the copies in `Store.BackupFolder`. Never a refusal.

**Optional keyed authenticity and journal seal (off by default).**

- **Keyed `.auth` sidecar (`Snapshot` section):** Create a 32-byte key file once with `New-PcmAuthKeyFile -Path <path>` (written with a private ACL) and copy it manually to the cloud admin server; keep a copy in the same off-site record as the fingerprints. When `Snapshot.Authenticate = $true` and `Snapshot.KeyFile` is set, Collect writes `<file>.auth` (HMAC-SHA-256 over the environment, run ID, finish time, content fingerprint and file SHA-256, tagged with the 8-character key ID) beside both the live database and each backup copy. Check, Convert and Recover verify `.auth` when present or configured: a missing or mismatched sidecar warns by default, and refuses Convert/Recover Apply only when `Snapshot.RequireAuthentication = $true` (`-AcceptUnverifiedSnapshot` overrides and is recorded). **Limit:** the key also sits on the Collect host for the unattended task, so `.auth` protects the copy channel and backup storage against tampering, not against an attacker who already controls the Collect host.
- **Journal seal and event chain (`Journal` section):** On the cloud admin server, `Journal.Seal = $true` with `Journal.KeyFile` writes an HMAC-SHA-256 seal (`meta` key `seal:<batch_id>`) over the immutable batch header and items before Convert starts writing to the cloud. Recover verifies it before any change: a mismatch warns by default and stops Recover Apply only when `Journal.RequireSeal = $true`. `Journal.ChainEvents = $true` links new `batch_event` rows through the nullable `prev` SHA-256 column without changing `JournalSchemaVersion`; older journals and unchained rows appended by earlier versions remain readable (reported as a warning if unchained rows follow chained rows).
- **Optional encrypted backup copies (`Storage` section, off by default):** For volume and off-site confidentiality, keep `data\` and `data\backup` on an encrypted volume and rely on the backup tool's encryption first. If you also enable `Storage.Protect = 'KeyFile'` or `'Certificate'`, Collect writes an **additional** AES-256-GCM copy (`...snapshot<N>_<ts>.db.pcmenc`) beside the clear backup copy; the clear live database and clear backup copy are never deleted or replaced. Two independent wrappers are mandatory (`Storage.KeyFile` + `Storage.RecoveryKeyFile`, or `Storage.CertificateThumbprint` + `Storage.RecoveryCertificateThumbprint`) so losing the primary key or certificate never loses the backup.
  - **Restore verification (`-Action Check -TestRestore`):** Run `.\Invoke-PraCloudMailbox.ps1 -Action Check -TestRestore` immediately after enabling protection and at least once every 30 days. It decrypts the newest `.pcmenc` copy in `Store.BackupFolder` into a private temporary folder, opens it read-only, verifies its content fingerprint (and compares with the clear sibling if present), records the timestamp in `PraCloudMailbox-restore-test.txt` beside the journal, and deletes the temporary folder in `finally`. Routine `Check` runs warn when more than 30 days have passed since the last restore test.
  - **Key-loss recovery procedure:** If the primary key file or certificate is lost, place the independent offline recovery key file at `Storage.RecoveryKeyFile` (or import the recovery certificate private key matching `Storage.RecoveryCertificateThumbprint`), then run `Unprotect-PcmBackupCopy` or `-Action Check -TestRestore` (or point `Store.Path` at the `.pcmenc` file on a 2.2.0 cloud admin server); the tool automatically falls back to the recovery wrapper. Re-encrypt with a fresh primary key pair afterwards. Older 2.1.1 servers cannot read `.pcmenc` files (they still read the clear copy); upgrade the cloud admin server before enabling `Storage.Protect`.
- **Minimum history and cleanup (`-Action Cleanup`, `Cleanup` section):** Never-deleted snapshots raise exposure, while short retention can remove the only generation written before an intrusion. Keep an off-site generation policy longer than a plausible dwell time (for example one generation per month kept offline for a year). `-Action Cleanup` (Preview by default) scans `Store.BackupFolder`, `Logging.Folder` and `Report.Folder` and lists every candidate **and** every kept file with its reason (`among the newest N`, `younger than M days`, `needed by batch X`, `last verified copy`, `last clear generation`); finished journal batches are listed for visibility and never deleted. The floor is **at least 10 backup generations and 90 days** (`Cleanup.MinGenerations = 10`, `Cleanup.MinDays = 90`): lower configured values are clamped up to the floor unless `-AllowBelowMinimumHistory` is passed explicitly and recorded. `-Action Cleanup -Mode Apply` is never automatic and never bypassed by `-Force`: it requires typing `CLEANUP` interactively and logs one line per deleted file.

**The Protection light (console, Setup).** The console summarises, read only, the optional protections of the configuration in use, in one light. It shows each item on one line: encryption at rest (`Storage.Protect`), snapshot authentication (`Snapshot.Authenticate`), journal seal (`Journal.Seal`), `Security.RequireProtectedFolders` and the folder permissions that every run already checks. It only looks whether a key file exists and whether a certificate is in the stores (the primary one with its private key); it never reads a key and never asks for a passphrase. The light is grey (*Optional protections are off*) when everything optional is off, which is a valid choice. It is green when what is on is usable and no folder is exposed. It is orange when a protection is on but its key file or certificate is missing, or when folders are exposed while `Security.RequireProtectedFolders` is off. It is red only when `Security.RequireProtectedFolders` is on and the folders are exposed, which is when an Apply would stop. The light never creates or changes a key or a permission: create keys with `New-PcmAuthKeyFile` and fix permissions with the `icacls` command, written with SIDs, that the light shows.

**The journal is opened read-only until the checks have passed.** A Preview of Convert or Recover, a Check, and any run stopped by the snapshot check leave the journal as it is, byte for byte. On a host that has no journal yet, a Convert Preview reports an empty journal and creates nothing; Recover never creates one (*Convert batch ... not found*); the first Convert Apply creates the file where it writes the batch.

<!-- icon: check -->
## 8. Check

```powershell
# PowerShell 7 on the cloud admin server
pwsh -File .\Invoke-PraCloudMailbox.ps1 -Action Check
pwsh -File .\Invoke-PraCloudMailbox.ps1 -Action Check -Scope SharedOnly
pwsh -File .\Invoke-PraCloudMailbox.ps1 -Action Check -Identity compta@contoso.com
pwsh -File .\Invoke-PraCloudMailbox.ps1 -Action Check -Snapshot 12
pwsh -File .\Invoke-PraCloudMailbox.ps1 -Action Check -Group PRA-Wave1 -ResolveOnly
pwsh -File .\Invoke-PraCloudMailbox.ps1 -Action Check -Batch 1a2b3c4d -Expect Provisioned -Once
```

![Check: tenant prerequisites, then one line per object](images/cli-check-light.png)

Steps: snapshot, Microsoft 365 connection, tenant prerequisites, objects. An object with an **Error** is not ready (exit code 1) and Convert would refuse it; warnings do not change the exit code. Run it after each change of the configuration, of the licences or of the scope, and regularly (for example weekly) to catch drift. With an interactive sign-in, Check also reads the Microsoft Entra roles of the account and warns (`ADMIN_ROLE`) when none of the roles that Convert needs is held.

`-Group <name> -ResolveOnly` only says which group is meant and how many members it has, and stops: it changes nothing, writes no report, and exits 0 when the group is found, 1 when it is not found or several groups match.

| Code | Level | Meaning |
|---|---|---|
| `APP_PERMISSION` | Error | A Graph application permission is missing |
| `LICENCE_GROUP` | Error | Licence group missing or without an Exchange plan |
| `LICENCE_CAPACITY` | Error / Ok | Free units for the objects that will take a **new** unit (a user who already holds the SKU, Kiosk mode and shared mailboxes already converted take none) |
| `LICENCE_GROUP_SOA` | Info | Licence group synchronised from AD: switched to the cloud at Convert, back to AD with the last user |
| `SHARED_LICENCE` | Error / Ok | Temporary licence of the shared mailboxes: SKU, Exchange plan, one free unit |
| `ENTRA_NOT_FOUND` | Error | No Entra ID object (neither by onPremisesImmutableId nor by UPN) |
| `ENTRA_MATCHED_BY_UPN` | Warn | Found by UPN only (the mailbox GUID is the one of the snapshot): check the source anchor |
| `ENTRA_WRONG_OBJECT` | Error | Found by UPN only **and** its mailbox GUID is not the one of the snapshot: the account is probably another person's. Nothing is changed on it and the object is not converted. Fix the source anchor or the UPN in Entra ID, or leave the object out |
| `ENTRA_NOT_SYNCED` | Error | Cloud-only object |
| `ALREADY_CLOUD_MANAGED` | Warn | Source of authority already in the cloud: a Convert already started |
| `PROVISIONING_ERROR` | Warn | Unresolved provisioning errors in Entra ID |
| `EXO_NOT_FOUND` | Error | No Exchange Online recipient |
| `EXO_MAILUSER` | Ok | MailUser with the on-premises ExchangeGuid |
| `GUID_CLEARED` / `GUID_MISMATCH` | Warn | ExchangeGuid empty (a Convert started) or different from the snapshot |
| `ALREADY_CLOUD_MAILBOX` | Error | Already a cloud mailbox |
| `KIND_NOT_SUPPORTED` | Error | Room or equipment mailbox, `Scope.ConvertRooms` is `$false` (the default) |
| `ROOM_CONVERT_ENABLED` | Info | Legacy synchronised Room/Equipment, `Scope.ConvertRooms` is `$true`: converted like a shared mailbox |
| `RESOURCE_COLLECT_REQUIRED` | Error | Native resource metadata/settings are absent, earlier or incomplete: run a new Collect before the disaster |
| `RESOURCE_CONFIGURATION_REQUIRED` | Error | Native-resource Check/Convert preview cannot verify cmdlet support, room lists, booking/delivery recipients or resource custom schema; no settings are omitted |
| `RESOURCE_DOMAIN_NOT_ACCEPTED` | Error | A native resource, or a room list of it, has an SMTP address in a domain that the tenant does not accept (or the accepted domains cannot be read): it is not converted and nothing is created for it |
| `RESOURCE_PROTECTION_UNKNOWN` | Error | Native readiness mode is missing, unknown or non-scalar; no lifecycle is assumed and nothing is changed |
| `TEAMS_STORAGE` / `NO_TEAMS_STORAGE` | Info | The ComponentShared storage will be promoted, or a new empty mailbox created |
| `COMPONENT_SHARED` | Info | Shared mailbox with a ComponentShared storage: the temporary licence promotes it, with its content |
| `EXCHANGE_PLAN_PRESENT` | Error | An Exchange Online mailbox plan is already enabled (by plan ID; Foundation does not count): clearing the ExchangeGuid would not create the mailbox while the plan stays. Remove the plan before the disaster or exclude the object |
| `ORG_HOLD` | Warn | Retention policies applied to every mailbox: they would also hold the users' cloud mailboxes and block their Recover |
| `NO_USAGE_LOCATION` | Info / Error | usageLocation empty: set from `Cloud.DefaultUsageLocation` at Convert, or an error when that setting is empty |
| `KIOSK_AVAILABLE` / `NO_KIOSK_PLAN` | Ok / Error | Kiosk mode: the Exchange Kiosk plan is in the user's licences, or not |
| `HOLD_PRESENT` | Warn (user) / Info (shared) | Hold on the object (it would block the Recover of a user) |
| `TAG_ALREADY_SET`, `USER_TAGGED` | Warn | Retention tag already set; a user must not carry it |
| `TRUSTEES_OK` / `TRUSTEE_UNKNOWN` | Ok / Warn | Shared mailbox permissions: every trustee (or group member) is known in Exchange Online, or not |
| `ADMIN_ROLE` | Info / Warn / Ok | Interactive sign-in: the Microsoft Entra roles of the account against what Convert needs; Purview and Exchange roles are not readable from Graph and are listed to check by hand |
| `LICENCE_SKU` | Error | `Licensing.Users.SkuPartNumber` is not a licence of the tenant |
| `EXO_UNEXPECTED_TYPE` | Error | An Exchange Online recipient type that the scenario does not know |
| `RESOURCE_COLLISION`, `RESOURCE_ABSENCE_UNVERIFIED` | Error | A native resource that already exists in the cloud, or whose absence could not be proved |
| `RESOURCE_UNPROTECTED` | Warn | Native resource Recover has no hold and no inactive copy |

### 8.1 Follow a batch

`Check -Batch <id>` follows the objects of a batch **without changing anything**. `-Expect` says the state they should be in (any letter case); the default is `Provisioned` after a Convert batch and `Deprovisioned` after a Recover batch.

| `-Expect` | What is verified (read only) |
|---|---|
| `Provisioned` | A user: a cloud mailbox (`UserMailbox`), the source of authority in the cloud, the Exchange plan enabled. A shared mailbox: `SharedMailbox`, tagged, the permissions of the snapshot present. A native resource: the mailbox that the journal owns |
| `Deprovisioned` | A `MailUser` with the on-premises ExchangeGuid, synchronised from AD again, the source of authority back in AD. A native resource: its cloud identity is gone |
| `Retained` | The cloud data is protected as the journal says: a case hold of the tool on the cloud mailbox of a user, an inactive mailbox for a shared mailbox, nothing for a native resource without protection. It connects to Security & Compliance when users are in the batch |

Without `-Once` the check waits, with the `Polling` settings (`MailboxTimeoutMinutes`, `SyncTimeoutMinutes`, `HoldTimeoutMinutes`), until every object is in the expected state or the time is over; with `-Once` it looks one time. Objects not in the expected state end the run with exit code 1 and a plain next step (the command to look again, and the command to resume the Convert or the Recover). Every run on a batch updates its **global report** (chapter 12).

**Every object of the batch is followed**, also the ones that Convert never started (no licence unit left, a stop, an error at the first step). They are listed as *not converted: Convert never started this object, nothing was changed on it* (or *not rolled back* after a Recover) and count as not in the expected state. With `-Expect Provisioned`, the check never says that every object is provisioned while the Convert batch is not **Complete**: the run ends with exit code 1 and proposes to resume the batch first (`Convert -Mode Apply -Batch <id>`). When a Recover already rolled back objects of the batch, the next step is not to resume it (see chapter 9) but to convert the leftovers again with a new Convert. The `-Identity`, `-CsvPath`, `-SearchBase`, `-Group`, `-Scope` and `-MaxObjects` options narrow the objects that are followed.

<!-- icon: cloud -->
## 9. Convert

```powershell
pwsh -File .\Invoke-PraCloudMailbox.ps1 -Action Convert                                   # preview: the plan, nothing is changed
pwsh -File .\Invoke-PraCloudMailbox.ps1 -Action Convert -Mode Apply                       # one confirmation, then the batch
pwsh -File .\Invoke-PraCloudMailbox.ps1 -Action Convert -Mode Apply -Scope UsersOnly -Force
pwsh -File .\Invoke-PraCloudMailbox.ps1 -Action Convert -Mode Apply -Batch 5b21030d       # resume a batch
pwsh -File .\Invoke-PraCloudMailbox.ps1 -Action Convert -Mode Apply -CsvPath .\data\wave1.csv   # a wave
pwsh -File .\Invoke-PraCloudMailbox.ps1 -Action Convert -Mode Apply -Group PRA-Wave1 -MaxObjects 200
```

![Convert -Mode Apply: users, then shared mailboxes in waves](images/cli-convert-light.png)

Steps: snapshot, Microsoft 365 connection, readiness (the rules of Check), plan and confirmation, users (source of authority and Exchange plan), users (cloud mailboxes), shared mailboxes. Every write to Entra ID, Exchange Online, the case hold or Entra Connect goes through `ShouldProcess` (the script has `ConfirmImpact = 'High'`): `-WhatIf` shows a Preview, `-Confirm` asks before each change, `-Force` and `-Confirm:$false` ask nothing, and a Preview never writes.

- **Refused objects**: an object with a Check error is not converted; the others are. Licence capacity is checked first: not enough free units = nothing is changed.
- **Batch**: Apply creates a batch in the journal (chapter 14) with the original state of every object — source of authority, ExchangeGuid, usageLocation, recipient type, tag, holds, direct licences with their disabled plans. Its ID is printed at the end with the next command, and is the only input of Recover.
- **Users**: in waves of 500, phase by phase for the whole wave: ExchangeGuid cleared (one Exchange Online call each), source of authority to the cloud (Graph batches of 20), **one** wait for the wave until Exchange Online no longer sees them as synchronised, usageLocation (Graph batches), then the plan: membership of the licence group checked and added by Graph batches, or the Kiosk / direct plan user by user. Then the tool polls every `Polling.IntervalSeconds` all the users together (filters of 50) until each one is a UserMailbox (`MailboxTimeoutMinutes`). A user still waiting at the timeout is *Pending*: run the same command with `-Batch` later.
- **Licence group synchronised from AD** (Group mode): its source of authority goes to the cloud once, before the first user; the journal records it.
- **Shared mailboxes**: in waves of `Licensing.Shared.Parallel` (100 by default), one temporary unit of `Licensing.Shared.SkuPartNumber` each and **never more than the free units** at the start of the wave, minus `Licensing.Shared.KeepFree` (0 by default): a shared mailbox that failed keeps its temporary licence, and no object is started without a unit (never left half-converted). Each wave goes phase by phase: identity start as for the users, temporary licence (Exchange can refuse a licence assignment for a few seconds after a usageLocation change, so it is retried for 45 s), one wait for all the mailboxes, `Type Shared` asked again until it is effective, tag, licence put back as before, **one** pause of 60 s for the wave, type checked, then the permissions of the snapshot, granted and read back: FullAccess with AutoMapping as collected, SendAs, SendOnBehalf; group trustees as their members.
- **Licence units across the waves**: an object that needs no unit (already a shared mailbox, or already holding the temporary licence) is never failed for a missing unit; only the objects that need one wait for one. A wave that finds no free unit waits **once** (the `Polling` settings, 5 minutes at most) for the units that the previous wave gave back. If none comes, the objects that need a unit are marked *Failed* (*not started: no free unit of … nothing was changed on this object*), the others go on, and the batch is *Partial*: free a unit, then resume with `-Batch`.
- **A batch that Recover touched is not resumed**: once a Recover batch exists for a Convert batch, `Convert -Batch <id>` stops with *Convert batch … cannot be resumed: Recover batch … already rolled back objects of it, and an object converted now could not be rolled back with it. Nothing was changed.* An object converted into that batch could never be rolled back, because Recover refuses a batch it has already finished. To convert the objects that the batch did not finish, run a **new Convert** for them (Preview first, then `-Mode Apply`), choosing them with `-Identity`, `-CsvPath` or `-Group`; the next steps say so.
- **An interrupted run is a failed run**: Ctrl+C, a closed window or a stop of the host before the end of the run ends with `RESULT: FAIL` and exit code 1 (never `PASS`), says at which step and on which object it stopped, and gives the command that resumes it. The rows still *Planned* count as *Pending*, and the batch the run left *Running* becomes *Partial* with a note.
- **Resume** (`-Batch`): only the objects not *Done* are taken again; objects that already hold their licence do not count in the capacity check. `-Identity`, `-CsvPath`, `-SearchBase`, `-Group`, `-Scope` and `-MaxObjects` narrow the objects of the batch that are resumed; an object outside the batch is refused.
- **Already converted**: an object that an earlier batch converted is refused, and the message names that batch (*… is already converted by Convert batch …: nothing was changed.*), with the command to continue it.
- **The plan shows who gets access, and what changed.** In the Preview, in the confirmation question and in the report, each shared mailbox is listed with its trustees by right (FullAccess, SendAs, SendOnBehalf), as the operator would see them in Exchange: the UPN or SMTP address as stored, a member of a group with the name of the group; the console shows the first five of each right, the *Permissions* column of the report row holds them all. The plan also compares the snapshot with the **previous complete snapshot of the same file**: objects whose kind changed (a user that became a shared mailbox comes first), new and gone objects, trustees added and removed on the objects of the run. A forged or damaged snapshot shows here before the Apply. A database with one snapshot only says *No previous snapshot in this database*. Names are shown with control characters, escape sequences and bidirectional marks replaced by `?`.
- **What the batch records.** Besides the original state of each object, Convert writes in the journal how it found the Entra object of each object (an Info event `EntraMatched`: `immutableId` or `UPN`) and, in the scope of the batch, the licence group, the tag attribute and value, the case hold policy and the domain of the snapshot. Recover compares them with the cloud and with its own configuration (chapter 10). A `Convert -Batch` resume warns when the licence group or the tag of the configuration is not the one of the batch.
- **Stop** (from the console, chapter 13.1): the wave in progress is finished (500 users or `Parallel` shared mailboxes), no new wave is started; the objects not started stay *Planned* and the batch *Partial*: resume it with `-Batch`.
- **Many objects**: the cloud state of every object is read in bulk before anything is changed (Entra ID users page by page, source of authority by Graph batches, Exchange Online by filters of 50 objects): about 20 minutes for 21,000 objects instead of 15 hours one by one.

> [!TIP]
> Converting in **waves** (for example the managers first) is supported: each Convert creates its own batch, and each batch is rolled back on its own. The licence group goes back to AD only with the last converted user of all the batches of the journal.

### 9.1 Which objects

Check, Convert and Recover take their objects from **one** source at a time (the run refuses a mix with *Choose one way to say which objects: …*); `-Scope` and `-MaxObjects` go with any of them.

| Source | Takes | Refuses, before any change |
|---|---|---|
| none | every object of the snapshot (or of the batch) | |
| `-Identity <value>` | one object: UPN, SMTP address, sAMAccountName, DN or GUID | an identity that is not in the snapshot or the batch |
| `-CsvPath <file>` (alias `-IdentityPath`) | the objects of a CSV file with an `Identity` column (comma or semicolon, the header in any letter case) or of a plain list, one identity per line (`#` starts a comment) | an object listed twice, an empty or invalid line (the message gives the line numbers), an object that is not in the snapshot or the batch |
| `-SearchBase <OU>` | the objects of an organizational unit of the snapshot, sub-units included, given as a distinguished name (`OU=Paris,DC=contoso,DC=com`) or as a canonical name (`contoso.com/Paris`) | an OU that holds no object |
| `-Group <value>` | the members of a group, nested groups included | several groups with the same name; no group at all; a group of which no member can be taken |

`-MaxObjects N` keeps the **first** N objects in the stable order of the snapshot (0, the default, means no limit) and says so in the header line; run the same selection again for the next wave. `-Scope` is `All`, `UsersOnly` or `SharedOnly`.

**How `-Group` is resolved.** First among the groups that Collect captured (`name`, `sAMAccountName`, distinguished name, primary SMTP address, display name or group GUID, any letter case): one match is used, several are refused with their list. When the snapshot has no such group — or is older than the capture and has no group table at all — the group is read in **Microsoft Entra ID** at the time of the run: a GUID is read directly; any other value is looked up by display name, mail or mail nickname (the answers are verified case-insensitively), several matches are refused, none is refused with *Group … is not in snapshot … nor in Microsoft Entra.* The members are the transitive members (nested groups included, paged) and are matched to the snapshot by the immutable ID, then the UPN, then the SMTP address. Reading groups needs one Graph permission among `GroupMember.Read.All`, `Group.Read.All`, `GroupMember.ReadWrite.All`, `Group.ReadWrite.All` or `Directory.Read.All`; without one, the run says so in plain words. The header line says where the group comes from, for example *Group … (captured by Collect, snapshot …): … member(s) including nested groups, … skipped*, or *Microsoft Entra group, read now* instead of the part in brackets.

**Skipped members.** A member that is not taken is not an error: the run says why, one line each on the console (`<name>: not taken, <reason>`, the first 25), then all of them in the log and in the report row **Skipped members**. The reasons come from the code:

| Reason | When |
|---|---|
| *a computer, not a mailbox*, *a contact, not a mailbox*, *a device, not a mailbox*, *an application, not a mailbox* | the class of the member |
| *not in …: no mailbox, or outside the scope of the Collect* | a user that is not in the snapshot |
| *excluded (a system mailbox, or listed in Scope.ExcludeSamAccountNames)* | system mailbox or excluded account |
| the kind left out by `-Scope` or by `Scope.Include*` | the options of the run |
| *not in this batch* | Recover (and a resumed Convert): the member is not an object of the batch |
| *already converted by Convert batch …* | Convert: an earlier batch has it |

For **Recover**, the source selects a wave **inside** the Convert batch: objects outside the batch are skipped with *not in this batch*, and if all are outside the run is refused. The next steps keep the source and the filters.

<!-- icon: refresh -->
## 10. Recover

```powershell
pwsh -File .\Invoke-PraCloudMailbox.ps1 -Action Recover -Batch 5b21030d                   # preview
pwsh -File .\Invoke-PraCloudMailbox.ps1 -Action Recover -Batch 5b21030d -Mode Apply
pwsh -File .\Invoke-PraCloudMailbox.ps1 -Action Recover -Batch 5b21030d -Mode Apply -Identity compta@contoso.com
pwsh -File .\Invoke-PraCloudMailbox.ps1 -Action Recover -Batch 5b21030d -Mode Apply -CsvPath .\data\wave1.csv
pwsh -File .\Invoke-PraCloudMailbox.ps1 -Action Recover -Batch 5b21030d -Mode Apply -Group PRA-Wave1
```

![Recover -Mode Apply: users back on-premises, shared mailboxes inactive and recreated by Entra Connect](images/cli-recover-light.png)

Run it once AD, Exchange and Entra Connect are rebuilt and synchronising. The tool never writes to Active Directory itself, so the rebuilt forest is a **trust input**: whatever Active Directory holds for each source anchor becomes the cloud identity after the synchronisation cycle (and where Entra Connect writeback is enabled, a sync cycle exports to Active Directory).

**Before Recover: rebuilt Active Directory checklist.** Confirm each point before the first Recover Apply:

- The forest was rebuilt clean or restored from a backup older than the intrusion, `krbtgt` was reset twice, privileged groups and `AdminSDHolder` were reviewed, and no unknown domain controller, replication partner, delegation, `DCSync` right, Group Policy or logon script remains.
- The source anchor of the mailboxes (`objectGUID` or `ms-DS-ConsistencyGuid`) matches the snapshot.
- Entra Connect was rebuilt clean at `EntraConnect.MinVersion` or later; review every enabled **writeback** feature (password, group, device, Exchange hybrid) and decide on each before the first synchronisation cycle.
- Start with a **pilot wave** (`-Group`, `-MaxObjects` or `-CsvPath`) and verify the returned objects before rolling back the rest.

To require an explicit operator record before Recover Apply starts, set **`Recover.RequireAdVerified = $true`** (default `$false`): Apply then prompts for the phrase `AD VERIFIED` (any letter case; `-Force` does not bypass it), or accepts `-AdVerified`, and records the operator and UTC timestamp in the log and journal (`batch_run`).

Steps: snapshot, Microsoft 365 and Security & Compliance connections, prerequisites (case hold policies, Entra Connect), plan and confirmation, users (back on-premises), shared mailboxes, licence group. Users (and shared mailboxes whose Convert stopped half-way) are rolled back in waves of 500, shared mailboxes in waves of `Recover.WaveSize` (`Licensing.Shared.Parallel` when it is not set); every phase of a wave runs for the whole wave at once, with a single wait instead of one per object. Each object goes the way its **current state** allows:

| State found | What Recover does |
|---|---|
| User with a cloud mailbox | Case hold lifted if present (any other hold stops the user: remove it first), source of authority back to AD (Graph batches), **one** delta cycle for the wave (skipped when already synchronised), Exchange plan removed (licences as before Convert), **one** wait for the wave until each one is a MailUser with the on-premises ExchangeGuid, case hold added to the wave and **one** wait for the stamps. The cloud mailbox stays as ComponentShared with its content, under the hold |
| Already back on-premises (synchronised MailUser, on-premises GUID) | Case hold added if missing and checked; **never lifted** |
| SharedMailbox | Case hold added to the wave and checked (otherwise nothing is deleted), scheduler paused **once for the wave**, identities deleted (Graph batches), inactive mailboxes checked, identities deleted permanently, scheduler resumed (always, even after an error), **one** delta cycle for the wave, new objects checked as MailUser with the on-premises GUID |
| Shared identity deleted by an earlier run | Recycle bin checked (purged if needed), delta cycle, recreated object checked, then the targeted synchronisation below if it is still missing |
| Shared mailbox whose Convert stopped half-way (MailUser or UserMailbox) | Rolled back like a user (temporary licence put back as before); never deleted |

- One scheduler pause and one delta cycle serve all the shared mailboxes of a wave.
- **An identity that the delta cycle does not recreate.** After the delta cycle the tool waits for the new objects (`Polling.SyncTimeoutMinutes`). A deleted identity that is still missing at the end of the wait is synchronised on its own, by its distinguished name in the snapshot, through the Entra Connect mode of the configuration (`Invoke-ADSyncSingleObjectSync` reads the object from Active Directory, synchronises it and exports it; a remote session often cannot reach the management service that this cmdlet needs, and then the objects that are left share one cycle in which the Active Directory connector runs a full synchronisation, `Set-ADSyncSchedulerConnectorOverride -FullSyncRequired` followed by `Start-ADSyncSyncCycle -PolicyType Delta`). The step is a line of the run (*Entra Connect, targeted synchronisation of the object*), an event of the journal and of the global report, so a resumed Recover never repeats it. The tool then waits again, for up to ten minutes. If the object is still missing, the object stays *Pending* and the run ends with `RESULT: PENDING`: the Next steps give the full synchronisation to run on the Entra Connect server (`Start-ADSyncSyncCycle -PolicyType Initial`; the tool never starts it by itself, it can take a long while) and the same Recover command to run after it.
- **Licence group**: given back to AD only when no converted user of any Convert batch of the journal is left.
- **The licence mode is the one of the batch**: Convert records the `Licensing.Users.Mode` (`Group`, `Kiosk` or `Direct`) it used. Recover takes the Exchange plan of the users back the way Convert gave it, so when the configuration says another mode now, the run stops **before any change**: *Convert batch … gave the Exchange plan of its users with Licensing.Users.Mode = … and the configuration now says …*. Set the mode back (with the same `GroupId` or `SkuPartNumber` as at Convert) and run the same command again. A batch without users, or made before the mode was recorded, is not concerned.
- **Anchors: what Recover compares before it changes an object.** The journal is a file on the cloud admin server and nothing signs it, so before the first change on an object Recover compares it with data that the journal writer cannot change. The checks run in the Preview too; an object that fails is left **untouched**, its row says why (the codes below), the journal records it as *Failed* (`AnchorRefused`) and the rest of the batch goes on.

  | Code | What is compared | Outcome |
  |---|---|---|
  | `ANCHOR_SHAPE` | The identity id of the journal is an Entra object id (a GUID). A path, a UPN or any other text builds **no request** | Refused, any path |
  | `ANCHOR_IDENTITY` | The Entra object carries the immutable id (`onPremisesImmutableId`) of the snapshot row, compared exactly (it is base64). Applies to a row that Convert found **by its immutable id** (recorded in the journal) | Refused |
  | `ANCHOR_IDENTITY_UPN` | The same difference for a row that Convert found by its UPN, or of a batch that records no match kind (an earlier version): a tenant whose source anchor is not the objectGUID legitimately has such rows | Warning only |
  | `ANCHOR_TAG` | A **shared mailbox** carries the tag of the batch (`Retention.TagAttribute` = `Retention.TagValue`, letter case ignored). A user is expected without the tag and is not checked | Refused |
  | `ANCHOR_UNREADABLE` | The Entra object could not be read for the comparison | Warning only |

  The deletion and the permanent purge of a shared identity are the irreversible steps: a mailbox that was born in the cloud, or an object that is not the one that Convert converted, cannot reach them. An identity that an earlier run already deleted is checked for its shape only. **`Recover.RequireAnchors = $false`** in the configuration file turns every refusal into a warning (the object goes on); the override is written in the banner, the log and the run of the journal. Use it only after you looked at the object in Entra ID and Exchange Online and know that it is the right one.
- **Post-sync attribute comparison (`POST_SYNC_DIFF`).** Once each user or shared mailbox returns as a synchronised `MailUser` with the snapshot's `ExchangeGuid`, Recover compares its `UserPrincipalName`, `PrimarySmtpAddress` and proxy `EmailAddresses` against the **snapshot** row (not the journal). Any difference is recorded as a `POST_SYNC_DIFF` warning on the row, in the log and in the journal (`PostSyncDiff`), naming the attribute and both values; nothing is rolled back automatically.
- **The X500 address of the cloud mailbox (report only).** A message that someone sent from the cloud while the infrastructure was down carries the X500 address of the cloud mailbox (its `LegacyExchangeDN`), and a reply to it bounces when the rebuilt on-premises object does not carry that address. Once the object of a shared mailbox is recreated, Recover reads the `LegacyExchangeDN` of its inactive mailbox (chosen by the Exchange GUID that the journal recorded) and compares it with the addresses of the recreated object. When it is missing, Recover gives **one warning per object**, with the exact command, and repeats the commands in the Next steps: `Set-ADUser -Identity <objectGUID> -Add @{proxyAddresses='X500:<LegacyExchangeDN>'}`, to run on a domain controller or an administration server that has the ActiveDirectory module. **This tool never writes to Active Directory**, and the check never blocks a row: a mailbox that cannot be read is a Detail line, and a mailbox that cannot be told from another one is a warning that gives the command to check it by hand.
- **The values of the batch are compared with the configuration.** Recover warns, once each and without stopping, when the licence group that Convert filled, the licence group that it switched to the cloud, the tag attribute or value, the case hold policy or the licence group of the native resources of the journal is not the one of the configuration of this run: the run goes on with the configuration, so put the right value back before the Apply. A batch that did not record a value is not compared.
- **A shared mailbox whose identity was deleted** is journaled around the deletion (*identity about to be deleted*, then *identity deleted*, with the cloud mailbox GUID). A run that stops during or after the deletion (the mailbox is not inactive within 15 minutes, a crash) therefore resumes at the wait for the inactive mailbox instead of saying that there is nothing to roll back: run `Recover -Batch <id>` again. A recycle bin that cannot be read is no longer taken for a purged identity: the object is reported as *Failed* (*the Entra ID recycle bin could not be read … run Recover -Batch again*) and the next run confirms it.
- A Recover batch is linked to its Convert batch; running Recover again resumes it. Once complete, Recover refuses to run again on the same Convert batch (*Convert batch … was already rolled back by Recover batch …*).
- **A wave**: `-Identity`, `-CsvPath`, `-SearchBase` or `-Group` (chapter 9.1) select the objects of the batch to roll back; the others wait for the next run with the same `-Batch`. **Stop** (from the console, chapter 13.1): the wave in progress is finished, no new wave is started; the objects not started stay *Pending*, the scheduler is resumed as always.
- The case hold overflow (`Retention.HoldPolicyLimit`) opens a sibling policy in the same case for the extra mailboxes.

<!-- icon: shield -->
## 11. After the Recover

| What | When | How |
|---|---|---|
| Disaster mails of the users | any time | In their ComponentShared storage, under the case hold. Search them with eDiscovery on the user; Microsoft documents `IncludeUserAppContent` for the cloud storage of users whose mailbox is on-premises (to confirm in your tenant) |
| Inactive shared mailboxes | once the retention policy has stamped them (up to 5 days) | `Get-Mailbox -InactiveMailboxOnly` shows the retention policy in `InPlaceHolds`; then remove the entry of the deleted identity (its old objectId) from the case hold policy |
| Case hold entries of the users | never, as long as the disaster mails must be kept | Removing the case hold releases the ComponentShared storage to its normal life |
| Journal and logs | after every run | Keep `data\PraCloudMailbox-journal.db`, `logs\` and `reports\`: they record what was changed |

> [!WARNING]
> `Invoke-HoldRemovalAction` is refused while the case hold policy exists: remove the location from the policy instead (`Set-CaseHoldPolicy -RemoveExchangeLocation <old objectId>`), and only once another hold (the retention policy) is in `InPlaceHolds`, otherwise the inactive mailbox is purged.

<!-- icon: chart -->
## 12. Reading the results

Each run writes:

| File | Content |
|---|---|
| `logs\PRA_<date>_<run>.log` | every step with its time; last line `RESULT: PASS`, `RESULT: PENDING` (exit code 2), `RESULT: FAIL` or `RESULT: CANCELLED` |
| `logs\PRA_<date>_<run>.transcript.txt` | the PowerShell transcript of the run |
| `reports\PRA_<date>_<run>.csv` | one row per object; UTF-8 with a byte order mark, semicolon as separator; a text that starts like a formula (`=`, `+`, `-`, `@`) gets a leading apostrophe, and a control character of a name (an escape sequence, a bell, a line break) or a bidirectional mark is written as a visible placeholder such as `<0x1B>`, so that typing the file in a terminal runs nothing |
| `reports\PRA_<date>_<run>.html` | the same, self-contained (no external resource): result, counters, next step, the settings of the run that differ from the file, the skipped members, a filterable table |
| `reports\PraCloudMailbox_<environment>_batch<id>_global.html` | the **global report** of a batch: every object and every step of its journey |
| `reports\PraCloudMailbox_<environment>_batch<id>_global.csv` | the same objects, one line each, for Excel |
| `reports\PraCloudMailbox_<environment>_batch<id>_global_events.csv` | every step of every object, one line each (the journeys) |

![HTML report of a Convert](images/report-convert-light.png)

| Column | Content |
|---|---|
| `Identity`, `Kind`, `PrimarySmtpAddress`, `ObjectGuid`, `ExchangeGuid` | the object, from the snapshot |
| `Action` | what the run did or plans |
| `Entra`, `ExchangeOnline`, `TeamsStorage`, `Licence`, `Holds`, `Permissions` | the codes or states per area (Check codes: chapter 8) |
| `FinalStatus` | `Planned`, `AlreadyDone`, `Success`, `Error`, `Pending`, `Skipped` |
| `Detail`, `Warnings` | the explanation, and what to look at |

**The global report.** One page per Convert batch, written at the end of every Convert, Recover and `Check -Batch` run (its path is in the next steps, and the three files are replaced at each run). It follows the batch end to end: every Convert run, every resume, every follow-up and every Recover wave, with the source of each run (which group, which list), and, for each object, its journey. The report has no limit: every object and every event of the journal is in it, however many there are. It is one self-contained page with no external resource and no network access. The totals, the batches, the runs and the settings of each run are plain HTML, readable even when scripts are blocked. The objects, their events and the follow-up check are stored compressed (gzip, not encrypted) and read by the script of the page in a current desktop Microsoft Edge or Google Chrome; the objects are shown through a virtual grid (at most 200 rows exist in the page), and a click on an object opens its whole journey, built from the events, in pages of 100. The page can be opened on a journey directly, with `#object=<identity or object GUID>` at the end of its address. The two CSV files hold the same data without any script: `…_global.csv` has one line per object (`ObjectGuid`, `Identity`, `Kind`, `Verdict`, `Batches`, `Stages`, `Note`, `EventCount`) and `…_global_events.csv` one line per event (`ObjectGuid`, `Identity`, `Kind`, `Time`, `Batch`, `Action`, `Step`, `Outcome`, `Detail`; the events of the batch itself have no object). Both are UTF-8 with a byte order mark, with a semicolon as separator; a text that starts like a formula gets a leading apostrophe, and a control character or a bidirectional mark is written as a visible `<0xNN>` placeholder, as in the console and the log.

![The global report of a batch](images/report-global-light.png)

Exit codes: `0` done, `1` failed (or an object is not ready for Check, or the run was interrupted before its end: Ctrl+C, a closed window), `2` done, next step required (an object is *Pending*: run the same command again later). **Next steps are always printed**, also after a failure (exit code 1): what the run kept in the journal, whether anything was changed, and the exact command to run again, with the same options, in the form `.\Invoke-PraCloudMailbox.ps1 -Action …`, to run from the package folder (`-ConfigPath` is repeated only when it is not the default file). The batch ID is written bare when PowerShell reads it back as the same text (a hexadecimal word that starts with a letter) and between single quotes otherwise: typed bare, an ID such as `96829e48` would be read as a number and `00123456` would lose its zeros, so copy the command as it is printed. The error block of the summary lists the first five object errors, then *... and … more, see the report*, then the line that says where the run stopped. An operator who answers no to the confirmation ends the run with exit code 1, the title *… cancelled - nothing was written*, the verdict `RESULT: CANCELLED` and no error: nothing was written.

# Part IV · Maintain

<!-- icon: layers -->
## 13. Architecture

| File | Role |
|---|---|
| `Invoke-PraCloudMailbox.ps1` | entry script: parameters, edition check, the package integrity bootstrap, the run context, the four actions (`Invoke-PcmCollect`, `Invoke-PcmCheck`, `Invoke-PcmCheckBatch`, `Invoke-PcmConvert`, `Invoke-PcmRecover`) and their helpers (targets, licence need, assessment of the current state, journal) |
| `PraCloudMailbox.psd1`, `PraCloudMailbox.psm1` | the manifest (the single source of the tool version, read by `Get-PcmToolVersion`) and the root module that loads `PRA.Common` and `PRA.Store` |
| `module\PRA.Common.psm1` | console theme, banner, steps, summary card, log, configuration (`Import-PcmConfiguration`), audit (log + transcript), private creation of the data, log and report folders, results and reports (`Complete-PcmRun`), the global report (`templates\GlobalReport.template.html`), the cloud module report |
| `module\PRA.Store.psm1` | SQLite (System.Data.SQLite 2.0.5 and SQLite 3.55.0 in `lib\sqlite`; the module loads the engine by its full path and turns foreign keys on at every open): snapshot schema 3, journal schema 3; older stores remain readable; the `.sha256` helpers |
| `module\PRA.Collect.psm1` | Collect (remote Exchange session): scope, mailboxes, permissions, groups expanded, contacts and distribution groups, target groups |
| `module\PRA.Cloud.psm1` | cloud: connections (certificate or interactive), Graph with retries, tenant facts, readiness rules (`Get-PcmReadiness`, pure functions), the follow-up of a batch, source of authority, licences, permissions, case hold, Entra Connect operations |
| `module\PRA.Gui.psm1`, `PRA.Gui.*.ps1`, `PRA.Gui.xaml` | the console (`-Gui`): the five pages, the state read from the files, the runs in a child process (chapter 13.1) |
| `module\Test-PackageIntegrity.ps1`, `PackageIntegrity.psd1` | the integrity verifier and the signed inventory (chapter 5) |
| `templates\Report.template.html` | the HTML report: a data-driven template (`{{DATA_NOTICE}}`, `{{DATA}}`) |

The run state is one hashtable, the **context**, created by the entry script and passed to every function: `Action`, `Mode`, `RunId`, `Config`, `StepIndex` / `StepTotal`, `Rows` (one result row per object), `Issues` (run errors), `BatchId`, `SnapshotLabel`, `NextSteps`, `FallbackNext`, `Journal` (open journal connection), `LogFile`, `TranscriptPath`, `ExitCode`.

Conventions: `Set-StrictMode -Version Latest` everywhere; generic lists created with `::new()`; never `@(...)[0]` on a result that can be empty (use `Select-Object -First 1`); files in UTF-8 **with BOM** and CRLF (the signature and the hashes of the integrity manifest cover the exact bytes); one `Write-Host` per console line (the transcript writes each `-NoNewline` piece on its own line). The console uses console colours, not ANSI sequences, so that the transcript and the log stay clean; `PRA_ICONS = Emoji | Symbols | Ascii` forces an icon style and `PRA_ANSI = 1` writes the colours as ANSI sequences (screenshots of the guides). **Nothing an operator types is case-sensitive** (parameter values, identities, file paths, batch IDs, typed confirmations): machine identifiers are compared exactly only where folding could merge two distinct objects, and GUIDs as hex.

### 13.1 The console

`-Gui` opens `module\PRA.Gui.psm1` (layout in `PRA.Gui.xaml`) in PowerShell 7.6 LTS, with the Fluent theme. The window never changes anything itself. It has five pages, **Setup**, **Task**, **Verify**, **Run** and **Next steps**; the Preview of the Verify page is mandatory, a change of task, source or settings voids it, and the typed word (`CONVERT`, `RECOVER`, `COLLECT`; any letter case; invisible characters refused) unlocks the run.

```steps
Read | The state comes from the files only: the configuration, the snapshot database and the journal (read-only), the lights of the detection (modules, certificate, Microsoft 365 reached with an HTTPS HEAD through the system proxy, Exchange reached with a remote session, scheduled task).
Run | Each action is `Invoke-PraCloudMailbox.ps1` in a child `pwsh.exe` (7.6, every action, Collect included) with its **own visible console**, never with `-NonInteractive`, so that an interactive sign-in can open; Apply gets `-Force` because the window asked its own confirmation. An interactive sign-in says where it waits in that console (chapter 4.3).
Settings | The settings changed for one run are written to `logs\gui\run-<id>\effective.config.psd1`, passed as `-ConfigPath`, with the original file as `-BaseConfigPath`. The file is never written.
Follow | `PRA.Common` writes one JSON line per console event to the file `PRA_EVENT_FILE`; a timer of the window reads the new complete lines every 400 ms.
Answer | A question of the run (Entra Connect `Manual`) is an `ask` event; the window writes `yes` or `no` to the answer file it names.
Stop | The window creates the file `PRA_STOP_FILE`; the run checks it before each object.
```

| Event | Data | Written by |
|---|---|---|
| `start` | title, action, mode, version, runId, logFile, details of the banner | `Write-PcmBanner` |
| `plan` | the steps of the run, known before it starts | `Write-PcmPlan` |
| `step` | index, total, title | `Write-PcmStep` |
| `target` | the group, list or OU that was resolved, with its counters | `Write-PcmTargetHeader` |
| `progress` | phase, done, total, percent, eta (rough time left, or empty) | `Write-PcmProgress` |
| `item` | status (`Ok`, `Warn`, `Fail`, `Info`, `Skip`, `Sub`), text, identity | `Write-PcmLog`, `Write-PcmItem` |
| `ask` | id, title, text, answer (path) | `Request-PcmOperator` |
| `summary` | title, status, values of the final card | `Write-PcmSummary` |
| `result` | status, exitCode, counters, seconds, batchId, nextSteps, logFile, csvReport, htmlReport, warnings, issues | `Complete-PcmRun` |

- **Which objects** (Task page): one mailbox, everything, an OU picked from the snapshot, a group (the **Check** button runs the engine with `-Group … -ResolveOnly`), or a CSV file. A rollback wave is a ticked grid, written to `logs\gui\wave-<batch>-<time>.csv` (`Identity` = object GUID) and passed with `-CsvPath`.
- **Schedule the daily Collect** (Collect page): a button that asks one question, then runs `-Action Schedule -Mode Apply -Force` in the child PowerShell like the other actions. The child asks for the account and its password in its own window; the console must have been started as administrator. When the run ends, the lights are read again (the light **Daily Collect**).
- **A preview is only good for the files it was made on**: the window remembers the content of the configuration file of the run (the copy made for it and the file it comes from), of the engine, of the modules, of the list or CSV file, and the snapshot it read. If one of them changes after the preview, the next step is refused (*The run is refused: the task, the objects or the settings changed since the preview. Preview again.*) and the preview must be run again. A Check or a Convert of new objects is run with `-Snapshot <id>`: the Apply reads the snapshot the preview read, never one that a Collect wrote in between.
- **Continue an interrupted rollback stays on its wave**: the objects of the wave that were not rolled back yet are written to a CSV file and passed with `-CsvPath`, so the continuation does not widen to the whole batch. A rollback wave that ended normally is no longer listed as interrupted. The command given in the Next steps carries the same `-CsvPath`.
- **Thousands of objects**: the lists of the window are looked up by GUID and virtualized, and the snapshot hash and the scheduled tasks are read again only when they changed, so a preview of several thousand objects and each keystroke stay fast. The activity log says where the complete log is.
- **Tables**: `DataTable` views, so that 21,000 objects filter as you type and the boxes bind both ways.
- **Files**: `logs\gui\<id>.events.jsonl`, `.stop`, `.stdout.txt`, `.stderr.txt`; the wave lists are kept, the logs name them.
- **Theme**: the buttons System / Light / Dark.
- The window cannot be closed during a run. The engine runs exactly as by hand without the window: no `PRA_EVENT_FILE`, no event; `Request-PcmOperator` asks the console.

### 13.2 Coexistence with PRA Remote Mailbox

Every command of this tool has the noun prefix `Pcm`; PRA Remote Mailbox uses `Pra`. The two tools can be imported in the same PowerShell session without either replacing a command of the other. A test compares the functions that this tool defines and exports with the frozen list of the commands of PRA Remote Mailbox 3.1.3 (`tests\fixtures\PraRemoteMailbox-3.1.3-commands.json`); a live test imports both manifests when `PRA_REMOTE_MAILBOX_PACKAGE` names a package folder of PRA Remote Mailbox.

<!-- icon: database -->
## 14. The databases

Two SQLite files, never mixed up: each one records its kind and the tool refuses the other. The snapshot uses **schema 3** and the journal **schema 3** (the journal of schema 3 adds the run and the content digest of the snapshot to each batch, and an index on `batch_item.object_guid`); snapshots of schema 1 and 2 and the journals of schema 1 and 2 remain readable without modification (they are upgraded only when a command that writes opens them), and a snapshot without the target-group tables sends `-Group` straight to Microsoft Entra ID. Old rows do not acquire invented values.

**Snapshots** (`Store.Path`, written by Collect): `snapshot` (one row per Collect: status, dates, server, scope, counters, and the domain SID and DNS root in the nullable columns `domain_sid` and `domain_dns_root`, added to a file of an earlier version when Collect opens it for writing; they are not part of the content digest), `mailbox`, `permission`, `group_member` (members of the groups used as trustees), `contact`, `distribution_group`, `dl_member`, `collect_issue`, `target_group` (the groups kept by Collect: name, sAMAccountName, distinguished name, SMTP address, display name, member count) and `target_member` (every member, with its class, its UPN, SMTP address, DN, the group it came through and its depth). Every data row carries its `snapshot_id`; deleting a snapshot deletes its rows. The `.sha256` beside the file is the only integrity record of the snapshot.

**Journal** (`Store.JournalPath`, cloud side, written by Convert and Recover; a new copy of the snapshot file never touches it; **not covered by a hash**; a Preview opens it read-only): `batch` (one row per Convert or Recover: action, snapshot, linked Convert batch, status, account, counters, and in `scope_json` the settings of the batch), `batch_item` (one row per object: Entra ID object, original state, last step, status, message), `batch_event` (every step with its time and outcome; an Info event `EntraMatched` per object says how Convert found its Entra object), `tenant_change` (licence group switched to the cloud, and when it was given back), `batch_run` (every run on a batch: who, when, which source and settings, how it ended: the input of the global report).

```powershell
Import-Module .\module\PRA.Store.psm1
$db = Open-PcmStore -Path .\data\PraCloudMailbox.db -Root . -ReadOnly
$snapshot = Get-PcmSnapshot $db
Read-PcmTable $db permission $snapshot.id | Format-Table access_right, trustee, trustee_upn, auto_mapping
Close-PcmStore $db

$journal = Open-PcmStore -Path .\data\PraCloudMailbox-journal.db -Root . -Kind Journal -ReadOnly
Get-PcmBatchItem $journal 5b21030d | Format-Table identity, kind, step, status, message
Close-PcmStore $journal
```

<!-- icon: beaker -->
## 15. Tests

```powershell
pwsh -NoProfile -File .\tests\Invoke-TestGate.ps1             # PowerShell 7.6: everything, Collect, Convert and Recover end to end
```

Pester 5 and PSScriptAnalyzer; offline, nothing reaches a server or a tenant. The gate runs every `*.Tests.ps1`, then the analyzer, and writes its evidence (Pester XML, analyzer CSV, summary) in `tests\evidence\gate`. The tests import a copy of the package whose signature check alone is substituted (`New-PcmTestPackage`), so the real code runs from an unsigned working tree.

- `PraCloudMailbox.Tests.ps1`: Collect against synthetic Exchange cmdlets, the store, the configuration, the readiness rules (pure functions), the licence helpers, the Entra Connect modes, the console and the reports, and hygiene rules on the code (StrictMode patterns, encodings).
- `PraCloudMailbox.Casing.Tests.ps1`: every operator-facing value in mixed letter case, and a static test of every case-sensitive comparison of the code against an allow-list.
- `PraCloudMailbox.Collect.Tests.ps1`: Collect through the remote session with deserialized-like objects, the target groups with nesting and a cycle.
- `PraCloudMailbox.FollowUp.Tests.ps1`: `Check -Batch`, the global report, run-only settings, interactive sign-in.
- `PraCloudMailbox.Snapshot.Tests.ps1`: the `.sha256` file and the verification (Verified, Not verifiable, Changed).
- `PackageIntegrity.Tests.ps1` and `PraCloudMailbox.Coexistence.Tests.ps1`: the verifier, the manifest and the coexistence with PRA Remote Mailbox. `PraLegacyFixtures.Tests.ps1`: old snapshots and journals stay readable.
- `PraCloudMailbox.Gui.Tests.ps1`: the data of the console (command lines, events read as they are written, tables, selection keys, waves, preview counts), the window built on a test configuration and a synthetic engine, a refused confirmation, run-only settings never written, the arguments of the child process. Questions and confirmations are answered by hooks.
- `PraCloudMailbox.EndToEnd.Tests.ps1`: the real Convert and Recover code against `FakeTenant.ps1`, an in-memory tenant that reproduces the behaviour of Exchange Online and Entra ID that the tool relies on — Teams storage promoted, mailbox disabled when the licence goes too early, a hold that blocks the switch back, inactive mailbox when a held identity is deleted, deleted object restored by Entra Connect unless purged, case hold "failed to be deployed" — with faults to inject: order of the steps, resume, refusals, waves, partial failures and the rollback of every state.
- `PraCloudMailbox.Anchors.Tests.ps1`: the anchors of Recover (identity id, immutable id, tag; refusals and their override), the first-seen ledger, the trustees and the changes of the Convert plan, the values of the batch against the configuration, the domain of the snapshot, and the journal that a Preview leaves untouched.
- `PraCloudMailbox.ExoChild.Tests.ps1`: `Exo.UseSubprocess` and `Exo.ChildStart` (configuration, the policy that applies, the refusal recognised by type and error identifier in any Windows language, the start modes, the arguments with spaces and apostrophes, the private folder, the pipe protocol, the stand-in functions, the error that comes back) and real child processes that run a stand-in ExchangeOnlineManagement.
- `PraCloudMailbox.VerifiedModules.Tests.ps1`: the check of the Microsoft modules against synthetic module folders (signature facts, pinned loader, highest usable Graph version, a copy earlier in the module path, import by full path), the notice of an interactive sign-in, `Exo.DisableWAM` and the marker of the Graph option.
- `PraCloudMailbox.Documentation.Tests.ps1`: the README and the guides: every link and picture, light and dark twins, no real name, every quoted parameter, message and permission exists in the code, the guides are in the integrity inventory.

The repository tools (not in the package, PowerShell 7.6 and Microsoft Edge):

```powershell
.\tools\New-DocumentationImages.ps1    # the pictures of the guides, light and dark: the real tool against the in-memory tenant
.\tools\Build-Documentation.ps1        # the HTML guides (user guide, administrator guide)
.\tools\New-ReadmeImages.ps1           # the graphics of the README (light and dark)
.\tools\Update-PackageIntegrity.ps1    # the SHA256 inventory (a DRAFT until the owner signs)
.\tools\New-PraCloudPackage.ps1        # the release folder, its zip and its .sha256 file
```

<!-- icon: wrench -->
## 16. Evolving the tool

- **A new Check rule**: a finding in `Get-PcmReadiness` (code, level, area, message), a row in the table of chapter 8, a unit test. A rule that refuses an object must be an *Error*: Convert refuses exactly the objects with an error.
- **A new step in Convert or Recover**: assess the current state first (a resumed run must not repeat it), write it to the journal (`Write-PcmJournal`), add the behaviour to `FakeTenant.ps1` and an end-to-end scenario, then check it against a real tenant before a release.
- **A new option that selects objects**: add it to `Get-PcmCommandLine` (the builder of the next-step commands) so that the next steps keep it.
- **Rehearse first**: every behaviour of Exchange Online and Entra ID the tool relies on was measured against a real tenant (appendix B). A change of order or a new operation needs the same proof.
- **After any change of a packaged file**: rebuild the guides, run `tools\Update-PackageIntegrity.ps1`, then the owner signs.

# Appendices

<!-- icon: lifebuoy -->
## Appendix A - Troubleshooting

| Symptom | Cause and what to do |
|---|---|
| Convert refused: *Tenant prerequisites not met* | Run Check: missing Graph permission, licence group, free units, temporary licence. Nothing was changed |
| *The cloud part cannot run on this computer.* | A cloud module is missing or too old (or several versions of Microsoft Graph are loaded). Run the `Install-Module` command of the message (one module per command), in a new window |
| PowerShell refuses `Invoke-PraCloudMailbox.ps1`, or a PowerShell window opened by the console stays open on its own while the console waits | The server cannot check the publisher's certificate and the execution policy checks signatures. Start the console with `pwsh -ExecutionPolicy Bypass -STA -File .\Invoke-PraCloudMailbox.ps1 -Gui`: see [Execution policy, publisher trust and application control](#execution-policy-publisher-trust-and-application-control). Nothing was run and nothing was changed |
| *Package integrity: the certificate chain of the publisher cannot be built on this computer* | An isolated server: the package starts on the signature, the pinned signer and the timestamp (see *Package integrity*). It is a warning, not an error. Install the root certificate of the publisher to remove it |
| *… is not validly signed by Microsoft* (`ExchangeOnlineManagement` or `Microsoft.Graph.Authentication`) | A file of the copy that PowerShell finds first has no valid Microsoft signature or was changed after it was signed, or a copy that you did not install sits earlier in `$env:PSModulePath` than the installed one: nothing was imported and nothing was sent to Microsoft 365. The error names the folder: delete a copy that you did not install, or install the module again from the PowerShell Gallery (the command is in the Next steps), and do not edit its files |
| *… is published unsigned and its SHA-256 is …, which this version of the tool does not know* | The loader file of a Microsoft Graph version that the tool does not pin. Install a version that the message names, or, after you have checked that the file is the one Microsoft published, add its SHA-256 to `Security.AcceptedModuleFileHashes` |
| *… sign-in: a Microsoft sign-in window may open and can be hidden behind other windows* (the console of the run), or a run that waits at the Microsoft sign-in | The interactive sign-in window is behind another window. Look for it in the taskbar, or set `Exo.DisableWAM = $true` for a browser sign-in, or use the certificate sign-in (chapter 4.3) |
| *Exo.DisableWAM must be $true or $false.* | The setting holds another value. Correct it in the configuration file |
| *Cloud.SignIn = Interactive cannot be used with Exo.UseSubprocess = $true* | The interactive sign-in does not run in the Exchange Online child process. Use `Cloud.SignIn = 'Certificate'` with `Exo.UseSubprocess = $true` under `AllSigned`, or set `Exo.UseSubprocess = $false` where the policy allows Exchange Online in the process of the run. Nothing was started or signed in |
| *Exo.ChildStart must be Auto, Stdin or File* | The setting holds another word (the message names the value and the file). Correct it in the configuration file; the letter case does not matter |
| *The execution policy … refused a PowerShell file of the Exchange Online module in the child process started from its standard input* | `Exo.ChildStart = 'Stdin'` under `AllSigned`: ExchangeOnlineManagement wrote an unsigned temporary module and the policy refused it. Set `Exo.ChildStart` to `Auto` or `File`: the child is then started with `-ExecutionPolicy Bypass` for that process only. No command was run in Exchange Online |
| *The Exchange Online part cannot run on this computer: the execution policy … is set by Group Policy …* | A Group Policy (`MachinePolicy` or `UserPolicy`) enforces `AllSigned` and a process parameter cannot override it: no start mode and no connection in the process can work. Ask the administrator of the policy for an exception for this computer, or run the Exchange Online part on a computer where `AllSigned` is not enforced by Group Policy. No command was run in Exchange Online |
| *The execution policy … refused a PowerShell file of the Exchange Online module in this PowerShell process* | `Exo.UseSubprocess` is off and the policy refused the temporary module: set `Exo.UseSubprocess = $true`, then run the same command again. The text ends with the type and the identifier of the original error |
| *The Exchange Online child process could not start* | The child process of `Exo.UseSubprocess` ended or did not answer before it was ready. The message ends with what the child wrote; nothing was sent to Exchange Online. Check that `pwsh.exe` next to the running PowerShell starts, and that the module is the one that the tool checked |
| *Exchange Online finds several recipients for the resource key …* (native resources) | The key holds an apostrophe, so it can only be read by identity, and the identity matches several recipients. The resource is not converted: remove the duplicate address or object (the message gives the command that lists them) and run the command again |
| *… the recreated object does not carry the X500 address of its cloud mailbox …* (Recover, shared mailbox) | Replies to mail sent from the cloud while the infrastructure was down would bounce. Run the `Set-ADUser` command of the warning (and of the Next steps) on a domain controller or an administration server: the tool never writes to Active Directory |
| *… so the two domains cannot be compared* | The snapshot and the one before it (or the batch) record different halves of a domain identity. Compare the files with the copies in `Store.BackupFolder`; the next Collect records both halves |
| *Microsoft 365 did not answer within … during …* | Microsoft 365 did not answer in time (a service incident, the network). Look at https://status.cloud.microsoft and the service health of the tenant, then run the command given in the next steps. A change that did not answer may or may not have been applied: the next run reads the state back first. See `Polling.CallTimeoutMinutes` |
| *Certificate … not found in Cert:\CurrentUser\My nor Cert:\LocalMachine\My.* | The certificate of the app is not on this computer, or has no private key. Import it, or use `Cloud.SignIn = 'Interactive'` |
| *… needs a window where you can sign in, and this PowerShell was started with -NonInteractive* | An interactive sign-in cannot run in a scheduled task or a `-NonInteractive` process. Use the certificate, or open PowerShell 7 normally |
| *… was changed after its last Collect* | The snapshot does not match its `.sha256`. Restore it from the external backup. `-AcceptUnverifiedSnapshot` only when you know why |
| *… cannot prove it is the file written by Collect* | No `.sha256` beside the snapshot. A Preview and a Check warn; a Convert or a Recover in Apply mode stops: copy the `.sha256` file with the snapshot, or `-AcceptUnverifiedSnapshot` when you know the file is the right one |
| *Batch … was made from snapshot …, which is not in …* or *… is not the snapshot that batch … was made from* | The snapshot of the batch was deleted by Collect (beyond `Store.KeepSnapshots`) or the database was replaced. Copy the file of that snapshot from `Store.BackupFolder` over `Store.Path`, with its `.sha256`, and run the command again |
| *Collect found no mailbox …* or *… fewer than the last complete snapshot …* | Collect refused to write a snapshot that lost its mailboxes (`Collect.MaxDropPercent`). Find out why Exchange returned fewer mailboxes, or raise the setting when the drop is expected |
| *The Entra ID account with this UPN is probably not this person …* (`ENTRA_WRONG_OBJECT`) | The account was found by UPN only and its mailbox GUID is not the one of the snapshot. Nothing was changed on it. Fix the source anchor or the UPN in Entra ID, or leave the object out |
| `ANCHOR_SHAPE`, `ANCHOR_IDENTITY` or `ANCHOR_TAG` on a row of Recover | The object was left untouched because the cloud contradicts the journal and the snapshot (chapter 10, anchors): look at the object in Entra ID and Exchange Online. When it is the right one, set `Recover.RequireAnchors = $false` in the configuration file, run Recover again, and set it back |
| *Snapshot … content fingerprint … does not match -ExpectedFingerprint …* | The snapshot file does not match the off-site content fingerprint you supplied. Nothing was changed. Restore the expected snapshot from your off-site backup and verify the fingerprint record (chapter 7) |
| *Snapshot run … was read on this host … with another content* | The database is not the one this host saw for that Collect run. Compare it with the copy in `Store.BackupFolder` and with the off-site copy before you go on (chapter 7) |
| *Snapshot … was collected in the domain … and the snapshot before it … in …* | The database holds snapshots of two domains. Find where the files came from |
| *Database … holds unexpected SQLite object(s) that this tool never creates …* | The snapshot or journal contains a trigger, view or virtual table. Nothing was written. Restore the database from a clean backup; set `Store.RefuseForeignObjects = $false` only if you know why the objects exist |
| *The existing database … did not match its .sha256 before this Collect …* | The live snapshot database on the Collect host changed between two runs. Collect still writes the new snapshot, but inspect the host and compare the database with your off-site backup |
| *The file … could not be put in place: another program (often the antivirus) holds it or the temporary file beside it* | An antivirus or another program still held the `.sha256` file of a snapshot, or a protected backup copy, that Collect had just written. The tool tried again for ten seconds. The snapshot is written, but a Convert or a Recover in Apply mode stops until a Collect writes its hash file. Exclude the `data\` and backup folders from the antivirus scan, then run Collect again |
| *Convert batch … cannot be resumed: Recover batch … already rolled back objects of it* | A Recover already touched this Convert batch. Do not resume it: run a new Convert (Preview first) for the objects that are not converted, with `-Identity`, `-CsvPath` or `-Group` |
| *Convert batch … gave the Exchange plan of its users with Licensing.Users.Mode = … and the configuration now says …* | `Licensing.Users.Mode` changed between Convert and Recover. Nothing was changed. Put the mode of the batch back in the configuration, then run Recover again |
| *… not converted: Convert never started this object* (Check `-Batch`) | The batch did not start this object (no free licence unit, a stop). Resume the Convert batch, or, after a Recover, run a new Convert for it |
| *… object(s) followed … provisioned, but Convert batch … not Complete* | Check `-Batch` does not say "every object is provisioned" for a batch with work left. Resume the batch with `Convert -Mode Apply -Batch <id>`, then check again |
| A run ended with `RESULT: FAIL` after Ctrl+C or a closed window | The run was interrupted before its end: the batch is *Partial*. Run the command given in the Next steps again; what was done is kept |
| *The run is refused: the task, the objects or the settings changed since the preview* (console) | A file of the run changed after the preview. Press *Preview* again |
| *Choose one way to say which objects* | Two of `-Identity`, `-CsvPath`, `-SearchBase`, `-Group` were given |
| *Group … is not in snapshot … nor in Microsoft Entra.* | Check the name; add the group to `Collect.TargetGroups` and collect again; or give the object ID |
| *This sign-in cannot read groups in Microsoft Entra ID* | None of the group-read permissions is granted: grant `GroupMember.Read.All`, or capture the group with Collect |
| A user stays *Pending* at Convert | Exchange Online is still provisioning: run `Convert -Mode Apply -Batch <ID>` again later. An `EXCHANGE_PLAN_PRESENT` object is refused for this reason |
| Licence assignment `400 Bad Request` right after the usageLocation | Exchange can refuse a licence for a few seconds after a usageLocation change; the tool retries for 45 s. If it persists, check `Cloud.DefaultUsageLocation` and the SKU |
| *other holds on the cloud mailbox block the rollback* (Recover, user) | A hold other than the case hold of the tool (Litigation, retention policy, another eDiscovery hold) blocks the switch: remove it, run Recover again. `ORG_HOLD` in Check warns about organisation-wide policies |
| *Policy ... failed to be deployed* on the case hold | Reported by Purview while the change is recorded: the tool reads the policy back and goes on; the stamp in `InPlaceHolds` is checked anyway. A policy in *Error* can be redeployed with `Set-CaseHoldPolicy -RetryDistribution` |
| *the case hold is not stamped on the shared mailbox: identity NOT deleted* | The hold did not reach the mailbox within `HoldTimeoutMinutes`: run Recover again later. The identity is never deleted without the hold |
| *back on-premises; case hold not stamped yet* (user *Pending*) | The user is back; the hold is still being applied: run Recover again later to check it |
| A deleted shared object came back with its old objectId | A synchronisation ran before the permanent deletion (scheduler not paused): the tool pauses it; in `Manual` mode, pause it before confirming |
| Recreated shared object not found | Entra Connect did not create it yet (or the AD object is missing). The tool synchronises the object on its own after the delta cycle; if that does not bring it back, run a delta cycle, then Recover again |
| An object stays *Entra Connect did not recreate it … run a full synchronisation on the Entra Connect server* | A delta cycle and a synchronisation of the object alone did not bring the identity back. Run `Start-ADSyncSyncCycle -PolicyType Initial` on the Entra Connect server (the Next steps of the run say so), wait for it to end, then run the Recover command of the Next steps again. If the object is still missing, check in the Synchronization Service Manager that the metaverse object of the AD object is linked to the Entra connector (the Microsoft Entra ID connector space) |
| *Entra Connect is busy with another synchronization cycle* | The delta cycle could not start after three attempts, one minute apart. Wait for the running cycle to end, then run `Recover -Batch <ID>` again: what is done is never repeated |
| *Package integrity: …* | A file of the package is unsigned, changed, missing or unexpected (chapter 5). Download the package again; never bypass the check |
| `-Action Schedule` says that the account is a computer account, a gMSA, SYSTEM or a local account | Exchange remote PowerShell refuses them, so Collect cannot run as one of them. Use a standard domain user account in the role group *View-Only Organization Management* |
| `-Action Schedule` stops at the step *Exchange access* | The account is new in the role group (wait a few minutes for the replication), or Exchange does not know it as a user: the message says which |
| `-Action Schedule` stops: it needs an elevated window | Open PowerShell 7 with *Run as administrator* and run the same command again. A Preview goes on with a warning |
| *Cannot open the remote session to Exchange on …* | Collect cannot reach `Exchange.Server`: domain membership, the right to use Exchange remote PowerShell, the server name and Kerberos |
| The console: *Convert the mailboxes* or *Roll back the mailboxes* stays disabled | No preview of the selection of now, or the word is not typed: the selection changed or the preview planned nothing. Run *Preview* again |
| The console: *ended without a result* | The child PowerShell stopped before the end of the run (missing module, script blocked): read `logs\gui\<id>.stderr.txt` and `.stdout.txt`, then run the same command by hand |

<!-- icon: beaker -->
## Appendix B - Lab validation

The behaviour of Exchange Online and Entra ID that the tool relies on was measured by hand first, then with the tool, in a test environment of four Exchange Server SE servers in a DAG, Active Directory, Entra Connect 2.6.3.0 and a Microsoft 365 E5 tenant with Teams.

| Test | What it proved |
|---|---|
| Source of authority transfer; GUID cleared + licence = cloud mailbox; shared mailbox on a new object; mail flow; a hold blocks the user rollback | The order of Convert and Recover for users and shared mailboxes |
| Licence by group (cloud management of a synchronised group), Kiosk plan inside the Teams licence, gap-free rollback order | The three licensing modes |
| The cloud mailbox of a Teams user is its Teams storage; there is no supported way to delete it; clearing the history empties its mails; a hold blocks the rollback | Why a user is never deleted and carries no retention tag |
| Teams chats (client and compliance copies) | Kept through the whole cycle |
| A shared mailbox deleted with a hold already in place becomes inactive; the adaptive scope never catches a mailbox already deleted without a hold | Why Recover puts the case hold before it deletes a shared identity |
| Shared mailbox on the same synchronised object: temporary licence, then identity deleted under an eDiscovery hold = inactive mailbox; new object recreated by one delta cycle | The shared mailbox rollback |
| Tool, users: licence group (cloud) and licence group synchronised from AD | Convert: cloud mailbox = Teams storage in under two minutes; Recover: MailUser with the on-premises GUID, case hold stamped in about 90 s, group back to AD last |
| Tool, Direct and Kiosk modes | No new unit when the user already holds the SKU; Recover put the assignment back with exactly the same disabled plans |
| Tool, shared mailboxes | Three shared mailboxes in one batch with **one** licence unit, 10/10 permissions; Recover with one scheduler pause and one delta cycle for the batch |
| Tool, waves and remoting | Two batches through a synchronised licence group (the group goes back to AD with the last one); `EntraConnect.Mode = Remoting` from a domain server |
| Tool, console | A Check, a Convert wave of one user and its Recover from the window; a connection timeout after a long delta cycle stopped the first Recover cleanly and the batch resumed without a new delta; Graph calls now retry a connection that failed without an answer |
| Tool, volume | A tenant of 21,700 users and 16,000 mailboxes: bulk reads in 20 s for every user, states identical to the reads one object at a time |
| Tool, Collect from another server | Collect run on a domain controller (not an Exchange server) through the remote session with Kerberos, as a domain user of *View-Only Organization Management* in a scheduled task: the snapshot holds exactly the same mailboxes, addresses, GUIDs, distinguished names and permissions as a Collect with the Exchange Management Shell on the Exchange server; SYSTEM is refused by Exchange remote PowerShell |
| Tool, native resources | Two unsynchronised rooms, one equipment mailbox and one RoomList: real Collect, Check, Convert, readbacks and memberships; Recover created three verified routing contacts while retaining the exact soft-deleted mailboxes, without licences, holds, purge or proxy removal |

**Not proved by the lab** (to confirm in your tenant): the delegated sign-in with the minimum Entra roles of chapter 4.5, the permanent deletion of a deleted shared identity with `User.ReadWrite.All` only, the Entra group lookup of `-Group` with each group-read permission, and, for native resources, individual calendar-item diagnostics, client Room Finder/Places discovery and delivery of a new message through the recovery contacts. Do not treat mailbox/list membership or SMTP envelope acceptance as a client or end-to-end message-delivery test.

<!-- icon: shield -->
## Appendix C - Security and data

- **App registration and certificate lifecycle.** The app registration has high privileges (users, licences, Exchange Administrator, eDiscovery Manager): keep its certificate on the non-domain-joined cloud admin server only, create it with a non-exportable private key (`New-SelfSignedCertificate -KeyExportPolicy NonExportable`), restrict key-file ACLs to SYSTEM, Administrators and the operator account, and treat the server as a Tier 0 asset. Rotate the certificate before expiry and remove retired keys promptly. With an interactive sign-in, use an administrator account with the roles of chapter 4.5 only.
- **Clocks and accounts.** Keep NTP time synchronisation healthy on both the Collect host and the cloud admin server (Kerberos, Authenticode timestamps, snapshot age checks and audit timelines all depend on accurate clocks). Rotate the Collect domain user password on your normal schedule and re-run `-Action Schedule -Mode Apply` to update the task credential. Monitor the Windows Task Scheduler Operational log (`Microsoft-Windows-TaskScheduler/Operational`) alongside `Store.MaxSnapshotAgeDays` (set to `2` when Collect runs daily).
- **Folder permissions.** Every run inspects the NTFS ACLs of the package, config, data, backup, log, report, Entra Connect script/credential and key files and warns (with language-neutral `icacls *SID` commands) when non-trusted SIDs hold write access or can read data files. Add trusted administrator SIDs to `Security.AcceptedWriterSids`; set `Security.RequireProtectedFolders = $true` to block Apply runs when package or data paths are exposed.
- **Snapshot and journal protection.** **The snapshot is the only copy of the directory data after the disaster**, and it holds names, addresses, GUIDs and permissions: back it up every day, externalise the backup (off-site, out of reach of the domain: offline or immutable, separate credentials, several generations), restrict its access list (never **Domain Users**), record the `PCMFP1` content fingerprint off-site, and copy its `.sha256` file with it. A snapshot that fails its `.sha256` check is restored from the external backup (chapter 7). Copy the journal (`data\PraCloudMailbox-journal.db`) off-site during operations; optional `.auth` sidecars, journal seals and dual-key AES-256-GCM backup copies (`.pcmenc`) are configured under `Snapshot`, `Journal` and `Storage`.
- **Personal data, retention and removing the tool.** Snapshots, journals, logs and reports contain directory personal data (names, addresses, GUIDs, permissions). Keep backups longer than a plausible dwell time before removing old generations with `-Action Cleanup` (enforces at least 10 generations and 90 days by default). To remove the tool cleanly: unregister the scheduled Collect task, revoke or delete the Entra app registration and its local certificate, archive or securely wipe `data\`, `logs\`, `reports\` and `config\`, then delete the package folder.
- **Package integrity.** The package is authenticated by an owner signature and a SHA256 inventory (chapter 5): obtain it from the official repository, compare the hash of the zip with its `.sha256` file, and never bypass the check.

### Windows Application events and exit codes

Exit codes: `0` = done, `1` = failed (or an object is not ready), `2` = done, next step required.

Windows Application log events are **off by default** (`Logging.WindowsEvents = 'Off'`). Set `Logging.WindowsEvents = 'Auto'` to emit structured events under source `PraCloudMailbox` (no mailbox or user PII lists). Register the source once from an elevated PowerShell window (`[System.Diagnostics.EventLog]::CreateEventSource('PraCloudMailbox', 'Application')`); `-Action Schedule -Mode Apply` registers it automatically when `WindowsEvents` is `Auto`.

| Event ID | Level | Meaning |
|---|---|---|
| `5100` | Information | Apply run started (RunId, Action, Mode, Batch, AccountSid, Version, Overrides count) |
| `5101` | Information | Apply run ended (Status, ExitCode, Success/Error/Pending/Skipped/Warnings counters) |
| `5102` | Error | Apply run failed (ExitCode, FirstErrorSource, counters) |
| `5200` | Warning | Safety override used in an Apply run (Override ID, Origin) |
| `5300` | Warning | Collect detected that the existing snapshot database did not match its `.sha256` before writing |
| `5400` | Error | Collect failed (including pre-bootstrap PowerShell 7.5 refusal when source exists) |

### Outbound network connections

| Destination | Port / protocol | Used by |
|---|---|---|
| `login.microsoftonline.com` | TCP 443 (HTTPS) | Microsoft Graph and Exchange Online sign-in; console Setup reachability probe |
| `graph.microsoft.com` | TCP 443 (HTTPS) | Check, Convert, Recover (users, groups, licences, source of authority) |
| `outlook.office365.com` | TCP 443 (HTTPS) | Exchange Online and Security & Compliance sessions; console Setup reachability probe |
| `Exchange.Server` | TCP 80 (HTTP / Kerberos WinRM) | Collect and Schedule (remote Exchange PowerShell); console Setup Exchange probe |
| `EntraConnect.Server` | TCP 5985 / 5986 (WinRM) | Recover in `Remoting` mode (or custom transport in `Script` mode) |

Set `Console.NetworkProbes = 'Off'` in `config\PraCloudMailbox.config.psd1` to stop the console Setup page from sending startup HTTPS or Exchange probes.

<!-- icon: tag -->
## Appendix D - Versions

MAJOR.MINOR.PATCH: MAJOR for an incompatible change of the configuration, of the databases or of the procedure, MINOR for a feature, PATCH for a fix. See `CHANGELOG.md`. **Supported versions:** only the latest release is supported and receives security updates.

**From 2.4.1 to 2.4.2.** Replace the whole package folder ([chapter 5](#5-installation)) and keep your `config\` file and the `data\`, `logs\` and `reports\` folders. No setting is added or changed.

**From 2.4.0 to 2.4.1.** Replace the whole package folder ([chapter 5](#5-installation)) and keep your `config\` file and the `data\`, `logs\` and `reports\` folders. No setting is added or changed.

**From 2.3.0 to 2.4.0.** Replace the whole package folder ([chapter 5](#5-installation)) and keep your `config\` file and the `data\`, `logs\` and `reports\` folders. Two optional settings are new, `Exo.UseSubprocess` and `Exo.ChildStart`, and no other setting is changed: a configuration without them behaves as in 2.3.0. Because an unknown key is refused, add them to a configuration that other hosts read only after every host runs 2.4.0. Only a cloud admin server under the execution policy `AllSigned` needs `Exo.UseSubprocess = $true`.

**From 2.2.2 to 2.3.0.** Replace the whole package folder ([chapter 5](#5-installation), including the order of the hosts) and keep your `config\` file and the `data\`, `logs\` and `reports\` folders. Two optional settings are new, `Exo.DisableWAM` and `Security.AcceptedModuleFileHashes`, and no other setting is changed: a configuration without them behaves as in 2.2.2. Because an unknown key is refused, add them to a configuration that other hosts read only after every host runs 2.3.0. Snapshots, journals and backups written by 2.2.2 and by older versions are read as before (schema 3 for both, same digests). What you will notice:

- Each cloud run spends a few seconds checking the files of the Microsoft modules before it imports them, and the Exchange Online module is checked before the first sign-in of the run, so that a refused copy stops the run before the Graph sign-in too ([chapter 4.2](#42-cloud-actions-cloud-admin-server)). The Collect host is not concerned.
- The interactive sign-in no longer leaves a Microsoft Graph option changed in your profile. With `Exo.DisableWAM = $true`, the option `DisableLoginByWAM` is set for the sign-in only and put back afterwards; the previous value is kept in `pcm-graphoption-restore.json` of the `.mg` folder of your profile until then, and put back at the next sign-in when the window was closed during the sign-in ([chapter 4.3](#43-app-registration-and-interactive-sign-in)). The console window of a run says where an interactive sign-in waits.
- The commands that a run prints put a batch ID between single quotes when PowerShell would read it as a number, and the CSV files show a control character of a name as a `<0xNN>` placeholder ([chapter 12](#12-reading-the-results)).
- Collect warns, once per shared mailbox, about SendAs holders that come only from inheritance ([chapter 7](#7-collect)), and Recover warns, once per recreated shared mailbox, when the object lacks the X500 address of its cloud mailbox ([chapter 10](#10-recover)). A resource key with an apostrophe is read by identity ([chapter 6.2](#62-unsynchronised-native-resource-lifecycle)).
- The Setup page of the console ends with a read-only **Protection** light ([chapter 7](#protect-the-snapshot)). The SQLite engine is 3.55.0, with System.Data.SQLite 2.0.5.
