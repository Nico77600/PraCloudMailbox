<p align="center">
  <picture>
    <source media="(prefers-color-scheme: dark)" srcset="package/docs/images/readme-banner-dark.png">
    <img alt="PRA Cloud Mailbox: scenario 2 disaster recovery from the cloud, with four actions and one journaled batch; user/shared mail is protected, native-resource bookings require export before Recover" src="package/docs/images/readme-banner-light.png">
  </picture>
</p>

<p align="center">
  <a href="https://nico77600.github.io/PraCloudMailbox/"><b>Website</b></a> &nbsp;&middot;&nbsp;
  <a href="#before-you-start"><b>Before you start</b></a> &nbsp;&middot;&nbsp;
  <a href="#get-started"><b>Get started</b></a> &nbsp;&middot;&nbsp;
  <a href="#special-cases"><b>Special cases</b></a> &nbsp;&middot;&nbsp;
  <a href="#protect-the-snapshot"><b>Protect the snapshot</b></a> &nbsp;&middot;&nbsp;
  <a href="#how-it-works"><b>How it works</b></a> &nbsp;&middot;&nbsp;
  <a href="#convert-and-recover"><b>Convert and Recover</b></a> &nbsp;&middot;&nbsp;
  <a href="#console"><b>Console</b></a> &nbsp;&middot;&nbsp;
  <a href="#reports"><b>Reports</b></a> &nbsp;&middot;&nbsp;
  <a href="#requirements"><b>Requirements</b></a> &nbsp;&middot;&nbsp;
  <a href="package/docs/PraCloudMailbox-UserGuide.md"><b>User guide</b></a> &nbsp;&middot;&nbsp;
  <a href="package/docs/PraCloudMailbox-Guide.md"><b>Administrator guide</b></a>
</p>

<p align="center">
  <a href="https://github.com/Nico77600/PraCloudMailbox/releases/latest"><img alt="Download the latest release" src="https://img.shields.io/github/v/release/Nico77600/PraCloudMailbox?label=Download%20the%20latest%20release&amp;style=for-the-badge"></a>
</p>

<p align="center">
  <a href="https://nico77600.github.io/PraCloudMailbox/#tutorials"><b>Watch the tutorials</b></a>: every step in the console and on the command line, about a minute each.
</p>

> [!TIP]
> **Download the latest release.** Open the [latest release](https://github.com/Nico77600/PraCloudMailbox/releases/latest) and download **`PraCloudMailbox-2.4.2.zip`** and **`PraCloudMailbox-2.4.2.zip.sha256`** under *Assets*. That ZIP is the owner-signed tool, with the HTML guides and bundled SQLite. Do not use the **Source code** archives or the green **Code** button: they are a copy of the repository, not the release package.

> [!CAUTION]
> The on-premises mailbox contents are **not migrated**. User and shared-mailbox cloud data is protected during Recover (eDiscovery case hold and inactive mailbox). New opt-in native resources follow a separate **destructive** lifecycle: no hold, no inactive copy, and cloud-created bookings/messages are **not preserved or merged** — export/reconcile them before Recover.

## Before you start

| You need | Notes |
|---|---|
| **A snapshot taken before the disaster** | A daily **Collect** writes it. After the disaster nothing on-premises can be read, so the snapshot is the only copy of your directory data: [protect it](#protect-the-snapshot). |
| **PowerShell 7.6 LTS** (`pwsh.exe`) | `winget install Microsoft.PowerShell`. Windows PowerShell 5.1 and PowerShell 7.5 are refused. |
| **Two computers, two jobs** | A **domain-joined Collect host** that reaches an Exchange server, and a separate **non-domain-joined cloud admin server** that reaches Microsoft 365. The cloud admin server is any Windows machine of yours that does not depend on the lost domain, not a server hosted in the cloud. A rehearsal can use one computer. |
| **The two cloud modules, for PowerShell 7** | `Microsoft.Graph.Authentication` 2.41.1+ and `ExchangeOnlineManagement` 3.10.1+ on the cloud admin server. Commands in step 2 below. Nothing to install on the Collect host. |
| **A way to sign in to Microsoft 365** | An app registration with a certificate, or an administrator who signs in (interactive sign-in). |
| **Your rights** | No Domain Admin, no Global Administrator: see *Minimum permissions* under [Requirements](#requirements). |
| **A licence group and the holds** | A licence group with an Exchange Online plan, free units for the shared mailboxes, an eDiscovery case hold policy and a retention policy for the inactive shared mailboxes. |
| **The release ZIP, unblocked** | Windows blocks downloaded files: unblock the whole folder (step 1). |
| **A safe place for the backups** | A location that survives the loss of the domain, for the snapshot, its `.sha256` file and the journal. |

## Get started

The **console** is the normal way to use the tool. Set it up once (**1 to 4**), then follow its pages: one path for everyone, split between the two computers. The console detects the job of the computer it runs on (**Collect**, **Cloud actions**, or **Everything**). **Always try one mailbox first.** The [user guide](package/docs/PraCloudMailbox-UserGuide.md) shows each step with a picture, in the console and on the command line.

```powershell
# 1 · Download PraCloudMailbox-2.4.2.zip and .sha256 from the latest release (under Assets, not Source code), verify and extract to C:\PRA\PraCloudMailbox
(Get-FileHash .\PraCloudMailbox-2.4.2.zip -Algorithm SHA256).Hash
Get-Content .\PraCloudMailbox-2.4.2.zip.sha256
Get-ChildItem C:\PRA\PraCloudMailbox -Recurse -File -Force | Unblock-File
Get-AuthenticodeSignature C:\PRA\PraCloudMailbox\module\Test-PackageIntegrity.ps1 | Format-List Status, SignerCertificate
gh attestation verify PraCloudMailbox-2.4.2.zip --repo Nico77600/PraCloudMailbox

# 2 · On the cloud admin server (PowerShell 7.6 as administrator): install the two cloud modules
Install-Module Microsoft.Graph.Authentication -MinimumVersion 2.41.1 -Scope AllUsers -Force
Install-Module ExchangeOnlineManagement -MinimumVersion 3.10.1 -Scope AllUsers -Force

# 3 · Fill in the settings (Exchange.Server, tenant, app certificate or interactive sign-in, licences, holds, Entra Connect) and copy the same file to both computers
notepad C:\PRA\PraCloudMailbox\config\PraCloudMailbox.config.psd1

# 4 · Open the console (start it as administrator on the Collect host, to schedule the daily Collect from its Collect page)
pwsh -STA -File C:\PRA\PraCloudMailbox\Invoke-PraCloudMailbox.ps1 -Gui
```

The `Install-Module` commands use `-Force`, so they also update or reinstall a module that is already installed. If an older version still conflicts, close every PowerShell window, open a new one (as administrator for `-Scope AllUsers`), run `Uninstall-Module <ModuleName> -AllVersions -Force`, then run the `Install-Module` command again.

The server cannot check the certificate of the publisher, or a console window stays open alone? See [Special cases](#special-cases).

**In the console**, five pages, from left to right:

1. **Setup**: one light per prerequisite, and what this computer can run. A red light says what is missing. The last light, **Protection**, only shows the optional protections of the configuration; it never changes anything.
2. **Task**: choose **Collect a snapshot** (Collect host), **Move mailboxes to Exchange Online** (A), **Roll back a conversion** (B) or **Check**. Start with **One mailbox (try one first)**: one mailbox first, always.
3. **Verify**: **Preview** (nothing is changed), type the confirmation word (`CONVERT`, `RECOVER` or `COLLECT`), then the red button.
4. **Run**: the steps, their waits and their warnings. **Stop after the current object** ends a run cleanly.
5. **Next steps**: the result, the reports, the **batch ID** to write down, and the exact next command.

<details>
<summary><b>What you see</b> · the Setup page of the console: one light per prerequisite and what this computer can run (Collect, Cloud actions, or Everything)</summary>
<br>
<picture>
  <source media="(prefers-color-scheme: dark)" srcset="package/docs/images/console-setup-dark.png">
  <img alt="The Setup page of the console: PowerShell, cloud modules, Microsoft 365, sign-in, snapshot, journal, Exchange and protection lights, all green or grey" src="package/docs/images/console-setup-light.png">
</picture>
</details>

<details>
<summary><b>Command line</b> · the same path without the console (scripts, scheduled tasks)</summary>

```powershell
cd C:\PRA\PraCloudMailbox
# On the Collect host (PowerShell 7.6 as administrator): schedule the daily Collect, then copy the snapshot + .sha256 off-site and to the cloud admin server
.\Invoke-PraCloudMailbox.ps1 -Action Schedule                  # Preview: checks, registers nothing
.\Invoke-PraCloudMailbox.ps1 -Action Schedule -Mode Apply      # asks for the domain account and registers the daily task

# On the cloud admin server. A · Move: Check (read-only), then ONE mailbox first (Preview, then Apply), then a wave or everyone
.\Invoke-PraCloudMailbox.ps1 -Action Check
.\Invoke-PraCloudMailbox.ps1 -Action Convert -Identity adele.vance@contoso.com
.\Invoke-PraCloudMailbox.ps1 -Action Convert -Identity adele.vance@contoso.com -Mode Apply
.\Invoke-PraCloudMailbox.ps1 -Action Convert -Group 'PRA-Wave1'                # preview
.\Invoke-PraCloudMailbox.ps1 -Action Convert -Group 'PRA-Wave1' -Mode Apply    # journaled conversion

# Follow the batch (note the batch ID printed by Apply)
.\Invoke-PraCloudMailbox.ps1 -Action Check -Batch <ID> -Expect Provisioned -Once

# B · Go back, once AD, Exchange and Entra Connect are rebuilt: Preview, then Apply with the Convert batch ID, then follow the rollback
.\Invoke-PraCloudMailbox.ps1 -Action Recover -Batch <ID>
.\Invoke-PraCloudMailbox.ps1 -Action Recover -Batch <ID> -Mode Apply
.\Invoke-PraCloudMailbox.ps1 -Action Check -Batch <ID> -Expect Retained -Once
```

Without `-Mode Apply` the tool only reads. Every Apply prints the batch ID and the exact next command. Copy that command as it is printed: it puts the batch ID between single quotes when PowerShell would read it as a number (`96829e48`, `00123456`).
</details>

## Special cases

| Situation | What you see | What to do |
|---|---|---|
| **The server cannot check the certificate of the publisher**: no Internet, no root certificate or no revocation list, as on a server rebuilt after a disaster | PowerShell refuses the script, or a PowerShell window stays open on its own (an orphan window) while the console waits | Open the console with **`pwsh -ExecutionPolicy Bypass -STA -File C:\PRA\PraCloudMailbox\Invoke-PraCloudMailbox.ps1 -Gui`**. Bypass applies to this window and to the windows it opens, nothing else. The tool still checks its own signature and every file at each start, and refuses a changed file. |
| The execution policy is set by **Group Policy** | `-ExecutionPolicy Bypass` changes nothing | Trust the publisher on the server, or ask for an exception: [administrator guide, chapter 5](package/docs/PraCloudMailbox-Guide.md#execution-policy-publisher-trust-and-application-control). |
| **AllSigned**, with Internet | PowerShell asks whether to run software from this publisher | Add the publisher to the Trusted Publishers once, after checking the thumbprint ([SECURITY.md](SECURITY.md)). On the **Collect host** do it before you register the daily task: a scheduled task cannot answer that question. Exchange Online under AllSigned (certificate sign-in only): set `Exo.UseSubprocess = $true` on the cloud admin server, so that the Exchange Online part runs in a child process started with `-ExecutionPolicy Bypass` for itself only ([administrator guide, chapter 5](package/docs/PraCloudMailbox-Guide.md#execution-policy-publisher-trust-and-application-control)). |
| Files **still blocked** | *cannot be loaded*, or a security warning for each file | Unblock the whole folder again (step 1). |
| An orange line *Package integrity: the certificate chain of the publisher cannot be built* | The tool starts anyway | Normal on an isolated server: the signature itself is valid. Installing the root certificate removes the line. |
| The **sign-in window** does not appear (interactive sign-in) | A run waits at the Microsoft sign-in | Look in the taskbar for the window *PRA Cloud Mailbox - cloud sign-in*: the sign-in may be behind it. Or set `Exo.DisableWAM = $true` for a browser sign-in. |
| `… is not validly signed by Microsoft` | The run stops before any sign-in | The error names the folder of the module copy that PowerShell finds first. Delete a copy that you did not install, or install the module again ([administrator guide, appendix A](package/docs/PraCloudMailbox-Guide.md#appendix-a---troubleshooting)). |
| **Two computers**: the Collect host does not reach Microsoft 365, the cloud admin server does not reach Exchange | The Setup page says **Collect** or **Cloud actions** | Normal: run each part on its computer and copy the snapshot with its `.sha256` file. |
| **No one at the keyboard** (scheduled task) | No prompt can be answered | The daily Collect is unattended by design. For the cloud actions use the certificate sign-in and `-Force`: [administrator guide, chapter 4.3](package/docs/PraCloudMailbox-Guide.md#43-app-registration-and-interactive-sign-in). |

## Protect the snapshot

> [!CAUTION]
> **After the disaster, the snapshot is the only copy of your directory data.** Active Directory, Exchange and Entra Connect are lost. If the snapshot is lost or changed, the tool has nothing to work from.
>
> - **Back it up every day and externalise the backup**: off-site, out of reach of the domain that can be compromised (offline, immutable, or separate credentials), in several generations.
> - **Protect access to the file and to its backups.** They hold names, addresses, GUIDs and permissions: a restricted access list, no share open to *Domain Users*.
> - **Copy the `.sha256` file with the snapshot** (and record the `PCMFP1` content fingerprint off-site for `-ExpectedFingerprint`). Check, Convert and Recover verify the file against it. If it says the file **changed**, restore it from the external backup. `-AcceptUnverifiedSnapshot` is only for when you know why. Without a `.sha256` file a Preview and a Check only warn, and a Convert or a Recover in Apply mode stops (`-AcceptUnverifiedSnapshot` accepts it).
> - **Back up the journal too, during the operations.** `data\PraCloudMailbox-journal.db` is written by Convert and Recover themselves, so the hash does not cover it. It is the only input of the rollback.

## Why

In a hybrid organisation, a mailbox hosted on-premises is only a *mail user* for Exchange Online. When **Active Directory, Exchange and Entra Connect** are lost at the same time — ransomware, loss of the site — the users can still sign in to Microsoft 365 and Teams still works, but nobody has a mailbox any more, and nothing can be written in AD to fix it. *PRA* stands for *Plan de Reprise d'Activité*, the disaster recovery plan; this is its **scenario 2** (scenario 1, Exchange servers lost with AD alive, is [PRA Remote Mailbox](https://github.com/Nico77600/PraRemoteMailbox)). The two tools can be installed on the same computer and loaded in the same PowerShell session.

Done by hand, giving each user a cloud mailbox means changing the source of authority of every identity, licensing it in the right order, recreating the shared mailboxes with their permissions — which can no longer be read on-premises — and, months later, undoing all of it **without deleting the mails received in the cloud**. This tool collects what it needs before the disaster, then does the conversion and the rollback in the order proven against a real tenant, verified at each step and journaled.

**Author:** Nicolas Fabert · **Version:** 2.4.2, 2027-01-02 ([changelog](CHANGELOG.md)).

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="package/docs/images/readme-principles-dark.png">
  <img alt="Design principles: collected before the disaster, preview first, journaled recovery, user/shared mail protected; unprotected native-resource bookings are not preserved" src="package/docs/images/readme-principles-light.png">
</picture>

## How it works

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="package/docs/images/readme-how-it-works-dark.png">
  <img alt="One configuration and one entry script: Exchange snapshot, cloud operations, journal and reports; four actions: Collect, Check, Convert, Recover" src="package/docs/images/readme-how-it-works-light.png">
</picture>

- **Two separated hosts.** `Collect` runs every day in PowerShell 7.6 on a **dedicated domain-joined server** that reaches an Exchange server (`Exchange.Server`, Kerberos) and writes one SQLite snapshot with its `.sha256` file and deterministic content fingerprint (`PCMFP1`). `Check`, `Convert` and `Recover` run in PowerShell 7.6 on a **separate non-domain-joined cloud admin server** from the copied snapshot: the console detects each host's role (`Collect` vs `Cloud actions`) automatically.
- **Same identity, Teams storage promoted.** `Convert` moves the source of authority of each identity to the cloud and gives it an Exchange plan: the **Teams storage of the user becomes their mailbox**, with their chats. Shared mailboxes are converted in waves, one temporary licence unit each (`Licensing.Shared.Parallel`, 100 by default, never using the `Licensing.Shared.KeepFree` units), given back after each wave.
- **Which objects, at run time.** Everything, or one mailbox (`-Identity`), a list (`-CsvPath`), an OU (`-SearchBase`) or a group (`-Group`, read from the snapshot first, then from Microsoft Entra ID), narrowed by `-Scope` and `-MaxObjects`. A member that is not a mailbox is skipped, and the run says why.
- **Preview by default, one batch ID.** Without `-Mode Apply` nothing is changed. Apply asks one confirmation, journals the original state of every object, and prints the batch ID with the exact next command, also after a failure.
- **Follow the batch.** `Check -Batch <ID> -Expect Provisioned|Deprovisioned|Retained [-Once]` reads the objects of a batch and tells whether they are in the state they should be in. It follows **every** object of the batch, also the ones that Convert never started, and never says "provisioned" while the batch is not Complete. One **global report** follows the batch from end to end: every object and every step of its journey, with no limit, in one page and in two CSV files.
- **Back without losing a mail.** `Recover -Batch <ID>` gives the identities back to AD in waves (one scheduler pause and one synchronisation per wave, not per object); the users' cloud data stays under an **eDiscovery case hold** (several policies in the same case once 1,000 mailboxes is reached), the cloud shared mailboxes become **inactive mailboxes**, and every licence is put back exactly as it was.
- **Checked modules, a few seconds per run.** Before the first cloud call, the tool checks that every file of the Microsoft Graph (`Microsoft.Graph.Authentication`) and Exchange Online modules carries a valid Microsoft signature, and imports the checked copy by its full path, so a copy of the same name that sits earlier in the module path never runs. A refusal names the folder and the commands to fix it ([administrator guide, chapter 4.2](package/docs/PraCloudMailbox-Guide.md#42-cloud-actions-cloud-admin-server)).
- **What is not recreated.** Convert and Recover work on mailboxes: users, shared mailboxes and, if you turn it on, native rooms and equipment. **Contacts, distribution groups, mail-enabled security groups, dynamic distribution groups and Microsoft 365 groups are not recreated.** Collect can keep contacts, distribution groups and dynamic distribution groups in the snapshot, for reference only; Microsoft 365 groups are not collected. **Calendar settings are restored only for the native rooms and equipment** of the opt-in `CloudResource` mode.

## Convert and Recover

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="package/docs/images/readme-flows-dark.png">
  <img alt="Users, Convert: GUID cleared, cloud authority, Exchange plan, cloud mailbox. Users, Recover: AD authority, plan removed, on-premises, case hold. Shared mailboxes, Convert: temporary licence, SharedMailbox, tag, permissions. Shared mailboxes, Recover: case hold, identity deleted, inactive mailbox, new object" src="package/docs/images/readme-flows-light.png">
</picture>

| Object | Convert | Recover |
|---|---|---|
| User | Cloud authority, Exchange plan, Teams storage promoted on the same identity | AD authority and original licences restored; cloud data under a case hold |
| Shared mailbox | Temporary licence per parallel object, SharedMailbox type, collected permissions | Held cloud mailbox becomes inactive; Entra Connect recreates the on-premises identity |
| Native room/equipment (opt-in) | New cloud-only resource, required RoomLists, booking settings; no contents or general ACLs imported | Owned resource deleted without hold; routing contact to the restored on-premises mailbox |

The states of user/shared mailboxes through the cycle:

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="package/docs/images/readme-states-dark.png">
  <img alt="User: mailbox on-premises, then cloud mailbox (the Teams storage), then on-premises again with the cloud mailbox under the case hold. Shared: on-premises, then cloud shared mailbox, then on-premises again with the cloud mailbox inactive under the hold, then retention" src="package/docs/images/readme-states-light.png">
</picture>

### Native rooms and equipment

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="package/docs/images/readme-resources-dark.png">
  <img alt="Native resource continuity: collect metadata and room lists, create real cloud resources, export/reconcile cloud bookings, then recover through owned routing contacts without hold or content merge" src="package/docs/images/readme-resources-light.png">
</picture>

New in 2.0.0, and off by default. For rooms/equipment excluded from Entra synchronisation, enable `Scope.ResourceMode = 'CloudResource'` and `Scope.ConvertRooms = $true`, then run a **new Collect**. Convert creates actual RoomMailbox/EquipmentMailbox resources with disabled sign-in and verified booking/delivery controls. Standard resources up to 50 GB require no mailbox licence; unfinished resources remain hidden with booking disabled.

Recover requires **both** verified on-premises routing (`Resources.OnPremisesReady`) and explicit loss acknowledgement (`Resources.AllowUnprotectedDeletion`); both ship as `$false`. Ownership, collisions, unexpected licences or holds block the operation. No purge, proxy removal or automatic second deletion; old protected journals keep their original contract, and RoomLists are retained.

Cloud actions require a **fresh, unconnected PowerShell process** so SDK retries cannot silently repeat an unprotected deletion. Setup, recovery and transport details: [administrator guide §6.2](package/docs/PraCloudMailbox-Guide.md#62-unsynchronised-native-resource-lifecycle). Test the whole cycle in your tenant before production.

### Shared mailbox permissions

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="package/docs/images/readme-permissions-dark.png">
  <img alt="Shared mailbox permissions: collected from Exchange before the disaster, groups expanded to users, saved in SQLite, granted and verified in Exchange Online; FullAccess with AutoMapping, SendAs and SendOnBehalf" src="package/docs/images/readme-permissions-light.png">
</picture>

Unlike scenario 1, Active Directory is also unavailable during the disaster: permissions must be **collected beforehand** from Exchange. The snapshot keeps FullAccess with AutoMapping, SendAs and SendOnBehalf, with group trustees expanded to users. Convert grants and reads back the collected permissions in Exchange Online; see the [administrator guide, chapter 9](package/docs/PraCloudMailbox-Guide.md#9-convert). General mailbox and calendar-folder ACLs are **not imported for native resources**.

## Console

Open the console with `pwsh -STA -File .\Invoke-PraCloudMailbox.ps1 -Gui` (PowerShell 7.6 LTS, Fluent theme, light or dark). Five pages guide the operator, who always **sees a preview before a change** and confirms by typing the action word. On a domain-joined Collect host it enables **Collect** and **Schedule** without requiring cloud modules; on a cloud admin server it enables **Check**, **Convert** and **Recover** without requiring Exchange reachability:

<table>
  <tr>
    <td width="50%" valign="top"><a href="package/docs/images/console-setup-light.png"><picture><source media="(prefers-color-scheme: dark)" srcset="package/docs/images/console-setup-dark.png"><img alt="The Setup page of the console: PowerShell, cloud modules, Microsoft 365, sign-in, snapshot, journal and Exchange lights, all green" src="package/docs/images/console-setup-light.png"></picture></a><br><sub><b>Setup</b> &middot; the lights: modules, Microsoft 365, sign-in, snapshot verified, journal</sub></td>
    <td width="50%" valign="top"><a href="package/docs/images/console-task-convert-group-light.png"><picture><source media="(prefers-color-scheme: dark)" srcset="package/docs/images/console-task-convert-group-dark.png"><img alt="The Task page of the console: Convert, a group chosen, found in the snapshot with its members and skipped members" src="package/docs/images/console-task-convert-group-light.png"></picture></a><br><sub><b>Task</b> &middot; four actions, then which objects: one mailbox, everything, an OU, a group, a CSV file</sub></td>
  </tr>
  <tr>
    <td width="50%" valign="top"><a href="package/docs/images/console-verify-preview-light.png"><picture><source media="(prefers-color-scheme: dark)" srcset="package/docs/images/console-verify-preview-dark.png"><img alt="The Verify page of the console: the preview of a Convert, the plan, the objects and the word to type" src="package/docs/images/console-verify-preview-light.png"></picture></a><br><sub><b>Verify</b> &middot; the mandatory preview, then the typed confirmation</sub></td>
    <td width="50%" valign="top"><a href="package/docs/images/console-next-light.png"><picture><source media="(prefers-color-scheme: dark)" srcset="package/docs/images/console-next-dark.png"><img alt="The Next steps page of the console: the batch ID, the reports and the command to roll the batch back" src="package/docs/images/console-next-light.png"></picture></a><br><sub><b>Next steps</b> &middot; the batch ID, the reports, the exact command</sub></td>
  </tr>
</table>

The settings changed in the console apply **to that run only**; the configuration file is never written. An interactive sign-in is available besides the certificate. The Setup page also shows a read-only **Protection** light for the optional protections of the configuration. The [user guide](package/docs/PraCloudMailbox-UserGuide.md#8-picture-dictionary) shows every page.

## Reports

<table>
  <tr>
    <td width="50%" valign="top"><a href="package/docs/images/cli-convert-light.png"><picture><source media="(prefers-color-scheme: dark)" srcset="package/docs/images/cli-convert-dark.png"><img alt="Convert -Mode Apply in the console: readiness, plan, users then shared mailboxes, and the summary card with the batch ID and the next command" src="package/docs/images/cli-convert-light.png"></picture></a><br><sub><b>Convert</b> &middot; readiness, plan, users then shared mailboxes; the summary card has the batch ID and the next command</sub></td>
    <td width="50%" valign="top"><a href="package/docs/images/cli-follow-light.png"><picture><source media="(prefers-color-scheme: dark)" srcset="package/docs/images/cli-follow-dark.png"><img alt="Check -Batch -Expect Provisioned -Once in the console: every object of the batch is provisioned" src="package/docs/images/cli-follow-light.png"></picture></a><br><sub><b>Follow a batch</b> &middot; read-only: is every object in the state the batch should give?</sub></td>
  </tr>
  <tr>
    <td width="50%" valign="top"><a href="package/docs/images/cli-recover-light.png"><picture><source media="(prefers-color-scheme: dark)" srcset="package/docs/images/cli-recover-dark.png"><img alt="Recover -Mode Apply in the console: users back on-premises under the case hold, shared mailboxes inactive and recreated by Entra Connect" src="package/docs/images/cli-recover-light.png"></picture></a><br><sub><b>Recover</b> &middot; users back on-premises under the case hold, shared mailboxes inactive and recreated by Entra Connect</sub></td>
    <td width="50%" valign="top"><a href="package/docs/images/report-global-light.png"><picture><source media="(prefers-color-scheme: dark)" srcset="package/docs/images/report-global-dark.png"><img alt="The global report of a batch: every run, then each object from end to end" src="package/docs/images/report-global-light.png"></picture></a><br><sub><b>Global report</b> &middot; one page for the whole batch: every run, every object end to end</sub></td>
  </tr>
</table>

Every run also writes a log, a PowerShell transcript, a CSV and an HTML report; Convert and Recover write the journal of the batch. Exit codes: 0 = done, 1 = failed (or an object is not ready), 2 = done, next step required.

## Requirements

| Item | Requirement |
|---|---|
| Scenario | Hybrid Exchange organisation synchronised by **Entra Connect**. After the disaster: AD restored from a backup (same objectGUID), Exchange, and Entra Connect **2.5.76.0** or later |
| PowerShell | **PowerShell 7.6 LTS** (`pwsh.exe`) for every action, Collect included, and for the console. Windows PowerShell 5.1 and PowerShell 7.5 or earlier are refused before any code runs |
| Collect host | A dedicated domain-joined computer with PowerShell 7.6 that reaches an Exchange server (`Exchange.Server`, remote Exchange PowerShell with Kerberos) and a domain user in *View-Only Organization Management*. Nothing else to install (SQLite 3.55.0 is bundled) |
| Cloud admin server | A separate non-domain-joined server that does not depend on the on-premises AD, PowerShell 7.6, `Microsoft.Graph.Authentication` 2.41.1+ and `ExchangeOnlineManagement` 3.10.1+ |
| Licences and holds | A licence group with an Exchange Online plan (or the Kiosk plan of the Teams licence, or direct licences), free units for the shared mailboxes (one per mailbox of a wave), an eDiscovery case hold policy, a retention policy for the inactive shared mailboxes |
| Console | Windows 10/11 or Windows Server 2016+, PowerShell 7.6 (Fluent theme). Windows Terminal for emoji and colours in the command line |

### Minimum permissions

Derived from the code, not from habit: no Domain Admin, no Global Administrator. The complete matrix by action and sign-in mode is in the [administrator guide, chapter 4.5](package/docs/PraCloudMailbox-Guide.md#45-minimum-permissions).

| Where | Minimum |
|---|---|
| Exchange on-premises (Collect) | Domain user in **View-Only Organization Management** (remote Exchange PowerShell via Kerberos) + default AD read via ADSI; no RSAT and no Exchange tools required |
| Microsoft Graph (application or delegated) | `User.ReadWrite.All`, `User-OnPremisesSyncBehavior.ReadWrite.All`, `LicenseAssignment.ReadWrite.All`, `Organization.Read.All`; in Group mode also `GroupMember.ReadWrite.All` (and `Group-OnPremisesSyncBehavior.ReadWrite.All` if the licence group is AD-synced); `GroupMember.Read.All` when reading `-Group` without Group write |
| Exchange Online | `Exchange.ManageAsApp` + **Exchange Administrator** (certificate sign-in), or **Exchange Administrator** (interactive sign-in) |
| Microsoft Purview (Recover / `Check -Expect Retained`) | **eDiscovery Manager** role group (for the case hold policy) |
| Entra Connect (Recover) | `ADSyncAdmins` via WinRM in `Remoting` mode, custom bridge in `Script` mode, or none in `Manual` mode |

## Quick start

The full path, with the commands, is in [Get started](#get-started). In short:

1. **Verify and extract** the release ZIP on the Collect host and on the cloud admin server, and unblock every file.
2. **Install** `Microsoft.Graph.Authentication` and `ExchangeOnlineManagement` on the cloud admin server.
3. **Fill in** `config\PraCloudMailbox.config.psd1` and copy the same file to both computers.
4. **Open the console** (`pwsh -STA -File .\Invoke-PraCloudMailbox.ps1 -Gui`), check the **Setup** lights, schedule the daily **Collect**, and [protect the snapshot](#protect-the-snapshot).
5. **Move one mailbox first**: Preview, then Apply, and write down the batch ID. **Go back** with Recover and that batch ID once AD, Exchange and Entra Connect are rebuilt ([Convert and Recover](#convert-and-recover)).

## Upgrading

- **From 2.4.1:** replace the whole package folder with 2.4.2; keep your `config\` file and `data\`, `logs\` and `reports\` folders unchanged. No setting is added or changed.
- **From 2.4.0:** replace the whole package folder with 2.4.2; keep your `config\` file and `data\`, `logs\` and `reports\` folders unchanged. No setting is added or changed.
- **From 2.3.0:** replace the whole package folder with 2.4.2; keep your `config\` file and `data\`, `logs\` and `reports\` folders unchanged. Nothing is imposed: the two settings of 2.4.0, `Exo.UseSubprocess` and `Exo.ChildStart`, are optional, and a configuration without them behaves as in 2.3.0. Only a cloud admin server under the `AllSigned` execution policy needs `Exo.UseSubprocess = $true`.
- **From 2.2.2:** replace the whole package folder with 2.4.2; keep your `config\` file and `data\`, `logs\` and `reports\` folders unchanged. Snapshots, journals and backups of 2.2.2 and of older versions are read as before, and nothing is imposed: the settings of 2.3.0, `Exo.DisableWAM` and `Security.AcceptedModuleFileHashes`, and those of 2.4.0, `Exo.UseSubprocess` and `Exo.ChildStart`, are optional, and a configuration without them behaves as in 2.2.2. Each run now spends a few seconds checking the Microsoft modules before it imports them. Add the new keys to a configuration shared with other hosts only after every host runs 2.4.0: an older version refuses a key it does not know.
- **From 2.2.0 or 2.2.1:** replace the whole package folder with 2.4.2, keep the same folders, and read the note of 2.2.2 below.
- **Built-in accounts (2.2.2):** `Collect.ExcludeBuiltInBySid` is now on by default: a new snapshot no longer contains the built-in privileged trustees (Administrator, Domain Admins and the like, recognised by SID in any Windows language). Snapshots written earlier are read unchanged; set the key to `$false` to keep them. A configuration copied from 2.2.1 still says `ExcludeBuiltInBySid = $false`: set it to `$true`.
- **From 2.1.1:** upgrade the **cloud admin server first**, then the Collect host. Upgrade PowerShell to **7.6 LTS** on every host and re-register the scheduled Collect task (`-Action Schedule -Mode Apply`) if it still points to a 7.5 `pwsh.exe`. Existing schema 3 snapshots and journals stay compatible; add new 2.2.x configuration keys only after every host runs 2.2.x.
- **From 1.x:** recreate the scheduled task of Collect with `pwsh.exe` 7.6 (not `powershell.exe`), set `Exchange.Server` and remove `Exchange.ConnectionMode`. Snapshots written before 2.0.0 have no `.sha256` file, so Convert or Recover in Apply mode stops until you run a Collect (or add `-AcceptUnverifiedSnapshot`).
- Replace the whole package folder, `lib` included, with the new one; move your `config\` file and `data\`, `logs\` and `reports\` folders over.

## Documentation

| Guide | Content |
|---|---|
| **[User guide](package/docs/PraCloudMailbox-UserGuide.md)** | For the people who run the tool, in plain English: the two scenarios, before you start, the one-time setup, **protect the snapshot**, **move** (one mailbox first, then a group, an OU, a list, everything, in waves), **go back** (a whole batch or a wave, resume), **check and read the report**, what to do when something goes wrong, a picture dictionary of every console page, a glossary. Every task is shown in the console and on the command line. |
| **[Administrator guide](package/docs/PraCloudMailbox-Guide.md)** | Everything else: the scenario and the states of a mailbox, the app registration, the **minimum permissions** of each action, the case hold and the retention policy, the configuration in detail, the package integrity, each action step by step, the Check codes, the reports, the architecture, the databases, the tests and troubleshooting. |

Both guides also exist as a single HTML file with a light and a dark theme (`package/docs/PraCloudMailbox-UserGuide.html`, `package/docs/PraCloudMailbox-Guide.html`): download them and open them locally, or use the copies in the release zip. `tools\Build-Documentation.ps1`, `tools\New-DocumentationImages.ps1` and `tools\New-ReadmeImages.ps1` rebuild the guides and the pictures.

## Tests

```powershell
# PowerShell 7.6 (pwsh), like the tool; Pester 5+ and PSScriptAnalyzer 1.25.0 installed
pwsh -NoProfile -File .\tests\Invoke-TestGate.ps1               # PowerShell 7.6: everything, Collect, Convert and Recover end to end
```

The end-to-end tests run the real Convert and Recover code against an in-memory tenant that reproduces the behaviour of Exchange Online and Entra ID that the tool relies on (Teams storage promoted, a hold that blocks the switch back, inactive mailbox when a held identity is deleted, deleted object restored by Entra Connect unless purged...), with faults to inject: order of the steps, resume, refusals, waves, stops and resumes, partial failures and the rollback of every state; the console is tested with a synthetic engine and with a real run in a child PowerShell, and the documentation tests keep the guides honest against the code. The tool was also validated on Exchange Server SE servers with Entra Connect and a Microsoft 365 E5 tenant: licence groups (cloud and synchronised), Kiosk and direct licences, shared mailboxes, waves, Entra Connect remoting (administrator guide, appendix B).

## Security and support

- **Supported version.** Only the latest release receives fixes. A fix is a new version that replaces the package folder; watch the releases and the security advisories of this repository to be told. No support period is promised: this is a personal project, provided AS-IS.
- **Verify what you download.** Every PowerShell file and the manifest in the ZIP carry the owner's timestamped Authenticode signature, and every stable file must match the signed SHA-256 inventory; the tool refuses to start from a tampered package with no bypass. Published release ZIPs are attested (SLSA provenance) and accompanied by a `.sha256` file and an SPDX bill of materials (`.spdx.json` and `-dependencies.md`). Release attestations prove ZIP provenance, not the safety of an operation. Verification commands and the signing thumbprint are in [SECURITY.md](SECURITY.md).
- **Report a vulnerability** privately through the Security tab of this repository as described in [SECURITY.md](SECURITY.md); contribution and publication rules are in [AGENTS.md](AGENTS.md).
- **Your data.** The organisation that runs the tool is the controller of the directory snapshots, journals and reports it stores. Keep them protected and delete them once the rollback is verified: [administrator guide, appendix C](package/docs/PraCloudMailbox-Guide.md#appendix-c---security-and-data).

## License

[MIT](LICENSE). Third-party components: [THIRD-PARTY-NOTICES.md](package/THIRD-PARTY-NOTICES.md) (System.Data.SQLite, public domain).

## Disclaimer

This Script is a Personal project.
It's provided "AS-IS". It's not an official Microsoft product so no support can be expected from Microsoft.

As any scripts you must read carefully the documentation and test it first in a Test environment before any run in Production.

The tool changes production objects in Entra ID and Exchange Online: run the preview, review the plan, keep the journal and test the whole cycle in a lab before using it in a real disaster.
