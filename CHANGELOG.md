# Changelog

## 2.4.2 - 2027-01-02

### Fixed

- **Singular and plural.** "1 mailbox are now in Exchange Online" and the sentences like it now read correctly in the console, on the command line and in the reports.
- **A file held for a moment by another program.** When an antivirus still holds a snapshot hash file or a protected backup copy that was just written, the tool tries again for up to ten seconds before it warns, and the warning says what to do.
- **Buttons of the console.** The main buttons keep the brand colour and a readable text under the mouse and when pressed.

## 2.4.1 - 2026-12-14

Minor bug fixes.

## 2.4.0 - 2026-12-12

Highlights, in plain words:

### Added

- **Exchange Online under the `AllSigned` execution policy.** `Exo.UseSubprocess` (default `$false`) runs every Exchange Online and Security & Compliance command of a run in one child PowerShell 7 process, and `Exo.ChildStart` (`Auto`, `Stdin` or `File`, default `Auto`) says how that child starts. Under `AllSigned`, `Auto` starts it with `-ExecutionPolicy Bypass` for that process only, after the tool has checked the Microsoft signature of every file of the module and noted its hash; the child checks the files again just before it imports the module. The script, the request and the token go through standard input, no script file is written, and the child answers with plain data. Under `AllSigned` the child supports the certificate sign-in; the interactive sign-in is not supported there and `Cloud.SignIn = Interactive` with `Exo.UseSubprocess = $true` is refused when the configuration is read, with the Next steps. Microsoft Graph stays in the process of the run.
- **A clear refusal.** A policy set by Group Policy cannot be overridden by a child process: the run stops before anything is sent to Exchange Online, with a message and Next steps that say so. A refusal by the policy at an in-process sign-in names `Exo.UseSubprocess` as the next step.

### Changed

- **Documents.** The guides no longer say that Exchange Online cannot be reached under `AllSigned`; they explain `Exo.UseSubprocess` and `Exo.ChildStart`.
- **Upgrading from 2.3.0.** Replace the package folder; both new settings are optional and a configuration without them behaves as in 2.3.0. Add them to a shared configuration only after every host runs 2.4.0.

## 2.3.0 - 2026-12-11

Highlights, in plain words:

### Fixed

- **Batch IDs in printed commands.** A batch ID that PowerShell would read as a number (`96829e48`, `00123456`) is now quoted in every command that a run prints or the console shows, so the command works when copied.
- **Control characters in CSV files.** A control character or a bidirectional mark in a name is written as a visible `<0xNN>` placeholder, as in the console and the log; a text that starts like a formula keeps its guard.
- **Resource keys with an apostrophe.** The address or alias of a native room or equipment that holds an apostrophe is read through its identity instead of a filter that Exchange Online refuses. When several recipients match, that resource stops with a message that names the key.
- **The Microsoft Graph sign-in option.** The interactive sign-in no longer changes a Microsoft Graph option of your profile for good. With `Exo.DisableWAM = $true` the option is set for the sign-in only and put back, also when a window was closed during the sign-in.

### Changed

- **The Microsoft modules are checked before they are imported.** Before the first cloud call, the tool checks the Microsoft signature of every file of the Graph (Authentication) and Exchange Online modules and imports the checked copy by its full path, so a copy of the same name that sits earlier in the module path never runs. The one unsigned Graph file is accepted only when its SHA-256 is pinned or listed in your configuration. A refusal names the folder and the commands to fix it. It takes a few seconds per run.
- **The domain of a snapshot.** When two records hold different halves of a domain identity, the warning now says that they cannot be compared.
- **Documents.** The README and the guides are reorganised: the console first, a *Before you start* table, a *Special cases* table, a chapter on execution policy, publisher trust and application control, and a troubleshooting that follows the moments of a run. PowerShell 7.6 LTS is named as the supported line.
- **SQLite.** The bundled engine is SQLite 3.55.0 with System.Data.SQLite 2.0.5.
- **Upgrading from 2.2.2.** Replace the package folder; snapshots, journals and backups are read as before, and both new settings are optional. Add them to a shared configuration only after every host runs 2.3.0.

### Added

- **`Exo.DisableWAM`** (default `$false`): signs in through the browser instead of the Windows account broker, for Exchange Online and Microsoft Graph, for the interactive sign-in only.
- **`Security.AcceptedModuleFileHashes`** (default empty): SHA-256 values of the unsigned Graph loader file that you accept besides the pinned ones.
- **A notice for the sign-in window.** The console window of a run says where an interactive sign-in waits, as the Microsoft window can hide behind other windows.
- **Inherited SendAs holders.** Collect warns, once per shared mailbox, about SendAs holders that come only from inheritance on premises and are not reproduced in Exchange Online; the list is in the log.
- **The X500 address of the cloud mailbox.** After a Recover, one warning per recreated shared mailbox gives the exact `Set-ADUser` command when the object lacks that address; the tool never writes to Active Directory.
- **A Protection light** on the Setup page of the console: a read-only summary of the optional protections of the configuration.

## 2.2.2 - 2026-11-30

Highlights, in plain words:

- **Built-in accounts left out of new snapshots.** `Collect.ExcludeBuiltInBySid` is now on by default, so new snapshots no longer contain built-in privileged trustees (Administrator, Domain Admins and the like, recognised by SID in any Windows language), and a mailbox of an account with `adminCount = 1` is kept and listed in one warning. Snapshots written earlier are read unchanged; a configuration copied from 2.2.1 still says `ExcludeBuiltInBySid = $false`: set it to `$true`.
- **Release packaging.** The configuration file has one line-ending form, so the release ZIP can be compared byte for byte with the tagged source; the CI package stage now builds the package and runs that comparison. The runtime files keep their UTF-8 byte order mark.
- **Texts and documents.** Report templates, screenshots and guides show the right version, the console message names PowerShell 7.6, one guide name ("Administrator guide") is used everywhere, a dead duplicate version check is removed, and the README shows how to verify the release attestation.

## 2.2.1 - 2026-11-29

- Documentation and README alignment; the runtime version headers read 2.2.1. PowerShell 7.6 is required on every host (see 2.2.0).

## 2.2.0 - 2026-11-29

Highlights, in plain words:

- **PowerShell 7.6 everywhere.** Every action, Collect and the console included, now requires PowerShell 7.6 or later (`pwsh.exe`). If an older 7.5 scheduled task starts the entry script, it stops before the integrity bootstrap with a clear message and writes a timestamped entry to `logs\PraCloudMailbox-engine.log`. Schedule Preview and the console **Daily Collect** light show the registered task engine version and last result code.
- **SQLite 3.54.1 and database hardening.** Bundled SQLite is updated to `System.Data.SQLite` 2.0.4 and official SQLite 3.54.1 (`e_sqlite3.dll`), with `PRAGMA foreign_keys = ON`, `trusted_schema = OFF`, defensive mode, and triggers/views disabled on every connection. By default (`Store.RefuseForeignObjects = $true`), a snapshot or journal containing unexpected triggers, views or virtual tables is refused before any write; older schema 1, 2 and 3 snapshots and journals stay readable with unchanged digests.
- **Recover cloud anchors and first-seen ledger.** Before changing a cloud object, Recover checks that the recorded identity ID is a GUID, that Entra objects matched by immutable ID still carry the snapshot's immutable ID, and that shared mailboxes carry the tool's tag (`Recover.RequireAnchors = $true` by default). A first-seen ledger beside the journal warns when a snapshot run reappears with different content or comes from an unexpected environment.
- **Content fingerprints and transparent plans.** Collect computes and prints a deterministic content fingerprint (`PCMFP1`) for off-site recording; Check, Convert and Recover accept `-ExpectedFingerprint` to stop before any change on mismatch. Convert plans show shared mailbox trustees and changes since the previous snapshot, plus a concise summary of the settings steering the run.
- **Rebuilt AD verification and host topology guidance.** Opt-in `Recover.RequireAdVerified = $true` requires `-AdVerified` or typing `AD VERIFIED` before Recover Apply, and compares post-sync attributes (`POST_SYNC_DIFF`). Cloud actions and the console warn when a domain-joined computer holds the cloud application certificate private key (`Security.AcceptedHostTopology = $true` silences it); private key exportability and key-file ACLs are checked with warnings.
- **Optional snapshot authenticity, journal sealing, encrypted backups and Cleanup.**
  - Opt-in `.auth` HMAC-SHA-256 sidecars (`Snapshot.Authenticate`, `Snapshot.RequireAuthentication`) and journal batch sealing / event chaining (`Journal.Seal`, `Journal.RequireSeal`, `Journal.ChainEvents`).
  - Opt-in AES-256-GCM encrypted backup copies (`.pcmenc` under `Storage.Protect = 'KeyFile' | 'Certificate'`) requiring two independent keys (primary + offline recovery), always keeping the clear readable copy, with `-Action Check -TestRestore` and a 30-day reminder.
  - Opt-in `-Action Cleanup` enforcing a 10-generation / 90-day history floor (unless `-AllowBelowMinimumHistory`), never automatic and requiring interactive `CLEANUP` confirmation.
- **Folder permissions, isolated servers, Windows events and console hardening.**
  - Read-only ACL checks on package, config, data, Entra Connect script/credential and key files, reporting non-trusted SIDs with language-neutral `icacls *SID` commands (`Security.RequireProtectedFolders` and `Security.AcceptedWriterSids` opt-in).
  - Package integrity verifier accepts non-redirecting cloud/dedup/WOF reparse tags (refusing symlinks/junctions), handles generated folders case-insensitively, and supports isolated servers via pinned-thumbprint, timestamped chain-only verification with a warning.
  - Opt-in Windows Application events (`Logging.WindowsEvents = 'Auto'`, source `PraCloudMailbox`, IDs `5100`–`5400`, off by default), optional UTC timestamp offset (`Logging.TimestampOffset`), operator SID in logs/journals, built-in trustee SID/RID exclusion (`Collect.ExcludeBuiltInBySid`), strict HTML report Content-Security-Policy hashes, `<0xNN>` control/bidi escaping in console/log and leading-space/bidi CSV formula guard, physical-path GUI folder enforcement, IPC nonce verification, typed consent option (`Security.TypedConsents`), and `Console.NetworkProbes = 'Off'` to skip startup probes.
- **Upgrading from 2.1.1.** Upgrade the **cloud admin server first**, then the Collect host; keep existing schema 3 snapshots and journals (no schema version change). Add new 2.2.0 configuration keys only after every host runs 2.2.0.

## 2.1.1 - 2026-11-17

Highlights, in plain words:

- **Values that look like dates.** A custom attribute or an office that looks like a date is written exactly as Collect read it. Exchange Online keeps such a text of a native room or equipment in its own date form: Convert accepts that form and names the value in a warning, instead of stopping.
- **The right environment and the right tenant.**
  - Check, Convert and Recover refuse a snapshot of another environment.
  - A batch keeps the tenant it was made in, and a run on another tenant or another environment refuses it.
  - A batch made by an earlier version is still accepted.
- **Your own Exchange Online session is safe.**
  - The tool refuses to start next to an Exchange Online session that is already open, and checks that its sessions are in `Cloud.TenantId`. This covers Security & Compliance too.
  - It signs out only its own connections. A failed sign-out is a warning that keeps the result of the run.
- **Entra Connect is checked before Recover changes anything.** In Remoting mode, Recover stops with nothing changed when the Entra Connect server cannot be reached; a Preview says so first.
- **Microsoft Graph throttling.** The wait that Microsoft Graph asks for (Retry-After) is honoured on every request, up to two minutes.
- **Dates the same everywhere.** Reports, CSV files, logs and file names write dates the same way whatever the language of the server.
- **Console.** A command shown or copied in the window is safe to paste: a value is always quoted literally. A run on a batch uses the batch's environment.
- **Smaller fixes.** `Check -Batch -Expect Retained` finds the inactive mailbox of a shared mailbox that Recover synchronised on its own. A mistyped Entra Connect server name is reported as such.
- **Recover, from 2.1.0.** When a delta cycle does not recreate a deleted shared mailbox, room or equipment identity, Recover runs a targeted Entra Connect synchronisation. It never runs an Initial cycle by itself.

## 2.1.0 - 2026-11-15

Highlights, in plain words:

- **Check -Batch tells the truth.** It follows every object of the batch, also the ones Convert never started or that failed at their first step, and no longer says "every object is provisioned" while the batch is not Complete.
- **No wrong object.** A user found in Microsoft Entra ID by its UPN only, with another mailbox GUID, is an error (`ENTRA_WRONG_OBJECT`) and is not converted.
- **An interrupted run is a failed run.** Ctrl+C or a closed window ends with `RESULT: FAIL` and the command to resume; the batch becomes Partial. A Convert is no longer resumed once a Recover rolled it back.
- **A batch stays tied to its snapshot.** Convert keeps the run and the content digest of its snapshot; Recover and Check stop when it is missing or different, and Collect never deletes the snapshot of a batch that is not rolled back.
- **A Collect that lost its mailboxes is refused** (`Collect.MaxDropPercent`, 50 by default), so the good snapshots stay. Convert and Recover in Apply mode need the `.sha256` file of the snapshot (or `-AcceptUnverifiedSnapshot`).
- **Recover follows the batch.** It uses the licence mode of the Convert batch, journals the deletion of a shared mailbox identity before it waits, and reads the recycle bin without taking an error for a purge.
- **Shared mailbox waves** no longer fail an object that needs no licence unit, and wait once for the units the previous wave gave back.
- **Global report with no limit.** Every object and every step is in the page and in two CSV files, one for the objects and one for the events.
- **Console.** Continuing a rollback stays on its wave, a preview is only good for the files it was made on, and a preview of thousands of objects no longer freezes the window.
- **Entra Connect script mode.** The server and the credential file come from the configuration (`EntraConnect.CredentialPath`), so the signed sample runs as it is.
- **Safer folders and lists.** The data, log, report and backup folders are created private. Lists in ANSI or UTF-8, with the Identity column anywhere, are read. A group name in non-ASCII letters is matched whatever its case.
- **Guides.** What the tool does not recreate (contacts, distribution groups, Microsoft 365 groups) is now said plainly.

## 2.0.0 - 2026-11-14

Highlights, in plain words:

- **PowerShell 7.5 for everything.** Collect and the console run in PowerShell 7.5 or later; Windows PowerShell 5.1 is no longer used. Collect reads Exchange through a remote session (Kerberos), so it can run from any domain-joined server. Set `Exchange.Server`; `Exchange.ConnectionMode` is gone.
- **The snapshot is protected.** Collect writes a `.sha256` file beside the snapshot and its backup. Check, Convert and Recover verify it and stop, with nothing changed, when the file was changed after its Collect (`-AcceptUnverifiedSnapshot` runs it anyway and says so). A snapshot without a `.sha256` file only gives a warning. The guides explain how to back it up off-site and restrict access.
- **A new guided console.** Five pages (Setup, Task, Verify, Run, Next steps), a mandatory preview, a typed confirmation, run-only settings that never write the configuration file, an interactive sign-in option, and a light, dark or system theme.
- **Choose the objects of a run.** `-CsvPath` (`-IdentityPath` still works), `-SearchBase` (an OU), `-Group` and `-MaxObjects`, one source per run. A group is read from what Collect kept (`Collect.TargetGroups`), then from Microsoft Entra ID; a member that is not a mailbox is skipped and the run says why. `Convert -Batch` honours these options too.
- **Follow a batch.** `Check -Batch <id> [-Expect Provisioned|Deprovisioned|Retained] [-Once]` tells whether the objects are in the state the batch should give. One global report per batch follows every run and every object end to end.
- **Interactive sign-in.** `Cloud.SignIn = 'Interactive'` lets an administrator sign in instead of the certificate; Check says which permissions and roles are missing.
- **Safer commands.** Nothing you type is case sensitive. Every change goes through `-WhatIf`, `-Confirm` and `-Force`; a Preview never writes. Without `-Action` the script prints how to use it and stops. A failed run always ends with the next step, with the exact command to run again; options that cannot go together get one command for each choice. The last line of a run is `RESULT: PASS`, `PENDING`, `FAIL` or `CANCELLED` (you answered no to the confirmation). Lists with a duplicate, an empty line or an unknown object are refused before any change. The cloud modules are checked first (`Microsoft.Graph.Authentication` 2.41.1, `ExchangeOnlineManagement` 3.10.1).
- **Schedule the daily Collect.** `-Action Schedule` checks the account (a domain user that Exchange accepts) and registers the daily task, from the command line or from the console. Preview first.
- **No more waiting for ever.** Every call to Microsoft 365 has a time limit (`Polling.CallTimeoutMinutes`, 5 minutes by default). When Microsoft 365 does not answer, the run stops with a plain message and the command to run again; a Convert or Recover batch continues from its journal.
- **One error per cause.** When the log folder cannot be created, the run says so once, with the cause, instead of repeating the error.
- **Licences.** `Licensing.Shared.KeepFree` keeps units of the shared mailbox licence out of Convert; `Recover.WaveSize` sets the Recover wave size.
- **Native rooms and equipment (opt-in).** With `Scope.ResourceMode = 'CloudResource'`, rooms and equipment excluded from synchronisation get real cloud resources with their booking settings and room lists. Recover has no hold and no inactive copy for them, and needs two explicit consents (`Resources.OnPremisesReady`, `Resources.AllowUnprotectedDeletion`). Shared mailboxes and users are unchanged.
- **A signed package.** The runtime is in the `package` folder, with `PackageIntegrity.psd1` and a check at every start. Modules are named `PRA.*`; every command has the prefix `Pcm`, so this tool and PRA Remote Mailbox can be loaded in the same PowerShell session.
- **New guides.** A beginner user guide (console and command line side by side, a picture of every page) and an administrator guide with the minimum permissions of each action.
- **Upgrading from 1.x.** Recreate the scheduled task of Collect with `pwsh.exe`, set `Exchange.Server`, remove `Exchange.ConnectionMode`. Keep your snapshot and journal files: older ones are still read (snapshots written before 2.0.0 have no `.sha256` file: run a Collect to get one).

## 1.2.0 - 2026-10-09

Volume: 15,000 users, 5,000 shared mailboxes.

### Changed
- The cloud state of every object is read in bulk before anything is changed (Check, Convert, Recover): Entra ID users
  page by page, source of authority by Graph batches, Exchange Online by filters of 50 objects. About 20 minutes for
  21,000 objects instead of 15 hours one by one; polls of many objects (mailboxes, synchronisation) also by sets.
- Convert goes phase by phase: users in waves of 500 (Graph batches, one wait per wave until Exchange Online no
  longer sees them as synchronised), shared mailboxes in waves of `Licensing.Shared.Parallel` (100 by default), one
  temporary unit each and never more than the free units; the permissions are granted once the temporary licence
  is given back. A stop from the window is taken between two waves.
- Recover goes phase by phase too, one wave at a time: users (and shared mailboxes whose Convert stopped half-way)
  in waves of 500, shared mailboxes in waves of `Licensing.Shared.Parallel`. Every phase of a wave runs for the
  whole wave at once (case hold, source of authority, Exchange plan removal, MailUser wait) with a single wait
  instead of one per object; a shared wave pauses the Entra Connect scheduler once for all its identity deletions
  and runs a single delta cycle, instead of once per mailbox. A stop from the window is honoured between waves (a
  wave already running is always finished).
- The case hold used by Recover can now hold more than 1,000 mailboxes: when the configured policy
  (`Retention.HoldPolicy`) is full, Recover creates `<HoldPolicy>-02`, `-03`... in the same eDiscovery case (with a
  rule that holds everything) and keeps using them transparently. A sibling policy being deleted is left out.
- Convert and Recover report their progress wave by wave: a console line and a 'progress' event (window: a second
  progress bar and a line under the step one, N of total objects of the current phase, with a rough time left once
  at least one wave is done) instead of only the final per-object result lines.
- The *Plan and confirmation* step of Convert and Recover shows a rough duration estimate from the number of waves
  (about 2 minutes per user wave, about 3 minutes per shared-mailbox pipeline round, lab order of magnitude - a real
  tenant can be much slower some evenings).
- Room and equipment mailboxes can be converted like shared mailboxes (`Scope.ConvertRooms`, default off): they
  still need `Scope.IncludeRoom` / `IncludeEquipment` at Collect. Their booking settings (capacity, auto-accept,
  booking policies) are not collected or recreated; the on-premises object is authoritative and comes back
  unchanged at Recover.

### Added
- `Licensing.Shared.Parallel` (1 to 1000, default 100).
- `Retention.HoldPolicyLimit` (1 to 1000, default 1000): mailboxes per case hold policy before Recover opens the
  next one in the series.
- `Scope.ConvertRooms` (default `$false`).

### Fixed
- The step progress bar of the window stayed at 0% through most of a run: `[Math]::Min`/`Max` silently truncated
  the fraction to an integer when compared to the whole-number literals `0` and `1`.

### Lab-validated 9 Oct
- Shared wave of 3 and user wave of 2 recovered in a real tenant with the new wave pipeline: a single scheduler
  pause and a single delta cycle for the whole shared wave, a single delta cycle for the whole user wave.
- Case hold overflow confirmed live: with `Retention.HoldPolicyLimit` lowered to force it, the configured policy
  filled up and a sibling policy was created automatically in the same case and correctly held the rest.
## 1.1.0 - 2026-10-08

A window for every action, and waves of objects. The engine is unchanged when it runs without the window.

### Added
- **The window** (`Invoke-PraCloudMailbox.ps1 -Gui`, Windows PowerShell 5.1 and PowerShell 7): the next step, the
  configuration (certificate found and valid until), the last snapshot and Check, the batches and this computer at a
  glance; a page per action with its table of objects (filter by text, status, type, 21,000 objects); Convert and
  Recover by waves of ticked objects. Every action runs the same script in its own PowerShell (5.1 for Collect, 7
  for the others) with its log, transcript, journal and report, and the activity panel follows it step by step.
  *Convert…* and *Recover…* are enabled only after a preview of exactly the same selection, and ask for a typed
  confirmation (`CONVERT`, `RECOVER`). *Stop after the current object* ends the run cleanly (resumable). The
  questions of Entra Connect `Manual` mode are asked in the window. Fluent theme with PowerShell 7.5 and later.
- `-IdentityPath`: Check, Convert and Recover on a list of objects (one identity per line, or a CSV file with an
  `Identity` column); the identities found nowhere are listed as a warning.
- `PRA.Common`: events of the run for the window (`PRA_EVENT_FILE`), stop request (`PRA_STOP_FILE`), questions
  to the operator in the window or in the console (`Request-PcmOperator`).
- Tests: `PraCloudMailbox.Gui.Tests.ps1` (both editions, a real child run included); end-to-end scenarios for waves
  with `-IdentityPath`, a stop of Convert and of Recover followed by their resume, and the events of a run.

### Changed
- Entra Connect `Manual` mode asks through `Request-PcmOperator`: in the window when the run belongs to it,
  otherwise in the console as before.
- The package contains `module\PRA.Gui.psm1` and `module\PRA.Gui.xaml`.

### Fixed
- Microsoft Graph calls are sent again when the connection failed without an answer (timeout, reset): seen in the
  lab just after a long delta cycle, it stopped a Recover (cleanly; running it again resumed the batch).
## 1.0.0 - 2026-10-08

First public release. Every action and every licensing mode of 0.2.1 was validated in the lab with the tool; this
release adds the publication material and two small fixes found while preparing it.

### Added
- **Documentation in two guides**, each in Markdown and as a single HTML file with a light and a dark theme: the
  **user guide** (prerequisites, one command per moment: every day, every week, the disaster, the rollback, the
  days after) and the **developer guide** (scenario, validated procedure and states of a mailbox, app registration,
  case hold and retention policy with the commands, configuration, every action, Check codes, reports,
  architecture, databases, tests, troubleshooting, lab results). New README with graphics.
- `config\EntraConnect.sample.ps1`: the contract of `EntraConnect.Mode = 'Script'` (PowerShell remoting with a
  credential saved with `Export-Clixml`), and `config\Targets.sample.csv` for `Scope.Mode = 'Csv'`.
- Repository tools (PowerShell 7.4, not in the package): `tools\Build-Documentation.ps1` (HTML guides),
  `tools\New-DocumentationImages.ps1` (screenshots rendered by the real tool against the in-memory tenant),
  `tools\New-ReadmeImages.ps1` (README graphics) and `tools\New-PraCloudPackage.ps1` (release folder and zip, with
  the environment values of the configuration emptied and checked).
- `LICENSE` (MIT) and `THIRD-PARTY-NOTICES.md` (System.Data.SQLite 1.0.119.0, public domain, checked by SHA-256
  against nuget.org).

### Changed
- The configuration of the repository is generic: every environment value is empty and `EntraConnect.Mode` is
  `Manual` until the administrator chooses `Remoting` or `Script`.

### Fixed
- Check: an object without usageLocation is an **error** (`NO_USAGE_LOCATION`) when `Cloud.DefaultUsageLocation` is
  empty — Convert refused it anyway, since a licence needs a country. With a default country it stays an
  information, which now names the country.
- Entra Connect `Manual` mode: the question no longer ends with "on ." when `EntraConnect.Server` is empty.
## 0.2.1 - 2026-10-07

Hardening after an independent code review (2 High, 3 Medium, 3 Low findings, all fixed) and end-to-end tests.

### Fixed
- **Recover run again could lift the case hold of users already back on-premises** (High): when a hold was slow to
  be stamped, the next run started the user again and removed him from the case hold. Recover now classifies every
  object by its current state (cloud mailbox, already back, shared, shared already deleted, half-converted shared);
  a hold is lifted only from a cloud mailbox, never from an object that is back. A complete Recover batch is not
  run again.
- **Licence group given back to AD while users of another wave still needed it** (High): it now goes back only
  when no converted user of any Convert batch of the journal is left, whichever batch switched it.
- **`EXCHANGE_PLAN_PRESENT`** was a warning in Check but a refusal in Convert: it is now an error in Check, with the
  real reason (test T2c), and the mailbox plans are recognised by plan ID.
- **Shared mailbox deleted by an earlier run** could never finish ("not a SharedMailbox: nothing deleted"): the
  next run checks the recycle bin and the recreated object. A shared mailbox whose Convert stopped half-way is rolled
  back like a user instead of being left as it was.
- **Kiosk and Direct licences**: the original direct licences are recorded by Convert; the plan is enabled inside the
  existing assignment and Recover puts the assignment back exactly as it was (it removed the whole SKU, Teams
  included). Batches written by 0.2.0 have no recorded licences: the licence added by Convert is removed as before.
- **Shared mailboxes**: no shared mailbox is started without a free unit of the temporary licence (one that failed
  keeps it; the next ones were left half-converted).
- `EXCHANGE_S_FOUNDATION` no longer counts as a mailbox plan.
- Entra Connect `Script` mode: a script that ends without `exit` no longer fails under StrictMode, and an exit code
  of an earlier call is no longer reused.
- Room and equipment mailboxes are refused by Check and Convert (`KIND_NOT_SUPPORTED`): their booking settings are
  not collected and they were not validated in the lab.
- Case hold policy: the tenant can answer "Policy ... failed to be deployed" to `Set-CaseHoldPolicy` (and to
  `New-CaseHoldPolicy`) while recording the change (lab 7-8 Oct). The tool reads the policy back and goes on when the
  change is there (the stamp in `InPlaceHolds` is checked anyway). The hold of a user is set by object ID, like the
  one of a shared mailbox.
- Licence capacity (Check and Convert) counts only the objects that will take a **new** unit: a user who already
  holds the SKU of his Exchange plan (hybrid user with Exchange disabled), Kiosk mode and shared mailboxes already
  converted take none (lab 8 Oct: Convert was refused with the SKU at 25/25 although nothing new was needed).

### Added
- Check: `ORG_HOLD` warning when retention policies apply to every mailbox (they would block the users' Recover).
- `tests\FakeTenant.ps1` and `PraCloudMailbox.EndToEnd.Tests.ps1`: 21 scenarios running the real Convert and Recover
  code against an in-memory tenant that reproduces the lab behaviours, with fault injection. Every fix above has a
  scenario that fails when the fix is removed (checked by mutation).
- Test gate: PowerShell 7 99 passed (+2 Windows PowerShell only), Windows PowerShell 5.1 81 passed (the 21
  end-to-end scenarios run in PowerShell 7 only); PSScriptAnalyzer clean. A second review of the fixes confirmed the
  8 findings fixed and found one more (a shared mailbox already converted was refused on resume when no unit was
  free, although it needs none), fixed with its scenario.

## 0.2.0 - 2026-10-07

Convert and Recover: the procedure validated in the lab, run by the tool.

- **Convert**: users (ExchangeGuid cleared, source of authority to the cloud, usageLocation set from the cloud,
  Exchange plan by licence group, Kiosk plan or direct licence; the Teams storage becomes the mailbox) in waves,
  then shared mailboxes one at a time (temporary licence, SharedMailbox, retention tag, permissions of the
  snapshot granted and verified, licence removed). A licence group synchronised from AD is switched to the cloud
  once and recorded. Objects with a Check error or an Exchange plan already enabled are refused.
- **Recover**: users (case hold lifted if present, source of authority back to AD, delta cycle, plan removed,
  MailUser with the on-premises GUID, case hold added and checked), shared mailboxes (case hold checked before
  anything is deleted, scheduler paused, identity deleted, inactive mailbox, identity purged, scheduler resumed,
  delta cycle, new object checked), licence group back to AD after the last user.
- **Journal** (`Store.JournalPath`, separate SQLite file): batches, original state of every object, every step,
  tenant changes. `-Batch` resumes a Convert or a Recover; every step checks the current state first.
- **Entra Connect** operations by `Remoting`, `Script` (operator script) or
  `Manual`. New settings: `Cloud.DefaultUsageLocation`, `Polling`, `EntraConnect.Mode/ScriptPath`.
- Offline test gate: Windows PowerShell 5.1 73 tests, PowerShell 7 71 tests (+2 Desktop only); PSScriptAnalyzer clean.
- Lab, 7 October 2026: full cycle of a user (licence group) and of a shared mailbox (temporary E5) with the tool;
  Collect 0.2.0 on an Exchange SE server with `powershell.exe -File`, then Check on it.
- Lab, 8 October 2026 (0.2.1): every mode with the tool. Remoting mode; three shared mailboxes in one batch with one
  E5 unit (Convert and Recover); licence group synchronised from AD (switched to the cloud and back); Direct mode on a
  user who already holds the SKU with Exchange disabled (licence restored exactly); Kiosk mode with the Teams licence
  from a group (only the direct assignment removed at Recover); two waves sharing the licence group (kept in the
  cloud until the last one is back). Collect 0.2.1 on the Exchange SE server.

### Fixed during the lab run
- `@()` on a generic list created by `New-Object` throws "Argument types do not match" (both editions): lists are
  created with `::new()`. `@(...)[0]` on an empty result throws under StrictMode: `Select-Object -First 1`. Tests
  block both patterns.
- `Connect-IPPSSession` loaded its own `Get-Recipient` and `Get-User`, which hid the Exchange Online ones and
  returned a stale recipient type (Recover waited forever for the MailUser): the session now loads the case hold
  cmdlets only.
- A licence assigned just after the usageLocation change can be refused (400): retried for 45 s. Graph errors now
  carry the Graph code and message.
- Resume: the licence capacity check counts only the objects that do not hold their licence yet; the snapshot count
  shows the objects of the batch; no delta cycle when the users are already synchronised; a Done object no longer
  keeps the message of an earlier failure. The Entra Connect script output is logged on one line.
- Check suggests Convert as the next step. `COMPONENT_SHARED` explains that a shared object recreated by Recover
  has a new, empty storage, never linked to the inactive mailbox (lab: three recreated objects).

## 0.1.0 - 2026-10-07

First version of the scenario 2 tool: preparation of the recovery.

- **Collect** (Windows PowerShell 5.1, Exchange on-premises): mailboxes in scope (Auto, OU, Group, Csv; users,
  shared, rooms, equipment), identities, GUIDs, addresses (X500 kept), custom attributes, optional statistics;
  shared mailbox permissions (FullAccess + AutoMapping from msExchDelegateListLink, SendAs, SendOnBehalf),
  trustees resolved to UPN/SMTP, groups expanded recursively, system and admin trustees excluded; optional mail
  contacts and distribution groups (members, owners, delivery settings, dynamic groups). Writes one snapshot per
  run to SQLite (Running then Complete), prunes old snapshots, writes a consistent backup copy (VACUUM INTO).
  A snapshot of one object (-Identity) asks for a confirmation (or -Force).
- **Check** (PowerShell 7.4+, certificate sign-in): snapshot age, Graph application permissions, licence
  capacity (licence group / Kiosk / direct, temporary licence of shared mailboxes), licence group managed from AD
  or the cloud, and per object: Entra ID object (by onPremisesImmutableId, then UPN), source of authority,
  provisioning errors, Exchange Online recipient and ExchangeGuid, ComponentShared storage, Exchange plan
  already enabled, usageLocation, Kiosk plan, holds, retention tag, shared mailbox trustees known in Exchange Online.
- Same console, log, transcript and HTML report as PRA Remote Mailbox 2.0.0; common module runs in both editions.
- Offline test gate: Windows PowerShell 5.1 56 tests, PowerShell 7 54 tests (+2 Desktop only); PSScriptAnalyzer clean.
- Lab: Collect on an Exchange SE server and Check against the lab tenant, 7 October 2026.

### Fixed during the lab run
- Windows PowerShell 5.1 leaves `$PSScriptRoot` empty in `param()` default values when a script runs with
  `-File` (scheduled task): `-ConfigPath` is now resolved in the script body. A test blocks the pattern.
