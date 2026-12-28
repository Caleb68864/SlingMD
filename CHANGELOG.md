# Changelog

All notable changes to SlingMD are documented in this file.

## [Unreleased]

### Added
- **UTC dates for sorting.** New email notes carry `dateUtc`, appointments `startDateTimeUtc` and
  `endDateTimeUtc` (ISO, `Z`), next to the readable fields, which are unchanged. Built-in Dataview
  timelines and thread renaming prefer them; old notes are not backfilled.
- **Recurring appointment series summary** has its own template (`RecurringAppointmentSummaryTemplate.md`
  overrides the built-in one) instead of the email thread layout.
- **Threads of emails without a conversation topic** keep landing in their existing thread folder after
  the thread id changed from the subject hash to the conversation index id.
- **Filename and property options from Steve O'Sullivan's fork** (steveosullivan/SlingMD,
  "SteveO custom build"). All off or unchanged by default, so existing notes keep their names and
  properties:
  - `{SenderFull}` in **Email Filename Format**: the sender's display name ("Sara Adams") rather
    than the short name.
  - **Filename {Date} Format**: how `{Date}` is written in the filename (default `yyyy-MM-dd`). The
    fork's naming is `{Subject} - {SenderFull} - {Date}` with `MM-dd-yyyy`.
  - **Record Outlook ids** and **Record threadId** (Email tab): untick to leave `internetMessageId`/
    `entryId` or `threadId` out of the note properties. `threadId` is kept while threads are grouped,
    because grouping finds a conversation's notes by it; without the ids, SlingMD only recognises an
    email it already slung within the same Outlook session.
  The fork's HTML-to-Markdown email bodies were already in SlingMD (since 1.2.5.0, with more
  handling than the fork's converter), so they were not brought again.

### Fixed
- **Dates in note titles, file names and tasks no longer follow Windows' regional calendar.** On a
  PC set to Thai (Buddhist calendar) an email from 23 Sep 2026 was titled `... - 2569-09-23`, and its
  Obsidian task dates were 2569, which the Tasks plugin can't read, while the date property said
  2026. Email and appointment titles, `{Date}` in file names and templates, appointment and
  recurring-instance file names, attachment month folders, contact birthdays, task dates and the
  timestamp in copied emails now always use the Gregorian calendar and `:` between hours and minutes.
  Nothing changes for other regional settings.
- **Shortened names no longer cut an emoji in half.** When a long subject, a note title or a
  contact's short name was cut at the length limit right inside an emoji (or another character
  outside the Basic Multilingual Plane), the file or folder name kept half of it, and the note's
  own title and links showed `�` instead, so they no longer matched the file. The cut now moves
  before the whole character.
- **Odd characters in a subject or name no longer break a note's properties.** Characters YAML
  can't hold (the C1 control characters a mis-decoded subject often contains, such as `\u0093` for a
  curly quote, plus U+FFFE/U+FFFF and half an emoji) made Obsidian reject the note's whole
  properties block. They are now written as escapes (`\x93`), which Obsidian reads.
  Contact aliases and the properties of copied emails now use the same escaping. Aliases that
  YAML would read as something other than text (`Null`, `No`, `true`, `1234`, `{Bob}`, `!Bob`) or
  that contain a comma are now quoted, so they stay the name that was added.
- **The summary note of a recurring meeting's folder now lists its meetings.** Its Dataview query
  pointed at the folder's full Windows path instead of the vault-relative one, and the meeting
  notes had no `threadId` for it to match, so it always came up empty. Meeting notes saved into a
  series folder now carry `threadId` (the folder name), and the summary is no longer rewritten for
  every meeting saved, which wiped anything you had added to it. Existing summaries are left as
  they are; delete one to have it rebuilt on the next save.
- **An email thread's summary note gets a title when Outlook reports an empty conversation topic**
  (it fell back to the subject only when the topic was missing, so the title was blank).
- **Subjects such as "Con.Ed bill" or "NUL.txt" no longer produce a file Windows can't create.**
  Windows reserves device names (CON, NUL, AUX, COM1...) followed by an extension as well, so such
  a note or folder name is now prefixed with `_` like the bare names already were. The rarer
  reserved names `COM0`, `LPT0` and `COM¹`-`COM³`/`LPT¹`-`LPT³` are handled too.
- **Threads keep the right order with a custom Email Date Format.** With a format such as
  `MM/dd/yyyy h:mm tt`, notes in a thread folder were dated by reading the date back with the PC's
  regional settings (under UK settings 04/09 became 4 September), so they were renamed out of order,
  and finding a thread ignored such dates altogether. The date is now read back in the format it
  was written in.

### Internal
- **Contact notes are handled in `SlingMD.Core`.** `ContactService` (contact notes, links, the
  contact index and fuzzy matching) moved there; reading senders, recipients and Outlook contacts
  stays in the add-in (`ContactServiceOutlookExtensions`), and the "is this an existing contact?"
  prompt goes through `IContactMatchPrompt`. Same notes, links and dialogs; its tests run on Linux
  (783 tests).
- **The "could not launch Obsidian" warning has tests** (`FileServiceLaunchTests`): `FileService`
  opens the `obsidian://` URI through a replaceable opener, by default the shell as before.
- **The appointment note is built in `SlingMD.Core`.** `AppointmentNoteEngine` takes an
  `AppointmentData` (plain values read from the `AppointmentItem` by the add-in's new
  `OutlookAppointmentReader`) and produces the title, front matter and note text; the code moved
  from `AppointmentProcessor` unchanged, and `AppointmentProcessor` now reads the appointment once
  and calls it. `AppointmentNoteEngineTests` pin the exact output on Linux (625 tests, up from 606);
  `AppointmentProcessorExportTests` pin the files `ProcessAppointment` writes, with a Moq
  `AppointmentItem`. The companion meeting note and the recurring-series summary are built there
  too, and saving a recurring occurrence no longer fetches its recurrence pattern only to discard it.
- **Thread folders are handled in `SlingMD.Core`.** `ThreadService` (folder and note names, finding
  an existing thread, moving and renaming notes, the summary note) moved there and takes the email
  as `EmailData`; its two message boxes go through `IUserNotifier`. Reading the conversation id from
  Outlook stays in the add-in as `ConversationIdReader`. Same names, files and dialogs.
  `ThreadServiceTests` and the new `ThreadServiceEmailDataTests` run on Linux (665 tests, up from
  629).

## [1.2.5.1] - 2026-11-17

### Added
- **Calendar picker for Save Today and Save Date Range.** The Save Date Range window lists every
  calendar you can open: each account's calendar and its sub-calendars, shared mailboxes, and
  calendars shared with you in the Calendar pane. Tick the ones to export; the choice is remembered
  and Save Today uses it too. The summary lists the calendars exported and any that couldn't be
  opened. (From the wadukejr fork.)
- **Appointment notes record their calendar**, e.g. `calendar: "Court Dates (jane@firm.com)"` in the
  properties and a **Calendar:** line in the note, so notes from several calendars can be told apart
  and queried. Custom appointment templates can use `{{calendar}}`. (From the wadukejr fork.)
- **Body cleanup patterns.** List regular expressions on the Email tab, and SlingMD removes what they
  match from the email body: confidentiality footers, "External sender" banners and the like. They run
  per line (`^` and `$` match at line ends; start a pattern with `(?s)` to span lines), on the reply and
  on the quoted history before it is folded, and a note that had text removed gets `bodyCleaned: true`
  so it isn't mistaken for a verbatim copy. The list starts empty. (From the wadukejr fork.)

- **Release ZIPs include `Trust-SlingMD.cmd`** for computers that refuse to install SlingMD because
  its publisher can't be verified. It unblocks the extracted files, trusts SlingMD's own signing
  certificate (`SlingMD.cer`, also in the ZIP) and runs setup. See *Installing on a locked-down
  computer* in the README.

### Changed
- **True/false properties are written in lowercase** (`true`, not `True`), so Obsidian shows them as
  checkboxes.

### Fixed
- **Repair Folder Links** (ribbon, Settings group) fixes links in older notes that point to a folder
  whose name ended in a dot, e.g. `[[Re_ Budget-Robert Smith Jr./file.pdf]]`, while Windows created
  the folder as `...Jr`. It looks through every note in the vault and rewrites only the folder part
  of such links, and only when the link is broken now and works afterwards; the rest of the note is
  left as it is.
- **Save Today and Save Date Range only ever exported the main mailbox's calendar**, even with
  several accounts. With no calendars picked, every account's own default calendar is now used.
- **The GitHub build passes again.** It runs on the Visual Studio 2022 image (the newest image lacks
  the Office add-in tools), signs with a throwaway certificate, and the tests reference the Outlook
  interop assemblies directly so they build without Office installed. (From the wadukejr fork.)
- **`{{<list>Yaml}}` in a custom template broke the note's properties** when a value held a quote
  or backslash (e.g. a display name like `Jane "JJ" Doe`). The values are now escaped, as the
  built-in frontmatter already was.
- **Control characters in a subject or name no longer make the properties unreadable.** They are
  written as `\xNN` escapes; tabs are kept.
- **Number properties are written the same way on every machine** (`1.5`, never `1,5` on a computer
  set to a comma decimal separator).
- **Launch Obsidian after saving a contact or a range of appointments opened nothing**, because the
  folder was passed to Obsidian as a full disk path. It is now passed relative to the vault.
- **Saving a single appointment opens that note in Obsidian** by its path in the vault, not just its
  name, so a note elsewhere in the vault with the same name is no longer opened instead.
- **An email whose conversation index couldn't be read got a thread folder of its own.** SlingMD now
  falls back to the subject, as it does when the index is missing, and logs why.
- **More failures are written to the log**: a folder that couldn't be created, Obsidian failing to
  open (the message now asks whether Obsidian is installed), a thread id falling back to a random
  one, a toast that couldn't be shown, and a ribbon icon that couldn't be loaded.
- **The attachments list is added to a note safely.** It used to be appended in place, so an
  interrupted write could leave a half-written section; the note is now rewritten through a temp
  file like every other save, and a failure is logged with the note's path.
- **A recipient whose address Outlook couldn't read no longer aborts the email's contact list.** The
  fallback address was read inside the error handler, where a second Outlook error escaped. Meeting
  attendee lists also stop leaking an Outlook object per attendee, and a To/CC recipient with an
  empty SMTP address now falls back to the address Outlook shows instead of being left out.
- **A failed contact alias update leaves no temp file behind** and is logged with the note's path.
- **SlingMD keeps working when its log folder can't be created.** The log could fail to start if
  the AppData folder wasn't writable, and every later attempt to write a log line then failed with
  it. Logging now just stops quietly. Old logs are cleaned up one by one, so a locked one no longer
  stops the rest, and a failed clean-up is logged.
- **A contact note that couldn't be checked for is logged**, and only file-system errors are passed
  over; the next contact-link format is still tried.
- **Folders named after a name ending in a dot pointed at a folder that wasn't there.** A sender or
  recipient such as "Robert Smith Jr." keeps its dot in note and contact names, but Windows drops a
  trailing dot or space from a folder name, so a thread folder, a recurring-meeting folder or a
  per-note attachment folder was created without it while SlingMD kept linking to the dotted name.
  Those folders are now named without trailing dots and spaces from the start, and moving a note
  into a thread folder finds its attachment folder again. Links already written to a dotted folder
  name in older notes are not rewritten.
- **Emails with no conversation topic are grouped by their Outlook conversation index again.**
  SlingMD asked Outlook for the conversation index as text, but it is binary, so it never got one and
  these emails were grouped by subject instead. It now reads it as binary, and releases the Outlook
  object it reads it through. **Heads-up:** this changes the thread id for such emails, so slinging a
  new email of a conversation you slung before may start a new thread folder beside the old one.
  Existing notes are not changed or moved. Emails with a conversation topic (most of them) are not
  affected.
- **A retried sling of an email with no readable conversation id landed in a new thread folder each
  time.** The last-resort thread id was random; it is now a hash of the email's Internet message id
  (or its EntryID when that can't be read), so the same email always gets the same id. A random id is
  left only for an item Outlook can't read anything from at all.

### Internal
- **The pure helpers now build and test without Office.** Most of `Services/Formatting/` (and the
  `ContactName` and `FilenameSubjectRule` models) moved to a new `SlingMD.Core` library built for
  .NET Framework 4.7.2 and .NET Standard 2.0, which the add-in references. `SlingMD.Core.Tests` runs
  their tests with `dotnet test SlingMD.Core.Tests` on any OS, and CI runs it on Linux.
  `package-release.ps1` checks `SlingMD.Core.dll` for a stale publish as well.
- **The settings, the log and the last six helpers moved to `SlingMD.Core` too.** `ObsidianSettings`
  (with `AutoSlingRule`, `WatchedFolder`, `CalendarFolderInfo` and `AttachmentInfo`/`AttachmentStorageMode`,
  which it serialises) and `Logger` now live there, so `BodyCleanerService`, `SubjectCleanerService`,
  `ThreadIdHasher`, `FilenameSubjectNormalizer`, `TemplatePathResolver` and `ContactAliasWriter`
  followed. Namespaces are unchanged. `SlingMD.Core` now references Newtonsoft.Json 13.0.3, the
  version the add-in already ships. Their tests and the five settings-model test files run in
  `SlingMD.Core.Tests` as well (428 tests on Linux, up from 275); five tests that compared against
  literal `C:\` paths now build the expected path with `Path.Combine`, with the same value on Windows.
- **The auto-sling rules, the sling decision, task due dates, the batch report and the
  recently-seen set moved to `SlingMD.Core` as well.** `RuleEngine`, `SlingDecisionEngine`,
  `ReminderDueDateCalculator`, `BatchSlingReport` and `BoundedHashSet` had no Office dependency; the
  DTOs they use (`MailItemSnapshot`, `SlingDecision`, `TaskDueSettings`, `TaskDueDates`,
  `EmailSlingResult`) moved with them. Namespaces are unchanged. Their tests now run in
  `SlingMD.Core.Tests` too (485 tests on Linux, up from 431).
- **`ThreadService.GetConversationId` has tests** (`ThreadServiceConversationIdTests`), using Moq
  doubles of the Outlook `MailItem` and `PropertyAccessor`: topic, conversation index, subject,
  message-id and EntryID fallbacks, and the random last resort.
- **The SlingMD.Tests path tests no longer assume a `C:\` drive.** Fifteen tests in
  `AttachmentServiceTests`, `FileServiceTests`, `EmailProcessorTests` and `TemplateServiceTests`
  built their input paths from literal `C:\` strings (or relied on sub-second file times), so they
  failed when the suite was run under Mono on Linux. They now build paths with `Path.Combine` and
  `Path.GetTempPath`; the expected values are unchanged and the same on Windows. The WinForms test
  classes under `SlingMD.Tests/Forms/` carry `[Trait("Category", "WindowsOnly")]`. Test code only.
- **Templates, file handling and the clipboard formatter moved to `SlingMD.Core`** (first step of
  the engine / front end split; plan in `docs/ROADMAP.md`). `TemplateService`, `FileService`,
  `SubjectFilenameCleaner`, `ClipboardEmailService`, `ContactInteractionMode`, `IClock`/`SystemClock`,
  `MapiPropertyTags`, `ClipboardEmail` and `AttachmentSignals` had no Office, WinForms or COM
  dependency. `FileService`'s "could not launch Obsidian" message box now goes through a new
  `IUserNotifier` (Core), implemented by `MessageBoxUserNotifier` in the add-in, which every
  `new FileService(...)` in the add-in passes. Namespaces are unchanged. `FileServiceTests`,
  `TemplateServiceTests`, `TemplateServiceAppointmentTests`, `ClipboardEmailServiceTests` and
  `SubjectFilenameCleanerTests` run in `SlingMD.Core.Tests` too (572 tests on Linux, up from 521).
- **The email note is built in `SlingMD.Core`.** `EmailNoteEngine` takes an `EmailData` (plain values
  read from the `MailItem` by the add-in's new `OutlookEmailReader`) and produces the title, file
  name, front matter and note text; the code moved from `EmailProcessor` unchanged, and
  `EmailProcessor` now reads the email once and calls it. Thread grouping, attachments, contacts,
  tasks and the duplicate check are still in the add-in (see `docs/ROADMAP.md`).
  `EmailNoteEngineTests` pin the exact output on Linux (583 tests, up from 572). The duplicate
  check's id cache moved too, as `ProcessedEmailCache`, with `ProcessedEmailCacheTests` (589).
  The wait for a renamed thread note to be openable moved too, as `FileAvailabilityWaiter`, with
  `FileAvailabilityWaiterTests` (594).
- **The progress window and toasts sit behind Core interfaces.** `StatusService` moved to
  `SlingMD.Core` and drives an `IProgressView`; the add-in's `ProgressFormView` wraps the existing
  `ProgressForm`. `EmailProcessor`'s toasts go through `IToastNotifier`, implemented by
  `ToastFormNotifier` over `ToastForm`. Same windows, text and timing; `StatusServiceTests` (599).
- **`NotificationService` moved to `SlingMD.Core`** and shows its toasts through `IToastNotifier`;
  the add-in passes `ToastFormNotifier`. Same log lines, toasts and Toast/Silent behaviour;
  `NotificationServiceTests` (606).
- **`EmailProcessor`'s dialogs sit behind a Core interface**, `IEmailPrompts`: the error boxes,
  Obsidian countdown, task-dates prompt (its choice comes back as a `TaskDateChoice`) and new-contact
  confirmation. The add-in's `DialogEmailPrompts` wraps the same `MessageBox`, `CountdownForm`,
  `TaskOptionsForm` and `ContactConfirmationDialog`. Same text, buttons and timing.
  `AppointmentProcessor` now shows its task-dates prompt and new-contact confirmation through the
  same interface (optional constructor argument, default `DialogEmailPrompts`); same dialogs and
  cancel handling. Its other message boxes and countdown are still direct (see `docs/ROADMAP.md`).
- **File-name sanitising uses the Windows list of invalid characters on every OS**, rather than
  whatever the machine running it reports. The result on Windows is unchanged.

## [1.2.5.0] - 2026-10-22

### Added

#### Copy emails for an AI session
- **Copied emails use the same Markdown conversion as notes**, show real addresses instead of
  Exchange paths like `/O=EXCHANGELABS/…`, turn embedded-image references into `[image: …]`, and
  write an empty To/CC as `[]`.
- **New `Copy Email` menu** on the Sling ribbon. It copies the selected emails, or their complete
  threads, to the clipboard as plain text, with or without a metadata header per email. When the
  text is too large for the clipboard, SlingMD offers to save it as a UTF-8 text file instead.

#### Better email bodies
- **HTML emails are converted to Markdown** — headings, lists, links, bold/italic and quotes come
  through instead of Outlook's plain-text rendering. Tracking pixels are dropped.
- **Tables come through.** Data tables become Markdown tables; layout tables (signatures,
  newsletters) keep their cells apart instead of running words together.
- **Safe Links are unwrapped** to the original address, and a link whose text is its own address
  is written as a plain URL.
- **Inline images are saved and linked.** Images embedded in the body (screenshots, pasted
  pictures, signature logos) are saved with the attachments and the `cid:` references in the note
  point at the saved files.

#### Appointments
- **Meeting join links are captured.** The Teams, Zoom, Google Meet or Webex link in an invitation
  (Safe Links unwrapped) becomes a `meetingUrl` property and a *Join the meeting* line in the note,
  and is available to templates as `{{meetingUrl}}`.

#### New options
- **Fold quoted replies** (Email tab, off by default) — the quoted history under a reply goes into a
  collapsed *Earlier messages* callout, so thread notes stop repeating every earlier message.
  Forwards are never folded.
- **Always create a thread folder** (Threading tab, off by default) — files every email into a
  thread folder on its first sling, so a note never moves when a reply arrives.
- **Reuse duplicate attachments** (Attachments tab, off by default) — a file identical to one
  already saved (e.g. a signature logo) is stored once in `Attachments/Shared` and linked from there.
- **Put note in its attachment folder** (Attachments tab, off by default, *Subfolder per note* mode
  only) — the note and its files live together in one folder.
- **Show the saved note in File Explorer** (General tab, off by default) — after you sling an email
  or appointment, Explorer opens with the note selected. Together with turning off *Launch
  Obsidian*, this makes SlingMD usable for plain Markdown files without Obsidian; the README has a
  short *Using SlingMD without Obsidian* section, and the vault status and startup prompt no longer
  assume an Obsidian vault.
- **Copy note path to clipboard** (General tab, **on** by default) — after a manual sling the saved
  note's full path is on the clipboard.

#### Ribbon and right-click
- **Right-click to sling.** Emails, appointments and contacts have a *Sling with SlingMD* entry in
  their right-click menu; with several emails selected it runs Sling Multiple.
- **The Sling button names what it will do** — *Sling Email*, *Sling Appointment*, *Sling Contact*
  or *Sling Selected*. The label code existed but was never connected to the button.

#### Settings
- **New *More…* menu in Settings**: open the settings folder, export your saved settings to JSON,
  import them (handy when moving to a new PC), or reset to defaults while keeping the vault path.
  Imports and resets fill the window only; Save keeps them, Cancel discards them.

#### Feedback
- **Toasts no longer steal focus.** They stack instead of overlapping, grow to fit long messages,
  pause while the mouse is over them and close when clicked. Copy Email confirms with a toast
  instead of a dialog you had to dismiss before pasting.
- **Sling All Contacts asks first and can be cancelled.** It confirms how many items it will go
  through, shows progress with a Cancel button instead of freezing Outlook silently, and can no
  longer be started twice at once.
- **Batch progress with Cancel.** Sling Multiple and Complete Thread show one progress window
  ("Slinging 3 of 25") with a Cancel button, and the summary separates emails already in the vault
  from failures, listing each failure with its error.
- **First-run help.** Settings shows whether the vault path points at an Obsidian vault, Browse
  accepts the vault folder itself, and a missing vault at startup offers to open Settings.
- **Duplicate slings say so.** Slinging an email that's already in the vault shows a toast instead
  of appearing to do nothing.
- **Successful slings are confirmed** with a toast showing where the note was saved, when Launch
  Obsidian is off.

### Changed
- **New installs tag email notes `email` instead of `FollowUp`.** The follow-up tag stays on the
  task line, so `#FollowUp` again means "has a follow-up task". Existing installs keep their saved
  tags.
- **Tags are cleaned up for Obsidian.** A leading `#` is removed, spaces become `-`, and characters
  Obsidian doesn't allow in tags are dropped, so `Follow Up` or `#x` no longer produce broken tags.
- **New installs write ISO 8601 dates** (`2026-04-22T14:05:30`) so Obsidian Properties and
  Dataview read them as dates. Existing installs keep their saved date formats; change *Email Date
  Format* / *Appointment Date Format* to switch.
- **Contacts are matched by email address.** New contact notes store an `email` property, and a
  sender whose display name differs from an existing note's is linked to that note instead of
  getting a duplicate. Notes without `email` (including older ones) still match by name; notes
  slung from Outlook contacts already have it.
- **Long paths are shortened automatically.** Outlook isn't long-path aware, so the Windows
  `LongPathsEnabled` registry switch doesn't help the add-in; deep vaults and long subjects failed
  with *"The specified path, file name, or both are too long"*, mostly during Complete Thread.
  SlingMD now keeps every file path under 240 characters and every folder under 230 by shortening
  thread folder names and note names at a word break. The date prefix on thread notes is kept, and
  names that already fit are unchanged. Temporary thread note names use a 12-character hash
  instead of the full Message-ID.
- **Complete Thread no longer prompts for every email.** It now runs like Sling Multiple: no
  task-date dialog, contact prompt, countdown or Obsidian launch per email (tasks use your default
  days). Obsidian opens once at the end, on the thread's summary note.
- **Sling with several items selected** now hands off to Sling Multiple. It used to export only the
  first item, silently.
- **The thread summary note (`0-….md`) is written once and never rewritten.** Its content renders
  live through Dataview, so rewriting it only wiped anything you'd added. Changes to the thread
  template now apply to new threads only.
- **`Save Inline Images` is on by default for new installs.** Upgraded installs keep their saved
  value (off), so turn it on under *Attachments* to get images in your notes.
- **Thread folders reuse the existing folder** even when an older email of the conversation is still
  loose in the inbox, and new folders are named from the conversation topic rather than the first
  note's title. Subfolders without a `0-` summary note (batch-sling folders) are no longer mistaken
  for threads.
- **Standalone notes are written under the name they keep inside a thread**, so links to a note
  survive a later move into a thread folder. Moved notes bring their attachments with them, gain
  the `threadNote` property, and have their links rewritten.
- **Obsidian opens notes by their path from the vault root**, so notes in thread folders open
  correctly when the Inbox isn't the vault root.

### Fixed
- **Attachment links work with standard Markdown links.** With *Use Obsidian wikilinks* off, a file
  like `Q3 Report.pdf` produced a broken link; targets are now escaped.
- **The attachments list is tidier.** It's a bulleted list, and inline images already shown in the
  body (signature logos, pasted pictures) are no longer repeated there.
- **The Appointment Template File setting now works.** Appointment notes were always built from a
  fixed layout, so a custom template was ignored. It's now used whenever the file exists in your
  Templates folder; without one, notes look the same as before. Label lines left empty (e.g.
  `**Optional:**` with no optional attendees) are dropped.
- **Appointment recurrence reads `None`, `Series`, `Occurrence` or `Exception`** instead of Outlook's
  internal names like `olApptNotRecurring`.
- **A malformed daily-note link format no longer aborts an appointment export**; it falls back to
  `yyyy-MM-dd`, as emails already did.
- **Subjects with " - " no longer lose the separator.** A former default subject-cleanup pattern
  (`[-_\s]{2,}`) removed it and fused the words on either side ("Renewal Meeting - BOT DOC" became
  "Renewal MeetingBOT DOC"). It's removed from existing settings automatically on load.
- **A different email with the same subject, sender and minute no longer overwrites a note**; the
  new note gets a `_N` suffix.
- **A colliding note is never deleted when a note moves into a thread folder.**
- **A contact note that can't be read (locked, open in another app) is no longer overwritten.**
- **Contact aliases no longer add a UTF-8 BOM** that showed as a stray character in Obsidian.
- **One locked or unreadable inbox note no longer aborts an export** whose note was already written.
- **Background slings no longer pop a modal error per email** when the vault is offline; they log
  and toast instead. A failed auto-sling is also retried later instead of being marked done.
- **Obsidian opens the right file** when a thread rename can't track the new note.
- **Invalid custom date formats** in appointment and contact notes fall back to the defaults instead
  of aborting the export.
- **COM handles are released reliably on shutdown** and when monitored folders share a name.

## [1.2.4.0-alpha] - 2026-08-06

> **Alpha release — lightly tested.** The features below are verified by unit tests and code
> review, but have not been exercised against a live Outlook install. Expect rough edges, and
> keep a backup of your vault. Prefer [1.2.3.0](https://github.com/Caleb68864/SlingMD/releases/tag/v1.2.3.0)
> if you need a stable build.

> **You must uninstall 1.2.3.0 before installing this build.** The signing certificate changed
> (`CN=AzureAD\CalebBennett` → `CN=SlingMD Development`), because the previous one expired on
> 2026-03-22. ClickOnce treats a different publisher as a different product, so it will refuse to
> update in place. Remove SlingMD via *Settings → Apps* first, then run `setup.exe`. Your settings
> live in AppData and are not affected.

### Added

#### Choose a destination folder when slinging a single email
- **New `Ask Where to Sling` setting** (Email tab, **off** by default). When enabled, slinging one
  email opens a folder picker listing the subfolders under your Inbox folder, where you can also
  type a new one to create. *Skip* writes to the Inbox folder as usual; *Cancel* aborts the sling.
  Previously only a multi-email batch sling could choose a destination — a single sling always went
  to the configured Inbox folder. Resolves [#14](https://github.com/Caleb68864/SlingMD/issues/14).
- The chosen folder is applied to an isolated copy of your settings, so background and auto-slings
  running at the same time keep writing to the real Inbox.

### Fixed

- **Folder picker no longer crashes when the vault path is unconfigured.** A blank Inbox path
  reached `Path.GetFullPath("")`, which threw straight out of the OK handler. The picker now
  disables folder creation and explains why.
- **Folder picker no longer creates vault folders next to `OUTLOOK.EXE`.** When `VaultBasePath` was
  unset the Inbox path resolved to a *relative* path, silently creating folders in Outlook's working
  directory with no error. The picker now requires an absolute, well-formed path.
- **Empty folders are no longer left behind by a sling that writes nothing.** The picker creates the
  destination folder on OK, but a sling can still stop early — slinging an already-slung email hits
  the duplicate check and writes no note. Such a folder is now removed, but only if this run created
  it and only while it is still empty, so a folder you picked is never touched.

## [1.2.3.0] - 2026-07-20

- **Settings persistence fixed** ([#13](https://github.com/Caleb68864/SlingMD/issues/13)) — settings on the Contacts, Tasks, Threading, and Developer tabs now survive an Outlook restart. The Settings dialog no longer closes when a save fails; it reports the specific error instead
- **Attachments fixed** ([#12](https://github.com/Caleb68864/SlingMD/issues/12)) — real attachments are now saved under default settings
- **Atomic settings writes** — settings are written to a temp file and swapped into place, so an interrupted write can no longer truncate the file and silently reset every setting
- **Numeric settings clamped on load**, so an out-of-range value can no longer prevent the Settings dialog from opening
- **Resource leaks fixed** — Outlook COM objects (Explorer, Selection, MailItem, Session) and GDI bitmaps are now released across the ribbon, auto-sling, and bulk paths
- **Hardening sweep** — file I/O and path safety, exception and null safety in the export path, background-monitor thread safety, and input validation
- **Release packaging verifies binaries** — the packaging script rebuilds and refuses to publish unless the shipped DLL matches the freshly built one byte-for-byte

## [1.2.2.3-prerelease] - 2026-05-06

### Added

#### Searchable settings help + hover tooltips
- **New `Help` button** in the Settings dialog footer opens a pop-out `HelpForm` with a live search box, a TreeView grouped by tab, and a detail pane that formats Title / Summary / Description / Default / Tokens / Examples per entry. Uses the SlingMD icon in the title bar; `Esc` clears the search, `Down` focuses the tree.
- **ⓘ indicator glyph** on every labelled setting (and many checkboxes) as a visual signal that hover-help exists.
- **Rich hover tooltips** on every setting pulled from a single `SettingsHelp` registry — so the tooltip and the manual entry are guaranteed to stay in sync. Tooltip display time bumped from 5 s → 30 s to give time to read the Tokens/Examples tables.
- **`SettingsHelp` registry** (`Forms/SettingsHelp.cs`) — one `HelpEntry` per setting with Title, Summary, Description, optional Tokens dictionary, optional Examples list, Default. Adding a new setting means one new entry + one `BindHelp(id, label, ...)` call and it appears in both surfaces automatically.

#### Complete Thread icon
- Programmatically-composed button icon (Sling logo + green-check badge) rendered via `getImage` rather than an unreliable `imageMso` reference. Cached at startup and disposed with the ribbon; falls back to the bare Sling logo if compositing fails.

#### Maintainability review (sprint)
- **Continuous integration** — `.github/workflows/ci.yml` runs MSBuild + vstest on `windows-latest` for every push and PR to `main`.
- **AutoSlingService eligibility is now testable** — extracted `AutoSlingService.EvaluateEligibility(enableAutoSling, isShuttingDown, isAlreadyProcessed, currentUserAddress, snapshot, rules, decisionEngine)` static method returning an `AutoSlingEligibility` enum (`Disabled` / `AlreadyProcessed` / `ShuttingDown` / `SelfSend` / `NoMatch` / `Sling`). 10 new unit tests cover the guard chain.
- **`SubjectFilenameCleaner`** (`Services/SubjectFilenameCleaner.cs`) — composes the three-step subject pipeline (`SubjectCleanerService.Clean` → `FilenameSubjectNormalizer.Normalize` → `FileService.CleanFileName`) that used to be duplicated inline as private `CleanSubject` helpers in both `EmailProcessor` and `AppointmentProcessor`. 6 new tests.
- **`NoteTitleBuilder.BuildTrimmed`** — wraps `Build` + trailing-dash-and-space strip, so both processors can stop re-implementing the `TrailingDashSpaceRegex` post-pass. 3 new tests.
- **`Infrastructure/MapiPropertyTags.cs`** — single home for the four MAPI property-tag URIs (`PrSmtpAddress`, `PrConversationIndex`, `PrAttachContentId`, `PrInternetMessageId`) previously scattered as duplicate `const string`s across `ContactService`, `ThreadService`, `AttachmentService`, and `EmailProcessor`.
- **`IClock` now threads through every date-touching service** — `EmailProcessor` (cache TTL), `ContactService` (contact-note `created`), `AppointmentProcessor` (COM fallback), `AttachmentService` (year-month folder). Completes the testability story advertised by the previous refactor. Constructors accept an optional `IClock clock = null` that defaults to `SystemClock`.
- **`EmailProcessor` internal injection-seam constructor** accepting `FileService`, `TemplateService`, `ThreadService`, `TaskService`, `ContactService`, `AttachmentService`, `IClock`. Any null argument falls back to production wiring; tests can now substitute a single collaborator without subclassing the orchestrator.
- **`FlagMonitorService` and `FolderMonitorService` implement `IDisposable`**, delegating to their existing `Stop`/`StopWatching` methods so they can participate in `using` blocks and signal ownership of Outlook COM handles to static analyzers.
- **`TemplateService.LoadTemplate` is mtime-cached** — keyed on `(path, lastWriteTimeUtc)`, invalidates automatically on user edits to templates. Replaces `File.ReadAllText` on every render call (4+ reads per sling → at most 4 reads per template file).
- **Round-trip test** for `ContactLinkFormat` / `EmailDateFormat` / `ContactDateFormat` / `AppointmentDateFormat` proving each new customization setting survives `Save` → `Load`, plus a normalization test confirming blank values restore defaults.
- **Named constants** in `EmailProcessor`: `CacheTtlMinutes`, `MaxFileWaitAttempts`, `InitialFileWaitDelayMs` replace three unrelated literal `5`s and a bare `50`.
- **Logging on COM-read failures in `ContactService`** — 15 previously silent `catch (System.Exception) { }` blocks now emit `Logger.Warning` with the field name, making it possible to diagnose "my phone numbers stopped exporting" without attaching a debugger.

### Changed
- **`Services/Formatting/*` helpers marked `internal`** — all 14 pure helpers (`ContactLinkFormatter`, `ContactNameParser`, `DateFormatter`, `EmailAddressParser`, `FileNameSanitizer`, `FilenameSubjectNormalizer`, `FrontmatterReader`, `LegacyFilenameStripper`, `MarkdownSectionFinder`, `NoteTitleBuilder`, `SubjectCleanerService`, `TemplatePathResolver`, `ThreadIdHasher`, `UniqueFilenameResolver`) accurately reflect their project-internal scope now. Tests continue to compile via `InternalsVisibleTo`.
- `ContactService.GetShortName` → `GetFilenameSafeShortName` so it no longer name-collides with `ContactName.ShortName` (which is a semantic short name, not a filename-safe one).

### Fixed
- **`Complete Thread` returned every email in the inbox** instead of just the current thread — `ThreadCompletionService.CollectMissingFromFolder` had lost its per-item conversation-ID check. `FindMissingEmails` now requires a `Func<MailItem, string> getConversationId` delegate (the caller passes `ThreadService.GetConversationId`) and each item's computed ID is compared against the target thread.
- **`Complete Thread` ribbon button rendered without an icon** — `imageMso="ConversationSettings"` and `"TaskMarkComplete"` both failed to resolve on real Outlook installs. Replaced with a custom composited Sling + green-check badge delivered via `getImage`.
- **Signing key is no longer committed to the repo** — `*.pfx` added to `.gitignore` and the `SlingMD.Outlook_TemporaryKey.pfx` previously tracked in `SlingMD.Outlook/` was removed from tracking. Regenerate a fresh key locally via *Visual Studio → Project → Signing*.
- **Help button alignment** — `FlowLayoutPanel.WrapContents` set to `false` in the Settings footer so Save / Cancel / Help stay on one row, and `Help`'s `Margin` matches Save/Cancel's default padding so all three buttons share the same vertical baseline.

---

### Earlier on this branch

#### Added — customization settings (user-facing)
- **`ContactLinkFormat`** — format string that controls how `{{to}}`, `{{from}}`, `{{cc}}` recipients and appointment organizer/attendees are rendered. Default `"[[{FullName}]]"` preserves today's wikilink output; users can switch to `"@{FirstName}{LastName}"` for `@JohnSmith` At-People plugin mentions, `"@{FirstInitial}{LastInitial}"` for initials, etc. Tokens supported: `{FullName}`, `{FirstName}`, `{LastName}`, `{MiddleName}`, `{Suffix}`, `{DisplayName}`, `{ShortName}`, `{Email}`, `{FirstInitial}`, `{LastInitial}`.
- **`EmailDateFormat`** — .NET format string for `{{timestamp}}` and the email `date` frontmatter field. Default `"yyyy-MM-dd HH:mm:ss"`.
- **`ContactDateFormat`** — .NET format string for the `{{created}}` placeholder in contact notes. Default `"yyyy-MM-dd"`.
- **`AppointmentDateFormat`** — .NET format string for appointment `{{startDateTime}}`/`{{endDateTime}}` metadata and the body `**Start:**`/`**End:**` lines. Default `"yyyy-MM-dd HH:mm"`.
- **`FilenameSubjectPatterns`** — ordered list of regex find/replace rules applied after subject cleanup to canonicalize filenames (e.g. `"Re: Re: foo"` → `"Re_foo"`). Ships with the 11 rules SlingMD has always used; clearing the list restores the built-in defaults so users can't accidentally regress baseline behavior.
- **Settings UI** — new textboxes in the Contacts, Email, and Appointments tabs of the Settings dialog for `ContactLinkFormat`, `ContactDateFormat`, `EmailDateFormat`, and `AppointmentDateFormat`.

#### New contact template placeholders (SS-05)
- `{{firstName}}`, `{{lastName}}`, `{{middleName}}`, `{{suffix}}`, `{{fullName}}`, `{{displayName}}` now populate from a parsed `ContactName` so contact templates can render name parts individually.

#### Auto-sling, thread completion, date-range appointments (earlier in the branch)
- Folder-watching auto-sling with rule engine (sender / domain / category matchers) and a watched-folder list.
- Manual **Complete Thread** command that backfills missing emails in a conversation from the current folder and Sent Items.
- Custom **Save Date Range** dialog for exporting appointments in an arbitrary window alongside the existing "Save Today's Appointments".
- `Sent to Obsidian` Outlook category auto-applied to slung emails for visual tracking.

### Fixed
- `TemplateService.RenderContactContent` previously skipped the user's `ContactTemplate.md` when `_settings.ContactTemplateFile` equaled the default filename — the gate was inverted. Removed. The bundled `Templates/ContactTemplate.md` is updated to match the rich in-memory default so existing-default users see no visible change.
- `TemplateService.BuildFrontMatter` produced unquoted, seconds-less `date: 2026-04-21 14:05` for any `DateTime` frontmatter value (bypassing YAML escaping and the rest of the customization story). Now routes through `DateFormatter` with `EmailDateFormat`, properly quoted and escaped.
- `Helpers/FileHelper.cs` — deleted. It was a dead static helper with its own divergent `CleanFileName` (used `-` instead of `_`) that had no call sites anywhere in the codebase; risked confusion if anyone re-wired it.

### Changed — testability refactor
Thirteen pure, unit-testable helpers were extracted from the Outlook-coupled services so formatting and decision logic can be exercised without Outlook installed. Every orchestrator now delegates through these helpers:

| Helper (`Services/Formatting/` unless noted) | Replaces inline logic in | Tests |
|---|---|---|
| `DateFormatter` | `EmailProcessor`, `AppointmentProcessor`, `ContactService`, `TemplateService` | 8 |
| `SubjectCleanerService` | `EmailProcessor.CleanSubject`, `AppointmentProcessor.CleanSubject`, subject-cleanup legacy-pattern migration | 16 |
| `ContactNameParser` | New — drives `ContactLinkFormat` token resolution | 12 |
| `ContactLinkFormatter` | `ContactService.BuildLinkedNames` (×2), `EmailProcessor` sender link, `AppointmentProcessor` organizer/attendees | 15 |
| `NoteTitleBuilder` | Inline title-format construction in `EmailProcessor` and `AppointmentProcessor` | 17 |
| `ThreadIdHasher` | `ThreadService.GetConversationId` two MD5 branches | 14 (incl. 5 golden-hash pins locking historical thread IDs) |
| `FrontmatterReader` | 5 inline regex parses in `ThreadService.FindExistingThread` and `ThreadCompletionService` | 10 |
| `FileNameSanitizer` | `FileService.CleanFileName` post-cleanup pass (invalid chars, prefix strip, separator collapse) | 15 |
| `FilenameSubjectNormalizer` | Duplicated 15-line Re_/Fw_ collapse + ColonSpace block in both processors | 12 |
| `TemplatePathResolver` | `TemplateService.BuildTemplateCandidatePaths` (4-location search) | 9 |
| `EmailAddressParser` | `AutoSlingService.ExtractDomain` + `ContactNameParser.ExtractLocalPart` | 13 |
| `MarkdownSectionFinder` | `ContactService.FindSectionStart` | 11 |
| `UniqueFilenameResolver` | Duplicated `while (File.Exists) { _N++ }` loop in `AttachmentService` and `AppointmentProcessor` | 10 |
| `LegacyFilenameStripper` | 3 inline regexes in `ThreadService.ResuffixThreadNotes` | 13 |
| `ReminderDueDateCalculator` (`Services/`) | `TaskService` due/reminder math, `AppointmentProcessor` appointment-task reminder | 8 + 5 clock-injected integration tests |
| `SlingDecisionEngine` (`Services/`) | `AutoSlingService` (swapped direct `RuleEngine.ShouldAutoSling` for matched-rule-returning helper) | 10 |
| `IClock` / `SystemClock` (`Infrastructure/`) | `DateTime.Now` in `TaskService` and `AppointmentProcessor` — now mockable via `FakeClock` | — |

#### Supporting infrastructure
- `ObsidianSettings.FilenameSubjectPatterns` default list is mirrored in `FilenameSubjectNormalizer.BuiltInDefaults`, with a pin test asserting the two stay in sync.
- `RuleEngine` gained `Match(...)` that returns the matched rule; `ShouldAutoSling` is now a thin wrapper over `Match(...) != null`.
- New DTOs under `Models/`: `ContactName`, `MailItemSnapshot`, `SlingDecision`, `TaskDueDates`, `TaskDueSettings`, `FilenameSubjectRule`.

#### Test coverage
- Total unit-test count grew from 163 → **356** (+193) across 15 new test files.
- All existing orchestrator tests (`EmailProcessorTests`, `ContactProcessorTests`, `AppointmentProcessorTests`, `TaskServiceTests`, `ThreadServiceTests`, `FlagMonitorServiceTests`, `FolderMonitorServiceTests`) continue to pass without modification.

## [1.1.0.7]

- **Contact Slinging** — export single contacts or your entire address book to Obsidian with rich detail notes (phone, email, company, address, birthday)
- **Appointment Contact Linking** — after exporting an appointment, attendees are checked against vault contacts; existing managed notes are refreshed, new contacts offered via dialog
- **Unified Sling Button** — main Sling button now handles emails, appointments, and contacts; dispatches based on selected item type
- **Obsidian Launch on Contact Export** — single-contact export now launches Obsidian for immediate feedback, matching email behavior
- **Unified Contact Template System** — one `RenderContactContent()` path for all contacts; custom templates get all 13 placeholders regardless of source (email or slung)
- **ContactNoteIncludeDetails Setting** — toggle `## Contact Details` section on/off for slung contacts in Settings > Contacts
- **"Sling All Contacts" Ribbon Button** — bulk-export entire address book with progress tracking and summary dialog
- **Contact Confirmation Dialog Clarity** — Cancel button renamed to "Skip Creating Contacts" for clearer intent
- **Custom Templates Documentation** — README now documents all template types, available placeholders, and includes example custom contact template
- New `ContactProcessor` orchestrator, `ExtractContactData()`, `CreateContactNote(ContactTemplateContext)` overload
- 12 new tests (87/87 total passing)

## [1.1.0.1] - 2026-03-13

### Added
- **Appointment Processing** — full pipeline for exporting Outlook calendar appointments to Obsidian markdown notes, mirroring the existing email export flow
- **Appointment Ribbon Integration** — "Save Today's Appointments" button in the Sling ribbon for bulk-exporting all of today's calendar items; "Sling" button in the appointment inspector for single-item export
- **Recurring Meeting Threading** — recurring meeting instances are automatically grouped into thread folders with summary notes, reusing the email threading pattern
- **Companion Meeting Notes** — optional blank meeting note created alongside the appointment note for capturing real-time meeting notes, linked bidirectionally
- **Appointment Task Creation** — configurable task creation for appointments (None / Obsidian / Outlook / Both), using the same TaskService pipeline as emails
- **Appointment Templates** — dedicated `AppointmentTemplate.md` and `MeetingNoteTemplate.md` with full template variable support (attendees, location, recurrence, resources, etc.)
- **ContactService Meeting Extensions** — `BuildLinkedNames`, `BuildEmailList`, and `GetMeetingResourceData` methods for extracting attendee information from appointments
- **TemplateService Appointment Support** — `AppointmentTemplateContext` (17 properties) and `MeetingNoteTemplateContext` for rendering appointment and meeting note content
- **Tabbed Settings Form** — settings dialog reorganized from a single scrollable form into 8 focused tabs (General, Email, Appointments, Contacts, Tasks, Threading, Attachments, Developer)
- 10 new appointment-related settings: `AppointmentsFolder`, `AppointmentNoteTitleFormat`, `AppointmentNoteTitleMaxLength`, `AppointmentDefaultNoteTags`, `AppointmentSaveAttachments`, `CreateMeetingNotes`, `MeetingNoteTemplate`, `GroupRecurringMeetings`, `SaveCancelledAppointments`, `AppointmentTaskCreation`
- 13 new tests across 4 test files covering appointment settings validation, processor logic, contact meeting methods, and template rendering (75/75 total tests passing)

### Fixed
- Settings form last row on every tab stretched to fill remaining space — added explicit `AutoSize` RowStyles with a `Percent` filler row to all tab `TableLayoutPanel` layouts
- Settings form displayed the default Windows icon — now loads `SlingMD.ico` from embedded resources for the title bar

## [1.0.0.124] - 2026-03-13

### Fixed
- Corrupt or malformed `ObsidianSettings.json` no longer crashes the add-in on startup; safe defaults are loaded instead ([#6](https://github.com/Caleb68864/SlingMD/issues/6))
- Settings now persist correctly across Outlook restarts and Sling operations ([#6](https://github.com/Caleb68864/SlingMD/issues/6))
- Fatal export errors no longer fall through into contact creation or Obsidian launch
- Canceling the task-options dialog no longer disables task creation for the rest of the Outlook session
- Thread summary notes (0-file) DataviewJS query now correctly scopes to the thread folder instead of producing a `SyntaxError: Invalid or unexpected token`
- Thread discovery now parses both second-precision (`yyyy-MM-dd HH:mm:ss`) and legacy minute-precision (`yyyy-MM-dd HH:mm`) date formats
- Frontmatter is now YAML-safe when email metadata contains double quotes, backslashes, or embedded newlines
- Attachment links now resolve correctly for same-folder, per-note-subfolder, and centralized attachment storage modes
- Exporting into a fresh vault with a missing inbox folder no longer throws during duplicate detection or cache initialization
- Contact notes now use `## Communication History` heading with a working DataviewJS query for email history ([#4](https://github.com/Caleb68864/SlingMD/issues/4))

### Added
- Customizable markdown templates for email notes, contact notes, task lines, and thread summaries via Settings ([#8](https://github.com/Caleb68864/SlingMD/issues/8))
- Regression test coverage for corrupt-settings fallback, task-state reset, missing inbox handling, thread date compatibility, frontmatter escaping, and attachment-link generation
- VSTO build/test prerequisite documentation in README

## [1.0.0.121] - 2025-12-15

### Fixed
- Outlook settings persistence improvements
- Contact history heading alignment

## [1.0.0.44] - 2025-03-15

### Added
- Automatic email thread detection and organization
- Thread summary pages with timeline views
- Configurable subject cleanup patterns
- Thread folder creation for related emails
- Participant tracking in thread summaries
- Dataview integration for thread visualization

### Improved
- Email relationship detection
- Thread navigation with bidirectional links

## [1.0.0.14] - 2025-02-01

### Added
- Follow-up task creation in Obsidian notes
- Follow-up task creation in Outlook
- Configurable due dates and reminder times
- Task options dialog for custom timing

## [1.0.0.8] - 2025-01-15

### Added
- Initial release
- Email to Obsidian note conversion
- Email metadata preservation
- Obsidian vault configuration
- Launch delay settings
