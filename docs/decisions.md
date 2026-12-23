# Decisions

Small reversible decisions made during development. Owner decisions are marked.

## 2026-12-23, v0.11.2 (T-53)

- Owner decision: a text in a CSV that begins with `=`, `+`, `-`, `@`, a tab or a carriage return gets an apostrophe in front. One function, `Export-CsvFile`, writes every CSV export of the window and the command line; a test fails when another place does. Texts are changed, values of a type (numbers, dates, periods) are not. A log column is a text, so `-` in the column `event` of a protocol log is changed too: a rule by column would have to know every table. The text PowerShell makes of a whole row tells which cells to look at: 50000 rows of 20 fields take about 5 seconds on Windows PowerShell 5.1 instead of 13, without protection 1. The apostrophe is not a complete protection where Excel splits a CSV at semicolons; the README says to import with the comma.
- `operator-log.csv` is written as before: it is a log, not an export, and the program reads it back.
- Summary: "Top 20 Senders" comes from `Get-SenderStatistics`, the function of the table By Sender, over one folding of the events; "By Server" from the reads themselves, one per server. Equal numbers are sorted by the name of the sender.
- `LoggedBy` is a field of its own, always the last. `ServerHostname` is not corrected: it is a field of Exchange, and scripts read it. The server an event was asked from is known for sure, so nothing is guessed. A search without `-Server` names the server of the session behind the command, or this computer. The column is on the Message Tracking tab, hidden like the other extra ones. The tooltip of Recent errors still shows `ServerHostname` as Server: its read has no `LoggedBy`, and a new field there would change that export. Follow has the field too and compares 20 fields now instead of 19; the added one is the same for all events of a server.
- A share is asked for its attributes before a log is read. `Test-Path` answers no to every failure, so a dead server looked like a wrong path. Windows error 67 (no such share) stays "not found": it is also what a mistyped name gives. Of a path with a wildcard the folder before it is asked.
- "No connection" belongs to the connected server because every command goes through its session. The names of the servers asked are kept as "no data from ...". An error that Exchange reports about another server, while the session is good, stays with that server.
- The protocol of a hop is everything after `with` up to the next keyword (`id`, `for`, `via`, `tls`, `from`, `by`) or `;`, without comments, because mail systems put comments and several words there.
- The folder of settings and operator log is set in a test file in the line after the load, and `tests/Isolation.Tests.ps1` reads all test files for it. A switch in `lib/Monitoring.ps1` for the tests would have changed the program for their sake.
- The speed of Follow in the real window is compared with work of the test itself on the same number of rows, before and after. The time by the clock is kept, not that of the processor, or waiting would not be seen.

## 2026-12-23, v0.11.1 (T-52)

- Owner decision: a red icon in the head of every table and panel with problems. This replaces two entries of v0.10.0: "only the badge beside Jobs, no marks in the headings" and "the Dashboard keeps its texts on the page". The badge with the number stays.
- One place draws the icons, `Show-ShellProblems`, from the same store as the badge and the list. A tab only ties its icon to a table once; it cannot show or hide it.
- The place of a hidden icon stays reserved, so the buttons of the head do not move when it comes or goes.
- Where one head serves several tables (the modes of Logs, the lines of Reports, the three results of Header Analyzer) there is one icon. It speaks of the open table; the problems of a hidden mode are counted by the badge.
- The certificates and the connector bindings are read together but have heads of their own, so they report apart. A certificate that was not read concerns both.
- Alerts of the Dashboard: that a server was not read is no alert but an entry in Problems. The rules (`Test-TransportAlerts`) are unchanged and could still make alerts of it, but the Dashboard, their only caller, asks them only about what was read.
- The head of Alerts with incomplete data and no alert is `none in what was read`, in the colour of a warning. A real alert keeps its own label; the icon beside it says that more may be missing.
- The Alerts panel has entries for everything the alerts are built on. They have the same server and reason as those of the other panels and merge with them, so the number does not grow.
- The status lines of the Dashboard, the queues and Recent errors give the number of problems and no reasons (the last two agreed with the plan). Other status lines are as before.

## 2026-12-23, v0.11.0 (T-50)

- Follow holds no session. Every read is a job of its own that gets the position and returns the new rows together with the next position; the window takes both or neither. A failed or late read therefore leaves neither a gap nor a double.
- One helper of the window for all tables (`gui/Follow.ps1`), one file for the reads (`lib/Follow.ps1`). The reads use the slot of the load or search they replace, so an answer that is not wanted any more is dropped by the existing rules.
- The jobs are quiet: the job log has only their failures, and they do not hold up the auto-refresh.
- Interval 10 s, `FollowIntervalSec` in the settings, not below 5: every read of message tracking opens a remote session. After failures 10, 20, 40, 60 s.
- Position in a log: the byte after the last whole line, per file, with the first 255 bytes as its mark, so another file of the same name is recognised. The two newest files of each kind are always opened, because the folder shows an old length of a file that is open. A file is opened with sharing for reading, writing and deleting.
- An unfinished last line waits. Only when a newer file has taken over and the line has not grown since the read before, it is taken as it is.
- Follow on Logs begins 256 KB before the end of the newest file: the operator sees the latest rows at once, and a log of 10 MB is not read for that. One read takes 4 MB; the rest comes at once with the next one.
- Tracking position is per server: read whole up to a time, and the events of the last 5 minutes before it. A server that fails does not hold up the others and is read from its own position later.
- A repeated event is one whose 19 fields are all equal. Equal events inside one answer are different events and are counted, so two real ones are not merged.
- Limit of 5000 events in one answer. An answer that reaches it is not used, because it does not say which events are missing; the period is halved until the answer is whole. The rest is told as a limit in Problems, and the head says up to when it was read.
- When the overlap alone holds more events than one answer (more than 5000 in 5 minutes), asking for it with every read would stand still. The two questions are then separate, each with a place of its own: new events forward from `Through`, and every period once more when it is 5 minutes old, from `Late`. Both move on with every read, because a period is made smaller until it fits, whatever the usual number of questions (8) is. The cost is each event read twice, however long the overlap. After a long gap a period that is old enough at its first reading is not read again.
- The overlap stays 5 minutes. Measured in the lab with a tail on both servers: a tracking event was in the file after 0.2 s in the middle, 0.4 s in 95% of the cases and 8.1 s at worst (two busy minutes of the host, which held up the tail too), far below a fifth of the overlap, 60 s. A wider period now and then is therefore not read.
- Tables have `RowHeaderWidth` 0. Follow may fill a table for the first time while its tab is hidden, and the rows made then got an empty row header, 6 px to the right of the others.
- The switch listens to `Checked` and `Unchecked`, not to `Click`: a screen reader sets it without a click.
- Another filter while Follow is on reads again from where Follow began. To filter only from now on would leave rows in the list that do not match, or lose those that did not match before.
- Sorted by a column, the list stands still and counts new rows; the button removes the sorting. A sorted list has no end to go to.
- A change of Scope ends Follow on Message Tracking only: the logs are read from a path and do not depend on it.
- 5000 rows are kept. What was cut off is counted in the head; `Load & Parse` or a search still reads everything.
- After a failure the rows stay, unlike those of a failed load: they are not the answer to another question. A gap that Follow knows of stays in Problems as long as its rows are on the screen.
- After Disconnect the read that still waits for the silent server is forgotten; it does not hold up Follow on the next connection.

## 2026-12-23, v0.10.0 (T-51)

- Owner decision (replaced in v0.11.1): only the badge beside Jobs, no marks in the headings of the tables. The number is that of the open tab, after merging: what the list shows.
- Owner decision: an invalid regex answers what was typed, so it stands beside the Pattern field and not in the list. An unknown DNS name is a result: it stays in the text of the result and in the line of the head.
- Owner decision: the entries of DNS and Header Analyzer stay after Disconnect as long as their result is there. All others go with Disconnect and with a new connection.
- One way for all tabs: a view gives `Problems` and `At`, the tab hands it to `Set-ShellProblem` after every read, a good one too. A good read has no problems, so it clears those of its table; no tab clears anything by itself.
- An entry is a server and a reason. The names of the servers are taken out of the texts of the reads (`EX1: down; EX2: down`), because these texts still serve the reports, the CLI and the status line. A text that names no known server belongs to the connected one, a text about local files to this computer or to the host of the UNC path.
- One server has one name in the list: connected by its full name and listed by the short one, it is told by the name of the list, when exactly one server there has that first label.
- The list is a modal window, opened by a click. Jobs and auto-refresh go on behind it, and it follows them.
- A table that was not read says `Not read at <time>, see Problems` in its own area. When a part answered and gave no rows, the text is that nothing was found but not everything was read.
- (Replaced in v0.11.1) The Dashboard keeps its texts on the page; its problems count for the badge.
- Warnings at the start: the cmdlets of the Exchange Management Shell are proxies of a remote session whose warnings go to the console past `3>&1`, `*>&1`, `-WarningVariable` and a PowerShell object of our own (tried in the lab). Only `-WarningAction SilentlyContinue` keeps the console clean, and with it the text does not come at all. So the call at the start is silent, and the Connect job, which uses the snap-in, reads the list of servers and gets the warnings as objects.
- The warnings are one entry per object: a line belongs to the server name in it, lines without a name to the object before, repeated lines are left out. The name is looked up in the list, not in English words. They are shown on the Dashboard tab until the next connection.
- Only inside the Exchange Management Shell with the snap-in. On a workstation these warnings never reached the console and are not read; a damaged server shows itself there by the reads that fail for it.

## 2026-12-23, v0.9.3 (T-48)

- Owner decision: the logs of the Frontend connectors get a log type of their own. The source of the folders is `Get-FrontendTransportService` (`ReceiveProtocolLogPath`, `SendProtocolLogPath`, `ConnectivityLogPath`; Microsoft Learn, "Set-FrontendTransportService" and "Configure protocol logging"), confirmed in the lab. This replaces the entry of v0.8.5 that such a path is entered by hand.
- The names are the existing ones with `Frontend` before them, because Exchange calls its connectors "Default Frontend ..." and the role `FrontendTransport`. The existing types keep their names and stand first.
- Send has a Frontend type too: the folder is written by default on every server, and it is where one sees what the Front End service passed on to a mailbox server. Connectivity as well, in its own mode and in the text search: same format, one more path. The Routing folder of that service and the logs of the Mailbox Transport services are not offered.
- The Front End service is read for the server the transport service has named. When this fails, the other paths stay good; the reason stands beside the Frontend types only. A service without a path is "has no path", as with the other types.
- Frontend Receive Protocol: state, question and change are of the receive connectors with the role `FrontendTransport`; Receive Protocol: with the role `HubTransport`. One function decides for both (`Get-ServiceReceiveConnector`). A connector whose role is neither `HubTransport` nor `FrontendTransport` by name (empty, a bare number) counts as not read and makes the list unknown instead of short. The change looks at the role again: when a named connector has left the service, none is changed.
- Owner decision, 2026-12-23: Receive Protocol is narrowed to the connectors of the Transport service. Up to 0.9.2 it named and changed the Frontend connectors too, although they write into another folder. The lists and the question say "transport service receive" or "frontend receive", and the question of Receive Protocol points to the other type.
- The state line splits the receive connectors (`Recv: 0/2 | Frontend recv: 2/3`) instead of counting all: a sum of both beside a list of one service would not fit it. It is the place where one sees, with any type open, that there are Frontend connectors as well. An unread role gives `?` for both.
- Edge Transport servers: Microsoft Learn says that their receive connectors are in the Transport service, but `TransportRole` is documented only for Mailbox servers ("Receive connectors", "New-ReceiveConnector"). The one statement found is by a user in Microsoft Q&A (question 669648): the default connector of an Edge server has the role `HubTransport`. With that role Receive Protocol works there as in 0.9.1. With any other role the list is NOT READ and names the connectors, and Enable and Disable change nothing, unlike 0.9.1; reading logs is not affected. Not tried, the lab has no Edge server.
- Frontend Send Protocol has no Enable and Disable. That log follows `IntraOrgConnectorProtocolLoggingLevel` of the Front End service, a setting of the server and not of a connector; the panel shows the level. Changing it would be a new kind of change. Send connectors that go through the Front End service follow their own level (Send Protocol).
- `Get-FrontendTransportService` is in the list of commands exported for the background jobs. A command that the server does not offer is left out by `Export-PSSession` without an error (tried in the lab), so the connection does not depend on it.

## 2026-12-23, v0.9.2 (T-49)

- The session and the runspace of a finished job are closed by runspaces of their own (`Start-AsyncCleanup`), not in the thread of the window. While the server is silent Windows waits 20 to 40 s for each. The answer of the job is shown before that. A job in clean-up is not a running one: it holds up neither the auto-refresh, nor a Connect, nor closing.
- Limits: from 10 clean-ups that are not done the auto-refresh waits and says so; at 30 a read or an action is refused with the reason, and a refused action is logged as FAILED, not started. Connect and the DNS check always start, so that there is a way out. The limits hold back new starts: what already runs then still ends and is cleaned up. A clean-up holds about 2 MB. In normal work none is left after a moment.
- A session that is closed into silence stays on the server until its own timeout and counts for the 18 sessions an account may have at a time. After 21 jobs were cut at once and several other cuts the lab server refused new sessions for about 7 minutes, the last time about 15 minutes after the big cut. The program cannot close them any more; 0.9.1 left them as well. The limits of clean-ups are not derived from the 18.
- The clean-up closes every session, a disconnected one too. It was left alone before because closing it may connect again; in the background that wait does not matter.
- The mark beside Connect turns red, `No connection: X (since hh:mm:ss)`, when a job of this connection ends without an answer: no session could be opened, or the connection broke in its last command. The words fit a silent server and one that refuses the session (no rights, too many sessions); the reason in the status line tells which. An error the server itself sends is an answer. It stays possible to read, act, connect and disconnect.
- The mark is green again when a job that was started after the loss gets an answer; the status line says `The connection to X is back`. An answer to an earlier job proves nothing. The start of the newest answered job is kept: a command sent before it says nothing when it fails later, so a read that hung in a short cut does not turn the mark red after others were answered. A failed Connect to another server leaves it red.
- The mark can be only as fast as Windows: a command that was already sent when the server went silent is given up after 20 to 65 s, a new session after about 21 s, and a job of several commands tells what it learned when it ends (a Dashboard refresh alone took 105 s in the lab; the auto-refresh reads the queues beside it and knew after 22 to 63 s). Until then the mark is still green and the status line says that jobs run. No separate probe is sent: it would be one more request to every server all the time, and a slow answer is not a lost connection.
- Without the remoting module (Exchange Management Shell) the jobs have no such session and nothing is told about it, so the mark is not followed there and cannot show a false loss. The errors stand on the tabs, and an action whose RPC call breaks stays FAILED there.
- The reason on the tabs is that of `New-PSSession`, `no connection to the server: ...`. Before each command the proxy looks at the state of the session it already has; that is a local object, and nothing is sent. When no session can be opened, the later commands of the same job fail at once instead of waiting 21 s each.
- Operator log: `UNKNOWN` when the connection broke while the command ran, because the server may have done it (a transport error, or the id `PowerShellNetworkFailedStartDisconnect`); `FAILED: no connection to the server` when there was no session, so nothing was sent. Per message or connector, not for the whole action. A cut in the reading check after Retry Queue does not undo its success.
- `Dashboard refreshed` appears only when everything was read. Otherwise `Dashboard INCOMPLETE, not read: <parts>: <reason>` or `Dashboard not read: <reason>`. The errors of Queues say `INCOMPLETE` in the status line too.
- Closing the window waits for nothing. The unfinished actions are logged first. When the window is gone, the process gives the sessions up to 5 s to close on the server and deletes the module folders. Then it ends, but it can live longer than those 5 s: Windows waits until calls that cannot be interrupted have returned. What is still open ends with it, and the server drops it by its idle timeout. In the lab the process was gone 16 s after the click with a silent server (0.9.1: also 16 s, 15 of them with the frozen window).
- `ExchangeTrace.ps1` behaves as before: the session check belongs to the jobs of the window.

## 2026-12-23, v0.9.1 (T-47)

- The old window (`ExchangeRetry.WinForms.ps1`, `lib/AsyncRunnerWinForms.ps1`) is removed; 0.9.0 is the last version that has it. The entries below about "the old window" and "both windows" describe the versions of their time.
- A start that cannot work names the reason and what to do. `ExchangeTrace.ps1` is named as a help meanwhile only where the window alone is what fails: it needs `lib/Core.ps1` and the same PowerShell, so a copy with a file of `lib/` missing gets the advice to copy the whole folder again.
- What only the old window used is gone from `lib/`: `Select-RowByText`, `Resolve-TrackingEnd`, `Get-LogReadView`, `Format-AlertText`, `Get-AlertsUnavailableView`, and the text that `Get-DashboardData` wrote beside its figures. Checked for each: no call and no mention of the name in a string in the window, in a scriptblock of a job, or in `ExchangeTrace.ps1`, which loads only `lib/Core.ps1`.
- The requests have one mode. `-WithTable`, `-WithProbe`, `-WithFailures`, `-PerConnector`, `-Detailed` and `-Literal` chose between the two windows; what they switched on is now the only way. `Set-TransportLogging` refuses a call without names of connectors instead of changing all of them.
- `Get-TransportReportData -Failures` stays optional: `ExchangeTrace.ps1` asks for a report without it, and the text for "no agent log on this server" differs with it. The text of the CLI must not change here.
- The settings `WindowWidth`, `WindowHeight` and `SplitterPositions` belonged to the old window. They are ignored when read and are not written any more. Whoever goes back to 0.9.0 finds the old window in its first size; server, scope and the size of the new window stay.
- Functions that neither window nor the CLI called before this task stay where they are, because removing them has nothing to do with the old window: `Disconnect-ExchangeRemote`, `Get-ExchangeQueues`, `Trace-ExchangeMessage`, `Get-RecentErrors`, `Get-TransportRuleReport`, `Get-CertificateReport`, `Get-CachedData`, `Set-CachedData`, `Clear-Cache`, `Get-OperatorLog`, `Clear-OperatorLog`.

## 2026-12-23, v0.9.0 (T-46)

- `ExchangeRetry.ps1` is the entry of the new window itself, not a script that calls another one, and `ExchangeRetry.Wpf.ps1` is gone without a forwarder. One window with two names would have to be explained and tested for ever, and only 0.8.x used the second name. README says to change shortcuts.
- The old window is `ExchangeRetry.WinForms.ps1`, unchanged but for its title and the texts that name the file. All tests of its code stay and read the new name. When it goes is a decision of the owner (step 15).
- The entry has no parameters, as before. It used to swallow whatever was written after its name; now it says that this is ignored. It says only how many words were ignored and shows none of them, because any of them may hold a password (`-Password=...`).
- No WPF, no STA, a missing file, a window that fails: each has its own reason. The old window is named only where it can work: its file is there, and what is missing is neither WPF nor a file of lib/. "An action may be unfinished" is said only when the window was open; before that a damaged copy is the likely cause, and the advice is to copy the whole folder. The printed commands have `-ExecutionPolicy Bypass`, because the default policy of a client refuses every script. The text goes to the console and into a message box, because the console of "Run with PowerShell" closes at once. Without STA the script does not start itself again: only `-MTA` leads there, and a second process would lose the environment of the Exchange Management Shell.
- Retry Selected, both windows: Exchange resumes only messages in status Suspended (Microsoft Learn, "Procedures for messages in queues"). The status is read first, only suspended messages are sent to Resume-Message, and the outcome counts the others as "not suspended and left as they were" (yellow, `SKIPPED` in the operator log). This adds one Get-Message per message and no new effect on the server. When the status cannot be read, or is PendingSuspend, Resume-Message is sent as before and the outcome says that its effect is not known.
- Retry Selected in the lab (Exchange SE, a queue in Retry): its messages have the status Ready, not Retry, so the hint to use Retry Queue comes for both. Resume-Message on a message that is not suspended gives no error and changes nothing, which is why the old "processed" could not be believed. A message suspended a moment ago can still be PendingSuspend; for it the outcome is "sent", and the lab server did resume it.
- A finished job removes the session its remoting module opened (`Get-PSSession | Remove-PSSession` in the job's runspace) before the runspace is closed. Closing the runspace alone kept about 2 MB and 20 handles per job for good; half an hour of auto-refresh (184 jobs) took the window from 331 to 1415 MB, with the removal from 314 to 371 MB and level for the last 15 minutes. Both windows had this since the remoting module came. With the snap-in, on an Exchange server, there is no session and there was no growth. A session in state Disconnected is left to the closing of the runspace, because removing it may first try to connect again, and this runs in the UI thread. Measured with a server that went silent during a refresh: the session is still Opened, and the UI thread waited 21 to 42 s per job, with this clean-up and without it alike (then in the closing of the runspace). To be fixed by closing the session outside the UI thread.
- Owner decision, 2026-12-23: in the new window the button is Resume Selected (menu: Resume), because "Retry" promises an attempt that Exchange offers only for a whole queue. Its question, status and outcome say Resume too (`ResumeMessage: 1 resumed`). The old window keeps its label and texts. The operator log keeps the action name `RetryMessage` in both, so that old and new entries can be searched together.
- Dashboard, Queues, Message Tracking, Logs, Diagnostics: a request that cannot start puts the mark of the running one back as it was before the click, because the earlier job still runs and its answer is still shown.

## 2026-12-23, v0.8.5 (T-45)

- Logs: one tab, three modes (Q1). Each mode keeps its own type, path, filter, rows, head and failure; only Max files is one field for all. A table per mode, so sorting, widths and selection stay when the mode changes.
- A path the window has filled in is replaced when the server or the type changes. Any other path is the operator's and stays, also over a Connect: the head names the path the rows came from. The old window empties it on Connect unless the type is Custom. Choosing a type puts in its path in both windows.
- Logs can be read without a connection from a path entered by hand, as in the old window. An answer that comes after a Connect is dropped all the same.
- The text search has the field Max files too (50 at first, the fixed limit of the old window). Reaching it is said in red in all modes: the old window did not say it.
- A read stops at 50000 rows and says in which file. The old window has no such limit and stands still over a large folder. Measured on 5.1 in the lab (generated receive logs, 9 fields): 50000 rows load in 17-18 s, the longest pause of the window is 0.5 s, sorting takes 0.3-0.5 s, an export 1.2 s, and the program needs 410 MB, or 870 MB with all three modes full. 100000 rows load in 34 s with an export pause of 3.2 s and 1.4 GB: too much beside other tools on a server, so the limit stays. The real receive logs of two days in the lab have 32000 rows.
- The filter of Protocol looks at the whole line first and splits only lines that can match: 50000 rows are filtered in 4 s instead of being slower than a load without a filter. The rows are the same; the old window keeps its way.
- Browse starts in the folder the shown rows were read from, a share as well. Any other path is not handed to the dialog of Windows: with a server that does not answer it stood still for 53 s in the lab. This can still happen when the server has gone away since the rows were read.
- A change of the logging that never comes back keeps Enable and Disable locked, because its outcome is unknown. The way out is to start the program again: closing it writes UNKNOWN for each connector into the operator log.
- The columns of a log shrink with the window down to a least width of their own, all of them together fit into 1280. Before that a time could not be read there.
- The path of the server is that of the transport service (`Get-TransportService`), as in the old window. Connectors of the front end ("Default Frontend ...") write below `TransportRoles\Logs\FrontEnd\ProtocolLog`: that path is entered by hand, or found with Browse. In the lab the receive path of the server has no files at all although two connectors log.
- Files whose rows have no `#Fields` line before them are named in red: their rows were left out silently.
- An invalid regex is searched as plain text, as in the old window, and the head says so in red.
- A column of a log is one of numbers only when every value in it is a whole number without leading zeros. Everything else is the text of the log; the times stay as Exchange writes them (UTC).
- The columns are those of all files together, in the table and in the export. The old window takes those of the first row.
- The filter of Connectivity waits 250 ms after a key. It goes over up to 50000 rows.
- The lines around a match and, in the other two modes, every field of the selected row stand below the table. The old window has this pane only in Log Search.
- F5 loads or searches again in the open mode. The old window has no F5 there.
- Enable and Disable are separate buttons (Q5) and read the state first. In a mixed state Enable changes only the connectors that do not log. The toggle of the old window stays as it is and offers only Disable then.
- Connectors are changed one by one, and one that fails does not keep the others from it (`-PerConnector`). The old window stops at the first. The operator log has one entry per connector with the target `organization\name` or `server\name`; the old window writes one entry for all.
- When a connector of the question is gone by the time of the change, none is changed, and each is logged as FAILED.
- Answering No is not logged, as on Queues.
- The log paths reach a tab by an action of their own (LogPaths), like the accepted domains.
- `Set-GridTable` does not look for selected rows when none was selected: with 50000 rows that took most of the time.
- The filter of Protocol is plain text in the new window, in any case, as in Connectivity (`Parse-SmtpProtocolLog -Literal`). In the old window `*`, `?` and `[` stay wildcards: `[10.0.0.5]` finds nearly every row there, and `[abc` fails the load.
- The state of the logging is read after every Connect, as in the old window. A failure is said on the panel only.
- A running change holds the buttons Enable and Disable until it has ended itself, also over Disconnect and a Connect to another server; the panel says so. Its outcome appears there with the name of its server. When a later line stands there, it comes in a box. The state is then read again on whatever server is connected, because send connectors belong to the whole organization.
- The question of Enable and Disable comes after a read. It is not asked when another tab, mode or window is open by then or the cursor is in a field, because a typed "y" would answer Yes. The panel says that nothing was changed.
- `-PerConnector` needs a protocol log and names. Without names it changed all connectors. A connector whose change failed without an error text is FAILED with "no reason given", not OK.
- `-MaxRows`, and `-MaxFiles` of the search, are refused without `-WithTable` instead of being ignored.
- Two differences reach the old window, both in the shared parsers. A `#Fields` line with a single name now gives a column of that name; before, the column was named after its first letter. An empty name in it (`a,,b`) now costs only its own column, whose values are left out; before, it failed the whole read, good files included.

## 2026-12-23, v0.8.4 (T-44)

- Header Analyzer: any change of the text empties the result, not only the next Analyze. Rows of one message can never stand beside the text of another (B10). The old window keeps them until Analyze.
- Header Analyzer has no Clear action: it asks no server, so Connect and Disconnect leave it alone. The same goes for the DNS result and the typed domain, as in the old window.
- DNS, new window only: every query is judged on its own. "No such name" and "no such record" are answers; a time out, a refusal or a server failure is not, and the part is named in the head and in the text as not read, with the health "Incomplete". One MX query comes before the rest, because a silent resolver would let every query wait for its time out. A name the resolver does not know is said in the head: it looked like a domain without mail records. A silent DKIM selector does not count once another one has the record; a DMARC percentage that is no number is shown as it stands, where the old window sees no record. The old window reads and says what it did.
- Certificates: the new window asks for those of the connected server (`-Server`). Where the Exchange snap-in is registered the cmdlet without it reads the computer it runs on, whatever server was entered. The old window does not pass it.
- Agents and the agent log have no server parameter and come from the server the session runs on. The head of AgentLog, Pipeline and Full says so. That server is this computer where the snap-in is registered, because the jobs load it, and the connected server elsewhere; whether the window itself has the cmdlets does not matter.
- A server on which no agent ever logged has no agent log folder, and Get-AgentLog fails (seen in the lab; an ordinary mailbox server is like that). For the new window this is an answer: AgentLog and Full are not incomplete, the text says that there is no agent log. The old window shows the error as before.
- Back pressure, both windows: over a remote session the diagnostics are an object, and the report had an error of the program itself instead of them (seen in the lab). Now their text is in the report. For a server that is not reached the cmdlet raises no error but answers with one inside the diagnostics; the new window counts that, and an empty answer, as a part not read.
- Certificates over a remote session have no Services. An empty cell reads as a certificate without services, so the new window says "not sent by the server". The old window leaves the cell empty.
- Certificates whose connector bindings could not be read are INCOMPLETE in the head. The old window says so only in the text below.
- The card of a rule is found by the place of the rule in the read list, not by its name, and says from which server and when it was read, because it stays open over the next read.
- Reports: one list, 5 slices and 9 reports (Q2). The slices share one job and one failure. Every report keeps its own last text until the server changes, so a text is never shown or saved under the name of another report. The old window has one text field for all.
- A second report drops the answer of the first (one slot, as in the old window). The first then shows its earlier result with the earlier time, or none.
- `Get-TransportReportData` can also return the list of parts it could not read. The text is unchanged. Without the list a failed section far down in Full was easily overlooked.
- What is missing is named first and explained after it, because the line may be cut. More than four servers are a number in the head.
- The period can be chosen for the slices only. Beside a report stands the time it is about.
- The accepted domains reach a tab by an action of its own (Domains). They come after Connected, when the tabs have been read already.
- The new window does not change the export: values that begin like a formula are written as they are, as in the old window. Whether they should be neutralised is open (owner decision).
- Nothing on these tabs is read by Connect or auto-refresh, as in the old window.

## 2026-12-23, v0.8.3 (T-43)

- Start and End are one text field each, `yyyy-MM-dd HH:mm`, with a calendar for the day. A field that is no time, or Start after End, is not searched: the reason stands beside the fields and the rows stay.
- The head of the table names the search the rows answer (period, filters, time), because the fields may have been edited since.
- The jump from Queues starts the search itself. It clears Sender, Recipient, Subject and EventId, and Start goes to three days before the message or error (two days of retries and some reserve), End follows the clock (decided by the leading session on the night mandate of the owner). The old window only fills in the Message-ID and opens the tab.
- "Track in Message Tracking" needs exactly one selected message with a Message-ID.
- The highlight follows the first selected row, also with the arrow keys. The old window highlights on a click and takes it back on a second one. Events without a Message-ID are never highlighted together.
- Four levels colour the EventId cell (error, warning, notice, delivered) instead of twelve colours of the old window: the highlight has the row for itself.
- Message path and cross-server trace open in windows beside the main one that do not block it. A trace that failed opens the same window with the reason.
- The key of an event in the table is made of nine columns, and events equal in all of them get a number: the log has events of one message with the same time and name.
- The chosen columns are not saved, as in the old window. Tracking is not searched by auto-refresh, as in the old window.
- After the review: the head names the servers that were asked, and what is missing begins with the reached limit and the server names, because the line may be cut. The message path repeats both: its window outlives the table.
- Both windows: a cross-server trace that got as many events as it asked for says so, keeps events of one second that differ in recipient or connector (one of two failed recipients was dropped before) and leaves events of one second in the order of the server. The times of a message path are written `yyyy-MM-dd HH:mm:ss`.
- Old window: Export CSV writes through the same function as Export, so the text of an error names the file and a missing folder is created.
- A typed time is a local one, as the clock is: without the kind the server would take it as its own time zone.

## 2026-12-22, v0.8.2 (T-42)

- The target of an action (queue or messages, NDR, connection) is read from the tab once, at the click. The question and the job are made from the same values; nothing is read from the screen after the answer.
- A connection that changed under the open question cancels the action, also when it is the same server again (S3, as in the old window). Such an action is not in the operator log: nothing was sent.
- An action that was confirmed but whose job could not start is logged as "FAILED, not started", in both windows.
- The table of messages always belongs to the selected queue: selecting a queue reads it (after 250 ms, so the arrow keys do not start a read per row), no selected queue means no messages. The old window reads on a double click.
- Enter in the question means No. The old window keeps its default, Yes.
- The outcome of the last action has a line of its own on the tab. The status line is overwritten by the refresh a second later.
- When every message is selected and a refresh brings a new one, the new one is not selected.
- Recent errors: the choice to hide them is kept, but a window lower than 800 opens with them hidden without changing that choice.
- After the independent review, in both windows (decided by the leading session on the night mandate of the owner): a message the job said nothing about is logged as UNKNOWN and makes the outcome an error, before it was silently left out; an operator log that could not be written is said beside the outcome, before only in Jobs; line breaks in a sender or subject are blanks in the question, so mail cannot add lines to it.
- While an action runs its line says "running...": the outcome of the action before must not be taken for the new one.

## 2026-12-22, v0.8.1 (T-41)

- "All clear" of the new window is not green when a panel below is red: the last hour below the threshold or not read, connectors not read. These are listed as "Check" and the header says "none, but check". The alert rules themselves are unchanged and shared with the old window (found by the independent review).
- The Dashboard is the pattern for read-only panels only. One assignment replaces the rows, so a table with actions or many rows is built in the job and gets its selection back by key (plan 3.2, 3.3).
- A tab of the new window is drawn by one assignment: a function of `lib/Views.ps1` returns one object with texts, rows and levels, the XAML binds to it. A typo in a binding is silent, so a test compares every binding with the object. This is the pattern for the other tabs.
- "Not connected", "failed" and "data" are the same object with other values. Whatever is on the screen comes from the last one, so nothing of an earlier read can stay.
- The view is built in the window from the answer of the job, not in the job: it has at most a few hundred short rows, and the old window uses the same request.
- Connectors stand below Queues, not across the bottom as in the mockup: that saves the height 1280x720 does not have.
- Alerts are sorted with the worst first (the old window has them in the order of the checks): the list scrolls after four lines. The header counts them.
- While a refresh runs, the earlier figures stay with their time and "Refreshing..." beside it. After a failure they go.
- Refresh without a connection only says so. The old window starts a read that must fail.
- No export: the old Dashboard has none, Ctrl+E gives the same text.
- The mouse wheel over the retry table moves the page when the table has nothing to scroll. WPF gives the wheel to the table in any case, and at 1280x720 the page stood still under the mouse (seen in the lab).
- Table cells have no tooltip by default any more. The last error has one, because its cell shows less than the value (Q12). The rule "tooltip only on a cut cell" comes with step 9.

## 2026-12-22, v0.8.0 (T-40)

- Connecting, disconnecting and closing moved from the old window to `lib/Connection.ps1`, and the old window calls them there. Two copies of the module switch and of its failures would drift apart. The old window keeps its texts, colours and order of calls.
- The new window has no page for the operator yet, only a line of text that says where to work. The table for the mouse test is added by the lab script, not by the program.
- A tab gives the window a set of named actions (Clear, Connected, Auto, Refresh, Export, Find, Reset). Keys, auto-refresh and a change of the server know nothing else about a tab.
- Log paths and accepted domains are read after Connect although no tab shows them yet: the order of the reads is the one of the old window, and steps 11 and 12 find them in `$script:App`.
- One background thread posts one piece of work every 200 ms: it polls the jobs and starts the auto-refresh when it is due. The next one is posted only after the last one has run.
- After the independent review: a tab that fails does not keep the others from being emptied or read, its error is shown afterwards. Closing waits at most 5 seconds for running jobs together; a job inside a call that cannot be interrupted is left to end with the process, and its module folder is removed by the next start.
- Reading and writing `settings.json` is locked between the windows of one user. A file that cannot be read as JSON is kept as `settings.json.bad` before the defaults replace it.
- The screen under the title bar decides about the size of the window, not the main one.
- Message boxes are posted, also the one for an empty server name. There is one way to open them, and it never holds up the polling.
- The running jobs are shown as text without a moving bar: no animations, for RDP (docs/gui-wpf.md, section 5).
- The Jobs panel is closed at the start; whether it was open is not kept.
- An error in a handler goes to Jobs and to the status line, the window stays open.
- A window that opened maximized because the screen is small is saved as maximized. On a larger screen it opens maximized once more.
- `Escape` is passed on after it emptied the filter: it also closes an open drop-down list.
- The table styles are in the theme already. The rule "tooltip only on a cut cell" comes with the first real table (step 9).

## 2026-12-22, v0.7.12 (T-39)

- Every Connect and Disconnect starts a new generation, also a Connect to the same server: the operator confirmed an action for what was on the screen before it.
- One slot per place on the screen: a later request of the slot replaces the earlier one. The dropped job still runs to its end on the server; only its answer is ignored (log level STALE).
- Actions have no slot. Their outcome always goes to the operator log; the tab is refreshed when the window shows the same server, also after a reconnect to it.
- An action whose confirmation outlived the connection is not run, and is not moved to the new connection either. The operator starts it again.
- Connect and Disconnect empty every tab that shows the connected server. Header Analyzer and the DNS result do not depend on it and stay, so does a path typed for `Custom...` and the domain typed for DNS.
- Inside the Exchange Management Shell the Connect job checks the name with Get-ExchangeServer. Without a registered snap-in the background jobs have no Exchange cmdlets there, so the remote way is used.
- When a message job fails as a whole, or the window closes while an action runs, the operator log says UNKNOWN, not FAILED: some messages may already be processed. Closing does not ask.
- `EXCHANGE_SERVER` wins over the server of the last run: it is set on purpose.

## 2026-12-22, v0.7.11 (T-38)

- A failed read empties the table, the export data and the context of its tab. The reason and the time stand on the tab; the old rows are not kept "for reference", because nothing marks them as old.
- The three log tabs have a line above the table for the reason. It is hidden while there is nothing to say, so the tabs look as before.
- Log files that were not read are listed by their path below the folder that was read (five at most) and the counter says INCOMPLETE. When none could be read the load has failed. The CLI is unchanged: it writes one error per file.
- After a Connect the log path fields are emptied until the paths of the new server arrive. A path typed for `Custom...` in Log Search stays. An answer of the server connected before is dropped, also a failure.
- Log files are looked for in subfolders on PowerShell 5.1 too. Before, `\*` with `-File -Recurse` found only the top folder there; PowerShell 7 always read the subfolders.
- A Cross-Server Trace where servers did not answer still opens its window, with their names above the table.
- When the alert evaluation fails, alerts found before the failure are not shown either: UNAVAILABLE is for the whole list.
- The job runner calls the window in this order: log line, number of running jobs, callback. A callback may keep a dialog open, and the indicator must not run meanwhile.

## 2026-12-22, v0.7.10 (T-34)

- SEND is a hand-over, not the end: a later POISONMESSAGE, a DROP without recipients or a DEFER cancels it, a later DELIVER wins again. A DROP that names the recipient and FAIL stay final.
- POISONMESSAGE and DROP without recipients do not cancel the SEND of a recipient that the server of the event never had (its RECEIVE, EXPAND and REDIRECT events name others): one recipient left for the internet, the other was lost on EX2, so the message is Partial.
- An event without recipients does not touch a recipient that the server of the event has already sent on and did not get back: that copy is no longer its to lose. Otherwise mail that left for the internet turned Failed, or Pending for good. When the RECEIVE of that server is not in the data, only recipients whose SEND went to it are affected.
- A SEND logged after the loss or the DEFER does not hide it when it is the hand-over to the very server that lost or deferred the message: the sender logs SEND only after the next server has accepted. A next hop logged as an IP address may be that server, so it does not hide the loss either, unless the sender got the message back in between. A DEFER that names only the next hop says nothing about who holds the message, so the retry to that hop is a delivery.
- A replaced address with nobody known behind it stays a Pending recipient, also when the group members appear only in DELIVER events: without the EXPAND it is not known whether that was all of them.
- An unread server list makes every "(All Servers)" figure incomplete, but does not block the connection: the connected server is still read.
- The grid may not select a row by itself. After a tab is shown or gets the focus with nothing selected, the automatic selection is undone; a click, a key or a refresh of a selected row keeps working.
- A failure in one Statistics table fails the whole load: one empty table among full ones would read as "no mail".

## 2026-12-22, v0.7.9 (T-33)

- A DROP whose every status is `250 ... RESOLVER.GRP.Expanded` or `RESOLVER.FWD.Forwarded` is not a failure: Exchange logs it for the group or the forwarding mailbox after the mail went on to the new addresses (seen in the lab). Any other DROP stays Failed.
- An empty group (expanded, no members) counts as Delivered with 0 recipients: nothing is left to wait for, and it does not change the rate over recipients.
- POISONMESSAGE counts as Failed until a later delivery of the same message, for example after the poison queue was released.
- A reached result limit is a visible note, not an error: the CLI exit code stays 0. A server that did not answer is an error: exit code 1.
- After a refresh the selection stays on the same queue. When that queue is gone, or a failed read emptied the grid before, nothing is selected, so the next action cannot hit another queue. The first load right after Connect, behind another tab, still marks the first row: the grid does it itself when it is shown.
- The server field and `-Server` for a remote connection take only a host name, FQDN or IPv4 address, because the value goes into `http://<server>/PowerShell/`.
- Protocol logging toggle: Disable when any connector of the selected type logs, otherwise Enable for all of them. Send connectors are changed for the whole organization and the prompt says so.

## 2026-12-21, v0.7.8 (T-32)

- Owner decision A: a message with some recipients delivered and some failed is Partial; the delivery rate is over recipients; the 95% alert uses it.
- A message with a recipient that has no outcome yet stays Pending, even when other recipients already failed or got it: Partial and Failed describe finished messages only (agreed with the plan).
- Statistics By Recipient and By Domain are unchanged: they already work per recipient.

## 2026-12-21, v0.7.7 (T-31)

- DROP counts as not delivered (Failed) for the recipients it names, or for every recipient still pending when it names none. Exchange logs DROP for messages removed without an NDR (spam, completed moderation requests); for the sender such mail did not arrive.
- PROCESS counts as delivered: Exchange logs it when a message was processed successfully and no DELIVER follows (for example system and moderation messages).
- EXPAND and RESOLVE use RelatedRecipientAddress (group, address as sent); Trace-ExchangeMessage now keeps that field. Older data without it leaves the group or alias Pending.
- Events with neither MessageId nor InternalMessageId are each a separate message.
- CLI exit code: 0 also when a search finds nothing (not an error), 1 for any error, including one failed report section.
- Message with several recipients and some failures: the rule stays "any failed recipient = Failed" until the owner chooses (question in T-31). Superseded in v0.7.8.
