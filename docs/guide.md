# ExchangeRetry in detail

How the window and the figures behave, for operators and for whoever changes the code. The overview is in the [README](../README.md).

- [The tabs in detail](#the-tabs-in-detail)
- [Requirements](#requirements)
- [Starting the window](#starting-the-window)
- [Where is it now](#where-is-it-now)
- [The old window](#the-old-window)
- [Problems](#problems)
- [Follow](#follow)
- [A server that goes silent](#a-server-that-goes-silent)
- [Resume of a message](#resume-of-a-message)
- [Command line sessions and exit codes](#command-line-sessions-and-exit-codes)
- [Delivery figures](#delivery-figures)
- [Message Tracking EventId Colors](#message-tracking-eventid-colors)
- [Transport Pipeline Coverage](#transport-pipeline-coverage)
- [Async Architecture](#async-architecture)
- [Project Structure](#project-structure)

## The tabs in detail

The window has seven tabs. The nine tabs of the window before 0.9.0 are all in them, see [Where is it now](#where-is-it-now).

| Tab | Description |
|-----|-------------|
| **Dashboard** | Transport health at a glance: alerts, delivery rates (1h/24h), queues, connectors. Covers **all transport servers** in scope |
| **Queues** | Queues with retry/suspend/resume, their messages with retry/suspend/remove and an outcome per message, filtering, auto-refresh, and **recent errors** (FAIL/DEFER/DSN) |
| **Message Tracking** | Search `Get-MessageTrackingLog` with filters across **one or all servers**. **Color-coded EventId** (failed, deferred, DSN, delivered), all events of the selected message highlighted, **column chooser**, **CSV export**, Show Message Path, Cross-Server Trace. **LoggedBy** is the server whose log has the event; `ServerHostname` is the field of Exchange, for SEND it names the next hop and for some events nothing |
| **Logs** | Three modes. **Protocol**: SMTP Send/Receive logs, protocol logging on and off. **Connectivity**: connectivity logs. **Text search**: regex search in any transport log. The **Frontend** types are the logs of the Front End Transport service (`Default Frontend ...` and the other connectors that clients and other mail servers reach first). Paths come **from the Exchange configuration**, UNC paths work, and the **active .LOG held open by the transport service** is read too |
| **Header Analyzer** | Received hops with delay highlighting, SPF/DKIM/DMARC results, **ARC chain**, **multiple DKIM signatures**, TLS detection, X-Headers and notable headers. Needs no connection |
| **Diagnostics** | **DNS**: MX/SPF/DKIM/DMARC and **Autodiscover** with **internal (system DNS) and external (public resolver) views** side by side, needs no connection. **Transport Rules**. **Certificates** and the connectors that use them |
| **Reports** | 9 reports: Full, Queues, Connectors, AgentLog, RoutingTable, DSN, Summary, Pipeline, BackPressure. 5 statistics tables: by sender, recipient, domain, hour, connector. Counts are messages, not tracking events (By Connector also shows events); sizes in **MB** |

- **EMS Auto-Detection** - detects Exchange Management Shell, loads snap-in into runspaces, auto-discovers local server
- **Server Scope** - auto-discovers all Exchange transport servers on connect. "(All Servers)" truly aggregates: per-server cmdlets (`Get-Queue`, `Get-MessageTrackingLog`, `Get-ExchangeDiagnosticInfo`) are queried on every server and merged; an unreachable server is skipped with a warning instead of failing the whole operation
- **Log Path Auto-Detection** - queries `Get-TransportService` for configured log locations, converts to UNC for remote access
- **Locked-Log Reading** - log parsers open files with `FileShare.ReadWrite`, so the current .LOG being written by the transport service is readable; unreadable files are skipped with a warning
- **Async Architecture** - all Exchange operations run in PowerShell runspaces. The tab says that it is reading, the status line how many jobs run, and **Jobs** there opens the job console
- **Export** - Queues, recent errors, Message Tracking, Logs, the hops of Header Analyzer and the statistics tables to CSV or JSON, a report to a text file. **Export CSV** in Message Tracking writes only the columns chosen there. Dashboard and Diagnostics have no export
- **CSV and Excel** - a text that begins with `=`, `+`, `-`, `@`, a tab or a carriage return gets an apostrophe in front in every CSV file, or Excel would take it for a formula, and the sender of a mail writes its subject. The window shows the text as it is. Numbers and dates are not changed. Values such as `+` and `-` in the column `event` of a protocol log get the apostrophe too. **JSON** has the data exactly as they are: take it for scripts. Excel opens a CSV by double click with the list separator of Windows; where that is a semicolon (Russian settings, for example) it cuts the lines at other places, and a cell may begin in the middle of a text. Import the file there with the comma as delimiter
- **Exchange Compatibility** - cmdlet usage verified against on-prem Exchange 2013/2016/2019/SE (no cloud-only parameters)

## Requirements

- Windows PowerShell 5.1 (the windows are checked on it) or PowerShell 7+
- For the window: Windows with a desktop and .NET Framework (WPF); not Server Core
- On-prem Exchange 2013 / 2016 / 2019 / Subscription Edition
- Exchange Management Shell (EMS) or remote access to Exchange server
- Kerberos authentication to Exchange

## Starting the window

When launched inside **Exchange Management Shell**, the tool:
1. Auto-detects EMS and loads the Exchange snap-in into async runspaces
2. Auto-discovers the local Exchange server name
3. Auto-connects and populates all log paths from transport config
4. Navigate tabs to monitor and manage transport
5. **Jobs** in the status line opens the job console, with the start, the end and the error of every operation

The script takes no parameters. Anything written after its name is ignored, and the console says so. It starts from any folder, from the Exchange Management Shell, with `powershell.exe -File`, and by a right click, **Run with PowerShell**. If it cannot start, a message says why.

- Opens with 1680x1000, or maximized when the screen is smaller. Size and position are kept; a position on a monitor that is gone is dropped.
- If the display scale is changed while the window is open, the picture gets blurred: start the program again.
- Not on Server Core, which has no desktop: use the CLI there, or run the window on a workstation.

`EXCHANGE_SERVER` in the environment fills the server field. It comes before the server of the last run; without both, the local server is used inside the Exchange Management Shell.

Files downloaded from the internet carry the Mark-of-the-Web and are blocked by
the RemoteSigned execution policy. The scripts unblock themselves on first run,
but if the main script itself refuses to start:
```powershell
Get-ChildItem -Recurse -Filter *.ps1 | Unblock-File
# or for a single session:
powershell.exe -ExecutionPolicy Bypass -File .\ExchangeRetry.ps1
```
By a right click, **Run with PowerShell**, Windows first asks whether to open a blocked file; it does not ask any more once the files are unblocked.

## Where is it now

| Tab of the old window | Now |
|-----------------------|-----|
| Dashboard | **Dashboard** |
| Queues | **Queues** |
| Message Tracking | **Message Tracking**; Message Path and Cross-Server Trace open in windows of their own |
| Protocol Logs | **Logs**, mode **Protocol**; protocol logging has a button each for Enable and Disable |
| Log Search | **Logs**, mode **Text search** |
| Header Analyzer | **Header Analyzer** |
| Diagnostics: DNS, Transport Rules, Certificates | **Diagnostics**, a page each |
| Diagnostics: Connectivity Logs | **Logs**, mode **Connectivity** |
| Statistics | **Reports**, the lines By Sender to By Connector in the list on the left |
| Reports | **Reports**, the same list |

## The old window

**0.9.0 is the last version with the old window** (WinForms, nine tabs). If you still need it, take the whole folder of 0.9.0 and keep it beside the new one. Both versions use the same settings file and the same operator log; only the size of the old window is not kept any more once 0.9.1 has saved its settings. Please report what makes you go back.

A new version copied over the folder of an old one does not remove files that are gone. Delete the files named under **0.9.1** in [Version](../CHANGELOG.md): the old window still opens with the new `lib`, but its actions on messages stop without a word. Shortcuts to `ExchangeRetry.Wpf.ps1` (0.8.x) have to be changed to `ExchangeRetry.ps1`.

## Problems

What a tab could not read is not written over its tables. **Problems: N** in red, beside **Jobs** in the status line, says how many problems the open tab has; without a problem it is not there. A click, or Alt+P, opens the list. The same list opens from the **red icon in the head** of every table and panel that was not read completely, by click or with Tab and Space; its tooltip says how many entries concern this table. The icon goes away with the next good read.


- One entry per server and reason, with the tables it concerns and the time of the last try. The same reason in three tables is one entry.
- A lost connection is one entry of the server the window is connected to: the others are asked through it, so nothing is known about them. The entry names the servers whose data is missing. What Exchange itself says about another server stays with that server.
- A reached limit of rows, a part that was not read, and a warning of Exchange about a damaged server object are entries too.
- **Copy all** puts the list on the clipboard. While it is open the auto-refresh goes on, and the list follows it.
- An entry goes away when the same table is read well, and with Disconnect or another connection. A warning about a damaged server object stays until then: it comes from the list of servers, which is read only when connecting. DNS and Header Analyzer need no connection: their entries stay with their result.

A table that was not read at all says so in its own area, `Not read at 10:15:02, see Problems`, so it does not look like a table without rows. On the Dashboard every panel has its icon; **Alerts** lists real alerts only, and says `All clear` only when everything was read. Otherwise the head is `none in what was read`, or `UNAVAILABLE` when nothing was. The status line gives the number of problems, not the reasons. Answers to what you typed stay beside the field: an invalid regex, a wrong time, a DNS name that does not exist. The outcome of an action, the questions, the operator log, the reports and the job console are as before.

## Follow

**Follow** on Logs (Protocol and Connectivity) and on Message Tracking shows new rows as they are written, with the filters of the tab. It is a switch of its own, separate from the auto-refresh; the status line says `Following: ...` on every tab while it is on.

- **Beginning.** Logs: the last 256 KB of the newest file of each kind, then everything that is added. Message Tracking: the events of the last 15 minutes, or from **Start** when that is later, for the servers of **Scope**; **End** follows the clock.
- **Interval.** Every 10 seconds; `FollowIntervalSec` in the settings file changes it, 5 is the lowest. A read never starts while the one before still runs. A new row appears after the time Exchange needs to write it, plus up to one interval, plus the read itself. Exchange keeps the lines of the protocol and connectivity logs in memory for a while (usually less than a minute in our lab, 95 seconds at worst), tracking events are in the file at once.
- **Another filter** while it is on: press the button (Load & Parse, Search) or Enter. The rows are read again from where Follow began, so none that match the new filter is lost, except those of a log file that appeared and was deleted meanwhile. The Connectivity filter works while you type, as before.
- **The list** goes on with the new rows. It stands still while you have scrolled up, selected a row or sorted by a column; **N new rows, go to the end** counts what came meanwhile and brings you back, without selection and sorting.
- **The latest 5000 rows** are kept. The head says how many older ones were cut off. Exports take what the table has.
- **A new log file** of the hour or by size is picked up, the rest of the old one first. The service can go on writing, renaming and deleting its files. A file that is gone, has become shorter or was replaced is an entry in **Problems**, because rows may be missing there. So is a clock that was set back, or the end of summer time, for Message Tracking. Events of that time may then be shown twice.
- **A failure** leaves the rows on the screen; **Problems** says why and since when data is missing. When the server or the file is back, Follow goes on from where it stopped. While a source fails it is asked less often, up to once a minute.
- **Late events.** Tracking events may reach the log late and out of order. Follow looks again at the last 5 minutes and leaves out what is there already, so an event may be up to 5 minutes late (in our lab 95% were there within half a second, the worst after 8 seconds while the host was busy). **One that comes later than that is not shown, and Follow cannot know that it is missing: a search finds it.** A late event stands at the bottom with its own time.
- **Many events.** One answer holds at most 5000 events per server. When there are more, the period is divided until every answer is whole, nothing is skipped, and what is left comes with the next reads at once. While it is behind, the head says `catching up, read up to 10:15:02` and **Problems** names the server. On a server with more than 5000 events in 5 minutes a late event may appear some minutes later than elsewhere, because new events go first.
- It ends when the log type, the path, the server or **Scope** (Message Tracking) is changed, when End is fixed, with Disconnect and with the window. The rows stay, except after a change of the connection.

## A server that goes silent

When the connection to the server is lost without an answer (a dropped VPN, a server without power), the window stays usable. A read that runs then ends after 20 to 65 seconds, a Dashboard refresh after up to about two minutes, and the tab gives the reason Windows reports. Until the first of them has ended the mark is still green, because nobody knows yet.

- **The mark** beside Connect turns red: `No connection: <server> (since 10:15:02)`, also when the server is there but refuses the session; the status line gives the reason. It turns green again with the first read that was started after that and got an answer: the next auto-refresh, or F5. Without either it stays red also when the server is back.
- **The status line** says what was not read; `Dashboard refreshed` appears only when everything was.
- **The Logs tab** reads the files of a server directly. A server that does not answer there is `no connection to the server`, with the text of Windows; `Log path cannot be read` that it or this computer refused, with the reason; `Log path not found` that the folder is not there. The answer about a silent server can take minutes: Windows itself waits that long for a share (27 to 82 s in the lab, up to 281 s in the window), and the program asks once.
- **An action** (Suspend, Resume, Remove, Retry, protocol logging) that is cut off while the command runs is `UNKNOWN` in the operator log: the server may have done it, look at the queue when it is back. `FAILED: no connection to the server` means that nothing was sent.
- **Closing the window** does not wait. The process ends a little later, without a window: about a second normally, about 16 seconds in the test with a silent server, longer while a call cannot be interrupted.
- Finished jobs close their connection in the background, which takes 20 to 40 seconds each while the server is silent. From 10 of them on, auto-refresh pauses; at 30, reads and actions are refused with that reason until some are done. Connect and the DNS check always work.
- **After the return** the server may refuse new sessions for some minutes. It does not know that the old ones are gone, and Exchange allows an account 18 at a time by default (`PowerShellMaxConcurrency`). The mark stays red then and the reason says so (`ActiveRunspaces: 18/18`); this also holds up other tools and windows of the same account. It passes by itself, in the lab after about 15 minutes.

This is about the window on a workstation. Inside the Exchange Management Shell the cmdlets run without such a session: a lost server is seen only in the errors of the tabs, the mark does not follow it, and an action whose call to another server breaks is `FAILED` in the operator log, not `UNKNOWN`. Look at the queue there too before repeating it.

## Resume of a message

**Resume Selected** (called Retry Selected in the old window) resumes messages that were suspended. Exchange has no command that makes a single message try again: a message in status Ready or Retry waits for its queue, and **Retry Queue** makes the whole queue try now. So the outcome says how many messages were resumed and how many were not suspended and left as they were.

## Command line sessions and exit codes

Outside the Exchange Management Shell, `-Server` opens a Kerberos session to `http://<Server>/PowerShell/` as the current Windows user (domain-joined machine, Exchange admin rights) and closes it at the end; use the FQDN if the short name has no HTTP SPN. Without EMS and without `-Server` the CLI stops with a message.

Exit code: `0` - done, also when nothing was found (`-OutputFile` then writes no file and says so); `1` - an error: no connection, a failed query, a report section that could not be read.

## Delivery figures

Dashboard, Summary report, Statistics and the CLI summary read every tracking event of the period (no 1000-event cap) and count messages and recipients, not events. One rule in `lib/Core.ps1` (`Get-MessageSummary`, `Get-DeliveryStats`) serves all of them:
- A message is a Message-ID with a RECEIVE event in the period. NDRs that Exchange generates are counted separately (NDR sent).
- Outcome per recipient: FAIL or DROP - failed; DELIVER, SEND, DUPLICATEDELIVER or PROCESS - delivered; otherwise pending. A group expanded to its members (EXPAND) and an address resolved to another one (RESOLVE) are replaced by the members or the resolved address, so neither the group nor the alias is an extra recipient.
- SEND only hands the message to the next server. It counts as delivered while nothing later is known; a later DEFER makes the recipient pending again, a later POISONMESSAGE or DROP failed. A delivery after that counts as delivered.
- When nobody is known behind a replaced address (forwarding loop, group members not in the data), the address stays a recipient without an outcome, so the message is Pending. A message without recipients is Delivered only for an empty group.
- Status of a message:
  - **Pending** - at least one recipient has no outcome yet;
  - **Delivered** - every recipient delivered;
  - **Failed** - every recipient failed;
  - **Partial** - some recipients delivered, the others failed.
- Delivery rate is over **recipients**: delivered / (delivered + failed) recipients; pending recipients are not in the rate. A message to 10 recipients with 1 failure gives 9 of 10 = 90% and one Partial message. The text always says so: `90.0% of recipients (9 of 10 recipients with an outcome delivered, 0 pending)`.
- The Critical alert (default threshold 95%) uses this per-recipient rate.
- The Summary report uses the same rules: **Top 20 Senders** counts messages like By Sender, **By Server** counts the events that each server logged. An NDR that Exchange makes is not counted as a message, so it stands in neither list; any other mail with an empty sender stands in both as `<>`.
- Statistics show the counts by status in the status line and a Partial column in By Sender and By Hour; the rate in By Hour is per recipient as well.

## Message Tracking EventId Colors

| EventId | Color | Meaning |
|---------|-------|---------|
| FAIL, SUBMITFAIL, RESUBMITFAIL, DELIVERFAIL | Red | Failed |
| POISONMESSAGE | Red | Poison message detected |
| DEFER, SUBMITDEFER, RESUBMITDEFER | Orange | Deferred |
| DSN | Violet | Delivery status notification |
| DELIVER | Green | Delivered to a mailbox |
| all others | none | A step on the way: RECEIVE, SEND, SUBMIT, EXPAND, RESOLVE, REDIRECT, TRANSFER |

Select an event, and **all events with the same MessageId** get a pale yellow background.

## Transport Pipeline Coverage

```
Internet/Internal
      |
      v
+-----------------+     +-----------------+
| Receive         |---->| Protocol Logs   |  Tab: Logs
| Connector       |     | (SMTP Receive)  |  mode Protocol
+-----------------+     +-----------------+
      |
      v
+-----------------+     +-----------------+
| Transport       |---->| Agent Log       |  Tab: Reports > AgentLog
| Agents          |     +-----------------+
+-----------------+
      |
      v
+-----------------+     +-----------------+
| Categorizer     |---->| Message Tracking|  Tab: Message Tracking
| (routing)       |     | RECEIVE/SUBMIT  |
+-----------------+     +-----------------+
      |
      v
+-----------------+     +-----------------+
| Queue           |---->| Queue Viewer    |  Tab: Queues + Errors
| (delivery)      |     | + FAIL/DEFER    |
+-----------------+     +-----------------+
      |
      v
+-----------------+     +-----------------+
| Send            |---->| Protocol Logs   |  Tab: Logs
| Connector       |     | (SMTP Send)     |  mode Protocol
+-----------------+     +-----------------+
      |
      v
+-----------------+     +-----------------+
| Delivery/Relay  |---->| Message Tracking|  Tab: Message Tracking
|                 |     | DELIVER/SEND    |  "Show Message Path"
+-----------------+     +-----------------+

+-----------------+
| Email Headers   |     Tab: Header Analyzer
| (hops, auth,    |     Parse & visualize
|  ARC, DKIM)     |
+-----------------+

+-----------------+
| DNS Records     |     Tab: Diagnostics > DNS
| MX/SPF/DKIM/   |     Internal + external resolver views,
| DMARC/Autodisc. |     Autodiscover A/CNAME + SRV
+-----------------+

+-----------------+
| Transport Logs  |     Tab: Logs, modes Connectivity and Text search
| (connectivity,  |     Regex search + context
|  routing, etc)  |
+-----------------+
```

## Async Architecture

```
+-------------------------------------------------+
| UI thread of the window                          |
|  +----------+  +----------+  +---------+        |
|  | Button   |  | Timer    |  | Poller  | (200ms)|
|  | Click    |  | Auto-    |  | checks  |        |
|  |          |  | refresh  |  | jobs    |        |
|  +----+-----+  +----+-----+  +----+----+        |
|       |              |            |              |
|       v              v            v              |
|  Start-AsyncJob    Start-     Update-AsyncJobs   |
|  (creates          AsyncJob   (EndInvoke,        |
|   runspace +                   callbacks)         |
|   EMS snap-in)                                    |
+---------+------------+-----------+---------------+
          |            |           |
          v            v           v
  +------------+  +------------+  +-----------------+
  | Runspace   |  | Runspace   |  | Job Console     |
  | (Exchange  |  | (Exchange  |  | [12:30] START #1|
  |  snap-in + |  |  snap-in + |  | [12:31] DONE #1|
  |  lib/*.ps1)|  |  lib/*.ps1)|  +-----------------+
  +------------+  +------------+
```

- Every Exchange operation runs in its own runspace with the Exchange snap-in loaded
- UI thread stays responsive - never blocks on network calls
- The status line shows how many jobs are running
- Auto-refresh skips if jobs are already running (prevents pileup)
- All callbacks wrapped in try/catch - core never crashes from module errors

## Project Structure

```
ExchangeRetry/
+-- ExchangeRetry.ps1           # The window (WPF), seven tabs
+-- gui/                        # What only the window needs
|   +-- Shell.ps1               # Header, status line, Jobs, polling, keys, size and position
|   +-- XamlLoader.ps1          # Reads the XAML files, finds the named elements
|   +-- Dialogs.ps1             # Message boxes, file dialogs, export
|   +-- Tables.ps1              # Filling a table: selection, sorting and scrolling stay
|   +-- Follow.ps1              # Follow: when to read, new rows, a list that stands still
|   +-- Problems.ps1            # Window with the problems of a tab
|   +-- ResultWindow.ps1        # Windows of Message Path and Cross-Server Trace
|   +-- tabs/*.ps1              # A file per tab: its handlers, its requests, drawing
|   +-- xaml/MainWindow.xaml    # Layout of the window
|   +-- xaml/*.xaml             # Layout of each tab and of the result windows
|   +-- xaml/Theme.xaml         # Colours, fonts, heights, table styles
+-- ExchangeTrace.ps1           # CLI - reuses lib/Core.ps1, console output
+-- lib/
|   +-- Core.ps1                # Exchange functions (connection, queues, tracking,
|   |                           #   headers, log parsing, reports, log path detection,
|   |                           #   multi-server aggregation, accepted domains)
|   +-- Diagnostics.ps1         # DNS (internal/external views, Autodiscover),
|   |                           #   transport rules, certificates
|   +-- Monitoring.ps1          # Settings, cache, operator log, alerts, statistics
|   +-- Views.ps1               # Texts, table rows and row levels for a window
|   +-- AsyncRunner.ps1         # Async framework (runspaces, EMS snap-in), no controls
|   +-- Follow.ps1              # What a read of Follow brings and where the next one begins
|   +-- AppState.ps1            # Connection state, which answers are still current
|   +-- Requests.ps1            # What each job runs, Start-Request
|   +-- Connection.ps1          # Connect, Disconnect, closing
+-- tests/
|   +-- ExchangeRetry.Tests.ps1 # Syntax + AST call-site validation, lib unit tests
|   +-- ExchangeTrace.Tests.ps1 # Header/log parsing and export tests
|   +-- MailFlow.Tests.ps1      # Delivery figures on lab events, reports, queue actions
|   +-- Review077.Tests.ps1     # 0.7.7 review findings: statistics, alerts, CLI
|   +-- Partial078.Tests.ps1    # 0.7.8 partial delivery, rate over recipients
|   +-- Review079.Tests.ps1     # 0.7.9 review findings: forwards, partial reads, CLI session
|   +-- Review0710.Tests.ps1    # 0.7.10: lost after SEND, loops, server list, statistics
|   +-- DataTable.Tests.ps1     # Table building: same result as the 0.7.9 function
|   +-- Views.Tests.ps1         # Texts, rows and levels of lib/Views.ps1
|   +-- AsyncRunner.Tests.ps1   # Job runner without a window, order of events
|   +-- Problems.Tests.ps1      # Problems of a tab: reported, merged, shown, cleared
|   +-- SourceFailure.Tests.ps1 # A source that failed is named: log files, servers, alerts
|   +-- Requests.Tests.ps1      # Every request against the real function signatures
|   +-- AppState.Tests.ps1      # Connect, Disconnect, failure; late answers are dropped
|   +-- Start.Tests.ps1         # Every way to start ExchangeRetry.ps1, and what it says when it cannot
|   +-- Isolation.Tests.ps1     # No test file touches the real settings and operator log
|   +-- Accept0112.Tests.ps1    # Findings of the acceptance of 0.11.1
|   +-- Wpf.Tests.ps1           # The real handlers of the window, its XAML files
|   +-- Dashboard.Tests.ps1     # The Dashboard tab: handlers, bindings
|   +-- QueueTables.Tests.ps1   # Tables, texts and operator log behind the Queues tab
|   +-- Queues.Tests.ps1        # The Queues tab: handlers, bindings, on Windows the real tab
|   +-- TrackingTables.Tests.ps1 # Tables and texts behind the Message Tracking tab
|   +-- Tracking.Tests.ps1      # The Message Tracking tab: handlers, bindings, the real tab
|   +-- Follow.Tests.ps1        # Follow: positions in log files and in message tracking
|   +-- Logs.Tests.ps1          # The Logs tab: modes, path, logging, tables from #Fields
|   +-- WpfFunctions.Tests.ps1  # Functions of gui/ that the tab tests replace, run for real
|   +-- Headers.Tests.ps1       # The Header Analyzer tab: handlers, tables, bindings
|   +-- Diagnostics.Tests.ps1   # The Diagnostics tab: handlers, requests, bindings
|   +-- Reports.Tests.ps1       # The Reports tab: handlers, statistics, parts not read
|   +-- WpfStandIns.ps1         # Stand-ins of the WPF controls for these
+-- docs/
|   +-- architecture.md         # Pipeline coverage, window and core, tabs
|   +-- data-flow.md            # Data flow diagrams for all features
+-- CLAUDE.md                   # Dev instructions
+-- .env.example                # Environment variables template
+-- .gitignore
```
