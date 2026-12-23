# ExchangeRetry

Full-featured PowerShell GUI + CLI for monitoring and managing Microsoft Exchange transport pipeline. Auto-detects Exchange Management Shell, auto-discovers servers, and runs all operations asynchronously - the GUI never freezes.

## Features

The window has seven tabs. The nine tabs of the window before 0.9.0 are all in them, see [Where is it now](#where-is-it-now).

| Tab | Description |
|-----|-------------|
| **Dashboard** | Transport health at a glance: alerts, delivery rates (1h/24h), queues, connectors. Covers **all transport servers** in scope |
| **Queues** | Queues with retry/suspend/resume, their messages with retry/suspend/remove and an outcome per message, filtering, auto-refresh, and **recent errors** (FAIL/DEFER/DSN) |
| **Message Tracking** | Search `Get-MessageTrackingLog` with filters across **one or all servers**. **Color-coded EventId** (failed, deferred, DSN, delivered), all events of the selected message highlighted, **column chooser**, **CSV export**, Show Message Path, Cross-Server Trace |
| **Logs** | Three modes. **Protocol**: SMTP Send/Receive logs, protocol logging on and off. **Connectivity**: connectivity logs. **Text search**: regex search in any transport log. The **Frontend** types are the logs of the Front End Transport service (`Default Frontend ...` and the other connectors that clients and other mail servers reach first). Paths come **from the Exchange configuration**, UNC paths work, and the **active .LOG held open by the transport service** is read too |
| **Header Analyzer** | Received hops with delay highlighting, SPF/DKIM/DMARC results, **ARC chain**, **multiple DKIM signatures**, TLS detection, X-Headers and notable headers. Needs no connection |
| **Diagnostics** | **DNS**: MX/SPF/DKIM/DMARC and **Autodiscover** with **internal (system DNS) and external (public resolver) views** side by side, needs no connection. **Transport Rules**. **Certificates** and the connectors that use them |
| **Reports** | 9 reports: Full, Queues, Connectors, AgentLog, RoutingTable, DSN, Summary, Pipeline, BackPressure. 5 statistics tables: by sender, recipient, domain, hour, connector. Counts are messages, not tracking events (By Connector also shows events); sizes in **MB** |

### Key Capabilities

- **EMS Auto-Detection** - detects Exchange Management Shell, loads snap-in into runspaces, auto-discovers local server
- **Server Scope** - auto-discovers all Exchange transport servers on connect. "(All Servers)" truly aggregates: per-server cmdlets (`Get-Queue`, `Get-MessageTrackingLog`, `Get-ExchangeDiagnosticInfo`) are queried on every server and merged; an unreachable server is skipped with a warning instead of failing the whole operation
- **Log Path Auto-Detection** - queries `Get-TransportService` for configured log locations, converts to UNC for remote access
- **Locked-Log Reading** - log parsers open files with `FileShare.ReadWrite`, so the current .LOG being written by the transport service is readable; unreadable files are skipped with a warning
- **Async Architecture** - all Exchange operations run in PowerShell runspaces. The tab says that it is reading, the status line how many jobs run, and **Jobs** there opens the job console
- **Export** - Queues, recent errors, Message Tracking, Logs, the hops of Header Analyzer and the statistics tables to CSV or JSON, a report to a text file. **Export CSV** in Message Tracking writes only the columns chosen there. Dashboard and Diagnostics have no export
- **Exchange Compatibility** - cmdlet usage verified against on-prem Exchange 2013/2016/2019/SE (no cloud-only parameters)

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

## Quick Start

### Requirements
- Windows PowerShell 5.1 (the windows are checked on it) or PowerShell 7+
- For the window: Windows with a desktop and .NET Framework (WPF); not Server Core
- On-prem Exchange 2013 / 2016 / 2019 / Subscription Edition
- Exchange Management Shell (EMS) or remote access to Exchange server
- Kerberos authentication to Exchange

### After downloading as ZIP
Files downloaded from the internet carry the Mark-of-the-Web and are blocked by
the RemoteSigned execution policy. The scripts unblock themselves on first run,
but if the main script itself refuses to start:
```powershell
Get-ChildItem -Recurse -Filter *.ps1 | Unblock-File
# or for a single session:
powershell.exe -ExecutionPolicy Bypass -File .\ExchangeRetry.ps1
```
By a right click, **Run with PowerShell**, Windows first asks whether to open a blocked file; it does not ask any more once the files are unblocked.

### GUI
```powershell
.\ExchangeRetry.ps1
```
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

### Where is it now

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

### The old window

**0.9.0 is the last version with the old window** (WinForms, nine tabs). If you still need it, take the whole folder of 0.9.0 and keep it beside the new one. Both versions use the same settings file and the same operator log; only the size of the old window is not kept any more once 0.9.1 has saved its settings. Please report what makes you go back.

A new version copied over the folder of an old one does not remove files that are gone. Delete the files named under **0.9.1** in [Version](#version): the old window still opens with the new `lib`, but its actions on messages stop without a word. Shortcuts to `ExchangeRetry.Wpf.ps1` (0.8.x) have to be changed to `ExchangeRetry.ps1`.

### Problems

What a tab could not read is not written over its tables. **Problems: N** in red, beside **Jobs** in the status line, says how many problems the open tab has; without a problem it is not there. A click, or Alt+P, opens the list. The same list opens from the **red icon in the head** of every table and panel that was not read completely, by click or with Tab and Space; its tooltip says how many entries concern this table. The icon goes away with the next good read.


- One entry per server and reason, with the tables it concerns and the time of the last try. The same reason in three tables is one entry.
- A reached limit of rows, a part that was not read, and a warning of Exchange about a damaged server object are entries too.
- **Copy all** puts the list on the clipboard. While it is open the auto-refresh goes on, and the list follows it.
- An entry goes away when the same table is read well, and with Disconnect or another connection. A warning about a damaged server object stays until then: it comes from the list of servers, which is read only when connecting. DNS and Header Analyzer need no connection: their entries stay with their result.

A table that was not read at all says so in its own area, `Not read at 10:15:02, see Problems`, so it does not look like a table without rows. On the Dashboard every panel has its icon; **Alerts** lists real alerts only, and says `All clear` only when everything was read. Otherwise the head is `none in what was read`, or `UNAVAILABLE` when nothing was. The status line gives the number of problems, not the reasons. Answers to what you typed stay beside the field: an invalid regex, a wrong time, a DNS name that does not exist. The outcome of an action, the questions, the operator log, the reports and the job console are as before.

### Follow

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

### A server that goes silent

When the connection to the server is lost without an answer (a dropped VPN, a server without power), the window stays usable. A read that runs then ends after 20 to 65 seconds, a Dashboard refresh after up to about two minutes, and the tab gives the reason Windows reports. Until the first of them has ended the mark is still green, because nobody knows yet.

- **The mark** beside Connect turns red: `No connection: <server> (since 10:15:02)`, also when the server is there but refuses the session; the status line gives the reason. It turns green again with the first read that was started after that and got an answer: the next auto-refresh, or F5. Without either it stays red also when the server is back.
- **The status line** says what was not read; `Dashboard refreshed` appears only when everything was.
- **An action** (Suspend, Resume, Remove, Retry, protocol logging) that is cut off while the command runs is `UNKNOWN` in the operator log: the server may have done it, look at the queue when it is back. `FAILED: no connection to the server` means that nothing was sent.
- **Closing the window** does not wait. The process ends a little later, without a window: about a second normally, about 16 seconds in the test with a silent server, longer while a call cannot be interrupted.
- Finished jobs close their connection in the background, which takes 20 to 40 seconds each while the server is silent. From 10 of them on, auto-refresh pauses; at 30, reads and actions are refused with that reason until some are done. Connect and the DNS check always work.
- **After the return** the server may refuse new sessions for some minutes. It does not know that the old ones are gone, and Exchange allows an account 18 at a time by default (`PowerShellMaxConcurrency`). The mark stays red then and the reason says so (`ActiveRunspaces: 18/18`); this also holds up other tools and windows of the same account. It passes by itself, in the lab after about 15 minutes.

This is about the window on a workstation. Inside the Exchange Management Shell the cmdlets run without such a session: a lost server is seen only in the errors of the tabs, the mark does not follow it, and an action whose call to another server breaks is `FAILED` in the operator log, not `UNKNOWN`. Look at the queue there too before repeating it.

### Resume of a message

**Resume Selected** (called Retry Selected in the old window) resumes messages that were suspended. Exchange has no command that makes a single message try again: a message in status Ready or Retry waits for its queue, and **Retry Queue** makes the whole queue try now. So the outcome says how many messages were resumed and how many were not suspended and left as they were.

### CLI
```powershell
# Parse email headers from file
.\ExchangeTrace.ps1 -HeaderFile .\header.txt

# Track message by Message-ID
.\ExchangeTrace.ps1 -MessageId "<abc@domain.com>" -Server exchange01

# Search by sender (last 7 days) or by recipient (last 24 hours)
.\ExchangeTrace.ps1 -Sender user@domain.com -StartDate (Get-Date).AddDays(-7) -Server exchange01
.\ExchangeTrace.ps1 -Recipient user@domain.com -Server exchange01.domain.local

# Search transport log files
.\ExchangeTrace.ps1 -TransportLogPath "\\exchange01\TransportLogs" -SearchPattern "user@domain.com"

# Full transport report
.\ExchangeTrace.ps1 -Report Full -Server exchange01

# Export to CSV
.\ExchangeTrace.ps1 -MessageId "<abc@domain.com>" -Server exchange01 -OutputFile results.csv -OutputFormat CSV
```

Outside the Exchange Management Shell, `-Server` opens a Kerberos session to `http://<Server>/PowerShell/` as the current Windows user (domain-joined machine, Exchange admin rights) and closes it at the end; use the FQDN if the short name has no HTTP SPN. Without EMS and without `-Server` the CLI stops with a message.

Exit code: `0` - done, also when nothing was found (`-OutputFile` then writes no file and says so); `1` - an error: no connection, a failed query, a report section that could not be read.

### Delivery figures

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
- Statistics show the counts by status in the status line and a Partial column in By Sender and By Hour; the rate in By Hour is per recipient as well.

### Environment Variable
```powershell
$env:EXCHANGE_SERVER = "exchange01.domain.local"
.\ExchangeRetry.ps1  # auto-fills server field
```
It comes before the server of the last run; without both, the local server is used inside the Exchange Management Shell.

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

## Keyboard Shortcuts

| Key | Action |
|-----|--------|
| **F5** | Refresh current tab |
| **Ctrl+E** | Export current tab data, where the tab has an export |
| **Ctrl+F** | Focus search/filter field |
| **Escape** | Clear search/filter |

## Testing

```powershell
Invoke-Pester -Path ./tests/
```

## Version

**0.11.1** - A red icon in the head of every table and panel that was not read completely (T-52); it opens the list of problems (see [Problems](#problems)). The red lines of the Dashboard are gone, its Alerts keep real alerts only, and the status lines after a refresh are short.

**0.11.0** - Follow (T-50): a switch on Logs (Protocol, Connectivity) and Message Tracking that shows new rows as they are written, with the filters of the tab (see [Follow](#follow)). Without it both tabs, their actions and exports are as before.

**0.10.0** - Problems of a tab in one window (T-51). The red lines over the tables are gone, the rows have their space; **Problems: N** beside Jobs opens a list grouped by server and reason (see [Problems](#problems)). A table that was not read says so in its own area. Started inside the Exchange Management Shell, the window no longer fills the console with the warnings about a damaged server object: they are one entry per object on the Dashboard tab. Copied reports, exports, the operator log and the command line are unchanged.

**0.9.3** - Log types of their own for the Front End Transport service on the Logs tab (T-48): **Frontend Receive Protocol**, **Frontend Send Protocol** and **Frontend Connectivity**, also in the text search. Their folders come from `Get-FrontendTransportService`; until now they had to be typed. When that service cannot be read, the reason stands beside these types and the other paths work as before. With Frontend Receive Protocol the logging panel shows, and Enable and Disable change, only the receive connectors of the Front End service. The send log of that service is not set by a connector: its level is shown, Enable and Disable are off. **Changed behaviour:** with Receive Protocol the panel shows, and Enable and Disable change, only the receive connectors of the Transport service. Up to 0.9.2 they changed the Frontend connectors too, although these write into another folder; use Frontend Receive Protocol for them, or both types one after the other for all receive connectors of a server. When the role of a receive connector cannot be read, both receive types say NOT READ and name it, and Enable and Disable change nothing. The state line counts the two services separately (`Recv`, `Frontend recv`). Everything else, Send Protocol and the command line included, works as before.

**0.9.2** - A server that goes silent (T-49). The window no longer freezes for 21 to 42 seconds per job when the server or the VPN is lost during a refresh, an action, Disconnect or closing: sessions are closed in the background. The tabs show the real reason instead of "No session has been associated with this implicit remoting module", a job waits for the lost server once and not at every command, the connection mark turns red and back, and the status line says "refreshed" only when everything was read. An action cut off while its command ran is `UNKNOWN` in the operator log, not `FAILED`. The CLI is unchanged.

**0.9.1** - The old window is gone (T-47); 0.9.0 is the last version that has it. Nothing else changes in the window and in the CLI. A start that cannot work no longer points to the old window: it names the reason and what to do, and says when the command line can help meanwhile. Settings of 0.9.0 are read. Files to delete when this version is copied over an older folder: `ExchangeRetry.WinForms.ps1`, `lib/AsyncRunnerWinForms.ps1` and `ExchangeRetry.Wpf.ps1`; the old window does not work with the new `lib`.

**0.9.0** - `ExchangeRetry.ps1` opens the new window (T-46). The old one stays complete as `ExchangeRetry.WinForms.ps1`; `ExchangeRetry.Wpf.ps1` is gone. A start that cannot work (no WPF, no STA, a missing file) says why in the console and in a message box, and names the old window where that one can work. The button for messages is called **Resume Selected** in the new window, because that is what it does; the old window keeps Retry Selected, and the operator log of both keeps `RetryMessage`. Both windows: it no longer says "processed" for messages that Exchange does not resume; it says how many were resumed and how many were not suspended and left as they were, also in the operator log. On the Diagnostics pages a second click that cannot start no longer hides the mark of the job that still runs; the same on Dashboard, Queues, Message Tracking and Logs. Both windows no longer grow in memory while auto-refresh runs over a remote connection. Checked in the lab: the seven tabs remotely (at 100, 125 and 150%) and inside a Management Shell process, every start, both windows on one settings file.

**0.8.5** - Logs tab of the new window (T-45), its last one: protocol logs, connectivity logs and the text search as three modes, each with its own fields, rows, head and failure. The head says which type, path, filter and number of files the rows answer; in red stand files that could not be read, files without a `#Fields` line, the limits of files (1 to 500, now also for the search) and of 50000 rows, an invalid regex, a folder that does not exist. The path of the server is filled in, a path entered by hand stays. Protocol logging has a button each for Enable and Disable, both lists of connectors are visible, the question names every connector and what changes, exactly those are changed, and the operator log has an entry for each. Checked in the lab against the old window: same rows, columns and exports. The old window works as before.

**0.8.4** - Header Analyzer, Diagnostics and Reports tabs of the new window (T-44). Header Analyzer works without a connection, and another text empties what the message before it left. Diagnostics has a page each for DNS, transport rules and certificates, with its own failure; a DNS server that does not answer is an error there, not a domain without records. Reports has the nine reports and the five statistics tables in one list: one load brings all five tables, every report keeps its own text, and the head says period, servers and time, and in red which parts could not be read. The old window works as before.

**0.8.3** - Message Tracking tab of the new window (T-43): search by Message-ID, sender, recipient, subject, event and period, the events in a table, the events of the selected message highlighted, column chooser, export. The head says which search the rows answer, and in red what is missing: servers not read, the limit of 1000 events per server. Start and End are fields to type in, with a calendar beside them; End follows the clock until it is edited. Message path and cross-server trace open in windows of their own beside the main one. From the Queues tab, "Track in Message Tracking" on a message and a double click on a recent error search for that message, without the filters entered before. Both windows use the same search, tables, path, trace and export. In both, a cross-server trace now says when it reached its limit of events and no longer drops one of two recipients that failed in the same second. Otherwise the old window works as before.

**0.8.2** - Queues tab of the new window (T-42): queues, messages of the selected queue and recent errors, with Retry, Suspend and Resume for a queue and Retry, Suspend and Remove for messages. The target is taken once, at the click: the question names server, queue, messages and whether the senders get an NDR, and exactly those go to the server, whatever is selected or refreshed meanwhile. After a reconnect under the open question nothing is done. The outcome stays on the tab until the next action. A refresh keeps selection, sorting and scrolling. Both windows now share the writing of the operator log, and an action whose job could not start is logged as well. New in the old window: an operator log that could not be written is said beside the outcome, and a message without an answer is logged as UNKNOWN. A click on a header of the Dashboard retry table sorts it (0.8.1 showed an error).

**0.8.1** - Dashboard tab of the new window (T-41): panels for alerts, delivery, queues and connectors instead of one page of text. Alerts are listed with the worst first and counted in the header; the delivery rate is red below the threshold of the alert; the last error of a queue is shown without the wrapping of Exchange, whole in the tooltip. A server that did not answer is named in the panels it is missing from. A failed refresh takes the earlier figures away and shows the alerts as UNAVAILABLE. The old window is unchanged.

**0.8.0** - Frame of the new WPF window (T-40), `ExchangeRetry.Wpf.ps1`: Connect, Disconnect, Scope, state of the connection, status line, Jobs panel, auto-refresh, keys, its own size and position. It has no tabs yet; `ExchangeRetry.ps1` stays the working tool and looks and behaves as before. Connecting, disconnecting and closing are one code for both windows, `lib/Connection.ps1`.

**0.7.12** - Preparation for the new window (T-39). Only the last request of a tab is shown: a slow answer of an earlier search, of the server connected before or from before Disconnect no longer replaces the current rows, the job console names it as STALE. Connect and Disconnect empty the tabs of the earlier server (Header Analyzer and the DNS result stay). A queue, message or protocol logging action whose question was still open while the connection changed is not run, and the window says so. Inside the Exchange Management Shell Connect runs as a job like the remote one and refuses a server that Exchange does not know. Disconnect cancels a Connect that still runs, also the first one. `EXCHANGE_SERVER` fills the server field. A message action whose job failed as a whole is written to the operator log as UNKNOWN, so is an action cut off by closing the window; an operator log that cannot be written is reported in the job console.

**0.7.11** - Preparation for the new window (T-38), the window itself looks as before. A failed or incomplete read is shown on its tab: Protocol Logs, Log Search and Connectivity Logs empty the table and show the reason and the time instead of keeping the rows of the earlier request; log files that could not be read are named and the counter says INCOMPLETE; a failed report can no longer be saved as the earlier one; after a reconnect the log paths of the previous server are dropped. Cross-Server Trace keeps the Subject column and names the servers that did not answer. Alerts that could not be evaluated show UNAVAILABLE instead of All clear. Protocol Logs takes the path of the selected log type. The progress indicator shows from the start of a job, the Jobs and Clear buttons are inside the window and work. Certificates no longer shows an empty ERROR line. Header Analyzer clears the hops and X-headers of the earlier message when the new text has none. The Connectivity Logs filter looks for the typed text literally, `*` is no wildcard any more. On PowerShell 5.1 the log tabs and the CLI now also read log files in subfolders, as their message always said.

**0.7.10** - Findings of the 0.7.9 review (T-34); 0.7.9 was not released. Delivery figures: a message that a second server put into the poison queue or dropped after the first one logged SEND is Failed, one deferred there is Pending (both were Delivered); a forwarding loop or a group with unknown members is Pending, or Failed with a DROP 550, instead of Delivered with 0 recipients. Protocol logging changes only the connectors that were confirmed, and nothing when the window was connected to another server meanwhile. When the transport server list cannot be read, "(All Servers)" says INCOMPLETE in the Dashboard, alerts, Queues, errors, Message Tracking, Statistics and reports. A failed tracking search clears the earlier results. Queues, messages and tracking rows are selected only by the operator, not by the grid. Statistics by sender and recipient, and Top Senders in the Summary report, take one pass (Windows PowerShell 5.1 needed minutes with many different addresses); a failure in them is shown instead of an empty table. Cross-Server Trace works again. Tables are filled in one pass (T-36): on Windows PowerShell 5.1 5000 rows take about 1 second instead of 20-25, 20000 rows about 5 seconds instead of 102.

**0.7.9** - Findings of the 0.7.7 and 0.7.8 review (T-33). Statistics fold the tracking events once instead of five times. Delivery figures: a mailbox that forwards (REDIRECT) or a group is replaced by the addresses the mail went to, in any order of the events; the DROP that Exchange logs for it ("250 ... Expanded / Forwarded") is no failure; POISONMESSAGE is Failed; an NDR received by a second server is not a message. A server that did not answer is named in the Dashboard, its alerts, the Queues tab and the Queues report instead of looking healthy. CLI session: closed also on Ctrl+C while connecting, commands of the same name in the console are kept, only the needed cmdlets are loaded; the server must be a plain host name. Message Tracking: the Recipient field works, a reached limit is shown (GUI and CLI). Protocol logging toggle reads the state first, lists the connectors, and is written to the operator log. Failed reads of errors, rules, certificates and statistics are shown as unavailable instead of as empty data. Auto-refresh keeps the selected queue. Single connectors are counted, hop delays over a minute are highlighted, the queue filter looks at values only.

**0.7.8** - Partial delivery (owner decision A, T-32). A message with some recipients delivered and the others failed is Partial instead of Failed; Pending while a recipient has no outcome. The delivery rate is over recipients (1 failure of 10 = 90%) in the Dashboard, Summary report, Statistics, CLI and the 95% alert, and its text says "of recipients". Summary report, Dashboard, CLI and the Statistics status bar show Partial and recipient counts; By Sender and By Hour have a Partial column.

**0.7.7** - Findings of the 0.7.6 review and the remaining CLI defects. Statistics read every tracking event of the period through the same reader as the Dashboard and Summary report (before: the first 1000 events per server); the status bar shows messages and events and marks a server that could not be read. A failed Dashboard refresh replaces the alerts with "ALERTS: UNAVAILABLE"; an unreadable tracking log is a Critical alert instead of "All clear". A right click in the Queues and message grids acts on the row under the cursor; message confirmations list identity, sender and subject. Delivery figures: EXPAND/RESOLVE, DUPLICATEDELIVER, PROCESS and DROP are handled, events without any id are not merged. Message Tracking shows whether End is fixed and has a Now button. Retry Queue reports a queue suspended meanwhile; a failed setup after a reconnect shows the server the jobs now use. CLI: connects to `-Server` by itself (Kerberos) and closes the session, `-Sender`/`-Recipient` searches work, exit code 1 on errors, no "Results exported" without a file, failure reasons in traces and the summary, RoutingTable reads Get-TransportService by identity.

**0.7.6** - Fixes from the mail-flow lab run (T-29) and the 0.7.5 review. Callbacks of async jobs get the values of the click through `Start-AsyncJob -State` (status `Connected: <server>`, operator log with queue identity, `RemoveMessage(NDR=True|False)`); a Pester test checks every callback; callback and grid binding errors go to the job console instead of being dropped. One delivery formula per message (`Get-DeliveryStats`: delivered / (delivered + failed) over messages accepted in the window) shown with the same text in Dashboard, Summary report and CLI; Statistics count messages, By Hour is filled. Resume Queue added; Retry Queue on a Suspended queue reports that nothing was done. Message Tracking End follows the clock until the user picks one. A failed queue read empties the Queues grid and marks it unavailable; Dashboard alerts use only their own read, Suspended queues get their own alert, alerts one per line. Summary and CLI show the failure reason and NDR subject; CLI counts a single queue. Remote mode: a failed reconnect keeps the old connection and says so, module folders of dead processes are cleaned up at start and all own folders on close, the module is imported by file (paths with `[ ]`), TEMP at a drive root and links are handled safely, a failed export is only a warning when the Exchange snap-in is registered.

**0.7.5** - Remote mode hardening after an independent review of 0.7.4. The implicit-remoting module is exported to a folder unique to the process and connection (`%TEMP%\ExchangeRetryRemote-<PID>-<id>`), so two GUI instances connected to different servers no longer overwrite each other's module; the folder is deleted on Disconnect, on reconnect and on exit. If the module cannot be exported, Connect fails with the reason instead of showing Connected and starting jobs that cannot work. The Connect job closes its own session; the GUI no longer keeps a dead session handle. Background job init gets its values as parameters instead of text spliced into the script, so any quote character in a path is safe, and a failed snap-in load is reported like a failed module import. New tests run Start-AsyncJob end to end with a module command.

**0.7.4** - Windows PowerShell 5.1 and remote mode fixes. Every .ps1 is pure ASCII (box-drawing characters, arrows and Cyrillic comments replaced): PS 5.1 reads BOM-less UTF-8 as ANSI and failed to parse ExchangeTrace.ps1; a Pester test now fails on any non-ASCII byte. Remote mode: the implicit-remoting module is exported inside the Connect job, so its path is now handed back to the UI runspace (Get-ExchangeRemoteModule / Set-AsyncExchangeModule) before the first background job starts; before this, no job had Exchange cmdlets ("Get-Queue is not recognized"). A failed module export or import is shown in the job console, the status bar and the job error instead of being swallowed. Window title shows the full version.

**0.7.3** - Output suppression cleanup: every `| Out-Null` replaced with `[void]` (method calls) or `$null =` (pipelines); Out-Null spins up a pipeline per call and is the slowest of the three.

**0.7.2** - Remote mode fixed for async jobs: Connect-ExchangeRemote now exports an implicit-remoting module (Export-PSSession) that every async runspace imports, since Add-PSSnapin only works where Exchange is installed locally. Removed the Control.Invoke scriptblock marshaling in the job console (thread-safety hazard); log search uses a compiled case-insensitive regex.

**0.7.1** - Connectivity Logs tab: live filter over loaded rows (matches any column), MaxFiles limit, entry counter and CSV/JSON export of the filtered view.

**0.7.0** - "(All Servers)" scope now really aggregates: queues, tracking, errors, statistics and reports iterate every transport server (Get-Queue / Get-MessageTrackingLog only read one server per call). Log parsers read the active .LOG held open by the transport service (FileShare.ReadWrite) and skip unreadable files with a warning instead of failing. DNS Diagnostics: internal (system DNS) + external (public resolver, configurable) views side by side, Autodiscover checks (A/CNAME + SRV), domain dropdown pre-filled with accepted domains.

**0.6.2** - Startup guard: auto-unblock downloaded scripts (Mark-of-the-Web broke dot-sourcing of lib/ under RemoteSigned) and fail fast with a clear message if libraries cannot load, instead of opening a half-broken GUI.

**0.6.1** - Fixed broken Retry Queue / queue message loading (parameter name mismatch), message actions now use queue message Identity and report per-item success/failure. Exchange 2019/SE cmdlet compatibility: removed unsupported -ConnectorId (Get-MessageTrackingLog) and -Server (Get-AgentLog) parameters. Deduplicated Parse-ConnectivityLog, quote-aware CSV log parsing, CLI reuses lib/Core.ps1, delivery-rate alert wired to dashboard stats, typed grid sorting.

**0.6.0** - EMS auto-detection with snap-in loading in runspaces. Auto-discover Exchange server and transport log paths. Message Tracking: color-coded EventId (12 types), MessageId click-highlight, column chooser, CSV export. Header Analyzer: ARC chain, multiple DKIM signatures, notable headers. Log parsing with recursive search. Statistics in MB.

**0.5.0** - Full async architecture with runspaces, job console, progress bars. 9 tabs: Dashboard, Queues+Errors, Message Tracking with Path/Cross-Server, Protocol Logs, Log Search, Header Analyzer, Diagnostics (DNS/Rules/Certs/ConnLogs), Statistics, Reports.
