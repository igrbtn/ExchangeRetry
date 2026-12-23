# Data Flow

## Connection & Server Discovery

Two ways, chosen at startup (`Test-ExchangeManagementShell`):

```
A) GUI started inside EMS (Exchange cmdlets already loaded)
   Connect click -> async job "Connect <server>" (New-ConnectRequest -InShell)
     Open-ExchangeShellConnection: Get-ExchangeServer checks the name, then the transport servers
   -> OnComplete as in B, without a module.
   Job runspaces load the Exchange snap-in themselves (Add-PSSnapin).

B) Remote (no EMS on this machine)
   Connect click
        |
        v
   Async job "Connect <server>"   (own runspace, -State @{ Server })
     Open-ExchangeRemoteModule
       Connect-ExchangeRemote
         New-PSSession http://<server>/PowerShell/ (Kerberos)
         Import-PSSession
         Export-PSSession -> %TEMP%\ExchangeRetryRemote-<PID>-<process start UTC>-<random>
       Get-ExchangeTransportServers
       Remove-PSSession (the job runspace is disposed right after)
     returns ModulePath, ModuleWarning, TransportServers
        |
        v
   OnComplete (UI thread, poller timer)
     Set-AsyncExchangeModule <ModulePath>     every later job imports this module
     remove the previous module folder (reconnect)
     completeConnect: status "Connected: <server>", Scope combo, operator log,
                      first refresh of Dashboard / Queues / Errors / Logging
```

CLI outside EMS (`Invoke-WithExchangeSession`):

```
New-PSSession http://<-Server>/PowerShell/ (Kerberos)
Export-PSSession -> %TEMP%\ExchangeRetryRemote-...   only the cmdlets the CLI calls
Import-Module -Scope Local                            the user's own commands stay
run the action
finally: Remove-Module, Remove-PSSession, delete the folder
         (also after Ctrl+C while connecting or importing)
```

Details that matter:

- **Values for callbacks.** OnComplete / OnError run later from the poller timer,
  when the click handler's local variables are gone. Everything a callback needs from
  the click (server, queue identity, NDR flag, report type) goes into
  `Start-Request -State @{...}` and arrives as the second callback parameter:
  `param($result, $state)`. Pester tests check every callback of both windows.
- **Job runspace init** (`New-AsyncInitScript`): lib files, then the snap-in when one
  is registered, else the remoting module. The module is imported by its .psd1/.psm1
  file path, so a TEMP path with `[ ]` works. A failed load is written to the job
  console, never swallowed.
- **End of a job.** `Update-AsyncJobs` (UI thread): log line, number of running jobs,
  mark of the connection (`Update-ShellLink`), callback. Its session and runspace go to
  `Start-AsyncCleanup`, a pool of background runspaces, because closing them waits 20 to
  40 s for a silent server. From 10 open clean-ups the auto-refresh waits, at 30
  `Start-Request` refuses reads and actions.
- **Is the server there.** `Add-ServerSessionCheck` puts a check of the session before
  each command of the module and keeps the outcome in the `Link` of the job;
  `Get-ServerLink` reads it, `Set-AppLink` decides about Lost and Back. With the snap-in
  there is no `Link` content and the mark stays as it is.
- **Closing.** `Stop-AppJobs` logs the unfinished actions and stops the jobs without
  waiting; when the window is gone `Wait-AppJobs` gives the clean-ups 5 s and deletes the
  module folders.
- **Export failed.** Without a snap-in the Connect job fails with the reason and
  nothing is marked connected. With a registered snap-in the jobs do not need the
  module: Connect goes on and the job console shows a warning.
- **Failed reconnect.** Connected to A, Connect to B fails: the connection to A stays
  in use, the status says `Connected: A (connect to B failed)` and the server field
  goes back to A.
- **Module folders.** Disconnect and reconnect remove the old folder. On close all
  folders of this process are removed (also one a running Connect job had just
  exported). On start `Remove-StaleExchangeRemoteModules` removes folders of
  processes that are gone; a folder whose process may still run (same PID and start
  time, or unknown) is kept. `Remove-ExchangeRemoteModule` only deletes an
  `ExchangeRetryRemote-*` folder directly in TEMP (TEMP may be a drive root) and
  refuses links (junction / symlink).

```
Populate Scope combo
  (All Servers) | EX01 | EX02 | ...
```

## Queue Management Flow

```
                    Scope: [Server / All]
                           |
              +------------+------------+
              |                         |
              v                         v
        Get-Queue                 Get-Queue
        -Server EX01              (no filter)
              |                         |
              +------------+------------+
                           |
                           v
                    DataGridView
                    (queue list)
                           |
                    User selects queue
                           |
                           v
                    Get-Message
                    -Queue <identity>
                           |
                           v
                    DataGridView
                    (message list)
                           |
              +------+-----+------+
              |      |            |
              v      v            v
         Resume-  Suspend-    Remove-
         Message  Message     Message (NDR on/off)
              |      |            |
              v      v            v
              per-message result -> operator log, status bar
```

Resume Selected (`Invoke-MessageRetry`, `RetryMessage` in the operator log), reads the status of each message and sends
Resume-Message only for a suspended one: Exchange resumes no other. Any other message is
left as it was and logged as `SKIPPED: not suspended (status <Status>)`. When the status
cannot be read, or is PendingSuspend, Resume-Message is sent and logged as `SENT`, without
a claim that it had an effect. A message in status Ready (the usual one, also in a queue in
status Retry) or Retry waits for its queue: Retry Queue.

Queue actions (toolbar and queue context menu): Retry Queue, Suspend Queue,
Resume Queue (`Invoke-QueueRetry` / `Invoke-QueueSuspend` / `Invoke-QueueResume`).
Retry Queue on a Suspended queue changes nothing on the server, so it is not run and
the GUI says to use Resume Queue. Each action is written to the operator log
(`%APPDATA%\ExchangeRetry\operator-log.csv`) with the queue identity and OK /
SKIPPED / FAILED; removals as `RemoveMessage(NDR=True|False)`.

When reading queues fails (for example the Transport service is stopped), the queue grid
and the message grid below it are emptied (a failed message read empties the message grid
too) and the label next to the filter shows `QUEUES UNAVAILABLE at <time>` with the
time of the last good read; the Dashboard builds its alerts only from its own read, never
from older data, and never says "All clear" then.

When only some servers of the scope answer (`Get-QueueRead` returns Queues and Errors),
the queues that were read are shown. In the window the missing servers are entries in
Problems, and the icon in the head of the table or panel opens them; the Alerts of the
Dashboard never say "All clear" then. The Queues report names them (`INCOMPLETE ...,
servers not read: <server: reason>`).

## Error Tracking Flow

```
Get-MessageTrackingLog
  EventId = FAIL     ─┐
  EventId = DEFER    ─┼─> Merge + Sort by Timestamp DESC
  EventId = DSN      ─┘
        |
        v
  DataGridView (errors panel)
    Time | Event | Sender | Recipients | Subject | Server | Error
        |
        v
  Summary: FAIL: N | DEFER: N | DSN: N
           + INCOMPLETE, not read: <server: reason>   some servers failed
           + LIMIT REACHED ...                        more events may exist
           or ERRORS UNAVAILABLE at <time>: <reason>  nothing could be read
```

## Delivery Figures (Dashboard, Summary report, CLI, Statistics)

```
Get-TrackingEventsForPeriod every event of the window (ResultSize Unlimited) per
                            server; the one reader of Dashboard, Summary report,
                            Statistics and CLI summary
        |
        v
Get-MessageSummary          one object per MessageId that has a RECEIVE event
  per recipient: FAIL or DROP -> Failed; DELIVER, SEND, DUPLICATEDELIVER or
  PROCESS -> Delivered; else Pending
  POISONMESSAGE -> Failed unless delivered later
  EXPAND / RESOLVE / REDIRECT replace the group / the address as sent / the forwarding
  mailbox (RelatedRecipientAddress) by the addresses of the event, in any event order;
  a mailbox that keeps a copy has a REDIRECT to itself and stays a recipient
  DROP with "250 ... Expanded" or "... Forwarded" for a replaced address is no failure
  message: Pending while any recipient has no outcome; Delivered when all got it,
  Failed when none did, else Partial
  events without MessageId and InternalMessageId are separate messages
  NDRs generated by Exchange (MessageId with a DSN event) are not messages
        |
        v
Get-DeliveryStats           Messages, Delivered, Partial, Failed, Pending, Deferred, NDR,
                            DeliveryRate = delivered recipients / (delivered + failed
                            recipients)
        |
        v
Format-DeliveryRate         "90% of recipients (9 of 10 recipients with an outcome
                            delivered, 0 pending)",
                            the same text in Dashboard, Summary report and CLI
```

Statistics (By Sender / Recipient / Domain / Hour) count the same messages: one row
value per message (By Recipient: per message and recipient), size once per message.
By Connector still counts events (EventCount) next to UniqueMessages.

## Message Tracking Flow

```
User input:
  MessageId / Sender / Recipient / Subject
  EventId filter / Date range
  (End follows the clock until the user picks a value: Read-TrackingPeriod)
        |
        v
Get-MessageTrackingLog
  (with all filters)
        |
        v
DataGrid (tracking results)
        |
        +--------> [Show Message Path]
        |               |
        |               v
        |          Filter by selected MessageId
        |          Sort by Timestamp ASC
        |               |
        |               v
        |          Popup window with step-by-step path:
        |            [1] RECEIVE -> [2] SUBMIT -> [3] SEND -> [4] DELIVER
        |            with connectors, IPs, contexts
        |
        +--------> [Export]
                        |
                        v
                   CSV / JSON file
```

The search reads at most 1000 events per server. When a server returned that many the
result label (GUI) and the output (CLI) say `LIMIT REACHED ...`.

## Follow

```
Follow on -> Start-Follow (begin: 256 KB before the end of the log | the last 15 minutes)
  every 10 s, unless a read still runs:
    job: Read-LogFollow | Read-TrackingFollow (position)
      logs:     per file the bytes after the last whole line, the older file first
      tracking: per server from 5 minutes before the position, repeated events left out;
                more than the limit: new events first, then once more what is 5 minutes old
    -> new rows + next position (both or neither)
        -> rows at the end of the table, more than 5000: the oldest off
        -> the list goes on to the end, or stands still and counts
  failure -> rows and position stay, Problems says since when; next try after 10 to 60 s
another type, path, scope, connection -> off, a late answer is dropped
```

## Change of Protocol Logging

The Logs tab has a button each for Enable and Disable (owner decision Q5):

```
Enable | Disable click -> connection and type of the click are kept -> read the state again
  state unknown, no connector to change -> nothing is changed, the tab says why
  prompt: each connector with its change, those that stay, the whole organization for send
  another tab, mode or window is open by now, the cursor is in a field -> not asked, the tab says why
  Yes, still the same connection -> Set-TransportLogging for the named ones
      -> both buttons stay off until this change has ended, also over a reconnect
      -> operator log: one entry per connector (OK, FAILED, UNKNOWN)
      -> read and show the state again
```

## Protocol Log Parsing Flow

```
User selects log directory
  (SendProtocolLog / ReceiveProtocolLog of Get-TransportService,
   Frontend types: of Get-FrontendTransportService)
        |
        v
Get-ChildItem *.LOG
  (newest N files)
        |
        v
For each file:
  Parse #Fields: header -> column names
  Parse CSV data lines
  Apply text filter across all columns
        |
        v
DataGridView (parsed entries)
  date-time | connector-id | session-id | sequence-number | ...
  local-endpoint | remote-endpoint | event | data | context
```

## Header Analysis Flow

```
User pastes headers / loads file
        |
        v
Parse-EmailHeaders
  |
  +-- Extract: Message-ID, From, To, Subject, Date, Return-Path
  +-- Extract: SPF, DKIM, DMARC results
  +-- Extract: X-MS-Exchange-* headers
  +-- Parse Received: headers
  |     Unfold multiline -> extract From/By/With/For/TLS/Timestamp
  |     Reverse to chronological order
  |     Calculate delays between hops
  |
  v
Display:
  Info panel (Message-ID, From/To, auth results, total delay)
  Hops grid (# | From | By | Protocol | TLS | Timestamp | Delay)
  X-Headers grid (Header | Value)
```

## Transport Reports Flow

```
User selects report type
        |
        v
Get-TransportReportData
  |
  +-- Queues:      Get-Queue -> summary by status
  +-- Connectors:  Get-SendConnector + Get-ReceiveConnector
  +-- AgentLog:    Get-TransportAgent + Get-AgentLog
  +-- RoutingTable: Get-TransportConfig + Get-TransportService
  +-- DSN:         Get-TransportConfig + Get-MessageTrackingLog (DSN)
  +-- Summary:     Get-MessageTrackingLog -> event counts, Get-DeliveryStats,
  |                top senders, failures with the reason from RecipientStatus
  +-- Pipeline:    Get-TransportAgent (sorted by priority)
  +-- BackPressure: Get-ExchangeDiagnosticInfo (ResourceThrottling)
  +-- Full:        All of the above
        |
        v
Console-style text output in dark theme textbox
        |
        v
[Save to File] -> .txt / .json
```
