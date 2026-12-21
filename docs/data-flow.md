# Data Flow

## Connection & Server Discovery

Two ways, chosen at startup (`Test-ExchangeManagementShell`):

```
A) GUI started inside EMS (Exchange cmdlets already loaded)
   Connect click -> Get-ExchangeTransportServers in the UI runspace -> completeConnect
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

Details that matter:

- **Values for callbacks.** OnComplete / OnError run later from the poller timer,
  when the click handler's local variables are gone. Everything a callback needs from
  the click (server, queue identity, NDR flag, report type) goes into
  `Start-AsyncJob -State @{...}` and arrives as the second callback parameter:
  `param($result, $state)`. A Pester test checks every callback in ExchangeRetry.ps1.
- **Job runspace init** (`New-AsyncInitScript`): lib files, then the snap-in when one
  is registered, else the remoting module. The module is imported by its .psd1/.psm1
  file path, so a TEMP path with `[ ]` works. A failed load is written to the job
  console, never swallowed.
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

Queue actions (toolbar and queue context menu): Retry Queue, Suspend Queue,
Resume Queue (`Invoke-QueueRetry` / `Invoke-QueueSuspend` / `Invoke-QueueResume`).
Retry Queue on a Suspended queue changes nothing on the server, so it is not run and
the GUI says to use Resume Queue. Each action is written to the operator log
(`%APPDATA%\ExchangeRetry\operator-log.csv`) with the queue identity and OK /
SKIPPED / FAILED; removals as `RemoveMessage(NDR=True|False)`.

When reading queues fails (for example the Transport service is stopped), the queue grid
and the message grid below it are emptied (a failed message read empties the message grid
too) and the label next to the filter shows `QUEUES UNAVAILABLE at <time>` with the
time of the last good read; the Dashboard builds its alerts only from its own read and
raises `Queue data unavailable` instead of alerts from older data.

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
  Summary: FAIL: N | DEFER: N | DSN: N | Total: N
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
  EXPAND / RESOLVE replace the group / the address as sent (RelatedRecipientAddress)
  by the members / the resolved address
  message: Failed if any recipient failed, Delivered if any delivered, else Pending
  events without MessageId and InternalMessageId are separate messages
  NDRs generated by Exchange (DSN event, no RECEIVE) are not messages
        |
        v
Get-DeliveryStats           Messages, Delivered, Failed, Pending, Deferred, NDR,
                            DeliveryRate = Delivered / (Delivered + Failed)
        |
        v
Format-DeliveryRate         "71.4% (25 of 35 finished messages delivered, 0 pending)"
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
  (End follows the clock until the user picks a value: Resolve-TrackingEnd)
        |
        v
Get-MessageTrackingLog
  (with all filters)
        |
        v
DataGridView (tracking results)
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

## Protocol Log Parsing Flow

```
User selects log directory
  (SendProtocolLog / ReceiveProtocolLog)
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
