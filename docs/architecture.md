# Architecture

## Transport Pipeline Coverage

```
                        ExchangeRetry Coverage
                        ======================

  Internet/Internal
        |
        v
  +------------------+     +------------------+
  | Receive          |     | Protocol Logs    |  <-- Tab: Logs, Protocol
  | Connector        |---->| (SMTP Receive)   |      Parse & filter
  | (SMTP/TLS)       |     +------------------+
  +------------------+
        |
        v
  +------------------+     +------------------+
  | Transport        |     | Agent Log        |  <-- Tab: Reports > AgentLog
  | Agents           |---->| (actions/events) |      View agent decisions
  | (anti-spam, etc) |     +------------------+
  +------------------+
        |
        v
  +------------------+     +------------------+
  | Categorizer      |     | Message Tracking |  <-- Tab: Message Tracking
  | (routing,        |---->| RECEIVE/SUBMIT   |      Filter by EventId,
  |  resolution)     |     | RESOLVE/EXPAND   |      Sender, Recipient,
  +------------------+     +------------------+      Subject, dates
        |
        v
  +------------------+     +------------------+
  | Queue            |     | Queue Viewer     |  <-- Tab: Queues
  | (submission,     |---->| retry/suspend/   |      Manage messages,
  |  delivery,       |     | remove + errors  |      view FAIL/DEFER/DSN
  |  poison, shadow) |     +------------------+
  +------------------+
        |
        v
  +------------------+     +------------------+
  | Send             |     | Protocol Logs    |  <-- Tab: Logs, Protocol
  | Connector        |---->| (SMTP Send)      |      Parse & filter
  | (SMTP/TLS)       |     +------------------+
  +------------------+
        |
        v
  +------------------+     +------------------+
  | Delivery /       |     | Message Tracking |  <-- Tab: Message Tracking
  | Relay            |---->| DELIVER/SEND/    |      "Show Message Path"
  |                  |     | FAIL/DSN/DEFER   |      full route view
  +------------------+     +------------------+

  +------------------+
  | Email Headers    |     <-- Tab: Header Analyzer
  | (Received hops,  |         Parse hops, delays,
  |  SPF/DKIM/DMARC, |         SPF/DKIM/DMARC,
  |  X-Headers, TLS) |         X-MS-Exchange-*
  +------------------+

  +------------------+
  | Transport Logs   |     <-- Tab: Logs, Text search
  | (connectivity,   |         Text search with
  |  routing, any)   |         context display
  +------------------+
```

## Window and core

```
  ExchangeRetry.ps1 (WPF window)        ExchangeTrace.ps1 (command line)
  gui/Shell.ps1, gui/tabs, gui/xaml           |
  gui/XamlLoader.ps1, gui/Dialogs.ps1,        |
  gui/Tables.ps1, gui/ResultWindow.ps1,       |
  gui/Follow.ps1                              |
        |                                     |
        v                                     v
  lib/ without controls: Connection (states, texts, connect and disconnect),
  AppState, Requests, Views, Follow, AsyncRunner, Monitoring, Core, Diagnostics
```

The command line loads `lib/Core.ps1` only. How the window is built and why: `docs/gui-wpf.md`.

## Tabs

| Tab | What it has | Code and layout |
|-----|-------------|-----------------|
| Dashboard | Alerts, delivery, queues, connectors, a panel each | `Dashboard` |
| Queues | Queues, messages of the selected queue, recent errors; actions for a queue and for messages | `Queues` |
| Message Tracking | Search, events, Message Path and Cross-Server Trace in windows of their own | `Tracking` |
| Logs | Modes Protocol, Connectivity and Text search, for the logs of the Transport and of the Front End Transport service (`Frontend ...`); protocol logging on and off | `Logs` |
| Header Analyzer | Hops, delays, authentication, X-headers; needs no connection | `Headers` |
| Diagnostics | DNS, Transport Rules, Certificates, a page each | `Diagnostics` |
| Reports | Five statistics tables and nine reports in one list | `Reports` |

A name in the last column stands for `gui/tabs/<name>.ps1` and `gui/xaml/<name>.xaml`.

### Message Path (window of its own)
```
+------------------------------------------------------------------+
| MESSAGE PATH: <abc123@domain.com>                                  |
| Subject: Test Message                                              |
| Sender: user@domain.com                                            |
|                                                                    |
|   [1] 14:22:01.123  RECEIVE      SMTP       EX01                  |
|       Connector : Default Frontend EX01                            |
|       Recipients: dest@target.com                                  |
|       ClientIP  : 203.0.113.10 (mail.sender.com)                  |
|                                                                    |
|   [2] 14:22:01.456  SUBMIT       STOREDRV   EX01                  |
|       Recipients: dest@target.com                                  |
|                                                                    |
|   [3] 14:22:02.100  SEND         SMTP       EX01                  |
|       Connector : Outbound to Internet                             |
|       Recipients: dest@target.com                                  |
|                                                                    |
|   [4] 14:22:03.200  DELIVER      STOREDRV   EX02                  |
|       Recipients: dest@target.com                                  |
+------------------------------------------------------------------+
```
