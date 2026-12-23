# ExchangeRetry

[English](README.md) | [Русский](README.ru.md)

A window and a command line for the mail transport of on-premises Microsoft Exchange: queues, message tracking, transport logs, headers, DNS and reports in one place, for one server or all of them. PowerShell only, nothing to install on the servers.

![Dashboard](docs/img/dashboard.png)

**0.11.2** is the current version, see the [changelog](CHANGELOG.md).

## Quick start

You need:

- Windows with a desktop and Windows PowerShell 5.1 (the window is checked on it). PowerShell 7 should work too.
- On-premises Exchange. Checked in a lab on Exchange 2019 and Subscription Edition; for 2013 and 2016 the cmdlets are the same, but nobody has run it there.
- An account with rights to the Exchange transport cmdlets.

```powershell
# In the Exchange Management Shell on the server, or on a workstation in the domain
.\ExchangeRetry.ps1
```

In the Exchange Management Shell the window connects to the local server by itself. On a workstation, type the full name of the server and press **Connect**: it opens a Kerberos session to `http://<server>/PowerShell/` as the current Windows user.

Files from a downloaded ZIP may be blocked by Windows. If the script refuses to start:

```powershell
Get-ChildItem -Recurse -Filter *.ps1 | Unblock-File
```

## The window

Seven tabs. **Scope** at the top chooses one server or **(All Servers)**.

| Tab | What it is for |
|-----|----------------|
| **Dashboard** | Alerts, delivery in the last hour and day, queues, connectors |
| **Queues** | Retry, suspend and resume a queue; resume, suspend and remove messages; recent errors (FAIL, DEFER, DSN) |
| **Message Tracking** | Search by sender, recipient, subject, Message-ID, event and period; the path of a message and its trace across servers |
| **Logs** | SMTP protocol logs, connectivity logs, regex search in any transport log, protocol logging on and off. The Frontend service has log types of its own |
| **Header Analyzer** | Hops with delays, SPF, DKIM, DMARC, ARC, TLS. Needs no connection |
| **Diagnostics** | DNS from inside and outside (MX, SPF, DKIM, DMARC, Autodiscover), transport rules, certificates |
| **Reports** | 9 reports and 5 statistics tables |

### Queues

![Queues](docs/img/queues.png)

Every change asks first. The question names the server, the queue and the messages, and exactly those are changed, whatever is refreshed or selected meanwhile. Each action is written to the operator log with its real outcome: done, failed, or unknown when the server was lost while the command ran.

### Message Tracking and Follow

![Message Tracking with Follow](docs/img/tracking-follow.png)

**Follow** shows new events as they are written, with the filters of the tab, like `tail -f`. It works on Message Tracking and on the protocol and connectivity logs. The list stands still while you scroll up or select a row, and a button counts what came meanwhile.

### Problems instead of red text

![Problems](docs/img/problems.png)

A **red icon** in the head of a table means that it was not read completely. A click opens the list: which server, why, and which tables it concerns. **Problems** beside **Jobs** gives the number for the open tab. The Dashboard says "All clear" only when everything was read.

### Keys

| Key | Action |
|-----|--------|
| **F5** | Refresh the tab |
| **Ctrl+E** | Export, where the tab has an export |
| **Ctrl+F** | To the search or filter field |
| **Escape** | Clear it |
| **Alt+P** | Open the list of problems |

## Command line

`ExchangeTrace.ps1` needs no desktop, so it runs on Server Core and in scheduled tasks.

```powershell
# One message, or all of a sender in the last 7 days
.\ExchangeTrace.ps1 -MessageId "<abc@example.com>" -Server exchange01.example.com
.\ExchangeTrace.ps1 -Sender user@example.com -StartDate (Get-Date).AddDays(-7) -Server exchange01.example.com

# A report: Full, Queues, Connectors, AgentLog, RoutingTable, DSN, Summary
.\ExchangeTrace.ps1 -Report Summary -Server exchange01.example.com

# Headers from a file, and a search in log files
.\ExchangeTrace.ps1 -HeaderFile .\header.txt
.\ExchangeTrace.ps1 -TransportLogPath "\\exchange01\TransportLogs" -SearchPattern "user@example.com"

# Into a file
.\ExchangeTrace.ps1 -Recipient user@example.com -Server exchange01.example.com -OutputFile result.csv -OutputFormat CSV
```

Without `-StartDate` the last 24 hours are searched. Exit code `0` means done, also when nothing was found; `1` means an error.

## Settings and the operator log

Both are in `%APPDATA%\ExchangeRetry`, for each Windows user separately:

- `operator-log.csv` - who changed what on which server, and the outcome;
- `settings.json` - size of the window, last server, `RefreshIntervalSec` (30), `FollowIntervalSec` (10) and the alert limits: `MaxQueueDepth` (100), `MinDeliveryRate` (95), `MaxRetryQueues` (0).

`EXCHANGE_SERVER` in the environment fills the server field at the start.

## Good to know

- Up to **1000 events per server** come with one tracking search. When there are more, the table has the red icon: narrow the period or the filter.
- The delivery rate counts **recipients**, not messages. A message to 10 people with one failure is 90%, not 0%. [How it is counted](docs/guide.md#delivery-figures).
- When a server goes silent, the window stays usable, but it may take a minute or two until every tab says so. [What happens then](docs/guide.md#a-server-that-goes-silent).
- A single message in Retry cannot be sent again by itself, Exchange has no such command. **Retry Queue** makes the whole queue try now.
- In a CSV export a text that begins with `=`, `+`, `-`, `@`, a tab or a carriage return gets an apostrophe in front, so that Excel does not run the subject of a foreign mail as a formula. Numbers and dates are as they were. Where Windows uses a semicolon as list separator (Russian settings, for example), a double click cuts the lines at other places and this protection is not complete: open the file through the import of Excel with the comma as delimiter. For scripts take JSON, the data there is exact.
- The window does not run on Server Core. Use the command line there.

## More

- [docs/guide.md](docs/guide.md) - every behaviour in detail, project structure
- [docs/architecture.md](docs/architecture.md) and [docs/data-flow.md](docs/data-flow.md) - how it is built
- [CHANGELOG.md](CHANGELOG.md) - all versions

Tests need Pester 5: `Invoke-Pester -Path ./tests/`. They leave the settings and the operator log of the current user alone.
