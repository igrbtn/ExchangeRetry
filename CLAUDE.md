# ExchangeRetry

Класс: A

## Overview
Полнофункциональный GUI + CLI для мониторинга и управления транспортом Microsoft Exchange. Отслеживание сообщений на каждом этапе пайплайна: очереди, message tracking, SMTP protocol logs, transport logs, анализ заголовков, отчёты. Все операции выполняются асинхронно через runspaces — GUI никогда не зависает.

## Quick Start
```powershell
# Окно (WPF), семь вкладок
.\ExchangeRetry.ps1

# Старое окно (WinForms), девять вкладок - путь назад
.\ExchangeRetry.WinForms.ps1

# CLI — парсинг заголовков
.\ExchangeTrace.ps1 -HeaderFile .\header.txt

# CLI — трассировка по Message-ID
.\ExchangeTrace.ps1 -MessageId "<abc@domain.com>" -Server exchange01

# CLI — поиск по транспортным логам
.\ExchangeTrace.ps1 -TransportLogPath "\\server\TransportLogs" -SearchPattern "user@domain.com"

# CLI — отчёт
.\ExchangeTrace.ps1 -Report Full -Server exchange01

# Тесты
Invoke-Pester -Path ./tests/
```

## Architecture

### Модульная структура (lib/):
- `Core.ps1` — Exchange-функции: подключение, очереди, message tracking, headers, reports
- `Diagnostics.ps1` — DNS (MX/SPF/DKIM/DMARC), transport rules, certificates, connectivity logs
- `Monitoring.ps1` — settings, cache, operator log, alerts, statistics
- `Views.ps1` - тексты, строки таблиц и уровни для окна, без контролов
- `AsyncRunner.ps1` - async framework: runspaces, job tracker; без контролов, журнал и счётчик даёт окно через `Set-AsyncUi`
- `AsyncRunnerWinForms.ps1` - панель Jobs, прогресс-бар и таймер для окна WinForms
- `AppState.ps1` - подключение и номера запросов: какой ответ ещё актуален; без контролов
- `Requests.ps1` - что выполняет каждое задание (`New-*Request`) и `Start-Request`; окно запускает задания только через него
- `Connection.ps1` - Connect, Disconnect, подпись состояния, Scope, уборка при закрытии; общее для старого и нового окна

### Окно WPF (`ExchangeRetry.ps1`, `gui/`)
- План и правила: `docs/gui-wpf.md`. С v0.9.0 (шаг 14) это основное окно. Параметров у скрипта нет; ошибку запуска показывает `Show-StartFailure` (консоль и окно с сообщением), способы запуска проверяет `tests/Start.Tests.ps1`
- `gui/Shell.ps1` - окно, опрос заданий, автообновление, клавиши, размер; `gui/XamlLoader.ps1`, `gui/Dialogs.ps1`, `gui/Tables.ps1`; разметка и тема в `gui/xaml/`
- Обработчики читают только `$script:App` и вызывают функции; `DispatcherTimer` не используется, опрос присылает фоновый поток
- `gui/tabs/<Вкладка>.ps1` и `gui/xaml/<Вкладка>.xaml`: в коде только подписки, запрос и одно присваивание `DataContext`. Что показать, решает функция в `lib/Views.ps1`; образец - Dashboard
- Dashboard - образец только для панелей без выбора строк. Вкладка с большой таблицей или действиями над строкой (Queues, Message Tracking, Logs) строит таблицу в задании, ставит её в строку `*`, а не в прокручиваемую страницу, и после обновления возвращает выбор по ключу с отключённым обработчиком (`docs/gui-wpf.md`, 3.2 и 3.3)
- Образец вкладки с таблицами и действиями - Queues. Таблицу меняет только `Set-GridTable` (`gui/Tables.ps1`): она сохраняет выбор по `RowKey`, сортировку и прокрутку; обработчик `SelectionChanged` в это время выходит по `$script:App.FillingGrid`. Колонки привязаны по имени (`{Binding Identity}`), не `[Identity]`: иначе не работает сортировка. Исключение - Logs: колонки из `#Fields` создаёт код, привязка `[date-time]` и явный `SortMemberPath`
- Действие берёт цель один раз, при нажатии: `New-RequestStamp`, значения строк, запрос; затем `Confirm-Action`, `Get-StaleReason`, `Start-Request -State $request.State` и `Complete-QueueAction` (журнал оператора). После ответа экран не читать
- Большая таблица - Message Tracking: `RowKey` каждой строки свой (`ConvertTo-TrackingTable`), подсветка письма - колонка `SameMessage`. Переход на письмо с другой вкладки - `Show-TrackedMessage`: чистит фильтры и сам ищет. Текст или таблица в отдельном немодальном окне - `Show-ResultWindow`
- Вкладка подключается через `Add-ShellTab` с набором действий (Clear, Connected, Auto, LogPaths, Domains, Refresh, Export, Find, Reset, Tick, Save)
- Несколько результатов на одной вкладке - Reports: у каждого отчёта свои текст, заголовок и ошибка, поэтому чужой текст не показать и не сохранить. Вкладка без сервера - Header Analyzer: в `Add-ShellTab` нет `Clear`

- Журналы - Logs: три режима со своими полями, результатом и ошибкой в `$script:App.Logs.Modes`. Таблицу строит `Get-LogTableRead` в задании; что не попало в строки (файлы, пределы, regex), говорит `Get-LogTableState`. Путь, вписанный окном, помнит `Filled`, любой другой путь - оператора, его не менять
- Включение и выключение логирования: сначала чтение состояния, затем вопрос через `Invoke-ShellLater`, запрос с `-PerConnector` готов до вопроса; в журнале оператора запись на каждый коннектор

### Старое окно (`ExchangeRetry.WinForms.ps1`), 9 вкладок:
Остаётся рабочим до шага 15 (решает владелец), поведение не менять. Тесты к его коду: `Window`, `AppState`, `SourceFailure`, `Requests`, `Review*`, часть `ExchangeRetry`, `Views`, `AsyncRunner` и `Wpf`.
1. **Dashboard** — здоровье транспорта: очереди, delivery rate (1h/24h), коннекторы, алерты
2. **Queues** — управление очередями: retry/suspend/remove с фильтрацией, auto-refresh, панель ошибок (FAIL/DEFER/DSN)
3. **Message Tracking** — Get-MessageTrackingLog с фильтрами + Show Message Path + Cross-Server Trace
4. **Protocol Logs** — парсинг SMTP Send/Receive protocol logs
5. **Log Search** — текстовый поиск по любым логам с контекстом
6. **Header Analyzer** — парсинг email-заголовков: hops, delays, SPF/DKIM/DMARC, TLS, X-Headers
7. **Diagnostics** — DNS health check, Transport Rules, Certificates, Connectivity Logs
8. **Statistics** — по отправителям, получателям, доменам, часам, коннекторам
9. **Reports** — Full, Queues, Connectors, AgentLog, RoutingTable, DSN, Summary, Pipeline, BackPressure

### Async Architecture:
- Все Exchange-операции выполняются в PowerShell runspaces (Start-AsyncJob)
- WinForms Timer (200ms) опрашивает завершение jobs и вызывает UI-callbacks
- Прогресс-бар и счетчик running jobs в нижней панели
- Collapsible job console с логом всех операций
- Comprehensive try/catch — ядро не падает при ошибках модулей/связи

### CLI (ExchangeTrace.ps1):
- Те же функции в консольном режиме с цветным выводом
- Экспорт в CSV/JSON

## Configuration
- `EXCHANGE_SERVER` — FQDN Exchange-сервера (env или ввод в GUI)
- Auto-refresh: 30 секунд (настраивается). Не запускается если есть running jobs
- Settings persist в AppData (JSON)

## Testing
- Framework: Pester v5
- Тесты: `tests/ExchangeRetry.Tests.ps1`, `tests/ExchangeTrace.Tests.ps1`, `tests/MailFlow.Tests.ps1`, `tests/Review077.Tests.ps1`, `tests/Partial078.Tests.ps1`, `tests/Review079.Tests.ps1`, `tests/Review0710.Tests.ps1`, `tests/DataTable.Tests.ps1`, `tests/Views.Tests.ps1`, `tests/AsyncRunner.Tests.ps1`, `tests/SourceFailure.Tests.ps1`, `tests/Requests.Tests.ps1`, `tests/AppState.Tests.ps1`, `tests/Window.Tests.ps1`, `tests/Wpf.Tests.ps1`, `tests/Start.Tests.ps1`, `tests/Dashboard.Tests.ps1`, `tests/QueueTables.Tests.ps1`, `tests/Queues.Tests.ps1`, `tests/TrackingTables.Tests.ps1`, `tests/Tracking.Tests.ps1`, `tests/Logs.Tests.ps1`, `tests/WpfFunctions.Tests.ps1`, `tests/Headers.Tests.ps1`, `tests/Diagnostics.Tests.ps1`, `tests/Reports.Tests.ps1`, `tests/ResultWindow.Tests.ps1` (подставные элементы: `tests/WpfStandIns.ps1`, данные: `tests/fixtures/`)

## Versioning
- Текущая версия: 0.9.0
