# ExchangeRetry

Класс: A

## Overview
Полнофункциональный GUI + CLI для мониторинга и управления транспортом Microsoft Exchange. Отслеживание сообщений на каждом этапе пайплайна: очереди, message tracking, SMTP protocol logs, transport logs, анализ заголовков, отчёты. Все операции выполняются асинхронно через runspaces - GUI никогда не зависает.

## Quick Start
```powershell
# Окно (WPF), семь вкладок
.\ExchangeRetry.ps1

# CLI - парсинг заголовков
.\ExchangeTrace.ps1 -HeaderFile .\header.txt

# CLI - трассировка по Message-ID
.\ExchangeTrace.ps1 -MessageId "<abc@domain.com>" -Server exchange01

# CLI - поиск по транспортным логам
.\ExchangeTrace.ps1 -TransportLogPath "\\server\TransportLogs" -SearchPattern "user@domain.com"

# CLI - отчёт
.\ExchangeTrace.ps1 -Report Full -Server exchange01

# Тесты
Invoke-Pester -Path ./tests/
```

## Architecture

### Модульная структура (lib/):
- `Core.ps1` - Exchange-функции: подключение, очереди, message tracking, headers, reports
- `Diagnostics.ps1` - DNS (MX/SPF/DKIM/DMARC), transport rules, certificates, connectivity logs
- `Monitoring.ps1` - settings, cache, operator log, alerts, statistics
- `Views.ps1` - тексты, строки таблиц и уровни для окна, без контролов
- `AsyncRunner.ps1` - async framework: runspaces, job tracker; без контролов, журнал и счётчик даёт окно через `Set-AsyncUi`
- `Follow.ps1` - живой просмотр: что приносит чтение журнала или трекинга и откуда начнётся следующее
- `AppState.ps1` - подключение и номера запросов: какой ответ ещё актуален; без контролов
- `Requests.ps1` - что выполняет каждое задание (`New-*Request`) и `Start-Request`; окно запускает задания только через него
- `Connection.ps1` - Connect, Disconnect, подпись состояния, Scope, уборка при закрытии

### Окно WPF (`ExchangeRetry.ps1`, `gui/`)
- План и правила: `docs/gui-wpf.md`. С v0.9.1 (шаг 15) это единственное окно, старое (WinForms) удалено; последняя версия с ним - v0.9.0. Параметров у скрипта нет; ошибку запуска показывает `Show-StartFailure` (консоль и окно с сообщением), способы запуска проверяет `tests/Start.Tests.ps1`
- `gui/Shell.ps1` - окно, опрос заданий, автообновление, клавиши, размер; `gui/XamlLoader.ps1`, `gui/Dialogs.ps1`, `gui/Tables.ps1`; разметка и тема в `gui/xaml/`
- Обработчики читают только `$script:App` и вызывают функции; `DispatcherTimer` не используется, опрос присылает фоновый поток
- `gui/tabs/<Вкладка>.ps1` и `gui/xaml/<Вкладка>.xaml`: в коде только подписки, запрос и одно присваивание `DataContext`. Что показать, решает функция в `lib/Views.ps1`; образец - Dashboard
- Dashboard - образец только для панелей без выбора строк. Вкладка с большой таблицей или действиями над строкой (Queues, Message Tracking, Logs) строит таблицу в задании, ставит её в строку `*`, а не в прокручиваемую страницу, и после обновления возвращает выбор по ключу с отключённым обработчиком (`docs/gui-wpf.md`, 3.2 и 3.3)
- Образец вкладки с таблицами и действиями - Queues. Таблицу меняет только `Set-GridTable` (`gui/Tables.ps1`): она сохраняет выбор по `RowKey`, сортировку и прокрутку; обработчик `SelectionChanged` в это время выходит по `$script:App.FillingGrid`. Колонки привязаны по имени (`{Binding Identity}`), не `[Identity]`: иначе не работает сортировка. Исключение - Logs: колонки из `#Fields` создаёт код, привязка `[date-time]` и явный `SortMemberPath`
- Действие берёт цель один раз, при нажатии: `New-RequestStamp`, значения строк, запрос; затем `Confirm-Action`, `Get-StaleReason`, `Start-Request -State $request.State` и `Complete-QueueAction` (журнал оператора). После ответа экран не читать
- Большая таблица - Message Tracking: `RowKey` каждой строки свой (`ConvertTo-TrackingTable`), подсветка письма - колонка `SameMessage`. Переход на письмо с другой вкладки - `Show-TrackedMessage`: чистит фильтры и сам ищет. Текст или таблица в отдельном немодальном окне - `Show-ResultWindow`
- Проблемы вкладки (не прочитано, прочитано не всё, достигнут предел) идут одной дорогой: функция в `lib/Views.ps1` кладёт в состояние `At` и `Problems` (`New-Problem`), вкладка после каждого чтения, удачного тоже, вызывает `Set-ShellProblem -Tab -Table -State`. Хранит их `$AppState.Problems` (`Set-AppProblem`, `Get-AppProblem`), показывают число `BtnProblems`, значки в заголовках и `gui/Problems.ps1`. Значок (стиль `ProblemMark`) вкладка один раз связывает с таблицей через `Add-ProblemMark`; показывает и убирает его только `Show-ShellProblems`. Красных строк нет, на Dashboard тоже: там состояние у каждой панели (`States`), в Alerts только настоящие тревоги; пустую область занимает `Empty` из `Get-TablePanelView`. Ответ на ввод (INVALID REGEX, NO SUCH NAME) - не проблема, он стоит у поля или в результате
- Предупреждения `Get-ExchangeServer`: в потоке окна вызов только с `-WarningAction SilentlyContinue` (proxy из EMS пишет в консоль мимо `3>&1`), текст читает задание Connect - `Get-ExchangeServerWarning`
- Вкладка подключается через `Add-ShellTab` с набором действий (Clear, Connected, Auto, LogPaths, Domains, Refresh, Export, Find, Reset, Tick, Save)
- Несколько результатов на одной вкладке - Reports: у каждого отчёта свои текст, заголовок и ошибка, поэтому чужой текст не показать и не сохранить. Вкладка без сервера - Header Analyzer: в `Add-ShellTab` нет `Clear`

- Журналы - Logs: три режима со своими полями, результатом и ошибкой в `$script:App.Logs.Modes`. Таблицу строит `Get-LogTableRead` в задании; что не попало в строки (файлы, пределы, regex), говорит `Get-LogTableState`. Путь, вписанный окном, помнит `Filled`, любой другой путь - оператора, его не менять
- Живой просмотр (Follow) - `gui/Follow.ps1` на все таблицы, правила в `docs/gui-wpf.md`, 3.2.2. Таблица растёт на месте, поэтому место строки в списке объектов - `RowIndex` минус `Offset`. Место чтения задание копирует, а не меняет
- Типы `Frontend ...` - журналы службы Front End Transport: пути дает `Get-FrontendTransportService`, а не `Get-TransportService`. Командлет для фоновых заданий должен быть в списке экспорта `Connect-ExchangeRemote`
- Включение и выключение логирования: сначала чтение состояния, затем вопрос через `Invoke-ShellLater`, запрос готов до вопроса; в журнале оператора запись на каждый коннектор

### Async Architecture:
- Все Exchange-операции выполняются в PowerShell runspaces (Start-AsyncJob)
- Фоновый поток раз в 200 мс присылает окну опрос завершённых jobs, UI-callbacks идут в потоке окна
- Сессию и runspace готового задания закрывает `Start-AsyncCleanup` в фоне, в потоке окна нельзя: с молчащим сервером это 20-40 с на задание. Пределы: с 10 незакрытых ждёт автообновление, с 30 `Start-Request` отказывает чтениям и действиям
- Отвечает ли сервер: `Add-ServerSessionCheck` и `Get-ServerLink` (Core), `Set-AppLink` (AppState), отметка - `Update-ShellLink`. Обрыв во время команды - `Unknown`, в журнале оператора `UNKNOWN`; нет сессии - `FAILED`
- Закрытие: `Stop-AppJobs` не ждёт, `Wait-AppJobs` (до 5 с) - когда окна уже нет
- Счётчик running jobs в строке состояния
- Панель Jobs (сворачивается) с логом всех операций
- Comprehensive try/catch - ядро не падает при ошибках модулей/связи

### CLI (ExchangeTrace.ps1):
- Те же функции в консольном режиме с цветным выводом
- Экспорт в CSV/JSON

## Configuration
- `EXCHANGE_SERVER` - FQDN Exchange-сервера (env или ввод в GUI)
- Follow: 10 секунд (`FollowIntervalSec`, не меньше 5)
- Auto-refresh: 30 секунд (настраивается). Не запускается если есть running jobs
- Settings persist в AppData (JSON)

## Testing
- Framework: Pester v5
- Тесты: `tests/ExchangeRetry.Tests.ps1`, `tests/ExchangeTrace.Tests.ps1`, `tests/MailFlow.Tests.ps1`, `tests/Review077.Tests.ps1`, `tests/Partial078.Tests.ps1`, `tests/Review079.Tests.ps1`, `tests/Review0710.Tests.ps1`, `tests/DataTable.Tests.ps1`, `tests/Views.Tests.ps1`, `tests/AsyncRunner.Tests.ps1`, `tests/SourceFailure.Tests.ps1`, `tests/Requests.Tests.ps1`, `tests/AppState.Tests.ps1`, `tests/Wpf.Tests.ps1`, `tests/Start.Tests.ps1`, `tests/Dashboard.Tests.ps1`, `tests/QueueTables.Tests.ps1`, `tests/Queues.Tests.ps1`, `tests/TrackingTables.Tests.ps1`, `tests/Tracking.Tests.ps1`, `tests/Logs.Tests.ps1`, `tests/WpfFunctions.Tests.ps1`, `tests/Headers.Tests.ps1`, `tests/Diagnostics.Tests.ps1`, `tests/Reports.Tests.ps1`, `tests/ResultWindow.Tests.ps1`, `tests/ServerLink.Tests.ps1`, `tests/Problems.Tests.ps1`, `tests/Follow.Tests.ps1`, `tests/Isolation.Tests.ps1`, `tests/Accept0112.Tests.ps1` (подставные элементы: `tests/WpfStandIns.ps1`, данные: `tests/fixtures/`)
- Файл тестов, который загружает `lib/Monitoring.ps1`, в следующей строке задаёт `$script:AppDataPath` внутри `$TestDrive`: иначе он пишет в настоящие настройки и журнал оператора. За этим следит `tests/Isolation.Tests.ps1`
- CSV пишет только `Export-CsvFile` (`lib/Core.ps1`): она ставит апостроф перед текстом, который Excel принял бы за формулу

## Versioning
- Текущая версия: 0.11.3
- История версий - `CHANGELOG.md`. README короткий и на двух языках (`README.md`, `README.ru.md`): правки вносить в оба, подробности поведения - в `docs/guide.md`. Строка `**x.y.z**` в README проверяется тестом
