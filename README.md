# Work Timer

A local, presence-aware desktop work timer for Windows. **Work Timer** starts tracking on your first keyboard or mouse activity, calculates active time by subtracting inactive intervals from the workday, and maintains an editable daily history with an Excel export.

> **Privacy note:** Idle detection uses Windows' last-input timestamp to determine elapsed inactivity. The script does not capture keystrokes, mouse content, screenshots, or send timekeeping data to a remote service.

## Features

- **Automatic start:** Begins a workday when keyboard or mouse input is first detected.
- **Presence-aware tracking:** Detects inactivity after a configurable no-input threshold.
- **Accurate active-time calculation:** Active time is the workday elapsed time minus the union of inactive periods, preventing overlap from being counted twice.
- **Editable inactive periods:** Review, add, modify, or remove manual, idle, paused, offline, sleep, and post-workday intervals.
- **Pause and end controls:** Pause/resume the timer or explicitly end the workday.
- **Always-on-top timer bar:** A bar that spans the screen it is on. It shows status, active hours, the next-tenth-hour countdown, Planned Hours, Scheduled End, start time, inactive time, and presence. It adapts to the screen's width, and less frequent tools are in an ellipsis (**⋯**) menu.
- **Planned Hours and Scheduled End:** Set how long today's workday is planned to be (0.25–24 hours). Work Timer shows the resulting scheduled end time and remembers your last choice for new days (8.00 until you change it).
- **Keyboard and screen-reader support:** The bar's controls can be reached with Tab, and they have names and descriptions for Narrator and other screen readers.
- **End-of-day reminder:** From 15 minutes before Scheduled End, a reminder asks you to end the workday or snooze it for 5–50 minutes.
- **Sleep and restart recovery:** Detects sleep/hibernate gaps and asks whether a period while the app was closed should count as work or be excluded.
- **Daily history:** Browse, filter, and edit prior workdays; incomplete days can be reviewed and corrected.
- **Excel work log:** Generates an `Work History.xlsx` workbook with a table, totals, and formulas—without requiring Microsoft Excel or third-party PowerShell modules to create it.
- **Single-instance protection:** Ensures only one Work Timer process runs for each Windows user.
- **Convenient shortcuts:** Create a Start menu shortcut or start automatically at sign-in without administrator rights.
- **Native desktop experience:** Windows Forms UI, app icon, taskbar identity, and high-DPI support.

## Requirements

- Windows
- [PowerShell 7.2](https://learn.microsoft.com/powershell/)
- A desktop session capable of running Windows Forms
- No administrator rights required
- No external PowerShell modules required
- Microsoft Excel is **optional**: the script generates the `.xlsx` file directly; Excel or another spreadsheet application is only needed to view it.

## Installation

1. Download or clone this repository.
2. Keep the repository (or at least `src\WorkTimer.ps1`) in a location that will remain available. The Start menu and startup shortcuts the app creates point at the script's current path.
3. Open PowerShell 7 and run, from the repository folder:

   ```powershell
   cd C:\Path\To\Daily-Work-Timer
   pwsh -NoProfile -STA -ExecutionPolicy Bypass -File .\src\WorkTimer.ps1
   ```

   The `-ExecutionPolicy Bypass` value above applies only to that launch. Alternatively, use your organization's approved PowerShell execution-policy and code-signing process.

4. Work Timer opens as a desktop application. It waits for your first keyboard or mouse activity before starting the workday.

### Start without a console window

The app-created Start menu and startup shortcuts launch Work Timer without showing a PowerShell console. To launch it manually in the same manner, use:

```powershell
conhost.exe --headless pwsh.exe -NoProfile -STA -WindowStyle Hidden -File "C:\Path\To\Daily-Work-Timer\src\WorkTimer.ps1"
```

On supported Windows versions, the application uses `conhost --headless`; otherwise, its shortcut logic falls back to launching `pwsh` directly.

## How It Works

### Active-time calculation

```text
Active work = time since workday start − union of all inactive periods
```

Inactive periods may be created automatically or manually:

| Type | When it is used |
| --- | --- |
| **Idle (no input)** | No keyboard or mouse input exceeds the configured threshold. |
| **Paused** | You pause the timer. |
| **Manual** | You add a period in the Idle Periods editor. |
| **Timer not running** | You choose to exclude a gap after reopening the app. |
| **Computer asleep** | A sleep or hibernation gap is detected. |
| **After workday ended** | You reopen an already ended workday; the intervening time is excluded by default. |

All periods remain editable, and totals are recalculated after each change.

### Main window

The main window is an always-on-top bar that spans the width of the screen it is on, without covering the taskbar. It opens vertically centred on the primary screen. Drag its title bar to move it up or down, or onto another monitor. When you let go, it fits the full width of that monitor. Within about a second it also adjusts to changes in screen resolution, to monitors being added or removed, and to the taskbar moving. If you change the Windows display scale (for example from 100% to 150%), restart Work Timer.

From left to right the bar shows:

| Area | What it shows |
| --- | --- |
| **Work Timer** | The status (Waiting for activity, Tracking, Paused, Idle - not counting, or Workday complete) and a short message below it. Hover over a message to see the full text. The messages are explained after this table. |
| **Hours active** | Active hours rounded to one decimal place, with the exact duration below. |
| **Countdown** | Time until active time reaches the next 0.1 hour, with a progress bar. |
| **Planned Hours** | Editable planned length of today's workday, from 0.25 to 24 hours. The arrows change it by 0.25. You can also type a value and press Tab or Enter. |
| **Scheduled End** | Start time plus Planned Hours, as `HH:mm`. Pauses and idle periods do not move it. If it falls after midnight, it reads, for example, `01:30 +1d`, and hovering shows `Scheduled end: 01:30 (next day)`. The workday still closes at midnight (see [End-of-day reminder](#end-of-day-reminder)). Shows `-` until the workday starts. |
| **Started / Inactive / Presence** | Workday start time, total inactive time, and whether you are currently active or away. |
| **Pause Timer / End Workday** | Pause or resume tracking (the button reads **Resume Timer** while paused); end the workday and save it to history. |
| **⋯** | Menu with **Idle Periods**, **Work History**, **Edit Start Time**, **Advanced Tools**, and **Close Work Timer**. Two more items appear only when needed: **Fix Previous Workday...**, at the top, and **Planned Hours...**. Both are explained below. |

The message under the status is one of:

| Message | Meaning |
| --- | --- |
| **Saved to Excel** | Normal. History is saved to `Work History.xlsx`. |
| **Fix previous day** (amber) | A previous workday was never ended. Click the message, or choose **⋯ → Fix Previous Workday...**, to enter when you stopped. |
| **Excel file open** (amber) | `Work History.xlsx` is open in another program. It updates once the file is closed. |
| **Timer problem** (red) | Something went wrong. Hover to read the problem, and see [I need diagnostic details](#i-need-diagnostic-details). |

**On narrower screens**, the bar hides groups so that **Hours active**, **Pause Timer**, **End Workday**, and **⋯** always fit. It hides them in this order: Started/Inactive/Presence, then the countdown, then Planned Hours, then Scheduled End, then the Work Timer status group. They come back when the screen is wide enough again. At 100% scale, the whole bar needs a screen about 1,370 pixels wide. When the Planned Hours box is hidden, use **⋯ → Planned Hours...** instead. It opens a small window with the same 0.25–24 box and a preview of the new Scheduled End. Press Enter or click **Apply** to save, or press Esc to cancel.

**Planned Hours is remembered.** The value is saved with today's workday, so it survives closing and reopening Work Timer on the same day. Your last choice is also saved as the default for new workdays, which start with it after midnight, after **Reset Today**, or on the first run of a day. The default is 8.00 until you change it. If a saved value is missing, not a number, or outside 0.25–24, Work Timer ignores it without losing the rest of the day or your other settings: today's value falls back to your default, and the default falls back to 8.00.

### Keyboard and screen readers

- **Tab** and **Shift+Tab** move between Planned Hours, Pause Timer, End Workday, and **⋯**.
- With **⋯** focused, **Enter** or **Space** opens its menu with the first item selected. Use the arrow keys and Enter to choose, and Esc to close.
- The **Apps** (menu) key or **Shift+F10** opens the **⋯** menu from anywhere on the bar, except inside the Planned Hours box, where it opens the box's own Cut/Copy/Paste menu.
- **Ctrl+Shift+A** opens Advanced Tools.
- Planned Hours, Pause/Resume, End Workday, and **⋯** have names and descriptions for Narrator and other screen readers. **⋯** is announced as "More options", a menu button. Hovering over the Scheduled End time shows its full text, such as `Scheduled end: 01:30 (next day)`.

### End-of-day reminder

From 15 minutes before **Scheduled End**, while the workday is open, Work Timer shows a **Scheduled end is approaching** reminder above the bar. The reminder appears even when the timer is paused or idle, because Scheduled End is a clock time, not an amount of active work. The bar keeps updating behind it. If another Work Timer window is open, such as Work History, the reminder waits until you close that window. Choose one of:

- **End Workday** (or press Enter) — opens the usual **End today's workday?** confirmation. If you click **Cancel** there, the reminder is snoozed for 5 minutes.
- **Snooze** (or press Esc) — hides the reminder for the selected time: 5 (default), 10, 20, 30, 40, or 50 minutes. When it runs out, the reminder appears again, and it keeps repeating until you end the workday.

The reminder only appears while that day's workday is open, and a workday never runs past midnight. If you haven't ended it by then, Work Timer closes it, marks it for review (see [Usage Notes](#usage-notes)), and closes any open reminder. A Scheduled End marked `+1d` therefore gets no reminder after midnight. For example, if you start at 18:00 with 8 Planned Hours, Scheduled End reads `02:00 +1d`, but the 01:45 reminder never appears. End the workday yourself before midnight.

Changing Planned Hours, or restarting Work Timer, clears any snooze, so the reminder appears again straight away if you are already inside the 15-minute window.

### Advanced tools

Open **⋯ → Advanced Tools**, or press **Ctrl+Shift+A** while the main window is focused. Available actions include:

- Edit the current workday's start time.
- Reopen a completed workday.
- Reset today's in-progress record.
- Change the idle threshold from 1 to 1,440 minutes.
- Enable or disable start-at-sign-in.
- Create a Start menu shortcut.
- Open the data folder, rebuild the Excel log, or view the error log.

## Data Storage and Backup

Work Timer stores data under:

```text
%APPDATA%\PowerShellPresenceWorkTimer
```

| File | Purpose |
| --- | --- |
| `state.json` | Current in-progress workday, including its Planned Hours (`PlannedWorkHours`). |
| `settings.json` | User settings: the idle threshold and the Planned Hours default for new workdays (`PlannedWorkHours`). |
| `work-history.json` | Primary saved work-history data. |
| `work-history.json.bak` | Backup retained during atomic history writes. |
| `Work History.xlsx` | Generated spreadsheet log. |
| `errors.log` | Diagnostic error log. |

The JSON history file is the source of truth. The Excel workbook is regenerated whenever history changes. If `Work History.xlsx` is open and locked, Work Timer retains the update and retries after the file becomes available.

### Backing up or moving data

To preserve history before changing computers or reinstalling Windows, close Work Timer and copy the entire data folder above to a secure backup location. Restore it to the same `%APPDATA%\PowerShellPresenceWorkTimer` location for the applicable user.

## Usage Notes

- **Closing the app does not track time.** If you close Work Timer during an active workday, it asks for confirmation. When reopened, it prompts you to count the gap as work or exclude it.
- **Sleep/hibernate is excluded automatically.** The detected interval can be adjusted later in **⋯ → Idle Periods**.
- **End the workday when possible.** If a day rolls over without being ended, Work Timer flags the prior day for review so you can enter the actual end time or total hours worked.
- **The default idle threshold is 480 minutes.** Adjust it in **⋯ → Advanced Tools** (or **Ctrl+Shift+A**).
- **This is a personal local timekeeping utility.** Verify totals against your organization's timekeeping, attendance, and records requirements before using them for official reporting.

## Troubleshooting

### The script says it requires Windows

Work Timer depends on Windows Forms and Windows APIs for last-input and session-change detection. Run it on Windows only.

### PowerShell says scripts are disabled

Launch it with the process-scoped command shown in [Installation](#installation), or follow your organization's approved execution-policy and signing procedures. Do not weaken system-wide execution policy solely to run this script.

### A second copy will not open

Only one instance runs per Windows user to prevent conflicting writes to the same state files. Select the existing Work Timer window from the taskbar or close it before launching another instance.

### The Excel workbook is not updating

Close `Work History.xlsx` in Excel or any application that has locked it. Work Timer retries pending exports automatically; you can also use **⋯ → Advanced Tools → Rebuild Excel Log**.

### I need to correct a prior day

Open **⋯ → Work History**, select the record, and choose **Edit Day**. For a day that was not ended before midnight, Work Timer prompts you when you start working the next day. Later, click **Fix previous day** on the bar or choose **⋯ → Fix Previous Workday...**.

### I need diagnostic details

Open **⋯ → Advanced Tools → View Error Log**, or review:

```text
%APPDATA%\PowerShellPresenceWorkTimer\errors.log
```

## Project Notes

- The application is written as a single PowerShell script and includes small embedded C# interop helpers for Windows APIs, session notifications, taskbar identity, and shortcut behavior.
- The workbook export is created as an Office Open XML package; it does not automate the Excel application.
- The script can import a legacy CSV work log if one is present in its data folder.

## Contributing

Contributions are welcome. Before submitting a change:

1. Keep the application compatible with PowerShell 7.2 and Windows.
2. Preserve local-first behavior and avoid adding telemetry or external dependencies without explicit documentation.
3. Test start/stop, pause, idle detection, sleep/restart recovery, history editing, Planned Hours and the end-of-day reminder, and Excel export.
4. Update this README when user-visible behavior, stored data, or requirements change.
