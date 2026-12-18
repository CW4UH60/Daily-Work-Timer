# Changelog

All notable changes to Work Timer should be documented here.

The format follows [Keep a Changelog](https://keepachangelog.com/en/1.1.0/), and this project uses an **Unreleased** section until formal releases are established.

## [Unreleased]

### Added

- Initial GitHub repository structure, dependency-free PowerShell parser validation, GitHub Actions workflow, contributor guidance, security-reporting guidance, and issue templates.
- **Planned Hours** on the main window: the planned length of today's workday, 0.25–24 hours, changed by 0.25 with the arrows or typed. It is saved for the day in `state.json` as `PlannedWorkHours` (#5). The last value you choose is also saved in `settings.json` as `PlannedWorkHours` and used for new workdays; it is 8.00 until you change it (#8).
- **Scheduled End** on the main window: start time plus Planned Hours, not moved by pauses or idle time (#5). An end after midnight shows as `HH:mm +1d`, with the full text on hover (#8). The workday still closes at midnight, so no reminder appears after midnight.
- **End-of-day reminder** from 15 minutes before Scheduled End: end the workday, or snooze for 5, 10, 20, 30, 40, or 50 minutes. It also appears while the timer is paused or idle (#5). It repeats after each snooze while that day's workday is open: until you end it, or until midnight, when an unfinished day is closed, marked for review, and any open reminder is closed (#8).
- **⋯ → Planned Hours...**, shown when the bar is too narrow for the Planned Hours box (#8).
- **⋯ → Fix Previous Workday...**, shown when a previous workday needs review (#8).
- Keyboard and screen-reader support on the bar (#8):
  - Tab order runs Planned Hours → Pause → End Workday → **⋯**.
  - Enter or Space on **⋯**, or the Apps key or Shift+F10, opens the menu.
  - Planned Hours, Pause/Resume, End Workday and **⋯** have accessible names and descriptions.
- `tests/WorkTimer.PlannedHours.Tests.ps1` (#7) and `tests/WorkTimer.TimerBar.Tests.ps1` (#8).

### Changed

- The standalone application source is stored at `src/WorkTimer.ps1`.
- The main window is now an always-on-top bar spanning the screen's width; drag its title bar to move it. The clock and date header was removed (#5).
- The bar fits the work area of whichever monitor it is on and adjusts to resolution, monitor, and taskbar changes. On narrow screens it hides lower-priority groups so Pause, End Workday, and **⋯** stay visible (#8).
- **Idle Periods**, **Work History**, **Edit Start Time**, **Advanced Tools**, and **Close Work Timer** moved into an ellipsis (**⋯**) menu at the right of the bar. **Ctrl+Shift+A** still opens Advanced Tools (#5).
- The bar's title is just **Work Timer**. The message under the status is shorter, with the full text on hover: **Saved to Excel**, **Fix previous day**, **Excel file open**, or **Timer problem** (#8).
- The end-of-day reminder now snoozes for 5 minutes if you choose End Workday and then cancel the confirmation. It also waits while another Work Timer window is open (#8).
- README, changelog, and manual test guide updated for the timer bar, Planned Hours, Scheduled End, and the end-of-day reminder; the Installation steps now launch `src\WorkTimer.ps1`.

### Fixed

- Clicking **Fix previous day** on the bar opens the previous-workday review again; #5 had made it unclickable (#8).
- A bad `PlannedWorkHours` value in `state.json` or `settings.json` no longer discards the day or the other settings (#8).
- An End Workday confirmation left open past midnight no longer ends the new day (#8).
