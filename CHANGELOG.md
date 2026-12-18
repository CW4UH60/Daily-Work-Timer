# Changelog

All notable changes to Work Timer should be documented here.

The format follows [Keep a Changelog](https://keepachangelog.com/en/1.1.0/), and this project uses an **Unreleased** section until formal releases are established.

## [Unreleased]

### Added

- Initial GitHub repository structure, dependency-free PowerShell parser validation, GitHub Actions workflow, contributor guidance, security-reporting guidance, and issue templates.
- **Planned Hours** on the main window: the planned length of today's workday, 0.25–24 hours, changed by 0.25 with the arrows or typed (default 8.00). It is saved in `state.json` as `PlannedWorkHours` and resets to 8.00 for each new day (#5).
- **Scheduled End** on the main window: start time plus Planned Hours, not moved by pauses or idle time, marked `(next day)` when it falls after midnight. The workday still closes at midnight, so no reminder appears after midnight (#5).
- **End-of-day reminder** from 15 minutes before Scheduled End: end the workday, or snooze for 5, 10, 20, 30, 40, or 50 minutes. It repeats after each snooze while that day's workday is open: until you end it, or until midnight, when an unfinished day is closed and marked for review (#5).

### Changed

- The standalone application source is stored at `src/WorkTimer.ps1`.
- The main window is now an always-on-top bar spanning the primary screen's width; drag its title bar to move it. The clock and date header was removed (#5).
- **Idle Periods**, **Work History**, **Edit Start Time**, **Advanced Tools**, and **Close Work Timer** moved into an ellipsis (**⋯**) menu at the right of the bar. **Ctrl+Shift+A** still opens Advanced Tools (#5).
- The pending-review message in the main window can no longer be clicked to open the review; the review prompt still appears at startup, and past days can be corrected from **⋯ → Work History** (#5).
- README, changelog, and manual test guide updated for the timer bar, Planned Hours, Scheduled End, and the end-of-day reminder; the Installation steps now launch `src\WorkTimer.ps1`.
