# Testing Guide

## Automated coverage

The Pester suite tests deterministic, non-UI behavior directly from `src/WorkTimer.ps1` without launching the Windows Forms application:

- PowerShell parser validity and required calculation/export function presence.
- Interval clipping and union logic, including overlapping inactive periods.
- Active-work totals, current idle time, pauses, and manual adjustments.
- Rounded hours, next-tenth-hour countdown boundaries, and inactive-period summaries.
- ISO timestamp and date-key conversion, including legacy-record behavior.
- Atomic-file replacement/backup behavior.
- Generated Excel workbook ZIP structure, table metadata, formulas, headers, and saved record content.

Run it with:

```powershell
pwsh -NoProfile -File .\scripts\Test-ScriptSyntax.ps1
Invoke-Pester -Path .\tests -Output Detailed
```

## Manual Windows test checklist

Perform applicable checks in an isolated test account or with disposable test data before release:

### Startup and UI

- Start the application in an interactive Windows desktop session.
- Confirm it starts in an STA PowerShell process and opens one window without an unwanted console window when launched through an app-created shortcut.
- Confirm a second launch activates or reports the existing instance rather than creating a competing writer.
- Check display scaling, keyboard navigation, dialogs, and close confirmation.

### Presence and workday behavior

- Verify tracking starts after the first keyboard/mouse input and after sign-in/unlock.
- Set a short idle threshold; verify idle begins after the threshold and ends on user input.
- Pause and resume; verify the paused interval is excluded once.
- Add, edit, overlap, and remove manual inactive periods; confirm totals update correctly.
- End and reopen a workday; confirm the post-end interval is represented as inactive by default.
- Leave a workday open across midnight; verify the review workflow flags the prior day.

### Recovery and storage

- Close and reopen during an active day; test both **Count as Work** and **Exclude** recovery choices.
- Sleep/hibernate and resume; verify the detected gap is excluded and remains editable.
- Verify settings, state, history, backup, and error handling using disposable copies of the application-data folder.
- Verify legacy CSV import only with non-production test files.

### Export and shortcuts

- Create history records and open the generated `Work History.xlsx` in Microsoft Excel.
- Confirm column values, day and hours-worked formulas, filters, totals, and expected sort order.
- Keep the workbook open while updating history; confirm the app indicates a pending export and updates after the file is closed.
- Test Start Menu and Start-with-Windows shortcut operations in a non-production user profile.

Record Windows version, PowerShell version, test date, scenarios exercised, and results for each release candidate.

## Timer bar, Planned Hours and end-of-day reminder

This is a step-by-step script for testing the main-window bar, **Planned Hours**, **Scheduled End**, and the end-of-day reminder. You don't need to know PowerShell to follow it: copy each command exactly, and compare what you see with the **Expected** text. Allow about 45 minutes, plus waiting time if you wait out the longer snoozes.

Work Timer always keeps its data in `%APPDATA%\PowerShellPresenceWorkTimer`, and this test writes to that folder. The safest way to run it is signed in to a separate Windows test account that has never used Work Timer. If you use your own account, Part A moves your real data aside first and Part G puts it back. **Do not skip either part**: they are harmless in a test account.

### What you need

- Windows 10 or 11, signed in to a normal desktop session.
- PowerShell 7.2 or later. To check, open **PowerShell 7** from the Start menu and run `pwsh --version`.
- A copy of this repository. In these steps it is at `C:\Path\To\Daily-Work-Timer`; use your own path instead.
- A clock you can see, such as the Windows taskbar clock. Times in Work Timer are 24-hour (`HH:mm`).
- Enough time to finish before midnight. At midnight Work Timer closes an unfinished day and marks it for review, which ends the reminder test and resets Planned Hours to 8.00.

### Part A: Move your real data aside

1. If Work Timer is running, close it: click **⋯** at the right of the bar, choose **Close Work Timer**, and click **Close** if asked. On an older version without **⋯**, close its window. Also close `Work History.xlsx` if it is open in Excel.
2. Open **PowerShell 7** from the Start menu.
3. Copy and run:

   ```powershell
   $data = Join-Path $env:APPDATA 'PowerShellPresenceWorkTimer'
   $backup = "$data.before-test"
   if (Test-Path -LiteralPath $backup) {
       Write-Warning "STOP: a backup already exists at $backup. Restore or move it before testing."
   }
   elseif (-not (Test-Path -LiteralPath $data)) {
       'No existing Work Timer data. Nothing to back up.'
   }
   else {
       try {
           Move-Item -LiteralPath $data -Destination $backup -ErrorAction Stop
           if ((Test-Path -LiteralPath $backup) -and -not (Test-Path -LiteralPath $data)) { "BACKUP OK: your data was moved to $backup" }
           else { Write-Warning 'BACKUP FAILED: the data folder did not move. Do not start Work Timer.' }
       }
       catch { Write-Warning "BACKUP FAILED: $($_.Exception.Message) Do not start Work Timer." }
   }
   ```

   **Expected:** either **BACKUP OK** or **No existing Work Timer data**. Write down which one you saw: you need it in Part G.

   If you see **STOP** or **BACKUP FAILED** instead, stop here and do not start Work Timer. Your data has not moved. The usual cause is Work Timer still running (check the taskbar) or `Work History.xlsx` still being open. Close it and run step 3 again, or ask the person who gave you this test.

### Part B: Start Work Timer and check the bar

4. In the same PowerShell window, copy and run, replacing the path with yours:

   ```powershell
   cd C:\Path\To\Daily-Work-Timer
   pwsh -NoProfile -STA -ExecutionPolicy Bypass -File .\src\WorkTimer.ps1
   ```

   The PowerShell window stays busy while Work Timer runs. Leave it open.

   **Expected:** a dark bar with the window title **Work Timer** appears across the full width of your main screen, about halfway down. The status is **Waiting for activity**, **PLANNED HOURS** is **8.00**, and **SCHEDULED END** is **-**. If you already moved the mouse or pressed a key, the status may already read **Tracking**. That is fine; go on to step 5.
5. Move the mouse.

   **Expected:** within about a second the status changes to **Tracking**. **STARTED** shows the current time, and **SCHEDULED END** shows that time plus 8 hours. For example, Started `09:12` gives Scheduled End `17:12`.
6. Drag the bar's title bar up or down the screen, then click another window, such as the PowerShell window.

   **Expected:** the bar moves with the mouse and stays on top of the other window.
7. Click **⋯** at the right end of the bar.

   **Expected:** a menu with **Idle Periods**, **Work History**, **Edit Start Time**, **Advanced Tools**, and **Close Work Timer**. Click **Idle Periods**, check that the **Idle Periods** window opens, and close it. Do the same for **Work History** and **Advanced Tools**. Don't choose **Close Work Timer** yet.
8. Click **Pause Timer**, wait 10 seconds, and note **SCHEDULED END**. Then click **Resume Timer**.

   **Expected:** while paused, the status is **Paused** and the button reads **Resume Timer**. **SCHEDULED END** does not change when you pause or resume.

### Part C: Planned Hours and Scheduled End

9. Click the **up** arrow next to **PLANNED HOURS** once.

   **Expected:** **8.25**, and **SCHEDULED END** moves 15 minutes later.
10. Click the **down** arrow three times.

    **Expected:** **7.50**, and **SCHEDULED END** is now 30 minutes earlier than in step 5.
11. Click in the **PLANNED HOURS** box, select its text, type `24`, and press **Tab**.

    **Expected:** **24.00**, and **SCHEDULED END** shows the start time followed by **(next day)**, for example `09:12 (next day)`.
12. Type `30` in the box and press **Tab**.

    **Expected:** the box changes it to **24.00**, the maximum. Type `0.1` and press **Tab**. **Expected:** the box changes it to **0.25**, the minimum. If a **Scheduled end is approaching** window appears, click **Snooze**; it is tested in Part E.
13. Type `6.75` and press **Tab**.

    **Expected:** **6.75**, and **SCHEDULED END** is the start time plus 6 hours 45 minutes.

### Part D: Planned Hours survives a restart

14. Click **⋯ → Close Work Timer**. In **Close Work Timer?**, click **Close**.

    **Expected:** the bar closes and the PowerShell window shows a prompt again.
15. Check that the value was saved. Copy and run:

    ```powershell
    Select-String -Path (Join-Path $env:APPDATA 'PowerShellPresenceWorkTimer\state.json') -Pattern 'PlannedWorkHours'
    ```

    **Expected:** a line containing `"PlannedWorkHours": 6.75`.
16. Within 2 minutes of closing, start Work Timer again with the same command as step 4:

    ```powershell
    pwsh -NoProfile -STA -ExecutionPolicy Bypass -File .\src\WorkTimer.ps1
    ```

    **Expected:** **PLANNED HOURS** is **6.75**, and **STARTED** and **SCHEDULED END** are the same as before the restart. If more than 2 minutes passed, Work Timer first asks **Count the time Work Timer was closed?**. Click **Exclude**; this is expected and not a failure.

Planned Hours is kept for the current day only. A new day, or **Advanced Tools → Reset Today**, starts again at 8.00.

### Part E: The end-of-day reminder and every Snooze choice

The reminder appears from 15 minutes before **Scheduled End**. Setting Planned Hours to 0.25 puts Scheduled End 15 minutes after **STARTED**, so the reminder appears straight away.

17. Set **PLANNED HOURS** to `0.25` and press **Tab**.

    **Expected:** within about a second, a window titled **Work Timer - Scheduled End** appears on top of the bar. It has:
    - the heading **Scheduled end is approaching**;
    - the message "Your scheduled end time is *HH:mm*. End the workday now, or choose how long to snooze this reminder.", where *HH:mm* matches **SCHEDULED END** on the bar;
    - a **SNOOZE FOR** list set to **5 minutes**;
    - **Snooze** and **End Workday** buttons, and no close (X) button.
18. Open the **SNOOZE FOR** list.

    **Expected:** exactly **5 minutes**, **10 minutes**, **20 minutes**, **30 minutes**, **40 minutes**, **50 minutes**.
19. Leave **5 minutes** selected, click **Snooze**, and write down the time.

    **Expected:** the reminder closes. It does **not** come back within the first 4 minutes, and it **does** come back about 5 minutes after you snoozed. Wait the full 5 minutes. Leave the reminder open: step 21 starts from it.
20. Use this step whenever the next step needs the reminder and it is **not** on screen. It works because changing Planned Hours clears any snooze. Type the values; don't use the arrow buttons for this.
    1. Click in the **PLANNED HOURS** box, select its text, type `8`, and press **Tab**. **Expected:** **8.00**, **SCHEDULED END** is **STARTED** plus 8 hours, and no reminder appears.
    2. Select the text again, type `0.25`, and press **Tab**. **Expected:** the reminder appears within about a second.
21. Repeat for **10**, **20**, **30**, **40**, and **50 minutes**. For each one:
    1. Start with the reminder open. After step 19, or after a full wait, it is already open. Otherwise, use step 20.
    2. Choose the duration in **SNOOZE FOR**, click **Snooze**, and write down the time.
    3. Then do one of these:
       - **Short check:** wait 2 minutes. **Expected:** the reminder does not come back. Write "short check" in the Notes column, then use step 20 to bring the reminder back for the next duration.
       - **Full wait:** wait the whole duration. **Expected:** the reminder comes back about that many minutes after you snoozed. Write "full wait" in Notes, and go straight on to the next duration with it.

    A release candidate should have at least one of 20–50 minutes tested with a full wait.
22. With the reminder open and **5 minutes** selected, press **Esc**.

    **Expected:** the reminder closes, just as if you had clicked **Snooze**. It does not come back within 2 minutes. Then use step 20 to bring the reminder back.
23. With the reminder open, click **Snooze**, then restart Work Timer as in steps 14 and 16.

    **Expected:** the reminder appears again straight after the restart, because a snooze is not remembered after closing. Leave it open for Part F.

### Part F: End Workday from the reminder

24. In the reminder, click **End Workday**.

    **Expected:** a second window, **End today's workday?**, says how many hours of active work will be saved.
25. Click **Cancel**.

    **Expected:** that window closes and the reminder appears again within about a second. Nothing was ended.
26. In the reminder, click **End Workday**, then click **End Workday** in **End today's workday?**.

    **Expected:** the status changes to **Workday complete**, the countdown area reads **Ended at *HH:mm***, and **Pause Timer** and **End Workday** on the bar are greyed out. Wait 1 minute: the reminder does not appear again.
27. Click **⋯ → Work History**.

    **Expected:** today's date is listed, and its **Hours worked** is about the number of hours the confirmation showed in step 26. Close the window.

### Part G: Put your real data back

28. If any step failed and `%APPDATA%\PowerShellPresenceWorkTimer\errors.log` exists, open it in Notepad. Copy **only** the lines from around the time of the failure into your report. Each line starts with the date and time. Before sharing them, replace your user name, computer name, and any folder paths with placeholders such as `<user>` and `<path>`. Do not attach the whole file. If the problem might be a security issue, don't put it in a public issue; report it privately as described in [SECURITY.md](../SECURITY.md).
29. Click **⋯ → Close Work Timer**. Because the workday has ended, it closes without asking.
30. In PowerShell, copy and run. This moves the test data aside rather than deleting it, and then moves your original data back:

    ```powershell
    $data = Join-Path $env:APPDATA 'PowerShellPresenceWorkTimer'
    $backup = "$data.before-test"
    $testData = "$data.test-" + (Get-Date -Format 'yyyyMMdd-HHmmss')
    try {
        if (Test-Path -LiteralPath $data) {
            Move-Item -LiteralPath $data -Destination $testData -ErrorAction Stop
            if (Test-Path -LiteralPath $data) { throw 'The test data folder did not move.' }
            "Test data moved to $testData"
        }
        if (Test-Path -LiteralPath $backup) {
            Move-Item -LiteralPath $backup -Destination $data -ErrorAction Stop
            if ((Test-Path -LiteralPath $data) -and -not (Test-Path -LiteralPath $backup)) { 'RESTORE OK: your original Work Timer data is back.' }
            else { throw 'The original data did not move back.' }
        }
        else { 'No backup to restore (Part A found no existing data).' }
    }
    catch { Write-Warning "RESTORE FAILED: $($_.Exception.Message) Do not start Work Timer. Your original data is still in $backup" }
    ```

    **Expected:**
    - If Part A said **BACKUP OK**, you see **RESTORE OK**.
    - If Part A said **No existing Work Timer data**, you see **No backup to restore**.

    If you see **RESTORE FAILED**, do not start Work Timer, and ask for help. Nothing has been deleted: your original data is in the `PowerShellPresenceWorkTimer.before-test` folder.

    The test data is kept in a folder named `PowerShellPresenceWorkTimer.test-` followed by the date and time. Once you have seen **RESTORE OK** or **No backup to restore**, you can delete that folder in File Explorer. To find it, type `%APPDATA%` in the File Explorer address bar.

### Record your results

Get the versions for the table by running these in PowerShell:

```powershell
[Environment]::OSVersion.VersionString
$PSVersionTable.PSVersion.ToString()
```

Fill in one row per step, or one row per sub-step for step 21:

| Windows version | PowerShell version | Date | Step | Pass/Fail | Notes |
| --- | --- | --- | --- | --- | --- |
| | | | 4 | | |
| | | | 5 | | |
| | | | … | | |
