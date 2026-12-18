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
- Planned Hours and the end-of-day reminder (`tests/WorkTimer.PlannedHours.Tests.ps1`):
  - Scheduled End is start time plus Planned Hours, unaffected by pauses or idle time, and can cross midnight.
  - `PlannedWorkHours` survives a save and reload, and older state files still load. Values outside 0.25–24 fall back without losing the rest of the day.
  - Changing Planned Hours accepts or rejects values correctly and clears a snooze.
  - The reminder appears from exactly 15 minutes before Scheduled End, never before tracking starts or after the day ends. A snooze holds it off for the chosen number of minutes.
- Timer bar behavior (`tests/WorkTimer.TimerBar.Tests.ps1`):
  - New days start with the remembered Planned Hours default, and bad or out-of-range defaults are ignored.
  - A confirmation left open past midnight never ends the new day.
  - Groups on narrow bars are hidden in priority order and come back when the bar widens.
  - Cancelling End Workday from the reminder snoozes it for 5 minutes, and the reminder never shows after the day ends.

Some reminder tests need `System.Windows.Forms`. They run on Windows, including in CI, and are skipped elsewhere.

Run it with:

```powershell
pwsh -NoProfile -File .\scripts\Test-ScriptSyntax.ps1
Invoke-Pester -Path .\tests -Output Detailed
```

## Security scan reports

Security analysis of this repository, including the upcoming Daybreak scan report, will be published in `docs/security/`. To report a vulnerability, follow [SECURITY.md](../SECURITY.md) instead of opening a public issue.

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

This is a step-by-step script for testing the main-window bar, **Planned Hours**, **Scheduled End**, the end-of-day reminder, the bar's layout on different screens, and keyboard and Narrator use. You don't need to know PowerShell to follow it: copy each command exactly, and compare what you see with the **Expected** text. Allow about 2 hours, plus waiting time if you wait out the longer snoozes. If a step can't be done on your computer, for example because you have no second monitor, write "skipped" and the reason in the results table.

Work Timer always keeps its data in `%APPDATA%\PowerShellPresenceWorkTimer`, and this test writes to that folder. The safest way to run it is signed in to a separate Windows test account that has never used Work Timer. If you use your own account, Part A moves your real data aside first and Part K puts it back. **Do not skip either part**: they are harmless in a test account.

### What you need

- Windows 10 or 11, signed in to a normal desktop session.
- PowerShell 7.2 or later. To check, open **PowerShell 7** from the Start menu and run `pwsh --version`.
- A copy of this repository. In these steps it is at `C:\Path\To\Daily-Work-Timer`; use your own path instead.
- A clock you can see, such as the Windows taskbar clock. Times in Work Timer are 24-hour (`HH:mm`).
- Permission to change the display resolution (Part E).
- Optional: a second monitor (Part E) and Microsoft Excel (Part I).
- Enough time to finish before midnight. At midnight Work Timer closes an unfinished day and marks it for review, which ends the reminder test. Part J, which tests midnight on purpose, is a separate run.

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

   **Expected:** either **BACKUP OK** or **No existing Work Timer data**. Write down which one you saw: you need it in Part K.

   If you see **STOP** or **BACKUP FAILED** instead, stop here and do not start Work Timer. Your data has not moved. The usual cause is Work Timer still running (check the taskbar) or `Work History.xlsx` still being open. Close it and run step 3 again, or ask the person who gave you this test.

### Part B: Start Work Timer and check the bar

4. In the same PowerShell window, copy and run, replacing the path with yours:

   ```powershell
   cd C:\Path\To\Daily-Work-Timer
   pwsh -NoProfile -STA -ExecutionPolicy Bypass -File .\src\WorkTimer.ps1
   ```

   The PowerShell window stays busy while Work Timer runs. Leave it open.

   **Expected:** a dark bar appears across the full width of your main screen, about halfway down, without covering the taskbar. Its left group reads **Work Timer**, then the status **Waiting for activity**, then **Saved to Excel**. If the status is too long to fit, it ends in "…"; hover over it to see the full text. **PLANNED HOURS** is **8.00**, and **SCHEDULED END** is **-**. If you already moved the mouse or pressed a key, the status may already read **Tracking**. That is fine; go on to step 5.
5. Move the mouse.

   **Expected:** within about a second the status changes to **Tracking**. **STARTED** shows the current time, and **SCHEDULED END** shows that time plus 8 hours. For example, Started `09:12` gives Scheduled End `17:12`.
6. Drag the bar's title bar up or down the screen, then click another window, such as the PowerShell window.

   **Expected:** the bar stays where you drop it, still the full width of the screen, and stays on top of the other window.
7. Click **⋯** at the right end of the bar.

   **Expected:** a menu with **Idle Periods**, **Work History**, **Edit Start Time**, **Advanced Tools**, and **Close Work Timer**. There is no **Planned Hours...** item, because the Planned Hours box is visible, and no **Fix Previous Workday...** item, because no earlier day needs review. Click **Idle Periods**, check that the **Idle Periods** window opens, and close it. Do the same for **Work History** and **Advanced Tools**. Don't choose **Close Work Timer** yet.
8. Click **Pause Timer**, wait 10 seconds, and note **SCHEDULED END**. Then click **Resume Timer**.

   **Expected:** while paused, the status is **Paused** and the button reads **Resume Timer**. **SCHEDULED END** does not change when you pause or resume.

### Part C: Planned Hours and Scheduled End

9. Click the **up** arrow next to **PLANNED HOURS** once.

   **Expected:** **8.25**, and **SCHEDULED END** moves 15 minutes later.
10. Click the **down** arrow three times.

    **Expected:** **7.50**, and **SCHEDULED END** is now 30 minutes earlier than in step 5.
11. Click in the **PLANNED HOURS** box, select its text, type `24`, and press **Tab**.

    **Expected:** **24.00**, and **SCHEDULED END** shows the start time followed by **+1d**, for example `09:12 +1d`, without being cut off. Hover over it. **Expected:** the tooltip reads `Scheduled end: 09:12 (next day)`, using your start time.
12. Type `30` in the box and press **Tab**.

    **Expected:** the box changes it to **24.00**, the maximum. Type `0.1` and press **Tab**. **Expected:** the box changes it to **0.25**, the minimum. If a **Scheduled end is approaching** window appears, click **Snooze**; it is tested in Part G.
13. Type `6.75` and press **Tab**.

    **Expected:** **6.75**, and **SCHEDULED END** is the start time plus 6 hours 45 minutes.

### Part D: Planned Hours is remembered

14. Click **⋯ → Close Work Timer**. In **Close Work Timer?**, click **Close**.

    **Expected:** the bar closes and the PowerShell window shows a prompt again.
15. Check that the value was saved both for today and as the default for new days. Copy and run:

    ```powershell
    $data = Join-Path $env:APPDATA 'PowerShellPresenceWorkTimer'
    Select-String -LiteralPath (Join-Path $data 'state.json'), (Join-Path $data 'settings.json') -Pattern 'PlannedWorkHours'
    ```

    **Expected:** two lines, one for `state.json` and one for `settings.json`, each containing `"PlannedWorkHours": 6.75`.
16. Within 2 minutes of closing, start Work Timer again with the same command as step 4:

    ```powershell
    pwsh -NoProfile -STA -ExecutionPolicy Bypass -File .\src\WorkTimer.ps1
    ```

    **Expected:** **PLANNED HOURS** is **6.75**, and **STARTED** and **SCHEDULED END** are the same as before the restart. If more than 2 minutes passed, Work Timer first asks **Count the time Work Timer was closed?**. Click **Exclude**; this is expected and not a failure. Whenever you restart Work Timer later in this script, the same applies.
17. Click **⋯ → Advanced Tools → Reset Today**, click **Reset**, and close Advanced Tools. Then move the mouse.

    **Expected:** the status returns to **Tracking**, and **STARTED** is the current time. **PLANNED HOURS** is still **6.75**, not 8.00, because new workdays start with the last value you chose. **SCHEDULED END** is the new start time plus 6 hours 45 minutes. Write down the new **STARTED** time.
18. Set up the next check: click **⋯ → Advanced Tools**. Set **Mark me idle after** to `30`, click **Apply**, and close Advanced Tools. Close Work Timer (**⋯ → Close Work Timer → Close**). Then run:

    ```powershell
    notepad (Join-Path $env:APPDATA 'PowerShellPresenceWorkTimer\settings.json')
    ```

    In Notepad, press **Ctrl+H**. Find `"PlannedWorkHours": 6.75` and replace it with `"PlannedWorkHours": "eight"`. Click **Replace All**, press **Ctrl+S** to save, and close Notepad.
19. Start Work Timer (step 16 command).

    **Expected:** **PLANNED HOURS** is **6.75**, because today's value in `state.json` is still good. Open **⋯ → Advanced Tools**. **Expected:** **Mark me idle after** still shows **30**, so the bad Planned Hours value did not reset your other settings. Close Advanced Tools.
20. Close Work Timer (**⋯ → Close Work Timer → Close**). Run:

    ```powershell
    notepad (Join-Path $env:APPDATA 'PowerShellPresenceWorkTimer\state.json')
    ```

    Replace `"PlannedWorkHours": 6.75` with `"PlannedWorkHours": "eight"` as in step 18. Save and close Notepad. Start Work Timer again.

    **Expected:** **STARTED** is the time you wrote down in step 17, so today's workday was kept. **PLANNED HOURS** is **8.00**, because both saved values are bad and 8.00 is the built-in default. No **Work Timer recovered your data** message appears.
21. Put things back: type `6.75` in the **PLANNED HOURS** box and press **Tab**. This saves a good value to both files again. Then open **⋯ → Advanced Tools**, set **Mark me idle after** back to `480`, click **Apply**, and close Advanced Tools.

    **Expected:** **PLANNED HOURS** is **6.75**. If you like, run the step 15 command again: both lines show `"PlannedWorkHours": 6.75`.

### Part E: The bar on different screens

Change the resolution in **Settings → System → Display → Display resolution**, and click **Keep changes** each time. Note your normal resolution first so you can return to it.

22. At your normal resolution, for example 1920×1080 at 100% scale, look along the bar.

    **Expected:** from left to right: the Work Timer group, hours, countdown, Planned Hours, Scheduled End, Started/Inactive/Presence, empty space, then **Pause Timer**, **End Workday**, and **⋯**. **⋯** ends at the right edge of the screen, and there is no horizontal scrollbar.
23. Change the resolution to **1366×768**, or 1280×720 if that is not offered.

    **Expected:** within about a second the bar fits the new width. **Pause Timer**, **End Workday**, and **⋯** stay fully visible at the right edge, with no scrollbar. Only Started/Inactive/Presence is hidden.
24. Change it to **1024×768**.

    **Expected:** Started/Inactive/Presence and the countdown are hidden. **PLANNED HOURS** and **SCHEDULED END** are still visible, and the buttons are at the right. Open **⋯**. **Expected:** there is no **Planned Hours...** item. Press **Esc**.
25. Change it to **800×600**. If your display offers no 800-wide mode, set **Display orientation** to **Portrait** at 1024×768 or 1366×768 instead.

    **Expected:** **PLANNED HOURS** and **SCHEDULED END** are hidden too. The Work Timer group, the hours, the buttons, and **⋯** remain.
26. Still at the narrow size, click **⋯ → Planned Hours...**.

    **Expected:** a **Planned Hours** window asks **How long is today's workday?**, with the cursor in the hours box showing **6.75** and a line reading `Scheduled end: HH:mm`. Select the box's text, type `6`, and press **Tab**. **Expected:** the line changes to the start time plus 6 hours. Press **Esc**. **Expected:** the window closes and nothing changes. Open **⋯ → Planned Hours...** again, select the box's text, type `6`, and press **Enter**.
27. Return to your normal resolution.

    **Expected:** every group is back and the buttons are again at the far right. **PLANNED HOURS** is **6.00**, and **SCHEDULED END** matches it. **⋯** no longer shows **Planned Hours...**. Running the step 15 command shows `PlannedWorkHours` with the value 6 in both files.
28. Windows 10 only (Windows 11 can't put the taskbar at the side): move the taskbar to the left or right edge of the screen.

    **Expected:** within about a second the bar starts at the edge of the taskbar and ends at the screen edge, without covering the taskbar. Move the taskbar back.
29. With two monitors: drag the bar by its title bar onto the second monitor and let go.

    **Expected:** it fills the full width of that monitor and stays at the height where you dropped it. Then disconnect or disable the second monitor. **Expected:** within about a second the bar is back on the remaining screen.
30. Optional: set **Display → Scale** to 125% or 150%, sign out and back in, and start Work Timer (step 4 command).

    **Expected:** the buttons are visible at the right, and lower-priority groups are hidden if the bar is too narrow. Set the scale back, sign out and in again, and start Work Timer (step 4 command) before Part F. Changing the scale while Work Timer is running needs a restart of Work Timer; that is expected.

### Part F: Keyboard and Narrator

31. Click the **Work Timer** text at the left of the bar so the bar is the active window, then press **Tab** repeatedly.

    **Expected:** focus moves through **PLANNED HOURS** → **Pause Timer** → **End Workday** → **⋯** → back to **PLANNED HOURS**. **Shift+Tab** goes the other way.
32. Tab to **⋯** and press **Enter**.

    **Expected:** the menu opens below the button with its first item highlighted. **↓** and **↑** move through it, and **Esc** closes it. Press **Space** with **⋯** focused. **Expected:** it opens the same way. Click **⋯** with the mouse. **Expected:** it opens with no item highlighted. Press **Esc**.
33. Tab to **Pause Timer** and press the **Apps** (menu) key, if your keyboard has one.

    **Expected:** the **⋯** menu opens once, below **⋯**, with its first item highlighted. Press **Esc**. Do the same with **Shift+F10**. **Expected:** the same.
34. Tab to **PLANNED HOURS** and press **Shift+F10** (or the Apps key).

    **Expected:** the box's own Cut/Copy/Paste menu appears, not the **⋯** menu. Press **Esc**.
35. Press **Ctrl+Win+Enter** to start Narrator, then Tab through the bar.

    **Expected:** Narrator says "Planned hours" for the box, "Pause timer" and "End workday" for the buttons, and "More options" followed by "menu button" for **⋯**, each followed by a short description. Click **Pause Timer**, then Tab back to it. **Expected:** Narrator says "Resume timer". Click **Resume Timer**, and press **Ctrl+Win+Enter** to stop Narrator.
36. Press **Ctrl+Shift+A**.

    **Expected:** Advanced Tools opens. Close it.

### Part G: The end-of-day reminder and every Snooze choice

The reminder appears from 15 minutes before **Scheduled End**. Setting Planned Hours to 0.25 puts Scheduled End 15 minutes after **STARTED**, so the reminder appears straight away.

37. Set **PLANNED HOURS** to `0.25` and press **Tab**.

    **Expected:** within about a second, a window titled **Work Timer - Scheduled End** appears on top of the bar. It has:
    - the heading **Scheduled end is approaching**;
    - the message "Your scheduled end time is *HH:mm*. End the workday now, or choose how long to snooze this reminder.", where *HH:mm* matches **SCHEDULED END** on the bar;
    - a **SNOOZE FOR** list set to **5 minutes**;
    - **Snooze** and **End Workday** buttons, and no close (X) button.
38. Watch the bar behind the reminder for 30 seconds.

    **Expected:** the **Exact:** time and the countdown keep changing every second.
39. Open the **SNOOZE FOR** list.

    **Expected:** exactly **5 minutes**, **10 minutes**, **20 minutes**, **30 minutes**, **40 minutes**, **50 minutes**.
40. Leave **5 minutes** selected, click **Snooze**, and write down the time.

    **Expected:** the reminder closes. It does **not** come back within the first 4 minutes, and it **does** come back about 5 minutes after you snoozed. Wait the full 5 minutes. Leave the reminder open: step 42 starts from it.
41. Use this step whenever a later step needs the reminder and it is **not** on screen. It works because changing Planned Hours clears any snooze. Type the values; don't use the arrow buttons for this.
    1. Click in the **PLANNED HOURS** box, select its text, type `8`, and press **Tab**. **Expected:** **8.00**, **SCHEDULED END** is **STARTED** plus 8 hours, and no reminder appears.
    2. Select the text again, type `0.25`, and press **Tab**. **Expected:** the reminder appears within about a second.
42. Repeat for **10**, **20**, **30**, **40**, and **50 minutes**. For each one:
    1. Start with the reminder open. After step 40, or after a full wait, it is already open. Otherwise, use step 41.
    2. Choose the duration in **SNOOZE FOR**, click **Snooze**, and write down the time.
    3. Then do one of these:
       - **Short check:** wait 2 minutes. **Expected:** the reminder does not come back. Write "short check" in the Notes column, then use step 41 to bring the reminder back for the next duration.
       - **Full wait:** wait the whole duration. **Expected:** the reminder comes back about that many minutes after you snoozed. Write "full wait" in Notes, and go straight on to the next duration with it.

    A release candidate should have at least one of 20–50 minutes tested with a full wait.
43. With the reminder open and **5 minutes** selected, press **Esc**.

    **Expected:** the reminder closes, just as if you had clicked **Snooze**. It does not come back within 2 minutes.
44. With no reminder showing, click **Pause Timer**, then do step 41.

    **Expected:** the reminder appears even though the status is **Paused**, because Scheduled End is a clock time. Click **Snooze**, then click **Resume Timer**.
45. Straight away, while the 5-minute snooze from step 44 is running, open **⋯ → Work History** and leave it open for 6 minutes.

    **Expected:** no reminder appears while **Work History** is open. Close **Work History**. **Expected:** the reminder appears within about a second.
46. With the reminder open, click **Snooze**, then restart Work Timer as in steps 14 and 16.

    **Expected:** the reminder appears again straight after the restart, because a snooze is not remembered after closing. Leave it open for Part H.

### Part H: End Workday from the reminder

47. In the reminder, click **End Workday**.

    **Expected:** a second window, **End today's workday?**, says how many hours of active work will be saved.
48. Click **Cancel** and write down the time.

    **Expected:** both windows close, and the reminder does **not** come back within 4 minutes. During those 4 minutes, open **⋯ → Idle Periods**. **Expected:** there is no **Computer asleep** period for the time the reminder was open. Close **Idle Periods**. **Expected:** the reminder comes back about 5 minutes after you clicked **Cancel**.
49. In the reminder, click **End Workday**, then click **End Workday** in **End today's workday?**.

    **Expected:** the status changes to **Workday complete**, the countdown area reads **Ended at *HH:mm***, and **Pause Timer** and **End Workday** on the bar are greyed out. Wait 5 minutes: the reminder does not appear again.
50. Click **⋯ → Work History**.

    **Expected:** today's date is listed, and its **Hours worked** is about the number of hours the confirmation showed in step 49. Close the window.

### Part I: The "Fix previous day" message

51. Click **⋯ → Close Work Timer**. Because the workday has ended, it closes without asking. Then run:

    ```powershell
    notepad (Join-Path $env:APPDATA 'PowerShellPresenceWorkTimer\work-history.json')
    ```

    In Notepad, press **Ctrl+H**. Find `"NeedsReview": false` and replace it with `"NeedsReview": true`. Click **Replace All**, save, and close Notepad. This makes today's test record look like a day that was never ended.
52. Start Work Timer (step 16 command).

    **Expected:** a **Finish Previous Workday** window opens on its own, saying the day wasn't ended. Click **Later**.
53. Look at the line under the status, at the left of the bar.

    **Expected:** it reads **Fix previous day** in amber, not cut off. Hover over it. **Expected:** the pointer is a hand, and the tooltip reads "A previous workday was never ended - click here (or use the ... menu) to enter when you stopped."
54. Click **Fix previous day**.

    **Expected:** the **Finish Previous Workday** window opens. Click **Later**.
55. Click **⋯**.

    **Expected:** the first item is **Fix Previous Workday...**. Click it. **Expected:** the same window opens. Click **Save**; the recorded times are fine for this test.
56. Look at the line under the status again.

    **Expected:** it reads **Saved to Excel** in grey. The pointer is an arrow over it, and clicking it does nothing. The tooltip reads "History is saved to Work History.xlsx". **⋯** no longer shows **Fix Previous Workday...**.
57. If Microsoft Excel is installed: click **⋯ → Work History → Open in Excel**, and close **Work History** while leaving Excel open. Then click **⋯ → Idle Periods**, click **Add Period** (the suggested times are fine), and close **Idle Periods**.

    **Expected:** the message reads **Excel file open** in amber, and its tooltip reads "Work History.xlsx is open elsewhere - it will update when closed." Close Excel. **Expected:** within about 30 seconds it reads **Saved to Excel** again.

### Part J (optional, separate run): Midnight

Do this on another day, around midnight, as its own run with Part A before it and Part K after it. Start Work Timer (step 4) and move the mouse, then:

58. At about 23:50, use **⋯ → Edit Start Time** to set a start time earlier today, and set **PLANNED HOURS** so that **SCHEDULED END** is a few minutes before midnight. For example, set the start to `08:00` and type `15.75`, which gives `23:45`. Leave the reminder open when it appears.

    **Expected:** at 00:00 the reminder closes on its own. When you move the mouse after midnight, a new day starts tracking, and you are asked to finish the previous workday because it was never ended.
59. On a later night, at about 23:58, click **End Workday** on the bar and leave **End today's workday?** open until after 00:00. Move the mouse after midnight, then click **End Workday** in that window.

    **Expected:** the new day is **not** ended: the status stays **Tracking**. The previous day is offered for review as a day that was never ended.

### Part K: Put your real data back

60. If any step failed and `%APPDATA%\PowerShellPresenceWorkTimer\errors.log` exists, open it in Notepad. Copy **only** the lines from around the time of the failure into your report. Each line starts with the date and time. Before sharing them, replace your user name, computer name, and any folder paths with placeholders such as `<user>` and `<path>`. Do not attach the whole file. If the problem might be a security issue, don't put it in a public issue; report it privately as described in [SECURITY.md](../SECURITY.md).
61. Click **⋯ → Close Work Timer**, and click **Close** if asked (for example, after Part J).
62. In PowerShell, copy and run. This moves the test data aside rather than deleting it, and then moves your original data back:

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

Fill in one row per step, or one row per sub-step for step 42:

| Windows version | PowerShell version | Date | Step | Pass/Fail | Notes |
| --- | --- | --- | --- | --- | --- |
| | | | 4 | | |
| | | | 5 | | |
| | | | … | | |
