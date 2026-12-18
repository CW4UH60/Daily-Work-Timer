BeforeAll {
    . (Join-Path $PSScriptRoot 'TestSupport.ps1')
    Initialize-WorkTimerTestEnvironment

    # Test-EndOfDayAlert compares against [Windows.Forms.DialogResult]; loading the assembly
    # only makes the enum available, it does not start the GUI.
    Add-Type -AssemblyName System.Windows.Forms

    Import-WorkTimerFunctions -Name @(
        'Initialize-Storage', 'Write-AppLog', 'Write-FileAtomic', 'Get-PropertyValue', 'New-List', 'New-Id',
        'Get-DateKey', 'ConvertTo-IsoText', 'ConvertFrom-IsoValue',
        'New-DayState', 'New-Period', 'Save-State', 'Read-State', 'Repair-FalseIdlePeriods', 'Convert-LegacyState',
        'Get-PlannedEndTime', 'Set-PlannedWorkHours', 'Test-EndOfDayAlert',
        # Imported only so they exist to be mocked; every test that reaches them mocks them.
        'Show-EndOfDayAlert', 'Request-EndWorkday', 'Update-Display'
    )

    function Use-IsolatedStorage {
        # A fresh folder per test inside TestDrive: never touches the real %APPDATA%.
        $root = Join-Path $TestDrive ([Guid]::NewGuid().ToString('N'))
        Set-WorkTimerTestStorage -Root $root
        $global:LegacyStatePath = Join-Path $global:AppDirectory 'presence-work-timer-state.json'
        $global:StartupWarnings = [Collections.Generic.List[string]]::new()
    }

    function New-PlannedState {
        param([AllowNull()][object]$Start, [double]$Hours = 8, [bool]$Tracking = $true, [bool]$Ended = $false)
        $state = New-DayState
        $state.TrackingStarted = $Tracking
        $state.SessionStart = $Start
        $state.PlannedWorkHours = $Hours
        $state.Ended = $Ended
        $state
    }

    function Write-RawState {
        param([Parameter(Mandatory)][hashtable]$Fields)
        Initialize-Storage
        [IO.File]::WriteAllText($global:StatePath, ($Fields | ConvertTo-Json -Depth 5), $global:Utf8)
    }

    function Reset-EodAlertState {
        $global:EodAlertSnoozedUntil = [DateTime]::MinValue
        $global:EodAlertDialogOpen = $false
        $global:EodAlertForEnd = $null
    }
}

Describe 'Get-PlannedEndTime' {
    It 'returns nothing before tracking has started' {
        $state = New-PlannedState -Start ([DateTime]'2026-07-03T08:00:00') -Tracking $false

        Get-PlannedEndTime -State $state | Should -BeNullOrEmpty
    }

    It 'returns nothing when tracking is flagged but there is no session start' {
        $state = New-PlannedState -Start $null -Tracking $true

        Get-PlannedEndTime -State $state | Should -BeNullOrEmpty
    }

    It 'is the session start plus the planned hours' {
        $state = New-PlannedState -Start ([DateTime]'2026-07-03T08:15:00') -Hours 7.5

        Get-PlannedEndTime -State $state | Should -Be ([DateTime]'2026-07-03T15:45:00')
    }

    It 'reads the current state by default' {
        $global:State = New-PlannedState -Start ([DateTime]'2026-07-03T09:00:00') -Hours 8

        Get-PlannedEndTime | Should -Be ([DateTime]'2026-07-03T17:00:00')
    }

    It 'is not moved by pauses, idle or manual inactive periods' {
        $start = [DateTime]'2026-07-03T08:00:00'
        $state = New-PlannedState -Start $start -Hours 8
        [void]$state.Periods.Add((New-Period -Type Idle -Start $start.AddHours(1) -End $start.AddHours(2)))
        [void]$state.Periods.Add((New-Period -Type Paused -Start $start.AddHours(3) -End $start.AddHours(3.5)))
        [void]$state.Periods.Add((New-Period -Type Manual -Start $start.AddHours(4) -End $start.AddHours(4.25)))
        $state.Paused = $true
        $state.PauseStart = $start.AddHours(5)
        $state.CurrentIdleStart = $start.AddHours(5)

        Get-PlannedEndTime -State $state | Should -Be ([DateTime]'2026-07-03T16:00:00')
    }

    It 'crosses midnight into the next calendar day' {
        $state = New-PlannedState -Start ([DateTime]'2026-07-03T20:30:00') -Hours 8

        Get-PlannedEndTime -State $state | Should -Be ([DateTime]'2026-07-04T04:30:00')
    }
}

Describe 'Planned hours persistence (Save-State / Read-State)' {
    BeforeEach {
        Use-IsolatedStorage
        $global:State = $null
    }

    It 'round-trips a fractional planned duration with the rest of the day' {
        $start = [DateTime]'2026-07-03T08:00:00'
        $global:State = New-PlannedState -Start $start -Hours 6.75
        $global:State.RecordId = 'record-1'

        Save-State
        $global:State = $null
        Read-State

        $global:State.PlannedWorkHours | Should -Be 6.75
        $global:State.TrackingStarted | Should -BeTrue
        $global:State.SessionStart | Should -Be $start
    }

    It 'saves a fresh day with the default of 8 hours' {
        $global:State = New-DayState

        Save-State

        (Get-Content -LiteralPath $global:StatePath -Raw | ConvertFrom-Json).PlannedWorkHours | Should -Be 8
    }

    It 'starts a new day with 8 planned hours when there is no state file' {
        Read-State

        $global:State.PlannedWorkHours | Should -Be 8
    }

    It 'loads a version 3 state file written before planned hours existed, defaulting to 8' {
        Write-RawState @{
            Version = 3; DateKey = '2026-07-03'; RecordId = 'old-1'; TrackingStarted = $true
            SessionStart = '2026-07-03T08:00:00.0000000'; Paused = $false; Ended = $false
            LastSampleTime = '2026-07-03T10:00:00.0000000'; AdjustmentSeconds = 0; Periods = @()
        }

        Read-State

        $global:State.PlannedWorkHours | Should -Be 8
        $global:State.RecordId | Should -Be 'old-1'
        $global:State.TrackingStarted | Should -BeTrue
        $global:State.SessionStart | Should -Be ([DateTime]'2026-07-03T08:00:00')
        $global:StartupWarnings.Count | Should -Be 0 -Because 'an old file is valid, not corrupt'
    }

    It 'loads a version 2 state file without planned hours, defaulting to 8' {
        Write-RawState @{
            Version = 2; DateKey = '2026-07-03'; RecordId = 'old-2'; TrackingStarted = $true
            SessionStart = '2026-07-03T08:00:00.0000000'; LastSampleTime = '2026-07-03T10:00:00.0000000'
            Periods = @(@{ Id = 'p1'; Type = 'Manual'; Start = '2026-07-03T09:00:00.0000000'; End = '2026-07-03T09:30:00.0000000' })
        }

        Read-State

        $global:State.PlannedWorkHours | Should -Be 8
        $global:State.RecordId | Should -Be 'old-2'
        @($global:State.Periods).Count | Should -Be 1
    }

    It 'keeps in-range boundary value <Value>' -ForEach @(
        @{ Value = 0.25 }
        @{ Value = 24 }
        @{ Value = 10.5 }
    ) {
        Write-RawState @{ Version = 3; DateKey = '2026-07-03'; PlannedWorkHours = $Value; Periods = @() }

        Read-State

        $global:State.PlannedWorkHours | Should -Be $Value
    }

    # A replacement day also has 8 planned hours, so "PlannedWorkHours is 8" alone cannot tell a
    # per-field fallback from a whole-state reset. These cases also require the saved day to survive.
    It 'falls back to 8 for <Label> and keeps the rest of the day' -ForEach @(
        @{ Label = 'out-of-range value 0'; Value = 0 }
        @{ Label = 'out-of-range value 0.1'; Value = 0.1 }
        @{ Label = 'out-of-range value 0.24'; Value = 0.24 }
        @{ Label = 'out-of-range value 24.01'; Value = 24.01 }
        @{ Label = 'out-of-range value 25'; Value = 25 }
        @{ Label = 'out-of-range value -4'; Value = -4 }
        @{ Label = 'a JSON null value'; Value = $null }
    ) {
        Write-RawState @{
            Version = 3; DateKey = '2026-07-03'; RecordId = 'keep-invalid-hours-day'; TrackingStarted = $true
            SessionStart = '2026-07-03T08:00:00.0000000'; LastSampleTime = '2026-07-03T10:00:00.0000000'
            PlannedWorkHours = $Value; Periods = @()
        }

        Read-State

        $global:State.PlannedWorkHours | Should -Be 8
        $global:State.RecordId | Should -Be 'keep-invalid-hours-day' -Because 'an invalid planned-hours value must not reset the day'
        $global:State.TrackingStarted | Should -BeTrue
        $global:StartupWarnings.Count | Should -Be 0 -Because 'the state file is otherwise valid'
    }

    It 'ends up with 8 planned hours for a non-numeric value (resulting value only)' {
        # Checks only the resulting value. Today it gets there through the whole-state reset (see the
        # skipped test below, which is the real regression check and is tied to the source fix).
        Write-RawState @{ Version = 3; DateKey = '2026-07-03'; PlannedWorkHours = 'eight'; Periods = @() }

        Read-State

        $global:State.PlannedWorkHours | Should -Be 8
    }

    It 'keeps the rest of the day when only the planned hours value is non-numeric' -Skip:$true {
        # SKIPPED - real bug in src/WorkTimer.ps1 Read-State: [double] on a non-numeric
        # PlannedWorkHours throws inside the try block, so the catch path discards the WHOLE
        # state (tracking, session start, periods) and warns that the file was unreadable,
        # instead of falling back to 8 for that one field. Un-skip once Read-State parses it safely.
        Write-RawState @{
            Version = 3; DateKey = '2026-07-03'; RecordId = 'keep-me'; TrackingStarted = $true
            SessionStart = '2026-07-03T08:00:00.0000000'; LastSampleTime = '2026-07-03T10:00:00.0000000'
            PlannedWorkHours = 'eight'; Periods = @()
        }

        Read-State

        $global:State.PlannedWorkHours | Should -Be 8
        $global:State.TrackingStarted | Should -BeTrue -Because 'a bad planned-hours value must not discard the running workday'
        $global:State.RecordId | Should -Be 'keep-me'
        $global:State.SessionStart | Should -Be ([DateTime]'2026-07-03T08:00:00')
        $global:StartupWarnings.Count | Should -Be 0
    }
}

Describe 'Set-PlannedWorkHours' {
    BeforeEach {
        $global:State = New-PlannedState -Start ([DateTime]'2026-07-03T08:00:00') -Hours 8
        $global:EodAlertSnoozedUntil = (Get-Date).AddMinutes(30)
        $global:EodAlertForEnd = [DateTime]'2026-07-03T16:00:00'
        Mock Save-State { }
        Mock Update-Display { }
    }

    It 'stores the new value, saves and refreshes the display' {
        Set-PlannedWorkHours -Hours 7.5

        $global:State.PlannedWorkHours | Should -Be 7.5
        Should -Invoke Save-State -Exactly 1
        Should -Invoke Update-Display -Exactly 1
    }

    It 'rounds to 2 decimal places' {
        Set-PlannedWorkHours -Hours 7.4567

        $global:State.PlannedWorkHours | Should -Be 7.46
    }

    It 'accepts the boundary value <Hours>' -ForEach @(
        @{ Hours = 0.25 }
        @{ Hours = 24 }
    ) {
        Set-PlannedWorkHours -Hours $Hours

        $global:State.PlannedWorkHours | Should -Be $Hours
    }

    It 'rejects <Hours> without saving or clearing the snooze' -ForEach @(
        @{ Hours = 0 }
        @{ Hours = 0.24 }
        @{ Hours = 24.01 }
        @{ Hours = 25 }
        @{ Hours = -1 }
    ) {
        $snoozedUntil = $global:EodAlertSnoozedUntil

        Set-PlannedWorkHours -Hours $Hours

        $global:State.PlannedWorkHours | Should -Be 8
        $global:EodAlertSnoozedUntil | Should -Be $snoozedUntil
        $global:EodAlertForEnd | Should -Not -BeNullOrEmpty
        Should -Invoke Save-State -Exactly 0
        Should -Invoke Update-Display -Exactly 0
    }

    It 'rejects NaN' -Skip:$true {
        # SKIPPED - guard gap in src/WorkTimer.ps1 Set-PlannedWorkHours: NaN fails both the
        # "-lt 0.25" and "-gt 24" checks, so it is stored and saved. Not reachable through the
        # NumericUpDown today, but any other caller (e.g. a settings-backed default) could hit it.
        Set-PlannedWorkHours -Hours ([double]::NaN)

        $global:State.PlannedWorkHours | Should -Be 8
        Should -Invoke Save-State -Exactly 0
    }

    It 'clears an active snooze so the new scheduled end gets its own alert' {
        Set-PlannedWorkHours -Hours 9

        $global:EodAlertSnoozedUntil | Should -Be ([DateTime]::MinValue)
        $global:EodAlertForEnd | Should -BeNullOrEmpty
    }
}

Describe 'Test-EndOfDayAlert gating' {
    BeforeEach {
        Reset-EodAlertState
        Mock Show-EndOfDayAlert { [pscustomobject]@{ Result = [Windows.Forms.DialogResult]::No; SnoozeMinutes = 10 } }
        Mock Request-EndWorkday { }
        Mock Update-Display { }
    }

    Context 'the 15-minute cutoff, at a fixed clock' {
        BeforeEach {
            $scheduledEnd = [DateTime]'2026-07-03T16:00:00'
            $global:State = New-PlannedState -Start ([DateTime]'2026-07-03T08:00:00') -Hours 8
        }

        It 'shows the alert exactly 15 minutes before the scheduled end' {
            $now = $scheduledEnd.AddMinutes(-15)
            Mock Get-Date ([scriptblock]::Create("[DateTime]::new($($now.Ticks))"))

            Test-EndOfDayAlert

            Should -Invoke Show-EndOfDayAlert -Exactly 1
        }

        It 'does not show the alert 15 minutes and 1 second before the scheduled end' {
            $now = $scheduledEnd.AddMinutes(-15).AddSeconds(-1)
            Mock Get-Date ([scriptblock]::Create("[DateTime]::new($($now.Ticks))"))

            Test-EndOfDayAlert

            Should -Invoke Show-EndOfDayAlert -Exactly 0
        }
    }

    Context 'the alert is not shown' {
        It 'when tracking has not started' {
            $global:State = New-PlannedState -Start (Get-Date).AddHours(-8) -Hours 8 -Tracking $false

            Test-EndOfDayAlert

            Should -Invoke Show-EndOfDayAlert -Exactly 0
        }

        It 'when there is no session start' {
            $global:State = New-PlannedState -Start $null -Tracking $true

            Test-EndOfDayAlert

            Should -Invoke Show-EndOfDayAlert -Exactly 0
        }

        It 'when the workday has already ended' {
            $global:State = New-PlannedState -Start (Get-Date).AddHours(-9) -Hours 8 -Ended $true

            Test-EndOfDayAlert

            Should -Invoke Show-EndOfDayAlert -Exactly 0
        }

        It 'more than 15 minutes before the scheduled end' {
            # Scheduled end is 20 minutes from now.
            $global:State = New-PlannedState -Start (Get-Date).AddHours(-8).AddMinutes(20) -Hours 8

            Test-EndOfDayAlert

            Should -Invoke Show-EndOfDayAlert -Exactly 0
        }

        It 'while snoozed' {
            $global:State = New-PlannedState -Start (Get-Date).AddHours(-8) -Hours 8
            $global:EodAlertSnoozedUntil = (Get-Date).AddMinutes(5)

            Test-EndOfDayAlert

            Should -Invoke Show-EndOfDayAlert -Exactly 0
        }

        It 'while the alert is already open' {
            $global:State = New-PlannedState -Start (Get-Date).AddHours(-8) -Hours 8
            $global:EodAlertDialogOpen = $true

            Test-EndOfDayAlert

            Should -Invoke Show-EndOfDayAlert -Exactly 0
            $global:EodAlertDialogOpen | Should -BeTrue -Because 'a nested check must not close the open alert'
        }
    }

    Context 'the alert is shown' {
        It 'inside the 15-minute window before the scheduled end, for that end time' {
            # Scheduled end is 10 minutes from now.
            $start = (Get-Date).AddHours(-8).AddMinutes(10)
            $global:State = New-PlannedState -Start $start -Hours 8
            $expectedEnd = $start.AddHours(8)

            Test-EndOfDayAlert

            Should -Invoke Show-EndOfDayAlert -Exactly 1 -ParameterFilter ([scriptblock]::Create(
                "`$ScheduledEnd.Ticks -eq $($expectedEnd.Ticks)"))
            $global:EodAlertDialogOpen | Should -BeFalse -Because 'the open flag is cleared once the alert closes'
            Should -Invoke Update-Display -Exactly 1
        }

        It 'after the scheduled end has passed' {
            $global:State = New-PlannedState -Start (Get-Date).AddHours(-9) -Hours 8

            Test-EndOfDayAlert

            Should -Invoke Show-EndOfDayAlert -Exactly 1
        }

        It 'again once the snooze has expired' {
            $global:State = New-PlannedState -Start (Get-Date).AddHours(-8) -Hours 8
            $global:EodAlertSnoozedUntil = (Get-Date).AddMinutes(-1)

            Test-EndOfDayAlert

            Should -Invoke Show-EndOfDayAlert -Exactly 1
        }
    }

    Context 'responding to the alert' {
        It 'Snooze for <Minutes> minutes snoozes about that long and records the scheduled end' -ForEach @(
            @{ Minutes = 5 }
            @{ Minutes = 30 }
            @{ Minutes = 50 }
        ) {
            $start = (Get-Date).AddHours(-8)
            $global:State = New-PlannedState -Start $start -Hours 8
            Mock Show-EndOfDayAlert ([scriptblock]::Create(
                "[pscustomobject]@{ Result = [Windows.Forms.DialogResult]::No; SnoozeMinutes = $Minutes }"))

            $before = Get-Date
            Test-EndOfDayAlert
            $after = Get-Date

            $global:EodAlertSnoozedUntil | Should -BeGreaterOrEqual $before.AddMinutes($Minutes)
            $global:EodAlertSnoozedUntil | Should -BeLessOrEqual $after.AddMinutes($Minutes)
            $global:EodAlertForEnd | Should -Be $start.AddHours(8)
            Should -Invoke Request-EndWorkday -Exactly 0
        }

        It 'does not show again straight after a snooze' {
            $global:State = New-PlannedState -Start (Get-Date).AddHours(-8) -Hours 8

            Test-EndOfDayAlert
            Test-EndOfDayAlert

            Should -Invoke Show-EndOfDayAlert -Exactly 1
        }

        It 'End Workday (Yes) hands over to the normal end-of-day flow without snoozing once the day ends' {
            $global:State = New-PlannedState -Start (Get-Date).AddHours(-8) -Hours 8
            Mock Show-EndOfDayAlert { [pscustomobject]@{ Result = [Windows.Forms.DialogResult]::Yes; SnoozeMinutes = 50 } }
            # The user confirms in the End Workday dialog, so the real flow ends the day.
            Mock Request-EndWorkday { $global:State.Ended = $true }

            Test-EndOfDayAlert

            Should -Invoke Request-EndWorkday -Exactly 1
            $global:EodAlertSnoozedUntil | Should -Be ([DateTime]::MinValue) -Because 'an ended day needs no reminder'
            $global:EodAlertDialogOpen | Should -BeFalse
        }

        # The two cases below specify behaviour added by PR #8 (frontend/timer-bar-fixes). Main
        # does not implement it yet, so they are skipped until PR #8 merges; un-skip them then.
        It 'End Workday (Yes) then cancelling the confirmation counts as a 5-minute snooze' -Skip:$true {
            $start = (Get-Date).AddHours(-8)
            $global:State = New-PlannedState -Start $start -Hours 8
            Mock Show-EndOfDayAlert { [pscustomobject]@{ Result = [Windows.Forms.DialogResult]::Yes; SnoozeMinutes = 50 } }
            # The user cancels the End Workday confirmation: the day stays open.
            Mock Request-EndWorkday { }

            $before = Get-Date
            Test-EndOfDayAlert
            $after = Get-Date

            Should -Invoke Request-EndWorkday -Exactly 1
            $global:EodAlertSnoozedUntil | Should -BeGreaterOrEqual $before.AddMinutes(5) -Because 'a cancelled end is a 5-minute snooze, not the selected 50'
            $global:EodAlertSnoozedUntil | Should -BeLessOrEqual $after.AddMinutes(5)
            $global:EodAlertForEnd | Should -Be $start.AddHours(8)
            $global:EodAlertDialogOpen | Should -BeFalse
        }

        It 'an alert closed by the timer (Abort) neither ends the day nor snoozes' -Skip:$true {
            $global:State = New-PlannedState -Start (Get-Date).AddHours(-8) -Hours 8
            Mock Show-EndOfDayAlert { [pscustomobject]@{ Result = [Windows.Forms.DialogResult]::Abort; SnoozeMinutes = 10 } }

            Test-EndOfDayAlert

            Should -Invoke Request-EndWorkday -Exactly 0
            $global:EodAlertSnoozedUntil | Should -Be ([DateTime]::MinValue)
            $global:EodAlertForEnd | Should -BeNullOrEmpty
            $global:EodAlertDialogOpen | Should -BeFalse
        }
    }
}
