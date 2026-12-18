BeforeAll {
    # Pester discovers each test file before it runs it. Load the test harness during
    # the run phase so its setup and helper functions are available to the tests.
    . (Join-Path $PSScriptRoot 'TestSupport.ps1')
    Initialize-WorkTimerTestEnvironment
    Import-WorkTimerFunctions -Name @(
        'Initialize-Storage', 'Write-FileAtomic', 'Get-PropertyValue', 'New-List', 'Get-DateKey',
        'New-DayState', 'Read-Settings', 'Save-Settings', 'Save-PlannedHoursDefault',
        'Get-PlannedEndTime', 'Test-EndOfDayAlert', 'Get-RoundedHours', 'Update-BarLayout'
    )
    if ($IsWindows) { Add-Type -AssemblyName System.Windows.Forms }
}

Describe 'Planned Hours default for new workdays' {
    BeforeEach {
        Set-WorkTimerTestStorage -Root $TestDrive
        [void](New-Item -ItemType Directory -Path $global:AppDirectory -Force)
        Remove-Item -LiteralPath $global:SettingsPath -ErrorAction SilentlyContinue
        $global:Settings = $null
    }

    It 'starts a new day with 8 hours when no default was ever chosen' {
        Read-Settings

        (New-DayState).PlannedWorkHours | Should -Be 8
    }

    It 'remembers the last chosen value in settings.json and uses it for the next new day' {
        Read-Settings
        Save-PlannedHoursDefault -Hours 7.5

        (Get-Content -LiteralPath $global:SettingsPath -Raw | ConvertFrom-Json).PlannedWorkHours | Should -Be 7.5
        $global:Settings = $null
        Read-Settings
        (New-DayState).PlannedWorkHours | Should -Be 7.5
    }

    It 'ignores a saved default outside 0.25 to 24 hours' {
        [IO.File]::WriteAllText($global:SettingsPath, '{ "IdleThresholdMinutes": 30, "PlannedWorkHours": 25 }')

        Read-Settings

        $global:Settings.PlannedWorkHours | Should -Be 8
        $global:Settings.IdleThresholdMinutes | Should -Be 30
        (New-DayState).PlannedWorkHours | Should -Be 8
    }

    It 'ignores a non-numeric saved default without losing the other settings' {
        [IO.File]::WriteAllText($global:SettingsPath, '{ "IdleThresholdMinutes": 30, "PlannedWorkHours": "eight" }')

        Read-Settings

        $global:Settings.PlannedWorkHours | Should -Be 8
        $global:Settings.IdleThresholdMinutes | Should -Be 30
    }

    It 'does not store NaN or infinity as the default' {
        Read-Settings
        Save-PlannedHoursDefault -Hours ([double]::NaN)
        Save-PlannedHoursDefault -Hours ([double]::PositiveInfinity)

        Test-Path -LiteralPath $global:SettingsPath | Should -BeFalse
    }

    It 'does not store an out-of-range value as the default' {
        Read-Settings
        Save-PlannedHoursDefault -Hours 0.1

        Test-Path -LiteralPath $global:SettingsPath | Should -BeFalse
    }
}

Describe 'Ending the workday when midnight passes during the confirmation' {
    BeforeAll {
        # Request-EndWorkday is imported here (not in the file's BeforeAll) because the alert tests stub it.
        Import-WorkTimerFunctions -Name @('Request-EndWorkday')
    }

    BeforeEach {
        $global:OldDay = [pscustomobject]@{ TrackingStarted = $true; Ended = $false; SessionStart = (Get-Date).AddHours(-9); PlannedWorkHours = [double]8 }
        $global:NewDay = [pscustomobject]@{ TrackingStarted = $true; Ended = $false; SessionStart = (Get-Date); PlannedWorkHours = [double]8 }
        $global:State = $global:OldDay
        $global:CompletedDays = [Collections.ArrayList]::new()
        $global:EodAlertDialogOpen = $false
        $global:EodAlertSnoozedUntil = [DateTime]::MinValue
        $global:EodAlertForEnd = $null
        function global:Update-Display { }
        function global:Update-Sample { }
        function global:Get-WorkSummary { [pscustomobject]@{ ActiveSeconds = 3600 } }
        function global:Complete-Workday { param($Reason, $At) [void]$global:CompletedDays.Add($global:State); $global:State.Ended = $true }
        # The day rolls over (old day auto-completed, new day already tracking) while the confirmation is open.
        function global:Show-Choice {
            $global:OldDay.Ended = $true
            $global:State = $global:NewDay
            $global:ChoiceAnswer
        }
    }

    It 'does not end the new day when the stale confirmation is accepted' {
        $global:ChoiceAnswer = $true

        Request-EndWorkday

        $global:CompletedDays.Count | Should -Be 0
        $global:NewDay.Ended | Should -BeFalse
    }

    It 'does not end the new day when the stale confirmation is cancelled' {
        $global:ChoiceAnswer = $false

        Request-EndWorkday

        $global:CompletedDays.Count | Should -Be 0
        $global:NewDay.Ended | Should -BeFalse
    }

    It 'still ends the day when no rollover happens' {
        function global:Show-Choice { $true }

        Request-EndWorkday

        $global:CompletedDays.Count | Should -Be 1
        $global:OldDay.Ended | Should -BeTrue
    }

    Context 'from the end-of-day alert' -Skip:(-not $IsWindows) {
        BeforeEach {
            function global:Show-EndOfDayAlert { param($ScheduledEnd) [pscustomobject]@{ Result = [Windows.Forms.DialogResult]::Yes; SnoozeMinutes = 30 } }
        }

        It 'neither ends nor snoozes the new day when the confirmation is accepted after rollover' {
            $global:ChoiceAnswer = $true

            Test-EndOfDayAlert

            $global:NewDay.Ended | Should -BeFalse
            $global:CompletedDays.Count | Should -Be 0
            $global:EodAlertSnoozedUntil | Should -Be ([DateTime]::MinValue)
        }

        It 'does not snooze the new day when the confirmation is cancelled after rollover' {
            $global:ChoiceAnswer = $false

            Test-EndOfDayAlert

            $global:NewDay.Ended | Should -BeFalse
            $global:EodAlertSnoozedUntil | Should -Be ([DateTime]::MinValue)
        }
    }

    AfterAll {
        foreach ($name in @('Update-Sample', 'Get-WorkSummary', 'Complete-Workday', 'Show-Choice', 'Request-EndWorkday')) {
            Remove-Item -LiteralPath "Function:\$name" -ErrorAction SilentlyContinue
        }
    }
}

Describe 'Bar layout on narrow and wide work areas' {
    BeforeAll {
        function New-FakeControl {
            param([int]$Width)
            [pscustomobject]@{ Name = ''; Width = $Width; Visible = $true; Margin = [pscustomobject]@{ Horizontal = 0 } }
        }
        # Design widths at 100% scale, in bar order (spacer excluded).
        $global:FakeGroups = [ordered]@{}
        foreach ($pair in @(('Identity', 148), ('Active', 250), ('Countdown', 150), ('Planned', 170), ('End', 128), ('Stats', 258), ('Actions', 204), ('Overflow', 48))) {
            $group = New-FakeControl -Width $pair[1]
            $group.Name = $pair[0]
            $global:FakeGroups[$pair[0]] = $group
        }
        $g = $global:FakeGroups
        $global:FakeBar = [pscustomobject]@{ Width = 0; IsDisposed = $false; Padding = [pscustomobject]@{ Horizontal = 16 } }
        $global:FakeBar | Add-Member -MemberType ScriptMethod -Name SuspendLayout -Value { }
        $global:FakeBar | Add-Member -MemberType ScriptMethod -Name ResumeLayout -Value { param($PerformLayout) }
        $global:Ui = @{
            Bar = $global:FakeBar
            Spacer = (New-FakeControl -Width 0)
            BarGroups = @($g.Identity, $g.Active, $g.Countdown, $g.Planned, $g.End, $g.Stats, $g.Actions, $g.Overflow)
            CollapseOrder = @($g.Stats, $g.Countdown, $g.Planned, $g.End, $g.Identity)
        }
        $global:LayingOutBar = $false

        function Get-HiddenGroupNames { @($global:FakeGroups.Values | Where-Object { -not $_.Visible } | ForEach-Object Name) }
    }

    It 'shows every group and pushes the actions right on a wide bar' {
        $global:FakeBar.Width = 1904
        Update-BarLayout
        Get-HiddenGroupNames | Should -BeNullOrEmpty
        $global:Ui.Spacer.Width | Should -Be (1904 - 16 - 1356)
    }

    It 'hides groups in priority order as the bar shrinks, keeping the hours and actions' {
        $expected = @(
            @{ Width = 1300; Hidden = @('Stats') }
            @{ Width = 992;  Hidden = @('Countdown', 'Stats') }
            @{ Width = 868;  Hidden = @('Countdown', 'Planned', 'Stats') }
            @{ Width = 768;  Hidden = @('Countdown', 'Planned', 'End', 'Stats') }
            @{ Width = 500;  Hidden = @('Identity', 'Countdown', 'Planned', 'End', 'Stats') }
        )
        foreach ($case in $expected) {
            $global:FakeBar.Width = $case.Width
            Update-BarLayout
            (Get-HiddenGroupNames) | Should -Be $case.Hidden -Because "at $($case.Width) px"
            $global:FakeGroups.Active.Visible | Should -BeTrue
            $global:FakeGroups.Actions.Visible | Should -BeTrue
            $global:FakeGroups.Overflow.Visible | Should -BeTrue
            $global:Ui.Spacer.Width | Should -BeGreaterOrEqual 0
        }
    }

    It 'brings every group back when the bar widens again' {
        $global:FakeBar.Width = 700
        Update-BarLayout
        $global:FakeBar.Width = 1904
        Update-BarLayout
        Get-HiddenGroupNames | Should -BeNullOrEmpty
    }

    AfterAll { Remove-Variable -Name Ui, FakeBar, FakeGroups, LayingOutBar -Scope Global -ErrorAction SilentlyContinue }
}

Describe 'End-of-day alert follow-up' -Skip:(-not $IsWindows) {
    BeforeEach {
        $global:State = [pscustomobject]@{
            TrackingStarted  = $true
            Ended            = $false
            SessionStart     = (Get-Date).AddHours(-8)
            PlannedWorkHours = [double]8
        }
        $global:EodAlertDialogOpen = $false
        $global:EodAlertSnoozedUntil = [DateTime]::MinValue
        $global:EodAlertForEnd = $null
        function global:Update-Display { }
        function global:Request-EndWorkday { $global:RequestEndCalls++ }
        $global:RequestEndCalls = 0
    }

    It 'snoozes for 5 minutes when End Workday is chosen but the confirmation is cancelled' {
        function global:Show-EndOfDayAlert { param($ScheduledEnd) [pscustomobject]@{ Result = [Windows.Forms.DialogResult]::Yes; SnoozeMinutes = 30 } }

        Test-EndOfDayAlert

        $global:RequestEndCalls | Should -Be 1
        $global:EodAlertSnoozedUntil | Should -BeGreaterThan (Get-Date).AddMinutes(4)
        $global:EodAlertSnoozedUntil | Should -BeLessThan (Get-Date).AddMinutes(6)
        $global:EodAlertDialogOpen | Should -BeFalse
    }

    It 'does not snooze when the workday was ended from the alert' {
        function global:Show-EndOfDayAlert { param($ScheduledEnd) [pscustomobject]@{ Result = [Windows.Forms.DialogResult]::Yes; SnoozeMinutes = 5 } }
        function global:Request-EndWorkday { $global:State.Ended = $true }

        Test-EndOfDayAlert

        $global:State.Ended | Should -BeTrue
        $global:EodAlertSnoozedUntil | Should -Be ([DateTime]::MinValue)
    }

    It 'does nothing further when the timer closed the alert because the day ended' {
        function global:Show-EndOfDayAlert { param($ScheduledEnd) [pscustomobject]@{ Result = [Windows.Forms.DialogResult]::Abort; SnoozeMinutes = 5 } }

        Test-EndOfDayAlert

        $global:RequestEndCalls | Should -Be 0
        $global:EodAlertSnoozedUntil | Should -Be ([DateTime]::MinValue)
    }

    It 'never shows the alert once the workday has ended' {
        $global:State.Ended = $true
        function global:Show-EndOfDayAlert { param($ScheduledEnd) throw 'The alert must not be shown.' }

        { Test-EndOfDayAlert } | Should -Not -Throw
    }
}

AfterAll {
    # Remove the stubs and globals this file defined so later test files start clean.
    foreach ($name in @('Update-Display', 'Request-EndWorkday', 'Show-EndOfDayAlert')) {
        Remove-Item -LiteralPath "Function:\$name" -ErrorAction SilentlyContinue
    }
    Remove-Variable -Name Settings, State, RequestEndCalls, EodAlertDialogOpen, EodAlertSnoozedUntil, EodAlertForEnd -Scope Global -ErrorAction SilentlyContinue
}
