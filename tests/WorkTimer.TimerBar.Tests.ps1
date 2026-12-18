BeforeAll {
    # Pester discovers each test file before it runs it. Load the test harness during
    # the run phase so its setup and helper functions are available to the tests.
    . (Join-Path $PSScriptRoot 'TestSupport.ps1')
    Initialize-WorkTimerTestEnvironment
    Import-WorkTimerFunctions -Name @(
        'Write-FileAtomic', 'Get-PropertyValue', 'New-List', 'Get-DateKey',
        'New-DayState', 'Read-Settings', 'Save-Settings', 'Save-PlannedHoursDefault',
        'Get-PlannedEndTime', 'Test-EndOfDayAlert'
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
