BeforeAll {
    . (Join-Path $PSScriptRoot 'TestSupport.ps1')
    Initialize-WorkTimerTestEnvironment
    Import-WorkTimerFunctions -Name @('Initialize-Storage', 'Write-AppLog', 'Initialize-SingleInstance', 'Close-SingleInstance')
}

Describe 'Work Timer security' {
    It 'keeps multiline messages and exception details in one diagnostic entry' {
        Set-WorkTimerTestStorage -Root $TestDrive
        try { throw "invalid`nvalue" }
        catch { Write-AppLog -Message "first`r`nsecond`u{2028}third" -ErrorRecord $_ }

        $lines = [IO.File]::ReadAllLines($global:ErrorLogPath)
        $lines.Count | Should -Be 1
        $lines[0] | Should -Match 'first second third'
        $lines[0] | Should -Match 'invalid value'
    }

    It 'signals the existing timer without granting every process foreground access' {
        $script:WorkTimerFunctionDefinitions['Initialize-SingleInstance'] | Should -Match '\$existing\.Set\('
        $script:WorkTimerAst.Extent.Text | Should -Not -Match 'AllowSetForegroundWindow\s*\(\s*-1\s*\)'
    }
}

Describe 'Single instance ownership' -Skip:(-not $IsWindows) {
    BeforeEach {
        Set-WorkTimerTestStorage -Root $TestDrive
        Initialize-Storage
        $global:InstanceLock = $null
        $global:ActivateEvent = $null
    }

    AfterEach { Close-SingleInstance }

    It 'starts even when the old predictable mutex already exists' {
        $global:UserSid = [Guid]::NewGuid().ToString()
        $bytes = [Text.Encoding]::UTF8.GetBytes("$($global:UserSid)|PresenceWorkTimer")
        $hash = [Convert]::ToHexString([Security.Cryptography.SHA256]::HashData($bytes)).Substring(0, 20)
        $oldMutex = [Threading.Mutex]::new($false, "Local\PresenceWorkTimer-$hash")
        try { Initialize-SingleInstance | Should -BeTrue }
        finally { $oldMutex.Dispose() }
    }

    It 'signals the owner on a second launch and reclaims the file after shutdown' {
        Initialize-SingleInstance | Should -BeTrue
        Initialize-SingleInstance | Should -BeFalse
        $global:ActivateEvent.WaitOne(1000) | Should -BeTrue
        Close-SingleInstance
        Initialize-SingleInstance | Should -BeTrue
    }
}
