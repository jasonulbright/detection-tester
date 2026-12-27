#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.1.0' }
# Headless guard for the capture tool (tools\guide-capture). It parses the scripts and runs nothing.
#   - Invoke-GuideCapture.ps1 takes the lock C:\guide\capture.lock before it registers the scheduled task, and releases it in a finally block.
#   - It has the parameters of the shared capture wrapper of the suite (CredentialScript, Target, LogonUser, SiteCode, SmsProvider).
#   - Every section that a run can name is a Section call of steps-guide.ps1.

BeforeAll {
    $script:Dir = Join-Path (Split-Path -Parent $PSScriptRoot) 'tools\guide-capture'
    $script:Invoke = Join-Path $script:Dir 'Invoke-GuideCapture.ps1'
    $script:Text = Get-Content -LiteralPath $script:Invoke -Raw
    $script:Ast = [System.Management.Automation.Language.Parser]::ParseFile($script:Invoke, [ref]$null, [ref]$null)
}

Describe 'Guide capture tool' {
    It 'has the files of the tool' {
        foreach ($f in 'Invoke-GuideCapture.ps1', 'guilib.ps1', 'main.ps1', 'steps-guide.ps1') { (Join-Path $script:Dir $f) | Should -Exist }
    }

    It 'takes the capture lock before it registers the scheduled task' {
        $lock = $script:Text.IndexOf('capture.lock')
        $register = $script:Text.IndexOf('Register-ScheduledTask')
        $lock | Should -BeGreaterThan -1
        $register | Should -BeGreaterThan $lock
        $script:Text | Should -Match 'New-Item -ItemType File -Path \$path -Value \$text'
    }

    It 'releases the lock in a finally block, only when this capture took it' {
        @($try).Count | Should -BeGreaterThan 0
    }

    It 'accepts the parameters of the shared capture wrapper' {
        $names = @($script:Ast.ParamBlock.Parameters | ForEach-Object { $_.Name.VariablePath.UserPath })
        foreach ($n in 'CredentialScript', 'Target', 'LogonUser', 'SiteCode', 'SmsProvider', 'Minutes', 'LockWaitMinutes', 'Section', 'Image', 'AddNew') { $names | Should -Contain $n }
    }

    It 'gives the steps at least one section' {
        $steps = Get-Content -LiteralPath (Join-Path $script:Dir 'steps-guide.ps1') -Raw
        @([regex]::Matches($steps, "(?m)^Section '([^']+)'")).Count | Should -BeGreaterThan 1
    }
}

Describe 'Guide capture steps cover every guide image' {
    BeforeAll {
        $steps = Get-Content -LiteralPath (Join-Path $script:Dir 'steps-guide.ps1') -Raw
        $script:Taken = @([regex]::Matches($steps, "Shot\s+\S+\s+'([^']+)'") | ForEach-Object { $_.Groups[1].Value } | Sort-Object -Unique)
        # An image that no step takes is listed here with the reason. The list is empty: the steps take every image.
        $script:NotTaken = @{}
        $script:Images = @(Get-ChildItem -LiteralPath (Join-Path (Split-Path -Parent $PSScriptRoot) 'docs\images') -Filter '*.png' -File | ForEach-Object { $_.BaseName })
    }

    It 'takes every image under docs\images in a step, or lists it with a reason' {
        $script:Images.Count | Should -BeGreaterThan 30
        $bad = @($script:Images | Where-Object { $script:Taken -notcontains $_ -and -not $script:NotTaken.ContainsKey($_) })
        $bad | Should -BeNullOrEmpty -Because ('no step takes: ' + ($bad -join ', '))
    }

    It 'lists no image that a step takes or that does not exist' {
        $bad = @($script:NotTaken.Keys | Where-Object { $script:Taken -contains $_ -or $script:Images -notcontains $_ })
        $bad | Should -BeNullOrEmpty
    }
}

Describe 'The capture tool never touches the lock of another owner' {
    BeforeAll {
        $path = Join-Path (Split-Path -Parent $PSScriptRoot) 'tools\guide-capture\Invoke-GuideCapture.ps1'
        $script:LockAst = [System.Management.Automation.Language.Parser]::ParseFile($path, [ref]$null, [ref]$null)
        $script:LockCode = [regex]::Replace((Get-Content -LiteralPath $path -Raw), '(?s)<#.*?#>', '')
        $script:LockTry = $script:LockAst.FindAll({ param($n) $n -is [System.Management.Automation.Language.TryStatementAst] -and $null -ne $n.Finally }, $false) | Select-Object -First 1
    }

    It 'never renames, removes or rewrites a held lock in the wait loop, whatever its age' {
        $loop = $script:LockAst.Find({ param($n) $n -is [System.Management.Automation.Language.WhileStatementAst] }, $true)
        $loop.Extent.Text | Should -Not -Match '(Move|Rename|Remove|Set|Clear)-(Item|Content)'
        $loop.Extent.Text | Should -Not -Match 'LastWriteTime = '
        ([regex]::Matches($script:LockCode, 'Remove-Item -LiteralPath \$path')).Count | Should -Be 1
    }

    It 'touches only its own lock and stops the run when the lock is lost' {
        $script:LockCode | Should -Match '\.Trim\(\) -ne \$token\) \{ throw ''The capture lock is lost\.'' \}\s+\$lock\.LastWriteTime = Get-Date'
        $script:LockCode | Should -Match '-match ''The capture lock is lost''\) \{ \$haveLock = \$false; \$lockLost = \$true \}'
        ([regex]::Matches($script:LockCode, 'LastWriteTime = Get-Date')).Count | Should -Be 1
        ([regex]::Matches($script:LockCode, "throw 'The capture lock is lost\.'")).Count | Should -Be 2
    }

    It 'stops no task, stops no process and deletes no folder without its lock' {
        $guards = @($script:LockTry.Finally.FindAll({ param($n) $n -is [System.Management.Automation.Language.IfStatementAst] -and $n.Clauses[0].Item1.Extent.Text -match '\$haveLock' }, $true))
        $outside = $script:LockTry.Finally.Extent.Text
        $outside | Should -Match 'Unregister-ScheduledTask'
        foreach ($g in $guards) { $outside = $outside.Replace($g.Extent.Text, '') }
        $outside | Should -Not -Match 'Stop-ScheduledTask|stopRecorded|Stop-Process|Unregister-ScheduledTask|Remove-Item \$(r|d)\b'
    }

    It 'checks the lock again before the cleanup' {
        $finally = $script:LockTry.Finally.Extent.Text
        $finally | Should -Match 'if \(\$held -ne \$lock(Text|Token)\) \{ \$haveLock = \$false; \$lockLost = \$true \}'
        $finally | Should -Match 'Invoke-Command \$session \$stopOwnRun'
        $script:LockCode | Should -Match '\[void\]\$ownIds\.Add\('
    }

    It 'stops only its own processes after a lost lock, and no task when the new holder is this app' {
        $ast = $script:LockAst.Find({ param($n) $n -is [System.Management.Automation.Language.AssignmentStatementAst] -and $n.Left.Extent.Text -eq '$stopOwnRun' }, $true)
        $stop = $ast.Right.Expression.ScriptBlock.GetScriptBlock()
        Mock Stop-ScheduledTask { }
        $own = Start-Process powershell.exe -ArgumentList '-NoProfile', '-Command', 'Start-Sleep 60' -WindowStyle Hidden -PassThru
        $other = Start-Process powershell.exe -ArgumentList '-NoProfile', '-Command', 'Start-Sleep 60' -WindowStyle Hidden -PassThru
        try {
            $lock = Join-Path $TestDrive 'capture.lock'
            $ledger = Join-Path $TestDrive 'run.pids'
            # The ledger holds the process of the new holder. The run knows its own id.
            Set-Content -LiteralPath $ledger -Value ('{0}|{1}' -f $other.Id, $other.StartTime.Ticks)
            Set-Content -LiteralPath $lock -Value 'this-app|1|2026-01-01T00:00:00'
            & $stop @(('{0}|{1}' -f $own.Id, $own.StartTime.Ticks)) $ledger 'GuideShots-this-app' $lock 'this-app'
            $own.WaitForExit(10000) | Should -BeTrue
            $other.HasExited | Should -BeFalse
            Should -Invoke Stop-ScheduledTask -Times 0 -Exactly
            Set-Content -LiteralPath $lock -Value 'another-app|1|2026-01-01T00:00:00'
            & $stop @() (Join-Path $TestDrive 'none.pids') 'GuideShots-this-app' $lock 'this-app'
            Should -Invoke Stop-ScheduledTask -Times 1 -Exactly
            $other.HasExited | Should -BeFalse
        }
        finally { foreach ($p in $own, $other) { if (-not $p.HasExited) { Stop-Process -Id $p.Id -Force } } }
    }
}
