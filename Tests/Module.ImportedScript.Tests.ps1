#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.1.0' }
# Imported script text: which texts need a review, the review text, the clauses that run in the background,
# the size limit of a manifest and the stop of a script that blocks.

BeforeAll {
    . "$PSScriptRoot\TestHelpers.ps1"
    Import-AppModule
    Mock Write-Log {} -ModuleName DetectionTesterCommon
}

Describe 'Get-DTScriptText' {
    It 'returns the text of a Script clause' {
        @(Get-DTScriptText -Clause @{ Type = 'Script'; ScriptText = 'Get-Date' }) | Should -Be @('Get-Date')
    }

    It 'returns the text of every Script clause of a Compound clause and nothing for the other clauses' {
        $clause = @{ Type = 'Compound'; Connector = 'Or'; Clauses = @(
                @{ Type = 'RegistryKey'; RegistryKeyRelative = 'A' }
                @{ Type = 'Script'; ScriptText = 'one' }
                @{ Type = 'File'; FilePath = 'C:\'; FileName = 'a' }
                @{ Type = 'Script'; ScriptText = 'two' }
            ) }
        @(Get-DTScriptText -Clause $clause) | Should -Be @('one', 'two')
    }

    It 'returns nothing for <Case>' -ForEach @(
        @{ Case = 'a null clause'; Clause = $null }
        @{ Case = 'a registry clause'; Clause = @{ Type = 'RegistryKey' } }
        @{ Case = 'an empty script text'; Clause = @{ Type = 'Script'; ScriptText = '  ' } }
        @{ Case = 'a compound clause without clauses'; Clause = @{ Type = 'Compound'; Clauses = @() } }
    ) {
        @(Get-DTScriptText -Clause $Clause).Count | Should -Be 0
    }

    It 'keeps the whole text, not a part of it' {
        $long = 'x' * 5000
        @(Get-DTScriptText -Clause @{ Type = 'Script'; ScriptText = $long })[0].Length | Should -Be 5000
    }
}

Describe 'Get-DTScriptHash' {
    It 'gives the same hash for the same text and another hash for another text' {
        Get-DTScriptHash -Text 'abc' | Should -Be (Get-DTScriptHash -Text 'abc')
        Get-DTScriptHash -Text 'abc' | Should -Not -Be (Get-DTScriptHash -Text 'abd')
    }

    It 'gives the SHA-256 of the UTF-8 text in upper case hex' {
        Get-DTScriptHash -Text 'abc' | Should -BeExactly 'BA7816BF8F01CFEA414140DE5DAE2223B00361A396177A9CB410FF61F20015AD'
    }
}

Describe 'Get-DTScriptHash line ends' {
    It 'gives one hash for CRLF and LF text' {
        Get-DTScriptHash -Text "a`r`nb" | Should -Be (Get-DTScriptHash -Text "a`nb")
    }
}

Describe 'Get-DTUnconfirmedImportedScript' {
    BeforeAll {
        $script:h1 = Get-DTScriptHash -Text 'one'
        $script:h2 = Get-DTScriptHash -Text 'two'
        $script:compound = @{ Type = 'Compound'; Clauses = @(@{ Type = 'Script'; ScriptText = 'one' }, @{ Type = 'Script'; ScriptText = 'two' }, @{ Type = 'Script'; ScriptText = 'one' }) }
    }

    It 'returns each imported text once' {
        $r = @(Get-DTUnconfirmedImportedScript -Clause $script:compound -ImportedHash @($script:h1, $script:h2) -ConfirmedHash @())
        $r.Count | Should -Be 2
        $r.Text | Should -Be @('one', 'two')
        $r[0].Hash | Should -Be $script:h1
    }

    It 'leaves out a text that the user confirmed' {
        $r = @(Get-DTUnconfirmedImportedScript -Clause $script:compound -ImportedHash @($script:h1, $script:h2) -ConfirmedHash @($script:h1))
        $r.Count | Should -Be 1
        $r[0].Text | Should -Be 'two'
    }

    It 'leaves out a text that is not imported' {
        @(Get-DTUnconfirmedImportedScript -Clause $script:compound -ImportedHash @($script:h2) -ConfirmedHash @()).Text | Should -Be @('two')
        @(Get-DTUnconfirmedImportedScript -Clause $script:compound -ImportedHash @() -ConfirmedHash @()).Count | Should -Be 0
        @(Get-DTUnconfirmedImportedScript -Clause $script:compound -ImportedHash $null -ConfirmedHash $null).Count | Should -Be 0
    }

    It 'treats an edited text as not imported' {
        $edited = @{ Type = 'Script'; ScriptText = 'one # edited' }
        @(Get-DTUnconfirmedImportedScript -Clause $edited -ImportedHash @($script:h1) -ConfirmedHash @()).Count | Should -Be 0
    }

    It 'returns nothing for a clause without script text' {
        @(Get-DTUnconfirmedImportedScript -Clause @{ Type = 'File' } -ImportedHash @($script:h1) -ConfirmedHash @()).Count | Should -Be 0
        @(Get-DTUnconfirmedImportedScript -Clause $null -ImportedHash @($script:h1) -ConfirmedHash @()).Count | Should -Be 0
    }
}

Describe 'Format-DTScriptReviewText' {
    It 'keeps the full text of a script of any length' {
        $long = (1..300 | ForEach-Object { "line $_" }) -join "`r`n"
        $text = Format-DTScriptReviewText -Text @($long)
        $text | Should -BeLike "Script ($($long.Length) characters)*"
        $text.EndsWith($long) | Should -BeTrue
    }

    It 'numbers several scripts and keeps each one whole' {
        $text = Format-DTScriptReviewText -Text @('first script', 'second script')
        $text | Should -BeLike '*Script 1 of 2 (12 characters)*first script*Script 2 of 2 (13 characters)*second script'
    }
}

Describe 'Get-DTScriptConfirmMessage' {
    It 'asks to run the script from the imported manifest and names the rights of the user' {
        Get-DTScriptConfirmMessage | Should -BeLike 'Run script from imported manifest?*signed-in user*'
    }
}

Describe 'Test-DTClauseNeedsBackground' {
    It 'is <Expected> for <Case>' -ForEach @(
        @{ Case = 'a script'; Clause = @{ Type = 'Script'; ScriptText = 'x' }; Expected = $true }
        @{ Case = 'a file on a UNC path'; Clause = @{ Type = 'File'; FilePath = '\\server\share'; FileName = 'a' }; Expected = $true }
        @{ Case = 'a file on a local path'; Clause = @{ Type = 'File'; FilePath = 'C:\Windows'; FileName = 'a' }; Expected = $false }
        @{ Case = 'a registry key'; Clause = @{ Type = 'RegistryKey' }; Expected = $false }
        @{ Case = 'a compound clause with a script'; Clause = @{ Type = 'Compound'; Clauses = @(@{ Type = 'RegistryKey' }, @{ Type = 'Script'; ScriptText = 'x' }) }; Expected = $true }
        @{ Case = 'a compound clause with a UNC file'; Clause = @{ Type = 'Compound'; Clauses = @(@{ Type = 'File'; FilePath = ' \\server\share'; FileName = 'a' }) }; Expected = $true }
        @{ Case = 'a compound clause with fast clauses'; Clause = @{ Type = 'Compound'; Clauses = @(@{ Type = 'RegistryKey' }, @{ Type = 'File'; FilePath = 'C:\'; FileName = 'a' }) }; Expected = $false }
        @{ Case = 'a null clause'; Clause = $null; Expected = $false }
    ) {
        Test-DTClauseNeedsBackground -Clause $Clause | Should -Be $Expected
    }
}

Describe 'Import-DetectionManifest size limit' {
    It 'does not read a manifest above 5 MB' {
        $p = Join-Path $TestDrive 'big.json'
        $bytes = New-Object byte[] (5MB + 1)
        [System.IO.File]::WriteAllBytes($p, $bytes)
        { Import-DetectionManifest -Path $p } | Should -Throw '*larger than 5 MB*'
    }

    It 'reads a manifest below the limit and keeps the full script text' {
        $long = 'Write-Output "x"' + (' # padding' * 100)
        $p = Join-Path $TestDrive 'ok.json'
        @{ Detection = @{ Type = 'Script'; ScriptText = $long } } | ConvertTo-Json -Depth 4 | Set-Content -LiteralPath $p -Encoding UTF8
        $det = Import-DetectionManifest -Path $p
        $det.ScriptText | Should -Be $long
    }

    It 'still reports a missing file' {
        { Import-DetectionManifest -Path (Join-Path $TestDrive 'none.json') } | Should -Throw '*not found*'
    }
}

Describe 'Test-ScriptDetection with a script that blocks' {
    It 'returns after the limit and does not wait for a blocking call' {
        $sw = [System.Diagnostics.Stopwatch]::StartNew()
        $r = Test-ScriptDetection -ScriptText '[System.Threading.Thread]::Sleep(60000)' -TimeoutSeconds 1
        $sw.Stop()
        $r.TimedOut | Should -BeTrue
        $r.Detected | Should -BeFalse
        $sw.Elapsed.TotalSeconds | Should -BeLessThan 20
    }
}
