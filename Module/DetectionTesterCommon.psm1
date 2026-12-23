<#
.SYNOPSIS
    Shared module for Detection Method Testing Tool.

.DESCRIPTION
    Provides:
      - Structured logging by using the vendored SuiteCommon module (Lib\SuiteCommon)
      - Detection tests (Test-RegistryKeyValueDetection, Test-RegistryKeyDetection,
        Test-FileDetection, Test-ScriptDetection, Test-CompoundDetection)
      - ARP enumeration (Get-InstalledApplications)
      - Manifest import (Import-DetectionManifest)
      - Export to CSV and HTML (Export-DetectionResultsCsv, Export-DetectionResultsHtml)

.EXAMPLE
    Import-Module "$PSScriptRoot\Module\DetectionTesterCommon.psd1" -Force
    Initialize-Logging -LogPath "C:\projects\detectiontester\Logs\test.log"
#>

# ---------------------------------------------------------------------------
# Shared core (vendored SuiteCommon)
# ---------------------------------------------------------------------------
# Logging (Initialize-Logging, Write-Log) and settings persistence come from
# the vendored copy at Lib\SuiteCommon\. -Global makes the functions
# resolvable from the shell script and from this module alike; the guard
# keeps a -Force reimport of this module from resetting SuiteCommon state
# mid-session.
if (-not (Get-Module SuiteCommon)) {
    Import-Module (Join-Path $PSScriptRoot '..\Lib\SuiteCommon\SuiteCommon.psd1') -Global -DisableNameChecking
}

# ---------------------------------------------------------------------------
# Private helper: value comparison matching ConfigMgr behavior
# ---------------------------------------------------------------------------

function Compare-DetectionValue {
    <#
    .SYNOPSIS
        Compares two values using ConfigMgr detection method semantics.
    .DESCRIPTION
        IsEquals is a culture-invariant string compare (letter case ignored) for every
        PropertyType. The ordering operators (GreaterEquals, GreaterThan, LessEquals,
        LessThan) depend on PropertyType:
          - 'Integer' / 'Int' / 'Int32' / 'Int64' / 'DWORD' / 'QWORD': both values must
            be whole numbers (Int64). A value with a decimal part does not match.
          - 'Version' / 'FileVersion' / 'ProductVersion', and 'String' (the default):
            both values parse as System.Version (1.2.3.4 form) and compare part by part.
            When they do not parse as versions, whole numbers compare as Int64.
            The 'String' kind orders by version, never by text: the shell sends 'String'
            for every registry value, so that 1.10 is greater than 1.9.
        A value that does not parse never matches, and an unknown operator never matches.
    .OUTPUTS
        [bool] True if comparison succeeds.
    #>
    param(
        [AllowEmptyString()][AllowNull()][string]$Actual,
        [AllowEmptyString()][AllowNull()][string]$Expected,
        [string]$Operator = 'IsEquals',
        [string]$PropertyType = 'String'
    )

    # The parameters are typed [string], so a null argument arrives as an empty string.
    if ($null -eq $Actual) { return $false }

    if ($Operator -eq 'IsEquals') { return ($Actual -eq $Expected) }

    # For greater/less, choose numeric kind by PropertyType.
    $isInteger = $PropertyType -in @('Integer','Int','Int32','Int64','DWORD','QWORD')
    $isVersion = $PropertyType -in @('Version','FileVersion','ProductVersion','String')

    if ($isInteger) {
        # A string cast to Int64 rounds '1.5' to 2. Parse the text as a whole number instead.
        $style = [System.Globalization.NumberStyles]::Integer
        $culture = [System.Globalization.CultureInfo]::InvariantCulture
        $iActual = [int64]0
        $iExpected = [int64]0
        if (-not ([int64]::TryParse($Actual, $style, $culture, [ref]$iActual) -and [int64]::TryParse($Expected, $style, $culture, [ref]$iExpected))) {
            Write-Log "Integer parse failed: Actual='$Actual', Expected='$Expected'" -Level WARN -Quiet
            return $false
        }
        switch ($Operator) {
            'GreaterEquals' { return ($iActual -ge $iExpected) }
            'GreaterThan'   { return ($iActual -gt $iExpected) }
            'LessEquals'    { return ($iActual -le $iExpected) }
            'LessThan'      { return ($iActual -lt $iExpected) }
        }
    }

    if ($isVersion) {
        try {
            $vActual   = [System.Version]$Actual
            $vExpected = [System.Version]$Expected
            switch ($Operator) {
                'GreaterEquals' { return ($vActual -ge $vExpected) }
                'GreaterThan'   { return ($vActual -gt $vExpected) }
                'LessEquals'    { return ($vActual -le $vExpected) }
                'LessThan'      { return ($vActual -lt $vExpected) }
            }
        } catch {
            # Fall through to integer attempt below for ambiguous cases (e.g. "8246" parses as a version OR an int).
            Write-Log "Compare-DetectionValue: Version parse failed for Actual='$Actual' Expected='$Expected'; trying Int64 path." -Level WARN -Quiet
        }
        $style = [System.Globalization.NumberStyles]::Integer
        $culture = [System.Globalization.CultureInfo]::InvariantCulture
        $iActual = [int64]0
        $iExpected = [int64]0
        if (-not ([int64]::TryParse($Actual, $style, $culture, [ref]$iActual) -and [int64]::TryParse($Expected, $style, $culture, [ref]$iExpected))) {
            Write-Log "Version/Integer parse failed: Actual='$Actual', Expected='$Expected'" -Level WARN -Quiet
            return $false
        }
        switch ($Operator) {
            'GreaterEquals' { return ($iActual -ge $iExpected) }
            'GreaterThan'   { return ($iActual -gt $iExpected) }
            'LessEquals'    { return ($iActual -le $iExpected) }
            'LessThan'      { return ($iActual -lt $iExpected) }
        }
    }

    Write-Log "Unknown operator/PropertyType combo: Operator=$Operator PropertyType=$PropertyType" -Level WARN -Quiet
    return $false
}

# ---------------------------------------------------------------------------
# Private helpers: version text, booleans, empty values
# ---------------------------------------------------------------------------

function ConvertTo-DTCleanFileVersion {
    <#
    .SYNOPSIS
        Turns the FileVersion text of a version resource into text that System.Version accepts.
    .DESCRIPTION
        A version resource holds free text: '1, 0, 0, 1' (commas and spaces), '10.0.1 (WinBuild.160101.0800)'
        (a build suffix) or '4.7.3062.0 built by: NET472REL1'. The leading run of numbers becomes
        '1.0.0.1', '10.0.1' and '4.7.3062.0'. Text that does not start with a number is returned
        without its parenthetical suffix and without spaces.
    .OUTPUTS
        [string] the cleaned version; an empty string for empty input.
    #>
    param([AllowEmptyString()][AllowNull()][string]$Version)
    if ([string]::IsNullOrWhiteSpace($Version)) { return '' }
    $text = $Version.Trim()
    $numbers = [regex]::Match($text, '^(\d+(?:\s*[.,]\s*\d+)*)(?:\s|\(|$)')
    if ($numbers.Success) { return (($numbers.Groups[1].Value -replace '\s*,\s*', '.') -replace '\s+', '') }
    return ($text -replace '\s*\(.*\)\s*$', '' -replace '\s+', '')
}

function ConvertTo-DTBoolean {
    <#
    .SYNOPSIS
        Reads a manifest or clause value as a boolean. 'false', '0' and 'no' (any case) are false;
        'true', '1' and 'yes' are true; a number is false when it is 0. A missing, empty or unknown
        value gives the default.
    #>
    param($Value, [bool]$Default)
    if ($null -eq $Value) { return $Default }
    if ($Value -is [bool]) { return $Value }
    if ($Value -is [string]) {
        switch ($Value.Trim().ToLowerInvariant()) {
            { $_ -in 'true', '1', 'yes' } { return $true }
            { $_ -in 'false', '0', 'no' } { return $false }
            default { return $Default }
        }
    }
    if ($Value -is [byte] -or $Value -is [sbyte] -or $Value -is [int16] -or $Value -is [uint16] -or $Value -is [int] -or $Value -is [uint32] -or $Value -is [int64] -or $Value -is [uint64] -or $Value -is [single] -or $Value -is [double] -or $Value -is [decimal]) { return ([double]$Value -ne 0) }
    return $Default
}

function Test-DTHasValue {
    <#
    .SYNOPSIS
        True when a value is present. The number 0 is a value; $null and an empty string are not.
    #>
    param($Value)
    return ($null -ne $Value -and [string]$Value -ne '')
}

# ---------------------------------------------------------------------------
# Detection tests
# ---------------------------------------------------------------------------

function Get-DTHiveDisplayPrefix {
    <#
    .SYNOPSIS
        Returns the display prefix ('HKLM' or 'HKCU') for a hive name.
    #>
    param(
        [ValidateSet('LocalMachine','CurrentUser')]
        [string]$Hive
    )
    if ($Hive -eq 'CurrentUser') { 'HKCU' } else { 'HKLM' }
}

function ConvertTo-DTHiveName {
    <#
    .SYNOPSIS
        Normalizes hive aliases (HKLM, HKCU, HKEY_LOCAL_MACHINE, and so on) to
        the canonical .NET names ('LocalMachine' or 'CurrentUser').
    .OUTPUTS
        [string] one of 'LocalMachine' or 'CurrentUser'.
    #>
    param([string]$Value)
    if ([string]::IsNullOrWhiteSpace($Value)) { return 'LocalMachine' }
    switch -Regex ($Value.Trim()) {
        '^(HKCU|HKEY_CURRENT_USER|CurrentUser)$' { return 'CurrentUser' }
        '^(HKLM|HKEY_LOCAL_MACHINE|LocalMachine)$' { return 'LocalMachine' }
        default { return 'LocalMachine' }
    }
}

function ConvertTo-DTRegistryRelativePath {
    <#
    .SYNOPSIS
        Strips a hive prefix from a registry path so OpenSubKey can use it
        as a relative path. Handles all common prefix forms:
          HKLM\..., HKCU\...
          HKEY_LOCAL_MACHINE\..., HKEY_CURRENT_USER\...
          HKLM:\..., HKCU:\...                (PowerShell PSDrive form)
          Registry::HKLM\..., Registry::HKEY_CURRENT_USER\...
          Microsoft.PowerShell.Core\Registry::HKLM\...
    .OUTPUTS
        [string] hive-stripped path; empty input returns empty string.
    #>
    param([string]$Path)
    if ([string]::IsNullOrWhiteSpace($Path)) { return '' }
    $p = $Path.Trim()
    # Strip the PowerShell registry provider prefix if present.
    $p = $p -replace '^(Registry::|Microsoft\.PowerShell\.Core\\Registry::)', ''
    # Strip any hive name with a backslash or colon-then-backslash separator, or a path that is only the hive name.
    $p = $p -replace '^(HKLM|HKCU|HKEY_LOCAL_MACHINE|HKEY_CURRENT_USER)(:\\|\\|:|$)', ''
    return $p.TrimStart('\')
}

function Get-DTHiveFromPath {
    <#
    .SYNOPSIS
        Inspects a registry path string and returns the hive it begins
        with ('LocalMachine', 'CurrentUser', or '' when the path has no
        hive prefix). Recognizes all the prefix forms that
        ConvertTo-DTRegistryRelativePath strips.
    .OUTPUTS
        [string] one of 'LocalMachine', 'CurrentUser', or '' (empty).
    #>
    param([string]$Path)
    if ([string]::IsNullOrWhiteSpace($Path)) { return '' }
    $p = $Path.Trim()
    # Drop any provider prefix so we can inspect the hive token directly.
    $p = $p -replace '^(Registry::|Microsoft\.PowerShell\.Core\\Registry::)', ''
    if ($p -match '^(HKCU|HKEY_CURRENT_USER)(:\\|\\|:|$)')  { return 'CurrentUser'  }
    if ($p -match '^(HKLM|HKEY_LOCAL_MACHINE)(:\\|\\|:|$)') { return 'LocalMachine' }
    return ''
}

function Test-RegistryKeyValueDetection {
    <#
    .SYNOPSIS
        Tests a RegistryKeyValue detection rule against the local computer.
    .OUTPUTS
        [hashtable] with keys: Detected, KeyExists, ValueFound, ActualValue, ExpectedValue, Operator, Details
    #>
    param(
        [Parameter(Mandatory)][string]$RegistryKeyRelative,
        [Parameter(Mandatory)][string]$ValueName,
        [string]$ExpectedValue,
        [string]$Operator = 'IsEquals',
        [string]$PropertyType = 'String',
        [bool]$Is64Bit = $true,
        [ValidateSet('LocalMachine','CurrentUser')]
        [string]$Hive = 'LocalMachine'
    )

    $hivePrefix = Get-DTHiveDisplayPrefix -Hive $Hive
    $result = @{
        Type          = 'RegistryKeyValue'
        Target        = "${hivePrefix}\$RegistryKeyRelative"
        Detected      = $false
        KeyExists     = $false
        ValueFound    = $false
        ActualValue   = $null
        ExpectedValue = $ExpectedValue
        Operator      = $Operator
        Hive          = $Hive
        Details       = ''
    }

    try {
        $view = if ($Is64Bit) {
            [Microsoft.Win32.RegistryView]::Registry64
        } else {
            [Microsoft.Win32.RegistryView]::Registry32
        }

        $hiveEnum = if ($Hive -eq 'CurrentUser') {
            [Microsoft.Win32.RegistryHive]::CurrentUser
        } else {
            [Microsoft.Win32.RegistryHive]::LocalMachine
        }

        # Both keys close in finally blocks, so an exception while reading does not leave a handle open.
        $rootKey = [Microsoft.Win32.RegistryKey]::OpenBaseKey($hiveEnum, $view)
        try {
            $subKey = $rootKey.OpenSubKey($RegistryKeyRelative)

            if ($null -eq $subKey) {
                $result.Details = "Key not found: ${hivePrefix}\$RegistryKeyRelative"
                Write-Log "RegistryKeyValue: Key not found - ${hivePrefix}\$RegistryKeyRelative" -Quiet
                return $result
            }

            try {
                $result.KeyExists = $true
                $rawValue = $subKey.GetValue($ValueName, $null)
            } finally {
                $subKey.Close()
            }
        } finally {
            $rootKey.Close()
        }

        if ($null -eq $rawValue) {
            $result.Details = "Value '$ValueName' not found in key"
            Write-Log "RegistryKeyValue: Value '$ValueName' not found" -Quiet
            return $result
        }

        $result.ValueFound = $true
        $result.ActualValue = [string]$rawValue

        $match = Compare-DetectionValue -Actual ([string]$rawValue) -Expected $ExpectedValue -Operator $Operator -PropertyType $PropertyType
        $result.Detected = $match

        if ($match) {
            $result.Details = "MATCH ($Operator): '$($result.ActualValue)' vs '$ExpectedValue'"
        } else {
            $result.Details = "NO MATCH ($Operator): '$($result.ActualValue)' vs '$ExpectedValue'"
        }

        Write-Log "RegistryKeyValue: $($result.Details)" -Quiet
    } catch {
        $result.Details = 'The registry value could not be read. See the log for details.'
        Write-Log "RegistryKeyValue error: $_" -Level ERROR -Quiet
    }

    return $result
}

function Test-RegistryKeyDetection {
    <#
    .SYNOPSIS
        Tests a RegistryKey existence detection rule against the local computer.
    .OUTPUTS
        [hashtable] with keys: Detected, KeyExists, Details
    #>
    param(
        [Parameter(Mandatory)][string]$RegistryKeyRelative,
        [bool]$Is64Bit = $true,
        [ValidateSet('LocalMachine','CurrentUser')]
        [string]$Hive = 'LocalMachine'
    )

    $hivePrefix = Get-DTHiveDisplayPrefix -Hive $Hive
    $result = @{
        Type          = 'RegistryKey'
        Target        = "${hivePrefix}\$RegistryKeyRelative"
        Detected      = $false
        KeyExists     = $false
        ActualValue   = $null
        ExpectedValue = '(key exists)'
        Operator      = 'Existence'
        Hive          = $Hive
        Details       = ''
    }

    try {
        $view = if ($Is64Bit) {
            [Microsoft.Win32.RegistryView]::Registry64
        } else {
            [Microsoft.Win32.RegistryView]::Registry32
        }

        $hiveEnum = if ($Hive -eq 'CurrentUser') {
            [Microsoft.Win32.RegistryHive]::CurrentUser
        } else {
            [Microsoft.Win32.RegistryHive]::LocalMachine
        }

        $rootKey = [Microsoft.Win32.RegistryKey]::OpenBaseKey($hiveEnum, $view)
        try {
            $subKey  = $rootKey.OpenSubKey($RegistryKeyRelative)
            if ($null -ne $subKey) {
                $result.Detected = $true
                $result.KeyExists = $true
                $result.Details = "Key exists: ${hivePrefix}\$RegistryKeyRelative"
                $subKey.Close()
            } else {
                $result.Details = "Key not found: ${hivePrefix}\$RegistryKeyRelative"
            }
        } finally {
            $rootKey.Close()
        }

        Write-Log "RegistryKey: $($result.Details)" -Quiet
    } catch {
        $result.Details = 'The registry key could not be read. See the log for details.'
        Write-Log "RegistryKey error: $_" -Level ERROR -Quiet
    }

    return $result
}

function Test-FileDetection {
    <#
    .SYNOPSIS
        Tests a File detection rule against the local computer.
    .OUTPUTS
        [hashtable] with keys: Detected, FileExists, ActualValue, ExpectedValue, Operator, Details
    #>
    param(
        [Parameter(Mandatory)][string]$FilePath,
        [Parameter(Mandatory)][string]$FileName,
        [string]$PropertyType = 'Existence',
        [string]$ExpectedValue,
        [string]$Operator = 'GreaterEquals',
        [bool]$Is64Bit = $true
    )

    $result = @{
        Type          = 'File'
        Target        = (Join-Path $FilePath $FileName)
        Detected      = $false
        FileExists    = $false
        ActualValue   = $null
        ExpectedValue = if ($PropertyType -eq 'Existence') { '(file exists)' } else { $ExpectedValue }
        Operator      = if ($PropertyType -eq 'Existence') { 'Existence' } else { $Operator }
        Details       = ''
    }

    try {
        $expandedPath = [System.Environment]::ExpandEnvironmentVariables($FilePath)
        # Approximate WOW64 file-system redirection: when Is64Bit=$false on a
        # 64-bit OS, the ConfigMgr agent runs detection in 32-bit mode and
        # %SystemRoot%\System32 transparently redirects to SysWOW64. We're a
        # 64-bit PS host, so simulate the redirection by string-rewriting.
        if (-not $Is64Bit -and [Environment]::Is64BitOperatingSystem) {
            $expandedPath = $expandedPath -ireplace '\\System32(\\|$)', '\SysWOW64$1'
        }
        $fullPath = Join-Path $expandedPath $FileName

        # A folder with the name of the file is not the file.
        if (-not (Test-Path -LiteralPath $fullPath -PathType Leaf)) {
            $result.Details = "File not found: $fullPath"
            Write-Log "File: $($result.Details)" -Quiet
            return $result
        }

        $result.FileExists = $true

        if ($PropertyType -eq 'Existence') {
            $result.Detected = $true
            $result.Details = "File exists: $fullPath"
        } elseif ($PropertyType -eq 'Version') {
            $versionInfo = [System.Diagnostics.FileVersionInfo]::GetVersionInfo($fullPath)
            $fileVersion = $versionInfo.FileVersion

            if ([string]::IsNullOrWhiteSpace($fileVersion)) {
                $result.Details = "File exists but has no version information"
                Write-Log "File: No version info for $fullPath" -Quiet
                return $result
            }

            # Clean version string: '1, 0, 0, 1' and build suffixes become a version that System.Version accepts.
            $fileVersion = ConvertTo-DTCleanFileVersion -Version $fileVersion
            $result.ActualValue = $fileVersion

            $match = Compare-DetectionValue -Actual $fileVersion -Expected $ExpectedValue -Operator $Operator -PropertyType 'Version'
            $result.Detected = $match

            if ($match) {
                $result.Details = "MATCH ($Operator): version '$fileVersion' vs '$ExpectedValue'"
            } else {
                $result.Details = "NO MATCH ($Operator): version '$fileVersion' vs '$ExpectedValue'"
            }
        } else {
            $result.Details = "Unsupported PropertyType: $PropertyType"
        }

        Write-Log "File: $($result.Details)" -Quiet
    } catch {
        $result.Details = 'The file could not be checked. See the log for details.'
        Write-Log "File error: $_" -Level ERROR -Quiet
    }

    return $result
}

function Test-ScriptDetection {
    <#
    .SYNOPSIS
        Tests a Script detection rule by executing a PowerShell scriptblock.
    .DESCRIPTION
        Any non-empty stdout from the script means DETECTED (matches ConfigMgr behavior).
        The script runs in an isolated runspace so 'exit' / 'throw' don't kill
        the host, and a timeout (default 30s) prevents an infinite loop or
        Start-Sleep from freezing the GUI permanently.

        ISOLATION LIMITATION: process-level APIs ([Environment]::Exit,
        [Process]::Kill on the parent PID, kernel32!ExitProcess) cannot be
        contained by an in-process runspace. Detection scripts under test
        are assumed to be packager-authored code, not adversarial input.
        For full isolation against arbitrary scripts, drive a child
        powershell.exe process - that's out of scope for this tool's
        v1.0 use case (test bench for trusted ConfigMgr detection rules).
    .OUTPUTS
        [hashtable] with keys: Detected, ScriptOutput, Details, TimedOut
    #>
    param(
        [Parameter(Mandatory)][string]$ScriptText,
        [string]$ScriptLanguage = 'PowerShell',
        [int]$TimeoutSeconds = 30
    )

    $result = @{
        Type          = 'Script'
        Target        = '(script)'
        Detected      = $false
        ActualValue   = $null
        ExpectedValue = '(non-empty output)'
        Operator      = 'Script'
        ScriptOutput  = $null
        TimedOut      = $false
        Details       = ''
    }

    if ($ScriptLanguage -ne 'PowerShell') {
        $result.Details = "Unsupported script language: $ScriptLanguage (only PowerShell supported)"
        Write-Log "Script: $($result.Details)" -Level WARN -Quiet
        return $result
    }

    $rs = $null
    $ps = $null
    $abandoned = $false
    try {
        $rs = [runspacefactory]::CreateRunspace()
        $rs.ApartmentState = 'STA'
        $rs.Open()
        $ps = [powershell]::Create()
        $ps.Runspace = $rs
        [void]$ps.AddScript($ScriptText)

        $async = $ps.BeginInvoke()
        # The limit is at least one second; the message names the limit that was used.
        $limitSeconds = [Math]::Max(1, $TimeoutSeconds)
        $deadline = [DateTime]::UtcNow.AddSeconds($limitSeconds)
        while (-not $async.IsCompleted -and [DateTime]::UtcNow -lt $deadline) {
            Start-Sleep -Milliseconds 100
        }

        if (-not $async.IsCompleted) {
            # Stop() waits for the script. A script in a blocking .NET call never lets it return. BeginStop() with a short wait
            # returns in every case. A script that does not stop is left behind and its runspace is not disposed here.
            try {
                $stopAsync = $ps.BeginStop($null, $null)
                if (-not $stopAsync.AsyncWaitHandle.WaitOne(2000)) {
                    $abandoned = $true
                    Write-Log 'Test-ScriptDetection: the script did not stop within 2 seconds and was left behind.' -Level WARN -Quiet
                }
            } catch { Write-Log "Test-ScriptDetection: BeginStop on timeout swallowed: $($_.Exception.Message)" -Level WARN -Quiet }
            $result.TimedOut = $true
            $result.Details = "Script timed out after ${limitSeconds}s (no output captured); treated as NOT DETECTED."
            Write-Log "Script: $($result.Details)" -Level WARN -Quiet
            return $result
        }

        $output = $ps.EndInvoke($async)
        $stdout = @($output | ForEach-Object { [string]$_ }) -join "`r`n"
        $stderr = @($ps.Streams.Error | ForEach-Object { [string]$_ }) -join "`r`n"

        $result.ScriptOutput = $stdout
        $result.ActualValue  = $stdout

        if (-not [string]::IsNullOrWhiteSpace($stdout)) {
            $result.Detected = $true
            $preview = $stdout.Substring(0, [Math]::Min(200, $stdout.Length))
            $result.Details = "Script produced output (DETECTED): $preview"
        } else {
            $result.Details = "Script produced no output (NOT DETECTED)"
            if (-not [string]::IsNullOrWhiteSpace($stderr)) {
                $errPreview = $stderr.Substring(0, [Math]::Min(200, $stderr.Length))
                $result.Details += '. The script wrote errors. See the log for details.'; Write-Log "Script error stream: $errPreview" -Level WARN -Quiet
            }
        }

        Write-Log "Script: $($result.Details)" -Quiet
    } catch {
        $result.Details = 'The script could not run. See the log for details.'
        Write-Log "Script error: $_" -Level ERROR -Quiet
    } finally {
        # Dispose failures can't be acted on; log and continue so cleanup races don't leak.
        if (-not $abandoned) {
            if ($ps) { try { $ps.Dispose() } catch { Write-Log "Test-ScriptDetection: ps.Dispose swallowed" -Level WARN -Quiet } }
            if ($rs) { try { $rs.Close(); $rs.Dispose() } catch { Write-Log "Test-ScriptDetection: rs cleanup swallowed" -Level WARN -Quiet } }
        }
    }

    return $result
}

function Test-CompoundDetection {
    <#
    .SYNOPSIS
        Tests a compound detection rule (And/Or) by evaluating each clause.
    .OUTPUTS
        [hashtable] with keys: Detected, Connector, ClauseResults, Details
    #>
    param(
        [Parameter(Mandatory)][string]$Connector,
        [Parameter(Mandatory)][array]$Clauses
    )

    $result = @{
        Type           = 'Compound'
        Target         = "(${Connector}: $($Clauses.Count) clauses)"
        Detected       = $false
        ActualValue    = $null
        ExpectedValue  = "(all $Connector)"
        Operator       = $Connector
        ClauseResults  = @()
        Details        = ''
    }

    $clauseResults = @()

    foreach ($clause in $Clauses) {
        $type = if ($clause.Type) { $clause.Type } else { 'RegistryKeyValue' }

        # A clause that cannot run (an empty key path from a manifest, for example) fails that clause only.
        try {
            $clauseResult = switch ($type) {
                'RegistryKeyValue' {
                    $p = @{
                        RegistryKeyRelative = $clause.RegistryKeyRelative
                        ValueName           = if ($clause.ValueName) { $clause.ValueName } else { 'DisplayVersion' }
                        ExpectedValue       = if (Test-DTHasValue $clause.ExpectedValue) { [string]$clause.ExpectedValue } elseif (Test-DTHasValue $clause.DisplayVersion) { [string]$clause.DisplayVersion } else { '' }
                        Operator            = if ($clause.Operator) { $clause.Operator } else { 'IsEquals' }
                        PropertyType        = if ($clause.PropertyType) { $clause.PropertyType } else { 'String' }
                        Is64Bit             = ConvertTo-DTBoolean -Value $clause.Is64Bit -Default $true
                        Hive                = if ($clause.Hive) { [string]$clause.Hive } else { 'LocalMachine' }
                    }
                    Test-RegistryKeyValueDetection @p
                }
                'RegistryKey' {
                    $p = @{
                        RegistryKeyRelative = $clause.RegistryKeyRelative
                        Is64Bit             = ConvertTo-DTBoolean -Value $clause.Is64Bit -Default $true
                        Hive                = if ($clause.Hive) { [string]$clause.Hive } else { 'LocalMachine' }
                    }
                    Test-RegistryKeyDetection @p
                }
                'File' {
                    $p = @{
                        FilePath      = $clause.FilePath
                        FileName      = $clause.FileName
                        PropertyType  = if ($clause.PropertyType) { $clause.PropertyType } else { 'Existence' }
                        ExpectedValue = $clause.ExpectedValue
                        Operator      = if ($clause.Operator) { $clause.Operator } else { 'GreaterEquals' }
                        Is64Bit       = ConvertTo-DTBoolean -Value $clause.Is64Bit -Default $true
                    }
                    Test-FileDetection @p
                }
                'Script' {
                    Test-ScriptDetection -ScriptText $clause.ScriptText -ScriptLanguage $(if ($clause.ScriptLanguage) { $clause.ScriptLanguage } else { 'PowerShell' })
                }
                default {
                    @{ Detected = $false; Details = "Unknown clause type: $type" }
                }
            }
        } catch {
            $clauseResult = @{ Type = $type; Detected = $false; Details = 'The clause could not be evaluated. See the log for details.' }
            Write-Log "Compound: clause of type $type failed - $($_.Exception.Message)" -Level WARN -Quiet
        }

        $clauseResults += $clauseResult
    }

    $result.ClauseResults = $clauseResults
    $detected = $clauseResults | ForEach-Object { $_.Detected }

    if ($Connector -eq 'And') {
        $result.Detected = ($detected -notcontains $false)
    } elseif ($Connector -eq 'Or') {
        $result.Detected = ($detected -contains $true)
    }

    $passCount = ($detected | Where-Object { $_ -eq $true }).Count
    $result.Details = "${Connector}: $passCount/$($Clauses.Count) clauses passed - $(if ($result.Detected) { 'DETECTED' } else { 'NOT DETECTED' })"
    if ($Connector -ne 'And' -and $Connector -ne 'Or') {
        $result.Details = "Unsupported connector '$Connector' (use And or Or) - NOT DETECTED"
    }
    $result.ActualValue = "$passCount/$($Clauses.Count) passed"

    Write-Log "Compound: $($result.Details)" -Quiet
    return $result
}

# ---------------------------------------------------------------------------
# ARP enumeration
# ---------------------------------------------------------------------------

function Get-InstalledApplications {
    <#
    .SYNOPSIS
        Enumerates installed applications from both ARP registry hives.
    .OUTPUTS
        [array] of [PSCustomObject] with DisplayName, Publisher, DisplayVersion, Architecture, RegistryKey, UninstallString
    #>

    $apps = @()
    # HKLM (machine-wide) and HKCU (per-user) ARP paths.
    # HKCU has only one path - per-user installs aren't architecture-split.
    $arpPaths = @(
        @{ Hive = 'LocalMachine'; Path = 'SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall';            Arch = 'x64'; Scope = 'Machine' }
        @{ Hive = 'LocalMachine'; Path = 'SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall'; Arch = 'x86'; Scope = 'Machine' }
        @{ Hive = 'CurrentUser';  Path = 'SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall';            Arch = 'x64'; Scope = 'User' }
    )

    foreach ($arp in $arpPaths) {
        try {
            $hiveEnum = if ($arp.Hive -eq 'CurrentUser') {
                [Microsoft.Win32.RegistryHive]::CurrentUser
            } else {
                [Microsoft.Win32.RegistryHive]::LocalMachine
            }

            # Every key closes in a finally block, so an exception does not leave a handle open.
            $rootKey = [Microsoft.Win32.RegistryKey]::OpenBaseKey(
                $hiveEnum,
                [Microsoft.Win32.RegistryView]::Registry64
            )
            try {
                $parentKey = $rootKey.OpenSubKey($arp.Path)
                if ($null -eq $parentKey) { continue }

                try {
                    $hivePrefix = Get-DTHiveDisplayPrefix -Hive $arp.Hive

                    foreach ($subKeyName in $parentKey.GetSubKeyNames()) {
                        try {
                            $subKey = $parentKey.OpenSubKey($subKeyName)
                            if ($null -eq $subKey) { continue }

                            try {
                                $displayName = $subKey.GetValue('DisplayName', $null)
                                if ([string]::IsNullOrWhiteSpace($displayName)) { continue }

                                $apps += [PSCustomObject]@{
                                    DisplayName          = [string]$displayName
                                    Publisher            = [string]$subKey.GetValue('Publisher', '')
                                    DisplayVersion       = [string]$subKey.GetValue('DisplayVersion', '')
                                    Architecture         = $arp.Arch
                                    Scope                = $arp.Scope
                                    Hive                 = $arp.Hive
                                    RegistryKey          = "${hivePrefix}\$($arp.Path)\$subKeyName"
                                    RegistryKeyRelative  = "$($arp.Path)\$subKeyName"
                                    UninstallString      = [string]$subKey.GetValue('UninstallString', '')
                                    QuietUninstallString = [string]$subKey.GetValue('QuietUninstallString', '')
                                    InstallLocation      = [string]$subKey.GetValue('InstallLocation', '')
                                    InstallDate          = [string]$subKey.GetValue('InstallDate', '')
                                }
                            } finally {
                                $subKey.Close()
                            }
                        } catch {
                            # Access denied on individual ARP subkeys is normal; skip and continue.
                            Write-Log "Get-InstalledApplications: skipped subkey '$subKeyName' ($($_.Exception.Message))" -Level WARN -Quiet
                        }
                    }
                } finally {
                    $parentKey.Close()
                }
            } finally {
                $rootKey.Close()
            }
        } catch {
            Write-Log "ARP enumeration error ($($arp.Hive) $($arp.Arch)): $_" -Level WARN -Quiet
        }
    }

    Write-Log ("Enumerated {0} installed applications (HKLM + HKCU)" -f $apps.Count) -Quiet
    return ($apps | Sort-Object DisplayName)
}

# ---------------------------------------------------------------------------
# Manifest import
# ---------------------------------------------------------------------------

function Import-DetectionManifest {
    <#
    .SYNOPSIS
        Parses a stage-manifest.json from the Application Packager and returns the Detection block.
    .DESCRIPTION
        Normalizes field names to handle variations between manifest formats.
    .OUTPUTS
        [hashtable] with normalized detection fields.
    #>
    param(
        [Parameter(Mandatory)][string]$Path
    )

    if (-not (Test-Path -LiteralPath $Path)) {
        throw "Manifest file not found: $Path"
    }

    # A stage manifest is a small file. A file above the limit is not read.
    $limitBytes = 5MB
    try {
        $sizeBytes = (Get-Item -LiteralPath $Path -ErrorAction Stop).Length
    } catch {
        throw "Failed to read manifest: $($_.Exception.Message)"
    }
    if ($sizeBytes -gt $limitBytes) {
        throw ("Manifest file is larger than {0} MB and was not read: {1}" -f ($limitBytes / 1MB), $Path)
    }

    # -Encoding UTF8 reads a manifest with non-ASCII text correctly in Windows PowerShell 5.1, which defaults to
    # the ANSI code page. -ErrorAction Stop makes an unreadable file (a folder, a locked file) an error here
    # and not an empty manifest.
    try {
        $text = Get-Content -LiteralPath $Path -Raw -Encoding UTF8 -ErrorAction Stop
    } catch {
        throw "Failed to read manifest: $($_.Exception.Message)"
    }

    try {
        $manifest = $text | ConvertFrom-Json
    } catch {
        throw "Failed to parse manifest JSON: $_"
    }

    $det = $manifest.Detection
    if ($null -eq $det) {
        throw "No 'Detection' block found in manifest"
    }

    # Handle compound detection (array of clauses with connector)
    if ($det.Clauses -and $det.Connector) {
        $normalizedClauses = @()
        foreach ($clause in $det.Clauses) {
            $normalizedClauses += (Resolve-DetectionFields -Det $clause)
        }
        return @{
            Type      = 'Compound'
            Connector = [string]$det.Connector
            Clauses   = $normalizedClauses
        }
    }

    return (Resolve-DetectionFields -Det $det)
}

function Resolve-DetectionFields {
    <#
    .SYNOPSIS
        Normalizes a single detection block's field names.
    #>
    param([Parameter(Mandatory)]$Det)

    $type = if ($Det.Type) { [string]$Det.Type } else { 'RegistryKeyValue' }

    $normalized = @{ Type = $type }

    switch ($type) {
        'RegistryKeyValue' {
            $rawPath = if ($Det.RegistryKeyRelative) { [string]$Det.RegistryKeyRelative } elseif ($Det.KeyPath) { [string]$Det.KeyPath } else { '' }
            $rawHive = if ($Det.Hive) { [string]$Det.Hive } else { '' }
            # If hive missing, infer from the path (covers all prefix forms incl. HKCU:\ and Registry::HKEY_*\).
            if (-not $rawHive) { $rawHive = Get-DTHiveFromPath -Path $rawPath }
            $normalized.RegistryKeyRelative = ConvertTo-DTRegistryRelativePath -Path $rawPath
            $normalized.ValueName           = if ($Det.ValueName) { [string]$Det.ValueName } else { 'DisplayVersion' }
            $normalized.ExpectedValue       = if (Test-DTHasValue $Det.ExpectedValue) { [string]$Det.ExpectedValue } elseif (Test-DTHasValue $Det.DisplayVersion) { [string]$Det.DisplayVersion } else { '' }
            $normalized.Operator            = if ($Det.Operator) { [string]$Det.Operator } else { 'IsEquals' }
            $normalized.PropertyType        = if ($Det.PropertyType) { [string]$Det.PropertyType } else { 'String' }
            $normalized.Is64Bit             = ConvertTo-DTBoolean -Value $Det.Is64Bit -Default $true
            $normalized.Hive                = ConvertTo-DTHiveName -Value $rawHive
        }
        'RegistryKey' {
            $rawPath = if ($Det.RegistryKeyRelative) { [string]$Det.RegistryKeyRelative } elseif ($Det.KeyPath) { [string]$Det.KeyPath } else { '' }
            $rawHive = if ($Det.Hive) { [string]$Det.Hive } else { '' }
            if (-not $rawHive) { $rawHive = Get-DTHiveFromPath -Path $rawPath }
            $normalized.RegistryKeyRelative = ConvertTo-DTRegistryRelativePath -Path $rawPath
            $normalized.Is64Bit             = ConvertTo-DTBoolean -Value $Det.Is64Bit -Default $true
            $normalized.Hive                = ConvertTo-DTHiveName -Value $rawHive
        }
        'File' {
            $normalized.FilePath      = if ($Det.FilePath) { [string]$Det.FilePath } else { '' }
            $normalized.FileName      = if ($Det.FileName) { [string]$Det.FileName } else { '' }
            $normalized.PropertyType  = if ($Det.PropertyType) { [string]$Det.PropertyType } else { 'Existence' }
            $normalized.ExpectedValue = if (Test-DTHasValue $Det.ExpectedValue) { [string]$Det.ExpectedValue } else { '' }
            $normalized.Operator      = if ($Det.Operator) { [string]$Det.Operator } else { 'GreaterEquals' }
            $normalized.Is64Bit       = ConvertTo-DTBoolean -Value $Det.Is64Bit -Default $true
        }
        'Script' {
            $normalized.ScriptText     = if ($Det.ScriptText) { [string]$Det.ScriptText } else { '' }
            $normalized.ScriptLanguage = if ($Det.ScriptLanguage) { [string]$Det.ScriptLanguage } else { 'PowerShell' }
        }
    }

    return $normalized
}

# ---------------------------------------------------------------------------
# Imported script text: review and confirm before a run
# ---------------------------------------------------------------------------

function Get-DTScriptText {
    <#
    .SYNOPSIS
        Returns the script text that a detection clause would run.
    .DESCRIPTION
        A Script clause gives its text. A Compound clause gives the text of each Script clause in it. Any other clause
        gives nothing. An empty text is left out.
    .OUTPUTS
        [string[]]
    #>
    [OutputType([string[]])]
    param([AllowNull()]$Clause)

    $texts = [System.Collections.Generic.List[string]]::new()
    if ($null -ne $Clause) {
        if ([string]$Clause.Type -eq 'Script') {
            if (-not [string]::IsNullOrWhiteSpace([string]$Clause.ScriptText)) { $texts.Add([string]$Clause.ScriptText) }
        } elseif ([string]$Clause.Type -eq 'Compound') {
            foreach ($child in @($Clause.Clauses)) {
                if ($null -ne $child -and [string]$child.Type -eq 'Script' -and -not [string]::IsNullOrWhiteSpace([string]$child.ScriptText)) {
                    $texts.Add([string]$child.ScriptText)
                }
            }
        }
    }
    return $texts.ToArray()
}

function Get-DTScriptHash {
    <#
    .SYNOPSIS
        Returns the SHA-256 of a script text as upper case hex. The text is read as UTF-8. A line end counts as one
        line feed, so a text box that returns CRLF for an imported LF text gives the same hash.
    #>
    [OutputType([string])]
    param([Parameter(Mandatory)][AllowEmptyString()][string]$Text)

    $sha = [System.Security.Cryptography.SHA256]::Create()
    try {
        $bytes = $sha.ComputeHash([System.Text.Encoding]::UTF8.GetBytes($Text.Replace("`r`n", "`n")))
    } finally {
        $sha.Dispose()
    }
    return (($bytes | ForEach-Object { $_.ToString('X2') }) -join '')
}

function Get-DTUnconfirmedImportedScript {
    <#
    .SYNOPSIS
        Returns the imported script texts of a clause that the user has not confirmed yet.
    .DESCRIPTION
        A script text is imported when its hash is in ImportedHash. It is confirmed when its hash is in ConfirmedHash.
        A user who edits the text changes the hash, so an edited text is no longer imported. A text that appears twice
        in the clause is returned once.
    .OUTPUTS
        One object per text, with the properties Hash and Text.
    #>
    param(
        [AllowNull()]$Clause,
        [AllowNull()][string[]]$ImportedHash,
        [AllowNull()][string[]]$ConfirmedHash
    )

    $imported  = @($ImportedHash | Where-Object { $_ })
    $confirmed = @($ConfirmedHash | Where-Object { $_ })
    $seen = @{}
    $pending = [System.Collections.Generic.List[object]]::new()
    foreach ($text in @(Get-DTScriptText -Clause $Clause)) {
        $hash = Get-DTScriptHash -Text $text
        if ($seen.ContainsKey($hash)) { continue }
        $seen[$hash] = $true
        if ($imported -contains $hash -and $confirmed -notcontains $hash) {
            $pending.Add([pscustomobject]@{ Hash = $hash; Text = $text })
        }
    }
    return $pending.ToArray()
}

function Format-DTScriptReviewText {
    <#
    .SYNOPSIS
        Builds the text of the review dialog: the full text of each script, nothing cut off.
    #>
    [OutputType([string])]
    param([Parameter(Mandatory)][AllowEmptyCollection()][string[]]$Text)

    $count = @($Text).Count
    $parts = for ($i = 0; $i -lt $count; $i++) {
        $heading = if ($count -gt 1) { "Script {0} of {1} ({2} characters)" -f ($i + 1), $count, $Text[$i].Length } else { "Script ({0} characters)" -f $Text[$i].Length }
        $heading + "`r`n" + ('-' * 40) + "`r`n" + $Text[$i]
    }
    return (@($parts) -join ("`r`n`r`n"))
}

function Get-DTScriptConfirmMessage {
    <#
    .SYNOPSIS
        Returns the question that the user answers before an imported script runs.
    #>
    [OutputType([string])]
    param()
    return 'Run script from imported manifest? The script runs on this computer with the rights of the signed-in user. Review the full text below first.'
}

function Test-DTClauseNeedsBackground {
    <#
    .SYNOPSIS
        Returns $true when a clause can take long and must run off the window thread.
    .DESCRIPTION
        A Script clause waits for a script. A Compound clause with a Script clause waits for each script in turn.
        A File clause on a UNC path waits for the network. A Compound clause with such a File clause does the same.
    #>
    [OutputType([bool])]
    param([AllowNull()]$Clause)

    if ($null -eq $Clause) { return $false }
    $type = [string]$Clause.Type
    if ($type -eq 'Script') { return $true }
    if ($type -eq 'File') { return ([string]$Clause.FilePath).Trim().StartsWith('\\', [System.StringComparison]::Ordinal) }
    if ($type -eq 'Compound') {
        foreach ($child in @($Clause.Clauses)) {
            if (Test-DTClauseNeedsBackground -Clause $child) { return $true }
        }
    }
    return $false
}

# ---------------------------------------------------------------------------
# Export
# ---------------------------------------------------------------------------

function ConvertTo-DTCsvSafeValue {
    <#
    .SYNOPSIS
        Stops a CSV cell from running as a formula when the file is opened in a spreadsheet.
    .DESCRIPTION
        A cell, or a column name, that starts with = @ (or a tab or a carriage return), or with + or - followed by text that
        is not a number, gets a single quote in front. The cells hold registry data and script output.
        A plain number such as -5 stays as it is.
    #>
    param($Value)
    if ($null -eq $Value -or $Value -is [System.DBNull]) { return '' }
    $text = [string]$Value
    if ($text.Length -eq 0) { return $text }
    $first = $text[0]
    if ($first -eq '=' -or $first -eq '@' -or $first -eq "`t" -or $first -eq "`r") { return "'" + $text }
    if ($first -eq '+' -or $first -eq '-') {
        $number = [double]0
        $isNumber = [double]::TryParse($text, [System.Globalization.NumberStyles]::Float, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$number)
        if (-not $isNumber) { return "'" + $text }
    }
    return $text
}

function Export-DetectionResultsCsv {
    <#
    .SYNOPSIS
        Exports a DataTable of test results to CSV. A cell that a spreadsheet would run as a formula
        gets a single quote in front (see ConvertTo-DTCsvSafeValue).
    #>
    param(
        [Parameter(Mandatory)][System.Data.DataTable]$DataTable,
        [Parameter(Mandatory)][string]$OutputPath
    )

    $parentDir = Split-Path -Path $OutputPath -Parent
    if ($parentDir -and -not (Test-Path -LiteralPath $parentDir)) {
        New-Item -ItemType Directory -Path $parentDir -Force -ErrorAction Stop | Out-Null
    }

    # Two column names can be the same after the quote prefix (=Time and '=Time). The second column gets
    # a number after its name, so that no column overwrites the value of another column.
    $reserved = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($col in $DataTable.Columns) { [void]$reserved.Add((ConvertTo-DTCsvSafeValue -Value $col.ColumnName)) }
    $used = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    $keys = @{}
    foreach ($col in $DataTable.Columns) {
        $key = ConvertTo-DTCsvSafeValue -Value $col.ColumnName
        if ($used.Contains($key)) {
            $number = 2
            while ($used.Contains("$key ($number)") -or $reserved.Contains("$key ($number)")) { $number++ }
            $key = "$key ($number)"
        }
        [void]$used.Add($key)
        $keys[$col.ColumnName] = $key
    }

    $rows = @()
    foreach ($row in $DataTable.Rows) {
        $obj = [ordered]@{}
        foreach ($col in $DataTable.Columns) {
            $obj[$keys[$col.ColumnName]] = ConvertTo-DTCsvSafeValue -Value $row[$col.ColumnName]
        }
        $rows += [PSCustomObject]$obj
    }

    $rows | Export-Csv -LiteralPath $OutputPath -NoTypeInformation -Encoding UTF8 -ErrorAction Stop
    Write-Log "Exported CSV to $OutputPath"
}

function Export-DetectionResultsHtml {
    <#
    .SYNOPSIS
        Exports a DataTable of test results to a self-contained HTML report.
    #>
    param(
        [Parameter(Mandatory)][System.Data.DataTable]$DataTable,
        [Parameter(Mandatory)][string]$OutputPath,
        [string]$ReportTitle = 'Detection Test Results'
    )

    $parentDir = Split-Path -Path $OutputPath -Parent
    if ($parentDir -and -not (Test-Path -LiteralPath $parentDir)) {
        New-Item -ItemType Directory -Path $parentDir -Force -ErrorAction Stop | Out-Null
    }

    # Status is conveyed by glyph shape, not by color.
    $css = @(
        '<style>',
        'body { font-family: "Segoe UI", Arial, sans-serif; margin: 20px; background: #fafafa; color: #1e1e1e; }',
        'h1 { color: #0078D4; margin-bottom: 4px; }',
        '.summary { color: #666; margin-bottom: 12px; font-size: 0.9em; }',
        'table { border-collapse: collapse; width: 100%; margin-top: 12px; }',
        'th { background: #0078D4; color: #fff; padding: 8px 12px; text-align: left; }',
        'td { padding: 6px 12px; border-bottom: 1px solid #e0e0e0; }',
        'tr:nth-child(even) { background: #f5f5f5; }',
        '.result-pass { font-weight: bold; }',
        '.result-fail { font-weight: bold; }',
        '.glyph { font-family: "Segoe UI Symbol", "Segoe UI", sans-serif; margin-right: 4px; }',
        '</style>'
    ) -join "`r`n"

    # HTML-encode every interpolated value so registry paths / script output
    # containing <, >, &, " can't corrupt the report or execute.
    function ConvertTo-HtmlSafe {
        param([AllowEmptyString()][string]$s)
        if ($null -eq $s) { return '' }
        return [System.Net.WebUtility]::HtmlEncode($s)
    }

    $headerRow = ($DataTable.Columns | ForEach-Object { "<th>$(ConvertTo-HtmlSafe $_.ColumnName)</th>" }) -join ''
    $bodyRows = foreach ($row in $DataTable.Rows) {
        $cells = foreach ($col in $DataTable.Columns) {
            $val = [string]$row[$col.ColumnName]
            $safe = ConvertTo-HtmlSafe $val
            if ($col.ColumnName -eq 'Result') {
                $glyph = if ($val -in @('Pass','Detected')) { '&#x2713;' } else { '&#x2717;' }
                $cssClass = if ($val -in @('Pass','Detected')) { 'result-pass' } else { 'result-fail' }
                "<td class='$cssClass'><span class='glyph'>$glyph</span>$safe</td>"
            } else {
                "<td>$safe</td>"
            }
        }
        "<tr>$($cells -join '')</tr>"
    }

    $titleSafe = ConvertTo-HtmlSafe $ReportTitle
    $html = @(
        '<!DOCTYPE html>',
        ('<html><head><meta charset="utf-8"><title>' + $titleSafe + '</title>'),
        $css,
        '</head><body>',
        "<h1>$titleSafe</h1>",
        "<div class='summary'>Generated: $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss') | Tests: $($DataTable.Rows.Count)</div>",
        "<table><thead><tr>$headerRow</tr></thead>",
        "<tbody>$($bodyRows -join "`r`n")</tbody></table>",
        '</body></html>'
    ) -join "`r`n"

    Set-Content -LiteralPath $OutputPath -Value $html -Encoding UTF8 -ErrorAction Stop
    Write-Log "Exported HTML to $OutputPath"
}
