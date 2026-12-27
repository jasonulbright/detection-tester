#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.1.0' }
# Tooltip guard. It parses the XAML files and the XAML here-strings of the app. It creates no WPF control and opens no window.
#
# Rules:
#   1. Every control in the audited list has a ToolTip.
#   2. The ToolTip text is ASCII, is not longer than 160 characters and ends in a period.
#
# The list holds the controls that Q-103 gave a tooltip. A new input control, check box, radio button, combo box or
# action button belongs in the list when it needs one. Controls that are skipped on purpose: OK and Cancel buttons,
# read-only text boxes, data grid columns and items inside a template.

BeforeDiscovery {
    . "$PSScriptRoot\SourceFiles.ps1"
    $script:TtAudited = @(
        'cboType', 'rkvHiveHKLM', 'rkvHiveHKCU', 'rkvView64', 'rkvView32', 'rkvKeyPath', 'rkvValueName', 'rkvOperator', 'rkvExpected',
        'rkHiveHKLM', 'rkHiveHKCU', 'rkView64', 'rkView32', 'rkKeyPath',
        'fileFileName', 'filePropType', 'fileOperator', 'scriptText',
        'cboScope', 'dgApps'
    )
    $script:TtCases = @($script:TtAudited | ForEach-Object { @{ Name = $_ } })
}

BeforeAll {
    . "$PSScriptRoot\SourceFiles.ps1"
    $script:TtRepoRoot = Split-Path -Parent $PSScriptRoot
    $script:TtNamespace = 'http://schemas.microsoft.com/winfx/2006/xaml/presentation'
    $script:TtKeyNamespace = 'http://schemas.microsoft.com/winfx/2006/xaml'
    $script:TtExcluded = '^(\.claude|\.git|Tests|tools|Logs|Lib)([\\/]|$)'

    function Get-TtRelativePath {
        param([string]$FullName)
        return $FullName.Substring($script:TtRepoRoot.Length).TrimStart('\', '/')
    }

    # The XAML here-strings of a script.
    function Get-TtHereString {
        param([string]$Text)
        $tokens = $null; $errors = $null
        $ast = [System.Management.Automation.Language.Parser]::ParseInput($Text, [ref]$tokens, [ref]$errors)
        $nodes = $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.StringConstantExpressionAst] -and $n.StringConstantType -in 'SingleQuotedHereString', 'DoubleQuotedHereString' }, $true)
        foreach ($n in @($nodes)) {
            if ($n.Value -notmatch ('^\s*<[^>]*xmlns="' + [regex]::Escape($script:TtNamespace) + '"')) { continue }
            $n.Value
        }
    }

    # Every XAML document of the app: the XAML files and the XAML here-strings of the scripts.
    function Get-TtDocument {
        $docs = @()
        $files = @(Get-ChildItem -LiteralPath $script:TtRepoRoot -File -Recurse | Select-SourceFile -Root $script:TtRepoRoot | Where-Object { (Get-TtRelativePath $_.FullName) -notmatch $script:TtExcluded })
        foreach ($f in @($files | Where-Object { $_.Extension -eq '.xaml' })) {
            $docs += @{ Source = (Get-TtRelativePath $f.FullName); Text = (Get-Content -LiteralPath $f.FullName -Raw) }
        }
        foreach ($f in @($files | Where-Object { $_.Extension -in '.ps1', '.psm1' -and $_.Name -notlike '*.Tests.ps1' })) {
            $i = 0
            foreach ($h in @(Get-TtHereString -Text (Get-Content -LiteralPath $f.FullName -Raw))) {
                $i++
                $docs += @{ Source = ('{0} here-string {1}' -f (Get-TtRelativePath $f.FullName), $i); Text = $h }
            }
        }
        return $docs
    }

    # The elements of every document, by x:Name.
    $script:TtElement = @{}
    foreach ($d in @(Get-TtDocument)) {
        [xml]$x = $d.Text
        foreach ($el in @($x.SelectNodes('//*'))) {
            $n = $el.GetAttribute('Name', $script:TtKeyNamespace)
            if (-not $n) { $n = $el.GetAttribute('Name') }
            if ($n) { $script:TtElement[$n] = $el }
        }
    }
}

Describe 'Tooltips of the audited controls' {
    It 'finds the control <Name>' -ForEach $script:TtCases {
        $script:TtElement.ContainsKey($Name) | Should -BeTrue -Because "$Name is in the audited list"
    }

    It 'gives <Name> a tooltip' -ForEach $script:TtCases {
        $tip = $script:TtElement[$Name].GetAttribute('ToolTip')
        $tip | Should -Not -BeNullOrEmpty -Because "$Name needs a ToolTip"
    }

    It 'writes the tooltip of <Name> in ASCII, in one sentence that ends in a period' -ForEach $script:TtCases {
        $tip = $script:TtElement[$Name].GetAttribute('ToolTip')
        $tip | Should -Match '^[\x20-\x7e]+$' -Because "$Name tooltip is ASCII"
        $tip | Should -Match '\.$' -Because "$Name tooltip ends in a period"
        $tip | Should -Not -Match '\.\s+\S' -Because "$Name tooltip is one sentence"
        $tip.Length | Should -BeLessOrEqual 160 -Because "$Name tooltip is short"
    }
}

Describe 'Tooltips of the controls that the script builds in code and of the dialog XAML' {
    BeforeAll {
        $script:CtRoot = Split-Path -Parent $PSScriptRoot
        $path = (Get-ChildItem -LiteralPath $script:CtRoot -Filter 'start-*.ps1' | Select-Object -First 1).FullName
        $ast = [System.Management.Automation.Language.Parser]::ParseFile($path, [ref]$null, [ref]$null)
        $types = 'Button|TextBox|PasswordBox|CheckBox|RadioButton|ComboBox|ListBox|MenuItem|DatePicker|Slider|ToggleButton|ToggleSwitch|NumericUpDown|DateTimePicker'
        # A control with one of these labels needs no tooltip.
        $exempt = 'Close', 'Cancel', 'OK', 'Continue'
        # Navigation and data lists, and boxes that only show a message.
        $exemptNames = 'lstNav', 'lstGroups', 'txtMsg'
        $assignments = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.AssignmentStatementAst] }, $true))
        $script:CtCode = @(foreach ($a in $assignments) {
                if ($a.Right.Extent.Text.Trim() -notmatch "^(New-Object\s+(System\.Windows\.Controls|MahApps\.Metro\.Controls)\.($types)\b|\[(System\.)?Windows\.Controls\.($types)\]::new\()") { continue }
                $var = $a.Left.Extent.Text
                $scope = $a.Parent
                while ($scope.Parent -and $scope -isnot [System.Management.Automation.Language.FunctionDefinitionAst]) { $scope = $scope.Parent }
                $inScope = @($scope.FindAll({ param($n) $n -is [System.Management.Automation.Language.AssignmentStatementAst] }, $true))
                $tips = @($inScope | Where-Object { $_.Left.Extent.Text -eq "$var.ToolTip" } | ForEach-Object { $_.Right.Extent.Text.Trim() })
                $labels = @($inScope | Where-Object { $_.Left.Extent.Text -in "$var.Content", "$var.Header" } | ForEach-Object { $_.Right.Extent.Text.Trim().Trim("'") })
                [pscustomobject]@{ Name = $var; Line = $a.Extent.StartLineNumber; Tips = $tips; Exempt = [bool](@($labels | Where-Object { $_ -in $exempt }).Count) }
            })
        $script:CtDocuments = 0
        $script:CtXaml = @(foreach ($n in $ast.FindAll({ param($x) $x -is [System.Management.Automation.Language.StringConstantExpressionAst] -or $x -is [System.Management.Automation.Language.ExpandableStringExpressionAst] }, $true)) {
                if ($n.Value -notmatch '^\s*<[^>]*xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"') { continue }
                [xml]$x = $n.Value.Replace('<!--SHARED_STYLES-->', '')
                $script:CtDocuments++
                foreach ($el in @($x.SelectNodes('//*'))) {
                    if ($el.LocalName -notmatch "^($types)$") { continue }
                    $inTemplate = $false
                    for ($p = $el.ParentNode; $p; $p = $p.ParentNode) { if ($p.LocalName -in 'ControlTemplate', 'Style') { $inTemplate = $true } }
                    $label = $el.GetAttribute('Content')
                    $name = $el.GetAttribute('Name', 'http://schemas.microsoft.com/winfx/2006/xaml')
                    if ($inTemplate -or $label -in $exempt -or $name -in $exemptNames) { continue }
                    [pscustomobject]@{ Element = $el.LocalName; Name = $name; Label = $label; Line = $n.Extent.StartLineNumber; ToolTip = $el.GetAttribute('ToolTip') }
                }
            })
    }

    It 'gives every control that the script builds in code a tooltip' {
        @($script:CtCode | Where-Object { -not $_.Exempt -and $_.Tips.Count -eq 0 } | ForEach-Object { '{0} (line {1})' -f $_.Name, $_.Line }) | Should -BeNullOrEmpty
    }

    It 'gives every control of the dialog XAML a tooltip' {
        $script:CtDocuments | Should -BeGreaterThan 0 -Because 'the scan must find the dialog XAML'
        @($script:CtXaml | Where-Object { -not $_.ToolTip } | ForEach-Object { '{0} {1} {2} (here-string at line {3})' -f $_.Element, $_.Name, $_.Label, $_.Line }) | Should -BeNullOrEmpty
    }

    It 'writes ConfigMgr in tooltips, never MECM or MCM, in ASCII' {
        $all = @($script:CtCode | ForEach-Object { $_.Tips }) + @($script:CtXaml | ForEach-Object { $_.ToolTip })
        @($all | Where-Object { $_ -cmatch '\b(MECM|MCM)\b' -or $_ -match '[^\x09\x0A\x0D\x20-\x7E]' }) | Should -BeNullOrEmpty
    }
}
