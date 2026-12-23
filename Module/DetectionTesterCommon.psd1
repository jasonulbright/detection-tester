@{
    RootModule        = 'DetectionTesterCommon.psm1'
    ModuleVersion     = '2026.12.19.0036'
    GUID              = 'a1b2c3d4-5678-9abc-def0-112233445566'
    Author            = 'Jason Ulbright'
    Description       = 'Shared module for Detection Method Testing Tool: detection tests, ARP enumeration, manifest import, export.'
    PowerShellVersion = '5.1'

    FunctionsToExport = @(
        # Logging comes from the vendored SuiteCommon module
        # (Lib\SuiteCommon), imported globally by the root module.

        # Detection tests
        'Test-RegistryKeyValueDetection'
        'Test-RegistryKeyDetection'
        'Test-FileDetection'
        'Test-ScriptDetection'
        'Test-CompoundDetection'

        # ARP enumeration
        'Get-InstalledApplications'

        # Manifest import
        'Import-DetectionManifest'

        # Imported script text
        'Get-DTScriptText'
        'Get-DTScriptHash'
        'Get-DTUnconfirmedImportedScript'
        'Format-DTScriptReviewText'
        'Get-DTScriptConfirmMessage'
        'Test-DTClauseNeedsBackground'

        # Export
        'Export-DetectionResultsCsv'
        'Export-DetectionResultsHtml'
    )

    CmdletsToExport   = @()
    VariablesToExport  = @()
    AliasesToExport    = @()
}
