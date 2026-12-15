@{
    RootModule = 'MSStoreTools.psm1'
    ModuleVersion = '0.1.0'
    GUID = '23368585-73f2-47c9-a537-053d3c3364d7'
    Author = 'MSStoreTools contributors'
    Description = 'Query Microsoft Store package versions, resolve download links and verify downloads on Windows.'
    PowerShellVersion = '7.2'
    CompatiblePSEditions = @('Core')
    FunctionsToExport = @('Get-MSStoreVersion', 'Get-MSStoreDownloadLink', 'Save-MSStorePackage')
    CmdletsToExport = @()
    VariablesToExport = @()
    AliasesToExport = @()
    PrivateData = @{
        PSData = @{
            Tags = @('Windows', 'MicrosoftStore', 'MSIX', 'Appx')
        }
    }
}
