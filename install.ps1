#requires -Version 7.2
[CmdletBinding()]
param([switch]$Force)

$ErrorActionPreference = 'Stop'
$package = & "$PSScriptRoot/build.ps1"
$manifest = Import-PowerShellDataFile "$PSScriptRoot/MSStoreTools/MSStoreTools.psd1"
$repository = "MSStoreTools-$([guid]::NewGuid().ToString('N'))"
Register-PSRepository -Name $repository -SourceLocation $package.DirectoryName -InstallationPolicy Trusted
try {
    Install-Module -Name MSStoreTools -RequiredVersion $manifest.ModuleVersion -Repository $repository -Scope CurrentUser -AllowClobber -Force:$Force
} finally {
    Unregister-PSRepository -Name $repository
}
Import-Module MSStoreTools -RequiredVersion $manifest.ModuleVersion -Force -Global -PassThru
