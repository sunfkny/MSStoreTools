[CmdletBinding()]
param([string]$DestinationPath = "$PSScriptRoot/dist")

$ErrorActionPreference = 'Stop'
$module = Join-Path $PSScriptRoot 'MSStoreTools'
$manifest = Test-ModuleManifest "$module/MSStoreTools.psd1"
$destination = New-Item -ItemType Directory -Path $DestinationPath -Force
Compress-PSResource -Path $module -DestinationPath $destination.FullName
Get-Item -LiteralPath (Join-Path $destination.FullName "MSStoreTools.$($manifest.Version).nupkg")
