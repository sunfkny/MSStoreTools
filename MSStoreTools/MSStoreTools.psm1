function Get-MSStoreMarket {
    $region = Get-ItemPropertyValue 'HKCU:\Control Panel\International\Geo' -Name Name -ErrorAction SilentlyContinue
    if ($region -match '^[A-Za-z]{2}$') { return $region }
    [Globalization.RegionInfo]::CurrentRegion.TwoLetterISORegionName
}

function Get-MSStoreOSVersion {
    $version = [Environment]::OSVersion.Version
    $revision = Get-ItemPropertyValue 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion' -Name UBR
    "$($version.ToString(3)).$revision"
}

. "$PSScriptRoot/Public/Get-MSStoreVersion.ps1"
. "$PSScriptRoot/Public/Get-MSStoreDownloadLink.ps1"
. "$PSScriptRoot/Public/Save-MSStorePackage.ps1"
