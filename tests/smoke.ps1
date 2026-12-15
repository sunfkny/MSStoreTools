[CmdletBinding()]
param([switch]$Installed, [switch]$Online)

$ErrorActionPreference = 'Stop'
$manifest = "$PSScriptRoot/../MSStoreTools/MSStoreTools.psd1"
$info = Test-ModuleManifest $manifest
$module = if ($Installed) {
    Import-Module MSStoreTools -RequiredVersion $info.Version -Force -PassThru
} else {
    Import-Module $manifest -Force -PassThru
}

$expected = 'Get-MSStoreDownloadLink', 'Get-MSStoreVersion', 'Save-MSStorePackage'
if (Compare-Object $expected @($module.ExportedFunctions.Keys)) { throw 'Unexpected exports' }
foreach ($name in 'GetCookie', 'SyncUpdates', 'GetExtendedUpdateInfo2') {
    [void][xml](Get-Content "$($module.ModuleBase)/Xml/$name.xml" -Raw)
}

$dir = Join-Path ([IO.Path]::GetTempPath()) ([guid]::NewGuid().ToString('N'))
try {
    & $module {
        param($dir)
        function Invoke-RestMethod {
            param($Uri, $OutFile)
            [IO.File]::WriteAllBytes($OutFile, [byte[]](1, 2, 3))
        }
        $item = [pscustomobject]@{
            Url = 'https://example.invalid/test'
            FileName = 'fixture.msix'
            HashAlgorithm = 'SHA256'
            Hash = [Convert]::ToBase64String([Security.Cryptography.SHA256]::HashData([byte[]](1, 2, 3)))
            Size = 3
        }
        function New-Object {
            param($ComObject)
            if ($ComObject -ne 'Shell.Application') { throw 'Unexpected COM object' }
            $shell = [pscustomobject]@{ Downloads = $dir }
            $shell | Add-Member ScriptMethod NameSpace {
                param($folder)
                if ($folder -ne 'shell:Downloads') { throw 'Unexpected shell folder' }
                @{ Self = @{ Path = $this.Downloads } }
            } -PassThru
        }
        $file = $item | Save-MSStorePackage
        if ($file.DirectoryName -ne $dir) { throw 'Redirected download directory ignored' }
        if ($file.Length -ne 3) { throw 'Invalid download length' }
        $item.Hash = [Convert]::ToBase64String([byte[]]::new(32))
        try {
            $item | Save-MSStorePackage -Path $dir -Force
            throw 'Corrupt download accepted'
        } catch {
            if ($_.Exception.Message -notlike 'SHA256 mismatch*') { throw }
        }
        if (!(Test-Path $file.FullName) -or @(Get-ChildItem $dir).Count -ne 1) {
            throw 'Failed download did not preserve the existing file'
        }
    } $dir
} finally {
    if (Test-Path -LiteralPath $dir) {
        Remove-Item -LiteralPath "$dir/fixture.msix" -ErrorAction SilentlyContinue
        [IO.Directory]::Delete($dir)
    }
}

if ($Online) {
    $results = @(MSStoreTools\Get-MSStoreVersion -ProductId 9PLM9XGG6VKS -Architecture X64 -SkuType full -LatestOnly |
        MSStoreTools\Get-MSStoreDownloadLink)
    if (!$results.Count) { throw 'No download links' }
    foreach ($link in $results) {
        if (!$link.Url -or !$link.Raw.WindowsUpdate.UpdateID -or $link.PackageFullName -ne $link.Raw.Package.PackageFullName) {
            throw 'Incomplete link metadata'
        }
    }
}
"Passed: $($module.Path)"
