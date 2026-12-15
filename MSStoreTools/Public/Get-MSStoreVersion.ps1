function Get-MSStoreVersion {
    <#
    .SYNOPSIS
        List Microsoft Store packages or check installed apps for updates.
    .DESCRIPTION
        UpdateOnly implies LatestOnly unless explicitly disabled. LatestOnly defaults
        to the Fulfill action unless Action, SkuType or SkuId is specified.
    .EXAMPLE
        Get-AppxPackage OpenAI.Codex | Get-MSStoreVersion -UpdateOnly
    .EXAMPLE
        Get-MSStoreVersion -ProductId 9PLM9XGG6VKS -Architecture X64 -SkuType full
    #>
    [CmdletBinding(DefaultParameterSetName = 'Name')]
    param(
        [Parameter(Mandatory, ParameterSetName = 'Name', Position = 0)]
        [string]$Name,

        [Parameter(Mandatory, ParameterSetName = 'Family', ValueFromPipelineByPropertyName)]
        [string]$PackageFamilyName,

        [Parameter(Mandatory, ParameterSetName = 'Product')]
        [string]$ProductId,

        [Parameter(ValueFromPipelineByPropertyName)]
        [ValidateSet('X86', 'X64', 'Arm', 'Arm64', 'Neutral')]
        [string]$Architecture,

        [ValidatePattern('^[A-Za-z]{2}$')]
        [string]$Market = (Get-MSStoreMarket),

        [Alias('Language', 'Languages')]
        [ValidatePattern('^[A-Za-z0-9-]+$')]
        [string]$Locale = (Get-UICulture).Name,

        [string]$SkuId,
        [string]$SkuType,
        [ValidateNotNullOrEmpty()]
        [string]$Action,
        [switch]$LatestOnly,
        [switch]$UpdateOnly
    )

    begin {
        if ($UpdateOnly -and !$PSBoundParameters.ContainsKey('LatestOnly')) {
            $LatestOnly = $true
        }
        if ($LatestOnly -and !$Action -and !$SkuId -and !$SkuType) {
            $Action = 'Fulfill'
        }

        $architectureNames = @{
            x86 = 'X86'
            x64 = 'X64'
            arm = 'Arm'
            arm64 = 'Arm64'
            neutral = 'Neutral'
            x86onarm64 = 'X86OnArm64'
        }
        $baseUri = 'https://displaycatalog.mp.microsoft.com/v7.0/products'
        $query = "market=$Market&languages=$Locale"
    }

    process {
        $installedByFamily = @{}
        $family = $PackageFamilyName
        if ($UpdateOnly -and $family -and $_.PackageFamilyName -eq $family -and $_.Version -and $_.Architecture) {
            $installedByFamily[$family] = $_
        }
        $id = $ProductId
        if ($PSCmdlet.ParameterSetName -eq 'Name') {
            $apps = @(Get-AppxPackage -Name $Name | Where-Object Name -eq $Name)
            if ($apps.Count -ne 1) {
                Write-Error "Expected one installed package named '$Name'. Found $($apps.Count)."
                return
            }
            $family = $apps[0].PackageFamilyName
            $installedByFamily[$family] = $apps[0]
        }

        if ($family) {
            $value = [uri]::EscapeDataString($family)
            $lookup = Invoke-RestMethod "$baseUri/lookup?alternateId=PackageFamilyName&value=$value&$query" -ErrorAction Stop
            if ($lookup.BigIds.Count -ne 1) {
                Write-Error "Expected one Store product for '$family'. Found IDs: $($lookup.BigIds -join ', ')."
                return
            }
            $id = $lookup.BigIds[0]
        }

        $catalog = Invoke-RestMethod "${baseUri}?bigIds=$([uri]::EscapeDataString($id))&$query" -ErrorAction Stop

        $rows = foreach ($entry in $catalog.Products.DisplaySkuAvailabilities) {
            $sku = $entry.Sku
            if ($SkuId -and $sku.SkuId -ne $SkuId) { continue }
            if ($SkuType -and $sku.SkuType -ne $SkuType) { continue }
            if ($Action -and $entry.Availabilities.Actions -notcontains $Action) { continue }

            foreach ($pkg in $sku.Properties.Packages) {
                $pfn = $pkg.PackageFamilyName
                if ($family -and $pfn -ne $family) { continue }
                if ($Architecture -and $pkg.Architectures -notcontains $Architecture) { continue }

                if ($UpdateOnly) {
                    if (!$installedByFamily.ContainsKey($pfn)) {
                        $installedByFamily[$pfn] = Get-AppxPackage -Name ($pfn -split '_')[0] |
                            Where-Object PackageFamilyName -eq $pfn |
                            Select-Object -First 1
                    }
                    $installed = $installedByFamily[$pfn]
                    if (!$installed) { continue }
                    if ($pkg.Architectures -notcontains $installed.Architecture.ToString() -and
                        $pkg.Architectures -notcontains 'neutral') { continue }

                }

                $v = [uint64]$pkg.Version
                $version = [version]::new(
                    ($v -shr 48) -band 0xffff,
                    ($v -shr 32) -band 0xffff,
                    ($v -shr 16) -band 0xffff,
                    $v -band 0xffff
                )
                if ($UpdateOnly -and $version -le [version]$installed.Version) { continue }

                $row = [pscustomobject]@{
                    PSTypeName = 'MSStore.Package'
                    PackageFullName = $pkg.PackageFullName
                    Name = ($pfn -split '_')[0]
                    Version = $version
                    Architecture = ($pkg.Architectures | ForEach-Object { if ($architectureNames[$_]) { $architectureNames[$_] } else { $_ } }) -join ', '
                    SkuId = $sku.SkuId
                    SkuType = $sku.SkuType
                    ProductId = $sku.ProductId
                Market = $Market
                Locale = $Locale
                    PackageFamilyName = $pfn
                    Raw = [pscustomobject]@{
                        Sku = $sku
                        Availabilities = $entry.Availabilities
                        Package = $pkg
                    }
                }
                $display = [System.Management.Automation.PSPropertySet]::new(
                    'DefaultDisplayPropertySet',
                    [string[]]($row.PSObject.Properties.Name -ne 'Raw')
                )
                $row | Add-Member -MemberType MemberSet -Name PSStandardMembers -Value $display -PassThru
            }
        }

        if ($LatestOnly) {
            $rows = foreach ($group in ($rows | Group-Object SkuId, PackageFamilyName, Architecture)) {
                $latest = ($group.Group | Sort-Object Version -Descending)[0].Version
                $group.Group | Where-Object Version -eq $latest
            }
        }
        if ($UpdateOnly -and !$SkuId -and !$SkuType) {
            # A shared payload can be listed under both full and trial licenses.
            $fullPackages = [System.Collections.Generic.HashSet[string]]::new()
            foreach ($row in $rows) {
                $pkg = $row.Raw.Package
                if ($row.SkuType -eq 'full' -and $pkg.PackageFullName -and $pkg.Hash) {
                    [void]$fullPackages.Add("$($pkg.PackageFullName)|$($pkg.HashAlgorithm)|$($pkg.Hash)")
                }
            }
            foreach ($row in $rows) {
                $pkg = $row.Raw.Package
                if ($row.SkuType -eq 'trial' -and $fullPackages.Contains("$($pkg.PackageFullName)|$($pkg.HashAlgorithm)|$($pkg.Hash)")) {
                    continue
                }
                $row
            }
        } else {
            $rows
        }
    }
}
