function Get-MSStoreDownloadLink {
    <#
    .SYNOPSIS
        Retrieves direct download links for Microsoft Store apps.

    .DESCRIPTION
        This script queries Microsoft's ClientWebService and DisplayCatalog APIs
        to generate direct download URLs for .appx, .msix, .appxbundle, and
        .msixbundle files without relying on third-party services like store.rg-adguard.net.
        Largely sourced from https://github.com/MattiasC85/Scripts/blob/master/OSD

    .PARAMETER Package
        A Get-MSStoreVersion result identifying a specific package.

    .PARAMETER PackageFullName
        Exact package identity including version, architecture and publisher ID.

    .PARAMETER WuCategoryId
        Optional Windows Update category for a known package identity.

    .EXAMPLE
        Get-MSStoreVersion OpenAI.Codex -SkuType full -UpdateOnly | Get-MSStoreDownloadLink

    .PARAMETER ProductId
        The Product ID of the Microsoft Store app. This is the alphanumeric string
        at the end of the store URL (e.g., 9WZDNCRFHVN5 for Windows Calculator).

    .PARAMETER Name
        Exact package name installed for the current user.

    .PARAMETER PackageFamilyName
        Package family name to look up in the Microsoft Store catalog.

    .PARAMETER Architecture
        The architecture of the packages to filter by. Valid values are X86, X64, Arm, Arm64, Neutral.
        Defaults to the piped Appx package architecture, or all architectures when omitted.

    .PARAMETER Market
        Two-letter market code. Defaults to the Windows home region.

    .PARAMETER Locale
        The locale to use in device attributes (e.g., en-US). Defaults to the Windows display language.

    .PARAMETER OSSkuId
        The OS SKU ID to use in device attributes. Defaults to the installed Windows SKU.

    .PARAMETER OSVersion
        The Windows OS version string to use in device attributes. Defaults to the Windows build including its update revision.

    .EXAMPLE
        Get-MSStoreDownloadLink -ProductId 9WZDNCRFHVN5 -Architecture X64

    .EXAMPLE
        Get-MSStoreDownloadLink -ProductId 9pkl3h9lwmb7
    .EXAMPLE
        Get-MSStoreDownloadLink -Name OpenAI.Codex

    .EXAMPLE
        Get-AppxPackage -Name OpenAI.Codex | Get-MSStoreDownloadLink -Architecture X64
    #>
    [CmdletBinding(DefaultParameterSetName = 'ProductId')]
    param(
        [Parameter(Mandatory, ParameterSetName = 'Package', ValueFromPipeline)]
        [PSTypeName('MSStore.Package')]
        [psobject]$Package,

        [Parameter(ParameterSetName = 'Identity')]
        [guid]$WuCategoryId,

        [Parameter(Mandatory, ParameterSetName = 'Identity')]
        [ValidateNotNullOrEmpty()]
        [string]$PackageFullName,
        [Parameter(Mandatory, ParameterSetName = 'ProductId', Position = 0)]
        [ValidateNotNullOrEmpty()]
        [string]$ProductId,

        [Parameter(Mandatory, ParameterSetName = 'Name')]
        [ValidateNotNullOrEmpty()]
        [string]$Name,

        [Parameter(Mandatory, ParameterSetName = 'PackageFamilyName', ValueFromPipelineByPropertyName)]
        [ValidateNotNullOrEmpty()]
        [string]$PackageFamilyName,

        [Parameter(ParameterSetName = 'PackageFamilyName', ValueFromPipelineByPropertyName)]
        [Parameter(ParameterSetName = 'ProductId')]
        [Parameter(ParameterSetName = 'Name')]
        [Parameter(ParameterSetName = 'Package')]
        [Parameter(ParameterSetName = 'Identity')]
        [ValidateSet("X86", "X64", "Arm", "Arm64", "Neutral")]
        [string]$Architecture,

        [ValidatePattern('^[A-Za-z]{2}$')]
        [string]$Market = (Get-MSStoreMarket),

        [Alias('Language', 'Languages')]
        [ValidatePattern('^[A-Za-z0-9-]+$')]
        [string]$Locale = (Get-UICulture).Name,

        [int]$OSSkuId = (Get-CimInstance Win32_OperatingSystem -Property OperatingSystemSKU).OperatingSystemSKU,

        [version]$OSVersion = (Get-MSStoreOSVersion)
    )

    process {
        # Set TLS version to 1.2 for API compatibility
        [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

        $release_type = "Retail"
        $osArchitecture = [Runtime.InteropServices.RuntimeInformation]::OSArchitecture.ToString().ToUpperInvariant()
        if ($osArchitecture -eq 'X64') { $osArchitecture = 'AMD64' }
        $target = $PackageFullName
        $deviceLocale = $Locale
        if ($Package.Locale -and !$PSBoundParameters.ContainsKey('Locale')) {
            $deviceLocale = $Package.Locale
        }
        Write-Verbose "Device locale=$deviceLocale OSVersion=$OSVersion OSSkuId=$OSSkuId"
        if ($PSCmdlet.ParameterSetName -eq 'Package') {
            $target = $Package.PackageFullName
            $category = $Package.Raw.Package.FulfillmentData.WuCategoryId
            if (!$category) { $category = $Package.Raw.Sku.Properties.FulfillmentData.WuCategoryId }
            if (!$category -or !$target) {
                Write-Error "Missing WuCategoryId or PackageFullName for '$target'."
                return
            }
        } elseif ($WuCategoryId) {
            $category = $WuCategoryId.ToString()
        } else {
            if ($target) {
                $parts = $target.Split('_')
                if ($parts.Count -ne 5) {
                    Write-Error "Invalid PackageFullName: '$target'."
                    return
                }
                $PackageFamilyName = $parts[0] + '_' + $parts[4]
            } elseif ($PSCmdlet.ParameterSetName -eq 'Name') {
                $families = @(Get-AppxPackage -Name $Name -ErrorAction Stop |
                    Where-Object Name -eq $Name |
                    Select-Object -ExpandProperty PackageFamilyName -Unique)
                if ($families.Count -ne 1) {
                    Write-Error "Found $($families.Count) installed package families for '$Name'. Specify -PackageFamilyName."
                    return
                }
                $PackageFamilyName = $families[0]
            }

            if ($PackageFamilyName) {
                $value = [Uri]::EscapeDataString($PackageFamilyName)
                $lookupUri = "https://displaycatalog.mp.microsoft.com/v7.0/products/lookup?alternateId=PackageFamilyName&value=$value&market=$Market&languages=$Locale"
                $catalog = Invoke-RestMethod -Uri $lookupUri -ErrorAction Stop
                if ($catalog.BigIds.Count -ne 1) {
                    Write-Error "Expected one Store product for '$PackageFamilyName'. Found IDs: $($catalog.BigIds -join ', ')."
                    return
                }
                $ProductId = $catalog.BigIds[0]
                Write-Verbose "$PackageFamilyName -> $ProductId"
            }

            Write-Verbose "Fetching product data for ProductId: $ProductId"
            $productUri = "https://storeedgefd.dsx.mp.microsoft.com/v9.0/products/$($ProductId)?market=$Market&locale=$Locale&deviceFamily=Windows.Desktop"

            try {
                $ProdInfo = Invoke-RestMethod -Method Get -Uri $productUri -ErrorAction Stop
            }
            catch {
                Write-Error "Failed to fetch product data from Store Edge API: $_"
                return
            }

            if ($ProdInfo.Payload.Price -gt 0) {
                Write-Warning "The requested app is not a free app. The API may restrict downloading encrypted payload for paid apps."
            }

            $FulfillmentData = $ProdInfo.Payload.Skus[0].FulfillmentData

            if (-not $FulfillmentData) {
                Write-Warning "No fulfillment data found for this product. It may be an .exe installer rather than an Appx/MSIX package."
                return
            }

            $DataObj = $FulfillmentData | ConvertFrom-Json
            $category = $DataObj.WuCategoryId.ToString()
        }
        Write-Verbose "Retrieved Windows Update Category ID: $category"

        # Generate dynamic dates for SOAP requests
        $now = [DateTime]::UtcNow
        $created = $now.ToString("yyyy-MM-ddTHH:mm:ss.fffZ")
        $rand = New-Object Random
        $cookieSecondsOffset = $rand.Next(-21600, 21601) # +/- 6 hours
        $lastChangeSecondsOffset = $rand.Next(-5184000, 5184001) # +/- ~60 days

        $expiresCookie = $now.AddDays(27).AddSeconds($cookieSecondsOffset).ToString("yyyy-MM-ddTHH:mm:ss.fffZ")
        $expiresSync = $now.AddMinutes(5).ToString("yyyy-MM-ddTHH:mm:ss.fffZ")
        $lastChange = $now.AddYears(-2).AddSeconds($lastChangeSecondsOffset).ToString("yyyy-MM-ddTHH:mm:ss.fffffffZ")
        $currentTime = $now.AddMilliseconds(7).ToString("yyyy-MM-ddTHH:mm:ss.fffZ")

        # 1. Get Cookie XML
        $CookieXML = Get-Content -LiteralPath "$PSScriptRoot/../Xml/GetCookie.xml" -Raw

        $CookieURL = "https://fe3.delivery.mp.microsoft.com/ClientWebService/client.asmx"
        $SoapHeaders = @{ 'Content-Type' = 'application/soap+xml; charset=utf-8' }

        Write-Verbose "Acquiring authentication cookie from ClientWebService..."
        $CookieXML = $CookieXML.Replace("{Created}", $created).Replace("{ExpiresCookie}", $expiresCookie).Replace("{LastChange}", $lastChange).Replace("{CurrentTime}", $currentTime)
        $cookieResp = Invoke-RestMethod -Method Post -Body $CookieXML -Uri $CookieURL -Headers $SoapHeaders
        $cookieValue = $cookieResp.GetElementsByTagName("EncryptedData")[0].firstChild.Data

        # 2. Get Update IDs XML (SyncUpdates)
        $WUIDReqXML = Get-Content -LiteralPath "$PSScriptRoot/../Xml/SyncUpdates.xml" -Raw

        $FinalWU = $WUIDReqXML.Replace("{CookieValue}", $cookieValue).Replace("{WuCategoryId}", $category).Replace("{ReleaseType}", $release_type).Replace("{OSArchitecture}", $osArchitecture).Replace("{Locale}", $deviceLocale).Replace("{OSSkuId}", $OSSkuId.ToString()).Replace("{OSVersion}", $OSVersion.ToString()).Replace("{Created}", $created).Replace("{ExpiresSync}", $expiresSync)

        Write-Verbose "Retrieving Update IDs (SyncUpdates)..."
        $WUResp = Invoke-RestMethod -Method Post -Body $FinalWU -Headers $SoapHeaders -Uri $CookieURL

        if (-not $WUResp) {
            Write-Error "Error getting SyncUpdates response!"
            return
        }

        [xml]$doc2 = $WUResp.InnerXml.ToString().Replace("&lt;", "<").Replace("&gt;", ">")

        $Files = $doc2.GetElementsByTagName("Files")
        $secfrag = $doc2.GetElementsByTagName("SecuredFragment")

        $PackageObjects = @()

        if ($target) {
            $byName = @{}
            foreach ($entry in $Files) {
                $byName[$entry.FirstChild.GetAttribute('InstallerSpecificIdentifier')] = $entry
            }
            $Files = $byName[$target]
            if (!$Files) {
                Write-Error "Windows Update did not return '$target' for category '$category'."
                return
            }
        }

        foreach ($node in $Files) {
            $id = $node.parentNode.parentNode.getElementsByTagName("ID")[0].FirstChild.Value
            $Filename = $node.FirstChild.Attributes['InstallerSpecificIdentifier'].Value + "_" + $node.firstChild.attributes['FileName'].Value

            $pkgObj = New-Object PSObject -Property @{
                File         = $node.FirstChild
                Identity     = $null
                Location     = $null
                Digest       = $node.FirstChild.GetAttribute('Digest')
                ID           = $id
                FileName     = $Filename
                UpdateID     = $null
                Revision     = $null
                Url          = $null
                Architecture = $null
            }

            # Extract architecture from filename
            if ($Filename -match "_x64_") { $pkgObj.Architecture = "X64" }
            elseif ($Filename -match "_x86_") { $pkgObj.Architecture = "X86" }
            elseif ($Filename -match "_arm_") { $pkgObj.Architecture = "Arm" }
            elseif ($Filename -match "_arm64_") { $pkgObj.Architecture = "Arm64" }
            elseif ($Filename -match "_neutral_") { $pkgObj.Architecture = "Neutral" }

            $PackageObjects += $pkgObj
        }

        foreach ($node2 in $secfrag) {
            $ID = $node2.parentNode.parentNode.parentNode.getElementsByTagName("ID")[0].FirstChild.Value
            $updID = $node2.parentNode.parentNode.firstChild
            $UpdateID = $updID.UpdateID
            $Revision = $updID.RevisionNumber

            foreach ($pkg in $PackageObjects) {
                if ($pkg.ID -eq $ID) {
                    $pkg.Identity = $updID
                    $pkg.UpdateID = $UpdateID
                    $pkg.Revision = $Revision
                    break
                }
            }
        }

        # Ensure we have updates
        $PackageObjects = $PackageObjects | Where-Object { $_.UpdateID -ne $null }

        if ($PackageObjects.Count -eq 0) {
            Write-Warning "Raw XML Response:`n$($doc2.OuterXml)"
            Write-Error "No updates found for this product."
            return
        }

        # 3. Get File URLs XML (GetExtendedUpdateInfo2)
        $FE3ReqXML = Get-Content -LiteralPath "$PSScriptRoot/../Xml/GetExtendedUpdateInfo2.xml" -Raw

        $FE3URL = "https://fe3.delivery.mp.microsoft.com/ClientWebService/client.asmx/secured"

        Write-Verbose "Fetching direct download links (GetExtendedUpdateInfo2)..."
        foreach ($pkg in $PackageObjects) {
            # If an Architecture filter is specified, skip packages that don't match
            if ($Architecture -and ($pkg.Architecture -ne $Architecture) -and ($pkg.Architecture -ne "Neutral")) {
                continue
            }

            $FinalFE3 = $FE3ReqXML.Replace("{UpdateID}", $pkg.UpdateID).Replace("{RevisionNumber}", $pkg.Revision).Replace("{ReleaseType}", $release_type).Replace("{OSArchitecture}", $osArchitecture).Replace("{Locale}", $deviceLocale).Replace("{OSSkuId}", $OSSkuId.ToString()).Replace("{OSVersion}", $OSVersion.ToString()).Replace("{Created}", $created).Replace("{ExpiresSync}", $expiresSync)
            $FE3Resp = Invoke-RestMethod -Uri $FE3URL -Method Post -Body $FinalFE3 -Headers $SoapHeaders

            $FileLocations = $FE3Resp.GetElementsByTagName("FileLocation")
            foreach ($location in $FileLocations) {
                if ($location.FileDigest -ceq $pkg.Digest) {
                    $pkg.Location = $location
                    $pkg.Url = $location.Url
                    break
                }
            }
            if (!$pkg.Url) {
                if ($target) { Write-Error "No download URL for '$target' with digest '$($pkg.Digest)'." }
                continue
            }

            $file = $pkg.File
            $fullName = $file.GetAttribute('InstallerSpecificIdentifier')
            $parts = $fullName.Split('_')
            $store = $Package.Raw.Package
            $hash = $store.Hash
            $algorithm = $store.HashAlgorithm
            if (!$hash) {
                $digest = $file.SelectSingleNode("*[local-name()='AdditionalDigest' and @Algorithm='SHA256']")
                if ($digest) {
                    $hash = $digest.InnerText
                    $algorithm = $digest.Algorithm
                } else {
                    $hash = $pkg.Digest
                    $algorithm = $file.DigestAlgorithm
                }
            }

            $result = [pscustomobject]@{
                PSTypeName = 'MSStore.Download'
                Name = $parts[0]
                Version = if ($Package) { $Package.Version } elseif ($parts.Count -eq 5) { [version]$parts[1] }
                Architecture = $pkg.Architecture
                PackageFullName = $fullName
                ProductId = if ($Package) { $Package.ProductId } else { $ProductId }
                SkuId = $Package.SkuId
                SkuType = $Package.SkuType
                FileName = $pkg.FileName
                Url = $pkg.Url
                Hash = $hash
                HashAlgorithm = $algorithm
                Size = if ($file.Size) { [long]$file.Size } elseif ($store.MaxDownloadSizeInBytes) { [long]$store.MaxDownloadSizeInBytes }
                Raw = [pscustomobject]@{
                    Package = $store
                    Sku = $Package.Raw.Sku
                    Availabilities = $Package.Raw.Availabilities
                    WindowsUpdate = [pscustomobject]@{
                        WuCategoryId = $category
                        UpdateID = $pkg.UpdateID
                        Revision = $pkg.Revision
                        Digest = $pkg.Digest
                        DigestAlgorithm = $file.DigestAlgorithm
                        UpdateIdentity = $pkg.Identity
                        File = $file
                        FileLocation = $pkg.Location
                    }
                }
            }
            $display = [System.Management.Automation.PSPropertySet]::new(
                'DefaultDisplayPropertySet',
                [string[]]($result.PSObject.Properties.Name -ne 'Raw')
            )
            $result | Add-Member -MemberType MemberSet -Name PSStandardMembers -Value $display -PassThru
        }
    }
}
