function Save-MSStorePackage {
    <#
    .SYNOPSIS
        Download Microsoft Store packages and verify their Base64 digests.
    .EXAMPLE
        Get-AppxPackage OpenAI.Codex | Get-MSStoreVersion -UpdateOnly |
            Get-MSStoreDownloadLink | Save-MSStorePackage
    .PARAMETER Force
        Replace a different file only after the download passes verification.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory, ValueFromPipelineByPropertyName)]
        [uri]$Url,

        [Parameter(Mandatory, ValueFromPipelineByPropertyName)]
        [ValidateNotNullOrEmpty()]
        [string]$FileName,

        [Parameter(Mandatory, ValueFromPipelineByPropertyName)]
        [string]$Hash,

        [Parameter(Mandatory, ValueFromPipelineByPropertyName)]
        [ValidateSet('SHA1', 'SHA256', 'SHA384', 'SHA512')]
        [string]$HashAlgorithm,

        [Parameter(ValueFromPipelineByPropertyName)]
        [long]$Size,

        [ValidateNotNullOrEmpty()]
        [string]$Path = (New-Object -ComObject Shell.Application).NameSpace('shell:Downloads').Self.Path,
        [switch]$Force
    )

    begin {
        $ErrorActionPreference = 'Stop'
        $directory = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Path)
    }

    process {
        if ($FileName.IndexOfAny([IO.Path]::GetInvalidFileNameChars()) -ge 0 -or
            $FileName.TrimEnd(' ', '.') -ne $FileName) {
            throw "Invalid package file name: $FileName"
        }

        $expected = [Convert]::ToHexString([Convert]::FromBase64String($Hash))
        $destination = [IO.Path]::Combine($directory, $FileName)
        if ([IO.File]::Exists($destination)) {
            $existing = Get-Item -LiteralPath $destination
            if ((!$Size -or $existing.Length -eq $Size) -and
                (Get-FileHash -LiteralPath $destination -Algorithm $HashAlgorithm).Hash -eq $expected) {
                Write-Verbose "Already verified: $destination"
                return $existing
            }
            if (!$Force) {
                throw "File differs from the requested package: $destination. Use -Force to replace it."
            }
        }

        [void][IO.Directory]::CreateDirectory($directory)
        $temp = [IO.Path]::Combine($directory, [IO.Path]::GetRandomFileName() + '.partial')
        try {
            Invoke-RestMethod -Uri $Url -OutFile $temp
            $length = (Get-Item -LiteralPath $temp).Length
            if ($Size -and $length -ne $Size) {
                throw "Size mismatch for $FileName. Expected $Size bytes, received $length."
            }
            if ((Get-FileHash -LiteralPath $temp -Algorithm $HashAlgorithm).Hash -ne $expected) {
                throw "$HashAlgorithm mismatch for $FileName."
            }
            [IO.File]::Move($temp, $destination, $Force.IsPresent)
            Get-Item -LiteralPath $destination
        }
        finally {
            [IO.File]::Delete($temp)
        }
    }
}
