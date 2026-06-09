param(
    [Parameter(Mandatory = $true)]
    [string]$InputPath,

    [string]$OutputDir,

    [ValidateSet('PNG', 'JPG', 'TIF')]
    [string]$Format = 'PNG',

    [int]$Width = 3840,

    [int]$Height = 2160,

    [int]$StartSlide = 1,

    [int]$EndSlide = 0,

    [switch]$Recurse,

    [switch]$Overwrite
)

$ErrorActionPreference = 'Stop'

function Resolve-FullPath {
    param([string]$PathValue)
    $executionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($PathValue)
}

function Get-Decks {
    param([string]$PathValue, [switch]$Recursive)

    $resolved = Resolve-FullPath $PathValue
    if (-not (Test-Path -LiteralPath $resolved)) {
        throw "InputPath does not exist: $PathValue"
    }

    $item = Get-Item -LiteralPath $resolved
    if ($item.PSIsContainer) {
        $files = Get-ChildItem -LiteralPath $resolved -File -Recurse:$Recursive |
            Where-Object { $_.Extension -match '^\.(pptx|ppt)$' -and $_.Name -notlike '~$*' }
        if (-not $files) {
            throw "No .ppt or .pptx files found in: $resolved"
        }
        return $files
    }

    if ($item.Extension -notmatch '^\.(pptx|ppt)$') {
        throw "InputPath must be a .ppt/.pptx file or a folder containing decks: $resolved"
    }

    return @($item)
}

function Get-OutputFolder {
    param(
        [System.IO.FileInfo]$Deck,
        [string]$RequestedOutputDir,
        [string]$ImageFormat
    )

    if ($RequestedOutputDir) {
        $full = Resolve-FullPath $RequestedOutputDir
        New-Item -ItemType Directory -Force -Path $full | Out-Null
        return $full
    }

    $suffix = "_4k_$($ImageFormat.ToLowerInvariant())"
    $folder = Join-Path $Deck.DirectoryName ($Deck.BaseName + $suffix)
    New-Item -ItemType Directory -Force -Path $folder | Out-Null
    return $folder
}

function Export-Deck {
    param(
        [object]$PowerPoint,
        [System.IO.FileInfo]$Deck,
        [string]$DeckOutputDir
    )

    Write-Host "Opening: $($Deck.FullName)"
    $presentation = $PowerPoint.Presentations.Open($Deck.FullName, $true, $false, $false)

    try {
        $slideCount = $presentation.Slides.Count
        if ($slideCount -lt 1) {
            Write-Warning "Skipping deck with no slides: $($Deck.FullName)"
            return
        }

        $from = [Math]::Max(1, $StartSlide)
        $to = if ($EndSlide -gt 0) { [Math]::Min($EndSlide, $slideCount) } else { $slideCount }

        if ($from -gt $to) {
            throw "Invalid slide range for $($Deck.Name): StartSlide=$StartSlide EndSlide=$EndSlide SlideCount=$slideCount"
        }

        $extension = switch ($Format) {
            'JPG' { 'jpg' }
            'TIF' { 'tif' }
            default { 'png' }
        }

        for ($i = $from; $i -le $to; $i++) {
            $filename = 'slide_{0:D3}.{1}' -f $i, $extension
            $target = Join-Path $DeckOutputDir $filename

            if ((Test-Path -LiteralPath $target) -and -not $Overwrite) {
                Write-Host "Skipping existing: $target"
                continue
            }

            $presentation.Slides.Item($i).Export($target, $Format, $Width, $Height)
            Write-Host "Exported: $target"
        }
    }
    finally {
        $presentation.Close()
    }
}

if ($Width -lt 1 -or $Height -lt 1) {
    throw "Width and Height must be positive integers."
}

if ($StartSlide -lt 1) {
    throw "StartSlide must be 1 or greater."
}

$decks = Get-Decks -PathValue $InputPath -Recursive:$Recurse

$powerPoint = $null
try {
    $powerPoint = New-Object -ComObject PowerPoint.Application
    $powerPoint.Visible = [Microsoft.Office.Core.MsoTriState]::msoTrue

    foreach ($deck in $decks) {
        $deckOut = Get-OutputFolder -Deck $deck -RequestedOutputDir $OutputDir -ImageFormat $Format
        if ($decks.Count -gt 1 -and $OutputDir) {
            $deckOut = Join-Path $deckOut $deck.BaseName
            New-Item -ItemType Directory -Force -Path $deckOut | Out-Null
        }
        Export-Deck -PowerPoint $powerPoint -Deck $deck -DeckOutputDir $deckOut
    }
}
catch {
    Write-Error $_.Exception.Message
    exit 1
}
finally {
    if ($powerPoint) {
        $powerPoint.Quit()
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($powerPoint) | Out-Null
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}

