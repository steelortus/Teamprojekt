# folderToZip.ps1
# Pack a result folder back into an Office/OpenDocument file.
# Counterpart to fileToFolder.ps1. Uses the folder selected in main.ps1.
#
# The original document is never overwritten: the output gets a "-repacked"
# suffix (and a number if that name already exists).

$resultFolder = $env:SELECTED_RESULT_FOLDER

function Get-OutputExtension {
    param([string]$Folder)

    if (Test-Path -LiteralPath (Join-Path $Folder "word") -PathType Container) { return ".docx" }
    if (Test-Path -LiteralPath (Join-Path $Folder "xl") -PathType Container) { return ".xlsx" }
    if (Test-Path -LiteralPath (Join-Path $Folder "ppt") -PathType Container) { return ".pptx" }

    $mimePath = Join-Path $Folder "mimetype"
    if (Test-Path -LiteralPath $mimePath -PathType Leaf) {
        $mime = [System.IO.File]::ReadAllText($mimePath).Trim()
        if ($mime -match 'opendocument.text') { return ".odt" }
        if ($mime -match 'opendocument.spreadsheet') { return ".ods" }
        if ($mime -match 'opendocument.presentation') { return ".odp" }
        return ".odf"
    }
    return ".zip"
}

function New-ZipFromFolder {
    param([string]$Folder, [string]$Output)

    # ODF requires "mimetype" to be the first entry, stored uncompressed.
    $mimePath = Join-Path $Folder "mimetype"
    if (Test-Path -LiteralPath $mimePath -PathType Leaf) {
        Add-Type -AssemblyName System.IO.Compression
        $stream = [System.IO.File]::Open($Output, [System.IO.FileMode]::Create)
        try {
            $zip = [System.IO.Compression.ZipArchive]::new(
                $stream, [System.IO.Compression.ZipArchiveMode]::Create)
            try {
                $entry = $zip.CreateEntry("mimetype",
                    [System.IO.Compression.CompressionLevel]::NoCompression)
                $writer = [System.IO.StreamWriter]::new($entry.Open())
                try { $writer.Write([System.IO.File]::ReadAllText($mimePath)) }
                finally { $writer.Dispose() }

                foreach ($file in (Get-ChildItem -LiteralPath $Folder -Recurse -File)) {
                    if ($file.FullName -eq $mimePath) { continue }
                    $relative = $file.FullName.Substring($Folder.Length + 1).Replace('\', '/')
                    $entry = $zip.CreateEntry($relative,
                        [System.IO.Compression.CompressionLevel]::Optimal)
                    $target = $entry.Open()
                    try {
                        $bytes = [System.IO.File]::ReadAllBytes($file.FullName)
                        $target.Write($bytes, 0, $bytes.Length)
                    }
                    finally { $target.Dispose() }
                }
            }
            finally { $zip.Dispose() }
        }
        finally { $stream.Dispose() }
        return
    }

    Add-Type -AssemblyName System.IO.Compression.FileSystem
    [System.IO.Compression.ZipFile]::CreateFromDirectory(
        $Folder, $Output,
        [System.IO.Compression.CompressionLevel]::Optimal, $false)
}

if (-not $resultFolder -or
    -not (Test-Path -LiteralPath $resultFolder -PathType Container)) {
    Write-Host "No valid result folder selected." -ForegroundColor Red
}
else {
    $folderName = Split-Path $resultFolder -Leaf
    if ($folderName -match '^result-(.+?)(-\d+)?$') {
        $baseName = $Matches[1]
    }
    else {
        $baseName = $folderName
    }

    $parent = Split-Path $resultFolder -Parent
    $extension = Get-OutputExtension $resultFolder
    $output = Join-Path $parent "$baseName-repacked$extension"
    $counter = 2
    while (Test-Path -LiteralPath $output -PathType Leaf) {
        $output = Join-Path $parent "$baseName-repacked-$counter$extension"
        $counter++
    }

    Write-Host ""
    Write-Host "Folder: $resultFolder"
    Write-Host "Type:   $extension"
    Write-Host "Output: $output"
    Write-Host ""
    Write-Host "Packing..." -ForegroundColor Cyan

    try {
        New-ZipFromFolder -Folder $resultFolder -Output $output
        $size = (Get-Item -LiteralPath $output).Length
        Write-Host "Done! Created $([System.IO.Path]::GetFileName($output)) ($size bytes)" -ForegroundColor Green
        if ($extension -in @(".odt", ".ods", ".odp")) {
            Write-Host "mimetype was stored as the first, uncompressed entry (ODF requirement)." -ForegroundColor Yellow
        }
    }
    catch {
        Write-Host "Packing failed: $_" -ForegroundColor Red
        if (Test-Path -LiteralPath $output -PathType Leaf) {
            Remove-Item -LiteralPath $output -Force -ErrorAction SilentlyContinue
        }
    }
}

Write-Host ""
Read-Host "Press Enter to return to the menu"
