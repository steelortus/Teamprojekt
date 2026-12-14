<#
.SYNOPSIS
    Highlights (yellow) every paragraph and run in word\document.xml that carries a given RSID.

.DESCRIPTION
    1. Reads FOLDERNAME and RSID (as parameters or interactively), checks that the folder
       exists and that the RSID occurs in word\document.xml.
    2. Copies FOLDERNAME to FOLDERNAME-<RSID>.
    3. In the copy, adds <w:highlight w:val="yellow"/> to:
         - every run (w:r) that has the RSID in any w:rsid* attribute
         - every run inside a paragraph (w:p) that has the RSID in any w:rsid* attribute,
           plus that paragraph's paragraph mark
       The original folder is never modified.

.EXAMPLE
    .\Highlight.ps1
    .\Highlight.ps1 -FolderName .\MyDocument -Rsid 00A1B2C3
#>



############################################
# TODO: FIX THE DOCUMENT GETTING CORRUPTED #
############################################




[CmdletBinding()]
param(
    [string]$FolderName,
    [string]$Rsid
)

$ErrorActionPreference = 'Stop'
$W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'

function Fail([string]$Message) {
    Write-Host "ERROR: $Message" -ForegroundColor Red
    exit 1
}

# ---------------------------------------------------------------------------
# Step 1: read input and validate
# ---------------------------------------------------------------------------
if ($env:SELECTED_RESULT_FOLDER) { $FolderName = $env:SELECTED_RESULT_FOLDER }

if (-not $FolderName) { $FolderName = Read-Host 'Folder name (unzipped .docx)' }
if (-not $Rsid)       { $Rsid       = Read-Host 'RSID (8 hex digits, e.g. 00A1B2C3)' }

$FolderName = $FolderName.Trim().Trim('"').TrimEnd('\', '/')
$Rsid       = $Rsid.Trim().ToUpperInvariant()

if (-not $FolderName) { Fail 'No folder name given.' }
if ($Rsid -notmatch '^[0-9A-F]{8}$') { Fail "'$Rsid' is not a valid RSID (expected 8 hex digits)." }

if (-not (Test-Path -LiteralPath $FolderName -PathType Container)) {
    Fail "Folder '$FolderName' does not exist."
}
$source    = (Resolve-Path -LiteralPath $FolderName).Path
$sourceDoc = Join-Path $source 'word\document.xml'

if (-not (Test-Path -LiteralPath $sourceDoc -PathType Leaf)) {
    Fail "'$sourceDoc' not found. Is '$FolderName' an unzipped .docx?"
}

$raw = [System.IO.File]::ReadAllText($sourceDoc)
if (-not [regex]::IsMatch($raw, "\bw:rsid[A-Za-z]*=""$Rsid""", 'IgnoreCase')) {
    Fail "RSID '$Rsid' does not occur in '$sourceDoc'."
}

# ---------------------------------------------------------------------------
# Step 2: copy folder to FOLDERNAME-RSID
# ---------------------------------------------------------------------------
$target    = "$source-$Rsid"
$targetDoc = Join-Path $target 'word\document.xml'

if (Test-Path -LiteralPath $target) {
    $answer = Read-Host "'$target' already exists. Overwrite? (y/n)"
    if ($answer -notmatch '^(y|yes|j|ja)$') { Fail 'Aborted by user.' }
    Remove-Item -LiteralPath $target -Recurse -Force
}

# -LiteralPath matters: [Content_Types].xml contains brackets, which -Path treats as wildcards
Copy-Item -LiteralPath $source -Destination $target -Recurse
Write-Host "Copied '$source' -> '$target'"

# ---------------------------------------------------------------------------
# Step 3: highlight paragraphs and runs with the RSID
# ---------------------------------------------------------------------------
$xml = New-Object System.Xml.XmlDocument
$xml.PreserveWhitespace = $true          # keep the XML byte-for-byte apart from our edits
$xml.Load($targetDoc)

$ns = New-Object System.Xml.XmlNamespaceManager($xml.NameTable)
$ns.AddNamespace('w', $W)

# Children of w:rPr that the schema requires AFTER w:highlight (Word is strict about order)
$AfterHighlight = @('u', 'effect', 'bdr', 'shd', 'fitText', 'vertAlign', 'rtl', 'cs', 'em',
                    'lang', 'eastAsianLayout', 'specVanish', 'oMath', 'rPrChange')

function Test-HasRsid([System.Xml.XmlElement]$Element) {
    foreach ($attr in $Element.Attributes) {
        if ($attr.NamespaceURI -eq $W -and $attr.LocalName -like 'rsid*' -and $attr.Value -ieq $Rsid) {
            return $true
        }
    }
    return $false
}

function New-WElement([string]$LocalName) {
    return $xml.CreateElement('w', $LocalName, $W)
}

# w:rPr of a run (must be the run's first child)
function Get-RunRPr([System.Xml.XmlElement]$Run) {
    $rPr = $Run.SelectSingleNode('w:rPr', $ns)
    if (-not $rPr) {
        $rPr = New-WElement 'rPr'
        [void]$Run.PrependChild($rPr)
    }
    return $rPr
}

# w:pPr/w:rPr of a paragraph = formatting of the paragraph mark
function Get-ParagraphMarkRPr([System.Xml.XmlElement]$Paragraph) {
    $pPr = $Paragraph.SelectSingleNode('w:pPr', $ns)
    if (-not $pPr) {
        $pPr = New-WElement 'pPr'
        [void]$Paragraph.PrependChild($pPr)
    }
    $rPr = $pPr.SelectSingleNode('w:rPr', $ns)
    if (-not $rPr) {
        $rPr = New-WElement 'rPr'
        # inside w:pPr, w:rPr must come before w:sectPr and w:pPrChange
        $before = $pPr.SelectSingleNode('w:sectPr | w:pPrChange', $ns)
        if ($before) { [void]$pPr.InsertBefore($rPr, $before) } else { [void]$pPr.AppendChild($rPr) }
    }
    return $rPr
}

function Set-YellowHighlight([System.Xml.XmlElement]$RPr) {
    $hl = $RPr.SelectSingleNode('w:highlight', $ns)
    if ($hl) {
        [void]$hl.SetAttribute('val', $W, 'yellow')
        return
    }

    $hl   = New-WElement 'highlight'
    $attr = $xml.CreateAttribute('w', 'val', $W)
    $attr.Value = 'yellow'
    [void]$hl.Attributes.Append($attr)

    $before = $null
    foreach ($child in $RPr.ChildNodes) {
        if ($child.NodeType -eq [System.Xml.XmlNodeType]::Element -and
            $child.NamespaceURI -eq $W -and $AfterHighlight -contains $child.LocalName) {
            $before = $child
            break
        }
    }
    if ($before) { [void]$RPr.InsertBefore($hl, $before) } else { [void]$RPr.AppendChild($hl) }
}

$runsToHighlight = New-Object 'System.Collections.Generic.HashSet[System.Xml.XmlElement]'
$paraCount = 0
$runCount  = 0

# Paragraphs with the RSID: highlight the paragraph mark and all runs inside
foreach ($p in @($xml.SelectNodes('//w:p', $ns))) {
    if (Test-HasRsid $p) {
        $paraCount++
        Set-YellowHighlight (Get-ParagraphMarkRPr $p)
        foreach ($r in @($p.SelectNodes('.//w:r', $ns))) { [void]$runsToHighlight.Add($r) }
    }
}

# Runs with the RSID (wherever they are)
foreach ($r in @($xml.SelectNodes('//w:r', $ns))) {
    if (Test-HasRsid $r) {
        $runCount++
        [void]$runsToHighlight.Add($r)
    }
}

foreach ($r in $runsToHighlight) {
    Set-YellowHighlight (Get-RunRPr $r)
}

if ($paraCount -eq 0 -and $runCount -eq 0) {
    Write-Host "WARNING: RSID '$Rsid' only appears on other elements (e.g. table rows or section properties); nothing was highlighted." -ForegroundColor Yellow
}

# Save as UTF-8 without BOM, no reformatting
$settings = New-Object System.Xml.XmlWriterSettings
$settings.Encoding = New-Object System.Text.UTF8Encoding($false)
$writer = [System.Xml.XmlWriter]::Create($targetDoc, $settings)
try     { $xml.Save($writer) }
finally { $writer.Close() }

Write-Host ''
Write-Host "Done." -ForegroundColor Green
Write-Host "  Paragraphs with RSID $Rsid : $paraCount"
Write-Host "  Runs with RSID $Rsid       : $runCount"
Write-Host "  Runs highlighted in total  : $($runsToHighlight.Count)"
Write-Host "  Output                     : $targetDoc"
