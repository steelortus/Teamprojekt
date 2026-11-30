# exportRsids.ps1
# Independent RSID snapshot tool (NOT started by main.ps1).
#
# Exports ALL RSIDs of changefile.docx into this folder:
#   rsids-<Timestamp>.csv   one row per RSID occurrence, with element context
#   rsid-history.csv        one row per RSID per snapshot, with a "new"/"gone"
#                           marker compared to the previous snapshot
#
# Run it after every save of changefile.docx to see how RSIDs change over time:
#   pwsh -File RSID-Test/exportRsids.ps1

param(
    [string]$DocxPath = (Join-Path $PSScriptRoot "changefile.docx"),
    [string]$OutputFolder = $PSScriptRoot
)

$ErrorActionPreference = 'Stop'

function Export-RowsCsv {
    param([string[]]$Columns, $Rows, [string]$Path)

    # Export-Csv writes nothing at all for an empty collection; keep the
    # header so every snapshot has the same columns.
    if ($Rows.Count -eq 0) {
        $header = ($Columns | ForEach-Object { '"' + $_ + '"' }) -join ','
        [System.IO.File]::WriteAllText($Path, $header + "`n",
            [System.Text.UTF8Encoding]::new($false))
        return
    }
    if (Test-Path -LiteralPath $Path -PathType Leaf) { Remove-Item -LiteralPath $Path -Force }
    $Rows | Export-Csv -LiteralPath $Path -NoTypeInformation -Encoding utf8
}

if (-not (Test-Path -LiteralPath $DocxPath -PathType Leaf)) {
    Write-Host "Document not found: $DocxPath" -ForegroundColor Red
    exit 1
}
if (-not (Test-Path -LiteralPath $OutputFolder -PathType Container)) {
    New-Item -ItemType Directory -Path $OutputFolder | Out-Null
}

# Extract into a private temp folder so the document can stay open elsewhere.
$temp = Join-Path ([System.IO.Path]::GetTempPath()) ("rsid-" + [Guid]::NewGuid().ToString("N"))
New-Item -ItemType Directory -Path $temp | Out-Null

function Get-ElementPath {
    param($Node)

    $parts = @()
    $cur = $Node
    while ($cur -and $cur.NodeType -eq 'Element') {
        $name = $cur.LocalName
        $index = 1
        $sibling = $cur.PreviousSibling
        while ($sibling) {
            if ($sibling.NodeType -eq 'Element' -and $sibling.LocalName -eq $name) { $index++ }
            $sibling = $sibling.PreviousSibling
        }
        $parts = @("$name[$index]") + $parts
        $cur = $cur.ParentNode
    }
    return ($parts -join '/')
}

function Get-TextSnippet {
    param($Element)

    $p = $Element
    if ($p.LocalName -ne 'p') {
        $p = $Element.SelectSingleNode("ancestor::*[local-name()='p'][1]")
    }
    if (-not $p) { return "" }
    $text = ($p.SelectNodes(".//*[local-name()='t']") |
        ForEach-Object { $_.InnerText }) -join ''
    if ($text.Length -gt 50) { $text = $text.Substring(0, 50) + '...' }
    return $text
}

try {
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    [System.IO.Compression.ZipFile]::ExtractToDirectory($DocxPath, $temp)

    $rows = [System.Collections.Generic.List[object]]::new()
    $snapshotTime = [datetime]::Now
    $stamp = $snapshotTime.ToString("yyyyMMdd-HHmmss")
    $snapshotFile = Join-Path $OutputFolder "rsids-$stamp.csv"
    $n = 2
    while (Test-Path -LiteralPath $snapshotFile -PathType Leaf) {
        $snapshotFile = Join-Path $OutputFolder "rsids-$stamp-$n.csv"
        $n++
    }
    $snapshotName = [System.IO.Path]::GetFileNameWithoutExtension($snapshotFile)

    # --- Settings RSIDs (w:rsidRoot and w:rsid) ---
    $settingsPath = Join-Path $temp "word\settings.xml"
    if (Test-Path -LiteralPath $settingsPath -PathType Leaf) {
        [xml]$settings = Get-Content -LiteralPath $settingsPath -Raw
        foreach ($node in $settings.SelectNodes(
            "//*[local-name()='rsids']/*[local-name()='rsid' or local-name()='rsidRoot']")) {
            $val = $node.GetAttribute('val', $node.NamespaceURI)
            if (-not $val) { continue }
            $rows.Add([PSCustomObject]@{
                Timestamp   = $snapshotTime.ToString("yyyy-MM-dd HH:mm:ss")
                Snapshot    = $snapshotName
                Source      = "settings.xml"
                Kind        = $node.LocalName
                RSID        = $val.ToUpperInvariant()
                Part        = "settings.xml"
                ElementPath = Get-ElementPath $node
                Text        = ""
            })
        }
    }

    # --- RSID attributes in all document parts (except settings.xml) ---
    $wordFolder = Join-Path $temp "word"
    foreach ($file in (Get-ChildItem -LiteralPath $wordFolder -Filter "*.xml" -File)) {
        try { [xml]$doc = Get-Content -LiteralPath $file.FullName -Raw -ErrorAction Stop }
        catch { continue }

        foreach ($attr in $doc.SelectNodes("//@*[starts-with(local-name(),'rsid')]")) {
            $val = $attr.Value
            if (-not $val) { continue }
            $el = $attr.OwnerElement
            $rows.Add([PSCustomObject]@{
                Timestamp   = $snapshotTime.ToString("yyyy-MM-dd HH:mm:ss")
                Snapshot    = $snapshotName
                Source      = "document"
                Kind        = $attr.LocalName
                RSID        = $val.ToUpperInvariant()
                Part        = $file.Name
                ElementPath = Get-ElementPath $el
                Text        = Get-TextSnippet $el
            })
        }
    }

    Export-RowsCsv -Columns @('Timestamp','Snapshot','Source','Kind','RSID','Part','ElementPath','Text') `
        -Rows $rows -Path $snapshotFile

    # --- Append to the history file, marking changes vs the previous snapshot ---
    $historyFile = Join-Path $OutputFolder "rsid-history.csv"
    $previous = @{}
    if (Test-Path -LiteralPath $historyFile -PathType Leaf) {
        $older = Import-Csv -LiteralPath $historyFile
        # Compare with the immediately preceding snapshot only, so a tag that
        # disappears and later returns is correctly reported as "new" again.
        $lastSnapshot = $older | Where-Object Snapshot -ne $snapshotName |
            Select-Object -ExpandProperty Snapshot -Last 1
        foreach ($r in ($older | Where-Object Snapshot -eq $lastSnapshot)) {
            $previous[$r.RSID] = $r
        }
    }

    $current = @{}
    foreach ($r in $rows) {
        if (-not $current.ContainsKey($r.RSID)) {
            $current[$r.RSID] = @{ Settings = 0; Document = 0; Parts = @() }
        }
        if ($r.Source -eq "settings.xml") { $current[$r.RSID].Settings++ }
        else {
            $current[$r.RSID].Document++
            if ($current[$r.RSID].Parts -notcontains $r.Part) { $current[$r.RSID].Parts += $r.Part }
        }
    }

    $history = [System.Collections.Generic.List[object]]::new()
    foreach ($rsid in ($current.Keys | Sort-Object)) {
        $v = $current[$rsid]
        $state = if (-not $previous.ContainsKey($rsid)) { "new" }
                 elseif ([int]$previous[$rsid].InDocument -eq 0 -and $v.Document -gt 0) { "doc-added" }
                 elseif ([int]$previous[$rsid].InDocument -gt 0 -and $v.Document -eq 0) { "doc-removed" }
                 else { "unchanged" }
        $history.Add([PSCustomObject]@{
            Timestamp       = $snapshotTime.ToString("yyyy-MM-dd HH:mm:ss")
            Snapshot        = $snapshotName
            RSID            = $rsid
            InSettings      = $v.Settings
            InDocument      = $v.Document
            DocumentParts   = ($v.Parts -join "; ")
            State           = $state
        })
    }
    foreach ($rsid in ($previous.Keys | Sort-Object)) {
        if (-not $current.ContainsKey($rsid)) {
            $history.Add([PSCustomObject]@{
                Timestamp       = $snapshotTime.ToString("yyyy-MM-dd HH:mm:ss")
                Snapshot        = $snapshotName
                RSID            = $rsid
                InSettings      = 0
                InDocument      = 0
                DocumentParts   = ""
                State           = "gone"
            })
        }
    }

    $historyColumns = @('Timestamp','Snapshot','RSID','InSettings','InDocument','DocumentParts','State')
    if ($history.Count -eq 0) {
        Export-RowsCsv -Columns $historyColumns -Rows $history -Path $historyFile
    }
    elseif ((Test-Path -LiteralPath $historyFile -PathType Leaf) -and
            ((Get-Item -LiteralPath $historyFile).Length -gt 0)) {
        $history | Export-Csv -LiteralPath $historyFile -NoTypeInformation -Encoding utf8 -Append
    }
    else {
        Export-RowsCsv -Columns $historyColumns -Rows $history -Path $historyFile
    }

    # --- Console summary ---
    Write-Host ""
    Write-Host "Document: $DocxPath"
    Write-Host "Snapshot: $snapshotName"
    Write-Host "Occurrences: $($rows.Count), distinct RSIDs: $($current.Count)" -ForegroundColor Cyan
    Write-Host "Settings RSIDs: $(($rows | Where-Object Source -eq 'settings.xml' | Select-Object RSID -Unique).Count)"
    Write-Host "Document RSIDs: $(($rows | Where-Object Source -eq 'document' | Select-Object RSID -Unique).Count)"
    Write-Host ""
    if ($current.Count -gt 0) {
        $history | Where-Object Snapshot -eq $snapshotName |
            Sort-Object State, RSID |
            Format-Table RSID, InSettings, InDocument, DocumentParts, State -AutoSize |
            Out-Host
    }
    else {
        Write-Host "No RSIDs found in this version of the document." -ForegroundColor Yellow

        # Explain the most common cause: LibreOffice does not write RSIDs at all.
        $appXml = Join-Path $temp "docProps\app.xml"
        if (Test-Path -LiteralPath $appXml -PathType Leaf) {
            [xml]$app = Get-Content -LiteralPath $appXml -Raw
            $application = $app.SelectSingleNode("//*[local-name()='Application']")
            $version = $app.SelectSingleNode("//*[local-name()='AppVersion']")
            if ($application) {
                Write-Host "Producer in app.xml: $($application.InnerText) (AppVersion $($version.InnerText))" `
                    -ForegroundColor Yellow
            }
        }
        Write-Host "Hint: LibreOffice does not write w:rsid attributes or a w:rsids list." `
            -ForegroundColor Yellow
        Write-Host "      Save the file with Microsoft Word, then run this script again." `
            -ForegroundColor Yellow
    }
    Write-Host ""
    Write-Host "Saved: $snapshotFile"
    Write-Host "Saved: $historyFile"
}
catch {
    Write-Host "RSID export failed: $_" -ForegroundColor Red
}
finally {
    Remove-Item -LiteralPath $temp -Recurse -Force -ErrorAction SilentlyContinue
}
