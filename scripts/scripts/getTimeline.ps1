# getTimeline.ps1
# Best-effort editing timeline from the RSIDs of an extracted .docx.
# Signals: rsidRoot, settings.xml order, tracked-change dates and the
# relation between paragraph RSIDs and their runs.
# Writes timeline.csv and timeline-relations.csv to the result folder.
# Docx only: LibreOffice/ODF does not write RSIDs.

[CmdletBinding()]
param(
    [string]$FolderName,
    [int]$MaxConsoleRows = 40,
    [switch]$IncludeUnused
)

$ErrorActionPreference = 'Stop'

if ($env:SELECTED_RESULT_FOLDER) { $FolderName = $env:SELECTED_RESULT_FOLDER }
if (-not $FolderName) { $FolderName = Read-Host 'Result folder (unzipped .docx)' }

$FolderName = $FolderName.Trim().Trim('"').TrimEnd('\', '/')
if (-not $FolderName -or
    -not (Test-Path -LiteralPath $FolderName -PathType Container)) {
    Write-Host 'No valid result folder selected.' -ForegroundColor Red
    return
}

$folder      = (Resolve-Path -LiteralPath $FolderName).Path
$wordFolder  = Join-Path $folder 'word'
$settingsXml = Join-Path $wordFolder 'settings.xml'

if (-not (Test-Path -LiteralPath (Join-Path $wordFolder 'document.xml') -PathType Leaf)) {
    Write-Host 'No supported document found (docx only).' -ForegroundColor Red
    return
}

# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------
$sessions  = @{}   # RSID -> session
$relations = @{}   # dedup key -> paragraph/run relation

function Get-Session([string]$Rsid) {
    $key = $Rsid.ToUpperInvariant()
    if (-not $sessions.ContainsKey($key)) {
        $sessions[$key] = [PSCustomObject]@{
            RSID = $key; Root = $false; Order = $null
            Kinds = @{}; Parts = @{}; Paragraphs = @{}
            Occurrences = 0; Runs = 0
            Dates = [System.Collections.Generic.List[datetime]]::new()
            Text = ''; Conflict = $false
        }
    }
    return $sessions[$key]
}

function Get-Attr($Element, [string]$Name) {
    foreach ($attr in $Element.Attributes) {
        if ($attr.LocalName -eq $Name) { return $attr.Value }
    }
    return $null
}

function Get-RsidNumber([string]$Rsid) {
    try { return [Convert]::ToInt64($Rsid, 16) }
    catch { return [long]::MaxValue }
}

# Lower key = assumed older: rsidRoot, then settings.xml order, then number.
function Get-OrderKey($Session) {
    if ($Session.Root) { return [double]0 }
    if ($null -ne $Session.Order) { return [double]$Session.Order }
    return [double]1e9 + (Get-RsidNumber $Session.RSID)
}

function Get-FirstDate($Session) {
    if (-not $Session -or $Session.Dates.Count -eq 0) { return $null }
    return @($Session.Dates | Sort-Object)[0]
}

function Get-ParagraphText($Paragraph) {
    if (-not $Paragraph) { return '' }
    $text = ($Paragraph.SelectNodes(".//*[local-name()='t']") |
        ForEach-Object { $_.InnerText }) -join ''
    $text = ($text -replace '\s+', ' ').Trim()
    if ($text.Length -gt 80) { $text = $text.Substring(0, 80) + '...' }
    return $text
}

function Convert-ReportDate([string]$Value) {
    if (-not $Value) { return $null }
    try {
        return [datetime]::Parse($Value,
            [System.Globalization.CultureInfo]::InvariantCulture,
            [System.Globalization.DateTimeStyles]::AdjustToUniversal -bor
                [System.Globalization.DateTimeStyles]::AssumeUniversal)
    }
    catch { return $null }
}

# ---------------------------------------------------------------------------
# 1. RSID list from settings.xml
# ---------------------------------------------------------------------------
$settingsCount = 0
if (Test-Path -LiteralPath $settingsXml -PathType Leaf) {
    try {
        [xml]$settings = Get-Content -LiteralPath $settingsXml -Raw -ErrorAction Stop
        $order = 0
        foreach ($node in $settings.SelectNodes(
            "//*[local-name()='rsids']/*[local-name()='rsid' or local-name()='rsidRoot']")) {
            $rsid = Get-Attr $node 'val'
            if (-not $rsid) { continue }

            $session = Get-Session $rsid
            if ($node.LocalName -eq 'rsidRoot') { $session.Root = $true }
            elseif ($null -eq $session.Order) { $session.Order = ++$order }
            $settingsCount++
        }
    }
    catch {
        Write-Host "Could not read settings.xml: $_" -ForegroundColor Yellow
    }
}

# ---------------------------------------------------------------------------
# 2. Scan all Word XML parts
# ---------------------------------------------------------------------------
$partsScanned = 0
$xmlFiles = @(
    Get-ChildItem -LiteralPath $wordFolder -Filter '*.xml' -Recurse -File |
        Where-Object { $_.FullName -ne $settingsXml } |
        Sort-Object FullName
)

foreach ($file in $xmlFiles) {
    try {
        $doc = New-Object System.Xml.XmlDocument
        $doc.PreserveWhitespace = $true
        $doc.Load($file.FullName)
    }
    catch {
        Write-Host "Could not read '$($file.Name)': $_" -ForegroundColor Yellow
        continue
    }

    $partsScanned++
    $part = $file.FullName.Substring($wordFolder.Length).
        TrimStart([char[]]@('\', '/')) -replace '\\', '/'

    # Paragraph numbers in document order, so rows stay traceable.
    $paragraphIndex = @{}
    $number = 0
    foreach ($p in $doc.SelectNodes("//*[local-name()='p']")) {
        $paragraphIndex[$p] = ++$number
    }

    # Every rsid* attribute in this part.
    foreach ($attr in $doc.SelectNodes("//@*[starts-with(local-name(),'rsid')]")) {
        if (-not $attr.Value) { continue }

        $session = Get-Session $attr.Value
        $session.Occurrences++
        $session.Kinds[$attr.LocalName]++
        $session.Parts[$part] = $true

        $p = $attr.OwnerElement.SelectSingleNode("ancestor-or-self::*[local-name()='p'][1]")
        if ($p) { $session.Paragraphs["$part#$($paragraphIndex[$p])"] = $true }
        if (-not $session.Text) { $session.Text = Get-ParagraphText $p }
    }

    # Runs and their effective session (own RSID or paragraph default).
    foreach ($run in $doc.SelectNodes("//*[local-name()='r']")) {
        $p = $run.SelectSingleNode("ancestor::*[local-name()='p'][1]")
        if (-not $p) { continue }

        $runRsid     = Get-Attr $run 'rsidR'
        $paraRsid    = Get-Attr $p 'rsidR'
        $paraDefault = Get-Attr $p 'rsidRDefault'

        $effective = if ($runRsid) { $runRsid }
                     elseif ($paraDefault) { $paraDefault }
                     else { $paraRsid }
        if ($effective) { (Get-Session $effective).Runs++ }

        $paraSession = if ($paraRsid) { $paraRsid } else { $paraDefault }
        if ($runRsid -and $paraSession -and
            $runRsid.ToUpperInvariant() -ne $paraSession.ToUpperInvariant()) {
            $key = "$part|$($paragraphIndex[$p])|$paraSession|$runRsid".ToUpperInvariant()
            if (-not $relations.ContainsKey($key)) {
                $relations[$key] = [PSCustomObject]@{
                    Part = $part; Paragraph = $paragraphIndex[$p]
                    ParagraphRSID = $paraSession.ToUpperInvariant()
                    RunRSID = $runRsid.ToUpperInvariant()
                    Occurrences = 0; Text = Get-ParagraphText $p
                }
            }
            $relations[$key].Occurrences++
        }
    }

    # Tracked changes carry real dates; attach them to their RSIDs.
    foreach ($change in $doc.SelectNodes(
        "//*[local-name()='ins' or local-name()='del' or local-name()='moveFrom' or local-name()='moveTo']")) {
        $date = Convert-ReportDate (Get-Attr $change 'date')
        if (-not $date) { continue }

        foreach ($node in $change.SelectNodes('. | .//*')) {
            foreach ($attr in $node.Attributes) {
                if ($attr.LocalName -like 'rsid*' -and $attr.Value) {
                    $session = Get-Session $attr.Value
                    if (-not $session.Dates.Contains($date)) { $session.Dates.Add($date) }
                }
            }
        }
    }
}

if ($sessions.Count -eq 0) {
    Write-Host "`nNo RSIDs found in '$folder'." -ForegroundColor Yellow

    $appXml = Join-Path $folder 'docProps\app.xml'
    if (Test-Path -LiteralPath $appXml -PathType Leaf) {
        try {
            [xml]$app = Get-Content -LiteralPath $appXml -Raw
            $application = $app.SelectSingleNode("//*[local-name()='Application']")
            if ($application) { Write-Host "Producer: $($application.InnerText)" -ForegroundColor Yellow }
        }
        catch { }
    }
    Write-Host 'Hint: LibreOffice does not write w:rsid attributes. Save with Word first.' `
        -ForegroundColor Yellow
    return
}

# ---------------------------------------------------------------------------
# 3. Order the sessions
# ---------------------------------------------------------------------------
# Numeric RSID order is only a heuristic; flag where it disagrees.
$settingsSessions = @(
    $sessions.Values |
        Where-Object { -not $_.Root -and $null -ne $_.Order } |
        Sort-Object Order
)
$conflicts = 0
for ($i = 1; $i -lt $settingsSessions.Count; $i++) {
    if ((Get-RsidNumber $settingsSessions[$i].RSID) -lt
        (Get-RsidNumber $settingsSessions[$i - 1].RSID)) {
        $settingsSessions[$i].Conflict = $true
        $settingsSessions[$i - 1].Conflict = $true
        $conflicts++
    }
}

$ordered = @($sessions.Values | Sort-Object { Get-OrderKey $_ })
$timelineRows = @()
for ($i = 0; $i -lt $ordered.Count; $i++) {
    $session   = $ordered[$i]
    $firstDate = Get-FirstDate $session
    $kinds = ($session.Kinds.GetEnumerator() | Sort-Object Key |
        ForEach-Object { "$($_.Key)=$($_.Value)" }) -join '; '

    $timelineRows += [PSCustomObject]@{
        Rank          = $i + 1
        RSID          = $session.RSID
        FirstTracked  = if ($firstDate) { $firstDate.ToString('yyyy-MM-dd HH:mm:ss') } else { '' }
        Confidence    = if ($firstDate) { 'high' }
                        elseif ($session.Root -or $null -ne $session.Order) { 'medium' }
                        else { 'low' }
        InDocument    = ($session.Occurrences -gt 0 -or $session.Runs -gt 0)
        OrderConflict = $session.Conflict
        SettingsOrder = if ($null -ne $session.Order) { $session.Order } else { '' }
        Occurrences   = $session.Occurrences
        Runs          = $session.Runs
        Paragraphs    = $session.Paragraphs.Count
        Kinds         = $kinds
        Parts         = (($session.Parts.Keys | Sort-Object) -join '; ')
        SampleText    = $session.Text
    }
}

# ---------------------------------------------------------------------------
# 4. Paragraph/run relations
# ---------------------------------------------------------------------------
$relationRows = @()
foreach ($relation in ($relations.Values | Sort-Object Part, Paragraph)) {
    $paragraphSession = $sessions[$relation.ParagraphRSID]
    $runSession       = $sessions[$relation.RunRSID]
    $paragraphDate    = Get-FirstDate $paragraphSession
    $runDate          = Get-FirstDate $runSession

    if ($paragraphDate -and $runDate -and $paragraphDate -ne $runDate) {
        $direction  = if ($runDate -gt $paragraphDate) { 'run newer' } else { 'paragraph newer' }
        $confidence = 'high'
    }
    else {
        $paragraphKey = Get-OrderKey $paragraphSession
        $runKey       = Get-OrderKey $runSession
        if ($runKey -gt $paragraphKey) { $direction = 'run newer'; $confidence = 'medium' }
        elseif ($runKey -lt $paragraphKey) { $direction = 'paragraph newer'; $confidence = 'medium' }
        else { $direction = 'unknown'; $confidence = 'low' }
    }

    $relationRows += [PSCustomObject]@{
        Part          = $relation.Part
        Paragraph     = $relation.Paragraph
        ParagraphRSID = $relation.ParagraphRSID
        RunRSID       = $relation.RunRSID
        Direction     = $direction
        Confidence    = $confidence
        Occurrences   = $relation.Occurrences
        Text          = $relation.Text
    }
}

# ---------------------------------------------------------------------------
# 5. CSV output
# ---------------------------------------------------------------------------
function Write-Csv($Rows, [string]$Path, [string[]]$Columns) {
    if ($Rows.Count -eq 0) {
        $header = ($Columns | ForEach-Object { '"' + $_ + '"' }) -join ','
        [System.IO.File]::WriteAllText($Path, $header + "`n",
            [System.Text.UTF8Encoding]::new($false))
        return
    }
    $Rows | Select-Object $Columns |
        Export-Csv -LiteralPath $Path -NoTypeInformation -Encoding utf8
}

$timelineFile  = Join-Path $folder 'timeline.csv'
$relationsFile = Join-Path $folder 'timeline-relations.csv'

Write-Csv $timelineRows $timelineFile @(
    'Rank', 'RSID', 'FirstTracked', 'Confidence', 'InDocument', 'OrderConflict',
    'SettingsOrder', 'Occurrences', 'Runs', 'Paragraphs', 'Kinds', 'Parts', 'SampleText'
)
Write-Csv $relationRows $relationsFile @(
    'Part', 'Paragraph', 'ParagraphRSID', 'RunRSID', 'Direction',
    'Confidence', 'Occurrences', 'Text'
)

# ---------------------------------------------------------------------------
# 6. Console summary
# ---------------------------------------------------------------------------
$rootSession = $sessions.Values | Where-Object Root | Select-Object -First 1
$docOnly     = @($sessions.Values | Where-Object {
    $null -eq $_.Order -and -not $_.Root
}).Count
$withDates   = @($sessions.Values | Where-Object { $_.Dates.Count -gt 0 }).Count
$unused      = @($timelineRows | Where-Object { -not $_.InDocument }).Count

Write-Host "`nTimeline for: $folder" -ForegroundColor Cyan
Write-Host "Parts: $partsScanned, settings entries: $settingsCount, distinct RSIDs: $($sessions.Count)"
Write-Host "Root: $(if ($rootSession) { $rootSession.RSID } else { 'none' }), document-only: $docOnly, with dates: $withDates"
Write-Host "Order conflicts: $conflicts, unused (settings only): $unused, relations: $($relationRows.Count)`n"

$consoleRows = @($timelineRows | Where-Object { $IncludeUnused -or $_.InDocument })
$shown = @($consoleRows | Select-Object -First ([Math]::Max(1, $MaxConsoleRows)))
if ($shown.Count -gt 0) {
    $shown | Format-Table Rank, RSID, FirstTracked, Runs, Paragraphs, Confidence, OrderConflict -AutoSize |
        Out-String -Width 200 | Write-Host
    if ($consoleRows.Count -gt $shown.Count) {
        Write-Host "... $($consoleRows.Count - $shown.Count) more rows in timeline.csv" `
            -ForegroundColor DarkGray
    }
}

Write-Host "`nRank follows rsidRoot and settings.xml order; dates come from tracked changes." `
    -ForegroundColor DarkGray
Write-Host 'Unused RSIDs are hidden in the console; use -IncludeUnused or read timeline.csv.' `
    -ForegroundColor DarkGray
Write-Host "`nSaved: $timelineFile`nSaved: $relationsFile`n"
Read-Host 'Press Enter to return to the menu'
