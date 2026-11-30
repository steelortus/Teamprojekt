# getLanguages.ps1
# List the languages used in the document and their share of the text.
#
# The share is based on characters (including spaces) in the text runs.
# Each character is assigned to the w:val (Latin), w:eastAsia (CJK) or
# w:bidi (complex script) slot by its Unicode range. The effective language
# is resolved from direct run formatting -> run style -> paragraph
# properties -> paragraph style -> document defaults (ECMA-376 style
# hierarchy). ODF uses fo:language/style:language-* with parent styles.

$resultFolder = $env:SELECTED_RESULT_FOLDER

$counts = @{}

function Get-AttributeValue {
    param($Node, [string]$Name)

    if (-not $Node) { return $null }
    $attr = $Node.Attributes | Where-Object { $_.LocalName -eq $Name } | Select-Object -First 1
    if ($attr) { return $attr.Value }
    return $null
}

function Get-LangMap {
    param($LangNode)

    $map = @{}
    if (-not $LangNode) { return $map }
    foreach ($attr in $LangNode.Attributes) {
        switch ($attr.LocalName) {
            'val'      { $map['val'] = $attr.Value }
            'eastAsia' { $map['eastAsia'] = $attr.Value }
            'bidi'     { $map['bidi'] = $attr.Value }
        }
    }
    return $map
}

function Get-Slot {
    param([char]$Character)

    $v = [int]$Character
    # CJK / Hangul / Kana and CJK punctuation
    if (($v -ge 0x3000 -and $v -le 0x303F) -or
        ($v -ge 0x3040 -and $v -le 0x30FF) -or
        ($v -ge 0x3400 -and $v -le 0x9FFF) -or
        ($v -ge 0xAC00 -and $v -le 0xD7AF) -or
        ($v -ge 0xF900 -and $v -le 0xFAFF) -or
        $v -ge 0x20000) {
        return 'eastAsia'
    }
    # Hebrew, Arabic and other RTL / complex scripts
    if (($v -ge 0x0590 -and $v -le 0x08FF) -or
        ($v -ge 0xFB1D -and $v -le 0xFDFF) -or
        ($v -ge 0xFE70 -and $v -le 0xFEFF)) {
        return 'bidi'
    }
    return 'val'
}

function Add-Count {
    param([string]$Tag, [string]$Slot, [string]$Source, [int]$Amount)

    if (-not $Tag) { return }
    $key = $Tag.ToUpperInvariant()
    if (-not $counts.ContainsKey($key)) {
        $counts[$key] = @{ Tag = $Tag; Chars = 0; Slots = @{}; Sources = @{} }
    }
    $counts[$key].Chars += $Amount
    if (-not $counts[$key].Slots.ContainsKey($Slot)) { $counts[$key].Slots[$Slot] = 0 }
    $counts[$key].Slots[$Slot] += $Amount
    if (-not $counts[$key].Sources.ContainsKey($Source)) { $counts[$key].Sources[$Source] = 0 }
    $counts[$key].Sources[$Source] += $Amount
}

function Resolve-OoxmlLang {
    param([string]$StyleId, [string]$Slot, $StyleMap, $Defaults)

    $seen = @{}
    $id = $StyleId
    while ($id -and -not $seen.ContainsKey($id)) {
        $seen[$id] = $true
        if ($StyleMap.ContainsKey($id) -and $StyleMap[$id].Lang.ContainsKey($Slot)) {
            return $StyleMap[$id].Lang[$Slot]
        }
        $id = $StyleMap[$id].BasedOn
    }
    if ($Defaults.ContainsKey($Slot)) { return $Defaults[$Slot] }
    return $null
}

function Get-OoxmlStyleMap {
    param([xml]$Doc)

    $map = @{}
    foreach ($style in $Doc.SelectNodes("//*[local-name()='style']")) {
        $id = Get-AttributeValue $style 'styleId'
        if (-not $id) { continue }
        $basedOn = $style.SelectSingleNode("./*[local-name()='basedOn']")
        $langNode = $style.SelectSingleNode("./*[local-name()='rPr']/*[local-name()='lang']")
        $map[$id] = @{
            BasedOn = if ($basedOn) { Get-AttributeValue $basedOn 'val' } else { $null }
            Lang    = Get-LangMap $langNode
        }
    }
    return $map
}

function Count-DocxPart {
    param([string]$Path, $StyleMap, $Defaults)

    try { [xml]$doc = Get-Content -LiteralPath $Path -Raw -ErrorAction Stop }
    catch { return }

    foreach ($p in $doc.SelectNodes("//*[local-name()='p']")) {
        $pPr = $p.SelectSingleNode("./*[local-name()='pPr']")
        $pStyleNode = if ($pPr) { $pPr.SelectSingleNode("./*[local-name()='pStyle']") } else { $null }
        $pStyle = if ($pStyleNode) { Get-AttributeValue $pStyleNode 'val' } else { $null }
        $pLangNode = if ($pPr) { $pPr.SelectSingleNode("./*[local-name()='rPr']/*[local-name()='lang']") } else { $null }
        $pLang = Get-LangMap $pLangNode

        foreach ($r in $p.SelectNodes(".//*[local-name()='r']")) {
            # Skip runs inside nested paragraphs (e.g. text boxes) - they are
            # counted when that paragraph itself is visited.
            $nearestP = $r.SelectSingleNode("ancestor::*[local-name()='p'][1]")
            if ($nearestP -ne $p) { continue }

            $text = ($r.SelectNodes("./*[local-name()='t']") |
                ForEach-Object { $_.InnerText }) -join ''
            if (-not $text) { continue }

            $rPr = $r.SelectSingleNode("./*[local-name()='rPr']")
            $rStyleNode = if ($rPr) { $rPr.SelectSingleNode("./*[local-name()='rStyle']") } else { $null }
            $rStyle = if ($rStyleNode) { Get-AttributeValue $rStyleNode 'val' } else { $null }
            $rLangNode = if ($rPr) { $rPr.SelectSingleNode("./*[local-name()='lang']") } else { $null }
            $rLang = Get-LangMap $rLangNode

            foreach ($ch in $text.ToCharArray()) {
                $slot = Get-Slot $ch
                $tag = $null
                $source = ""

                if ($rLang.ContainsKey($slot)) {
                    $tag = $rLang[$slot]; $source = "direct"
                }
                if (-not $tag -and $rStyle) {
                    $tag = Resolve-OoxmlLang $rStyle $slot $StyleMap $Defaults
                    if ($tag) { $source = "run style" }
                }
                if (-not $tag -and $pLang.ContainsKey($slot)) {
                    $tag = $pLang[$slot]; $source = "paragraph"
                }
                if (-not $tag -and $pStyle) {
                    $tag = Resolve-OoxmlLang $pStyle $slot $StyleMap $Defaults
                    if ($tag) { $source = "paragraph style" }
                }
                if (-not $tag -and $Defaults.ContainsKey($slot)) {
                    $tag = $Defaults[$slot]; $source = "default"
                }
                if (-not $tag) { $tag = "unassigned"; $source = "-" }

                Add-Count $tag $slot $source 1
            }
        }
    }
}

function Get-OdfStyleMap {
    param([xml]$Doc, $Map)

    foreach ($style in $Doc.SelectNodes("//*[local-name()='style']")) {
        $name = Get-AttributeValue $style 'name'
        if (-not $name) { continue }
        $props = $style.SelectSingleNode("./*[local-name()='text-properties']")
        $lang = @{}
        if ($props) {
            $pairs = @(
                @('language', 'country', 'val'),
                @('language-asian', 'country-asian', 'eastAsia'),
                @('language-complex', 'country-complex', 'bidi')
            )
            foreach ($pair in $pairs) {
                $l = Get-AttributeValue $props $pair[0]
                $c = Get-AttributeValue $props $pair[1]
                if ($l) { $lang[$pair[2]] = if ($c) { "$l-$c" } else { $l } }
            }
            foreach ($attr in $props.Attributes) {
                if ($attr.LocalName -like 'rfc-language-tag*') {
                    $slot = if ($attr.LocalName -like '*asian*') { 'eastAsia' }
                            elseif ($attr.LocalName -like '*complex*') { 'bidi' }
                            else { 'val' }
                    $lang[$slot] = $attr.Value
                }
            }
        }
        $Map[$name] = @{
            Parent = Get-AttributeValue $style 'parent-style-name'
            Lang   = $lang
        }
    }
    return $Map
}

function Resolve-OdfLang {
    param([string]$Name, [string]$Slot, $StyleMap, $Defaults)

    $seen = @{}
    while ($Name -and -not $seen.ContainsKey($Name)) {
        $seen[$Name] = $true
        if ($StyleMap.ContainsKey($Name) -and $StyleMap[$Name].Lang.ContainsKey($Slot)) {
            return $StyleMap[$Name].Lang[$Slot]
        }
        $Name = $StyleMap[$Name].Parent
    }
    if ($Defaults.ContainsKey($Slot)) { return $Defaults[$Slot] }
    return $null
}

function Count-OdfPart {
    param([string]$Path, $StyleMap, $Defaults)

    try { [xml]$doc = Get-Content -LiteralPath $Path -Raw -ErrorAction Stop }
    catch { return }

    foreach ($node in $doc.SelectNodes("//*[local-name()='body']//text()")) {
        $text = $node.Value
        if (-not $text) { continue }

        $el = $node.ParentNode
        $styleName = $null
        while ($el -and $el.NodeType -eq 'Element') {
            $attr = $el.Attributes | Where-Object { $_.LocalName -eq 'style-name' } | Select-Object -First 1
            if ($attr) { $styleName = $attr.Value; break }
            $el = $el.ParentNode
        }

        foreach ($ch in $text.ToCharArray()) {
            $slot = Get-Slot $ch
            $tag = Resolve-OdfLang $styleName $slot $StyleMap $Defaults
            if (-not $tag) { $tag = "unassigned" }
            Add-Count $tag $slot "style" 1
        }
    }
}

if (-not $resultFolder -or
    -not (Test-Path -LiteralPath $resultFolder -PathType Container)) {
    Write-Host "No valid result folder selected." -ForegroundColor Red
}
else {
    $documentXml = Join-Path $resultFolder "word\document.xml"
    $contentXml  = Join-Path $resultFolder "content.xml"
    $filetype = ""

    if (Test-Path -LiteralPath $documentXml -PathType Leaf) {
        $filetype = "docx"

        $stylesXml = Join-Path $resultFolder "word\styles.xml"
        $styleMap = @{}
        $defaults = @{}
        if (Test-Path -LiteralPath $stylesXml -PathType Leaf) {
            [xml]$stylesDoc = Get-Content -LiteralPath $stylesXml -Raw -ErrorAction Stop
            $styleMap = Get-OoxmlStyleMap $stylesDoc
            $defaultNode = $stylesDoc.SelectSingleNode(
                "//*[local-name()='docDefaults']/*[local-name()='rPrDefault']/*[local-name()='rPr']/*[local-name()='lang']")
            $defaults = Get-LangMap $defaultNode
        }

        foreach ($file in (Get-ChildItem -LiteralPath (Join-Path $resultFolder "word") -Filter "*.xml" -File)) {
            if ($file.Name -eq "styles.xml") { continue }
            Count-DocxPart $file.FullName $styleMap $defaults
        }
    }
    elseif (Test-Path -LiteralPath $contentXml -PathType Leaf) {
        $filetype = "odt"

        $styleMap = @{}
        $defaults = @{}
        foreach ($name in @("content.xml", "styles.xml")) {
            $path = Join-Path $resultFolder $name
            if (-not (Test-Path -LiteralPath $path -PathType Leaf)) { continue }
            [xml]$doc = Get-Content -LiteralPath $path -Raw -ErrorAction Stop
            $styleMap = Get-OdfStyleMap $doc $styleMap
            if (-not $defaults.Count) {
                $defNode = $doc.SelectSingleNode(
                    "//*[local-name()='default-style'][@*[local-name()='family' and .='paragraph']]/*[local-name()='text-properties']")
                if ($defNode) {
                    $pairs = @(
                        @('language', 'country', 'val'),
                        @('language-asian', 'country-asian', 'eastAsia'),
                        @('language-complex', 'country-complex', 'bidi')
                    )
                    foreach ($pair in $pairs) {
                        $l = Get-AttributeValue $defNode $pair[0]
                        $c = Get-AttributeValue $defNode $pair[1]
                        if ($l) { $defaults[$pair[2]] = if ($c) { "$l-$c" } else { $l } }
                    }
                }
            }
        }

        Count-OdfPart $contentXml $styleMap $defaults
    }
    else {
        Write-Host "No supported document found (docx / odt only)." -ForegroundColor Red
    }

    if ($counts.Count -gt 0) {
        $total = 0
        foreach ($entry in $counts.Values) { $total += $entry.Chars }

        Write-Host ""
        Write-Host "Folder: $resultFolder"
        Write-Host "Type:   $filetype"
        Write-Host ""
        Write-Host "Share of text characters by language (including spaces):"
        Write-Host ""

        $rows = foreach ($entry in $counts.Values) {
            [PSCustomObject]@{
                Language = $entry.Tag
                Chars    = $entry.Chars
                Percent  = ("{0:N1}%" -f (100.0 * $entry.Chars / $total))
                Slots    = (($entry.Slots.GetEnumerator() | Sort-Object Name |
                    ForEach-Object { "$($_.Key):$($_.Value)" }) -join ', ')
                Sources  = (($entry.Sources.GetEnumerator() | Sort-Object Name |
                    ForEach-Object { "$($_.Key):$($_.Value)" }) -join ', ')
            }
        }

        $rows | Sort-Object Chars -Descending |
            Format-Table Language, Chars, Percent, Slots, Sources -AutoSize -Wrap |
            Out-Host

        Write-Host "Total characters counted: $total"
        $unknown = $rows | Where-Object Language -eq 'unassigned'
        if ($unknown) {
            Write-Host "Note: $($unknown.Chars) characters had no language marking anywhere in the style hierarchy." `
                -ForegroundColor Yellow
        }
    }
}

Write-Host ""
Read-Host "Press Enter to return to the menu"
