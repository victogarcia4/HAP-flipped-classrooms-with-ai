$ErrorActionPreference = "Stop"

$root = "C:\Users\skint\Desktop\Flipping the AP Classroom"
$unit = Join-Path $root "BIOL2402\lecture_activities\Unit_5"
$source = Join-Path $unit "BIOL2402-CH13-fliiped_Activities.md"
$template = Join-Path $root "flipping_human_AP\lecture_activities\Unit_1\BIOL2251-CH1-Flipped_Activities.docx"

$docxOut = Join-Path $unit "BIOL2402-CH13-Endocrine_System-Instructor_Guide.docx"
$pptxOut = Join-Path $unit "BIOL2402-CH13-Endocrine_System-Student_Slides.pptx"
$pdfOut = Join-Path $unit "BIOL2402-CH13-Endocrine_System-Student_Version.pdf"
$htmlOut = Join-Path $unit "BIOL2402-CH13-Endocrine_System-Student_Website.html"

$raw = Get-Content -Raw -Path $source
$lines = $raw -split "`r?`n"

function Clean-Inline($text) {
    if ($null -eq $text) { return "" }
    $s = [string]$text
    $s = $s -replace "\*\*(.*?)\*\*", '$1'
    $s = $s -replace '`([^`]*)`', '$1'
    $s = $s -replace "^\s*>\s?", ""
    return $s.Trim()
}

function Escape-Html($text) {
    return [System.Net.WebUtility]::HtmlEncode([string]$text)
}

function Get-Section($startPattern, $endPattern) {
    $start = -1
    for ($i = 0; $i -lt $lines.Count; $i++) {
        if ($lines[$i] -match $startPattern) { $start = $i; break }
    }
    if ($start -lt 0) { return @() }
    $end = $lines.Count
    for ($i = $start + 1; $i -lt $lines.Count; $i++) {
        if ($lines[$i] -match $endPattern) { $end = $i; break }
    }
    return $lines[$start..($end - 1)]
}

function Parse-Activities {
    $acts = New-Object System.Collections.Generic.List[object]
    $current = $null
    $field = ""
    foreach ($line in $lines) {
        if ($line -match "^#\s+(\d+)\.\s+(.+)$") {
            if ($null -ne $current) { $acts.Add($current) }
            $current = [ordered]@{
                Number = [int]$Matches[1]
                Title = Clean-Inline $Matches[2]
                Objective = ""
                Bloom = ""
                Format = ""
                Duration = ""
                Description = ""
                Key = New-Object System.Collections.Generic.List[string]
                Cases = New-Object System.Collections.Generic.List[string]
                Concept = ""
            }
            $field = ""
            continue
        }
        if ($null -eq $current) { continue }
        if ($line -match "^\*\*Learning Objective\(s\):\*\*\s*(.+)$") { $current.Objective = Clean-Inline $Matches[1]; $field = "Objective"; continue }
        if ($line -match "^\*\*Bloom's Level\(s\):\*\*\s*(.+)$") { $current.Bloom = Clean-Inline $Matches[1]; $field = "Bloom"; continue }
        if ($line -match "^\*\*Format:\*\*\s*(.+)$") { $current.Format = Clean-Inline $Matches[1]; $field = "Format"; continue }
        if ($line -match "^\*\*Duration:\*\*\s*(.+)$") { $current.Duration = Clean-Inline $Matches[1]; $field = "Duration"; continue }
        if ($line -match "^\*\*Description:\*\*\s*(.+)$") { $current.Description = Clean-Inline $Matches[1]; $field = "Description"; continue }
        if ($line -match "^\*\*Instructor Key") { $field = "Key"; continue }
        if ($line -match "^\*\*Cases:\*\*") { $field = "Cases"; continue }
        if ($line -match "^\*\*Key Concept:\*\*|^\*\*Integration Point:\*\*|^\*\*Key Distinction:\*\*|^\*\*Common Error:\*\*|^\*\*Feedback Connection:\*\*|^\*\*Clinical Reasoning:\*\*") { $field = "Concept"; continue }
        if ($line -match "^---\s*$") { $field = ""; continue }
        if ($line.Trim().Length -eq 0) { continue }
        $clean = Clean-Inline $line
        if ($clean.Length -eq 0) { continue }
        switch ($field) {
            "Description" { $current.Description = ($current.Description + " " + $clean).Trim() }
            "Key" { $current.Key.Add($clean) }
            "Cases" { $current.Cases.Add($clean) }
            "Concept" {
                if ($current.Concept.Length -eq 0) { $current.Concept = $clean }
                else { $current.Concept = ($current.Concept + " " + $clean).Trim() }
            }
        }
    }
    if ($null -ne $current) { $acts.Add($current) }
    return $acts
}

$activities = Parse-Activities
$summaryLines = Get-Section "^## Executive Summary" "^## HAPS-Aligned"
$summary = (($summaryLines | Where-Object { $_ -notmatch "^##|^---$" -and $_.Trim().Length -gt 0 }) | ForEach-Object { Clean-Inline $_ }) -join "`n`n"

function Add-WordParagraph($doc, $text, $styleName = $null) {
    $p = $doc.Paragraphs.Add()
    $p.Range.Text = [string]$text
    if ($styleName) {
        try { $p.Range.Style = $styleName } catch {}
    }
    $p.Range.InsertParagraphAfter()
    return $p
}

function Add-WordBullets($doc, $items) {
    foreach ($item in $items) {
        if ([string]::IsNullOrWhiteSpace($item)) { continue }
        $p = Add-WordParagraph $doc (Clean-Inline $item)
        $p.Range.ListFormat.ApplyBulletDefault()
    }
}

function Build-InstructorDoc {
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    try {
        if (Test-Path $template) {
            $doc = $word.Documents.Add($template)
            $doc.Content.Delete()
        } else {
            $doc = $word.Documents.Add()
        }

        Add-WordParagraph $doc "BIOL 2402 - Chapter 13: Endocrine System" "Title" | Out-Null
        Add-WordParagraph $doc "Flipped Lecture Activities | Instructor Guide" "Subtitle" | Out-Null
        Add-WordParagraph $doc "Lone Star College | Human Anatomy & Physiology II" | Out-Null
        Add-WordParagraph $doc "Source file: BIOL2402-CH13-fliiped_Activities.md" | Out-Null
        Add-WordParagraph $doc "Executive Summary" "Heading 1" | Out-Null
        foreach ($para in ($summary -split "`n`n")) { Add-WordParagraph $doc $para | Out-Null }

        Add-WordParagraph $doc "Activity Quick Index" "Heading 1" | Out-Null
        $table = $doc.Tables.Add($doc.Paragraphs.Last.Range, $activities.Count + 1, 5)
        $table.Borders.Enable = 1
        $headers = @("#", "Activity", "Duration", "Format", "Bloom")
        for ($c = 1; $c -le 5; $c++) { $table.Cell(1, $c).Range.Text = $headers[$c - 1] }
        $r = 2
        foreach ($a in $activities) {
            $table.Cell($r, 1).Range.Text = [string]$a.Number
            $table.Cell($r, 2).Range.Text = $a.Title
            $table.Cell($r, 3).Range.Text = $a.Duration
            $table.Cell($r, 4).Range.Text = $a.Format
            $table.Cell($r, 5).Range.Text = $a.Bloom
            $r++
        }
        $doc.Paragraphs.Add() | Out-Null

        Add-WordParagraph $doc "Instructor Activity Guide" "Heading 1" | Out-Null
        foreach ($a in $activities) {
            Add-WordParagraph $doc ("{0}. {1}" -f $a.Number, $a.Title) "Heading 2" | Out-Null
            Add-WordParagraph $doc ("Learning Objective(s): " + $a.Objective) | Out-Null
            Add-WordParagraph $doc ("Bloom's Level(s): " + $a.Bloom) | Out-Null
            Add-WordParagraph $doc ("Format: " + $a.Format) | Out-Null
            Add-WordParagraph $doc ("Duration: " + $a.Duration) | Out-Null
            Add-WordParagraph $doc "Description" "Heading 3" | Out-Null
            Add-WordParagraph $doc $a.Description | Out-Null
            if ($a.Cases.Count -gt 0) {
                Add-WordParagraph $doc "Cases" "Heading 3" | Out-Null
                Add-WordBullets $doc $a.Cases
            }
            if ($a.Key.Count -gt 0) {
                Add-WordParagraph $doc "Instructor Key" "Heading 3" | Out-Null
                Add-WordBullets $doc $a.Key
            }
            if ($a.Concept.Length -gt 0) {
                Add-WordParagraph $doc "Teaching Emphasis" "Heading 3" | Out-Null
                Add-WordParagraph $doc $a.Concept | Out-Null
            }
        }

        Add-WordParagraph $doc "Implementation Notes" "Heading 1" | Out-Null
        Add-WordParagraph $doc "Use this instructor guide as the answer-key and facilitation copy. Student-facing products remove detailed keys and emphasize prompts, pathways, and discussion structure." | Out-Null
        $doc.SaveAs2($docxOut, 16)
        $doc.Close()
    } finally {
        $word.Quit()
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null
    }
}

function Add-PptText($slide, $text, $x, $y, $w, $h, $size, $bold = $false, $fill = $null, $fontColor = 0) {
    $shape = $slide.Shapes.AddShape(1, $x, $y, $w, $h)
    $shape.Line.ForeColor.RGB = 0
    $shape.Line.Weight = 2.25
    if ($fill -ne $null) {
        $shape.Fill.ForeColor.RGB = $fill
    } else {
        $shape.Fill.ForeColor.RGB = 16777215
    }
    $shape.TextFrame.MarginLeft = 12
    $shape.TextFrame.MarginRight = 12
    $shape.TextFrame.MarginTop = 8
    $shape.TextFrame.MarginBottom = 8
    $shape.TextFrame.TextRange.Text = [string]$text
    $shape.TextFrame.TextRange.Font.Name = "Aptos Display"
    $shape.TextFrame.TextRange.Font.Size = $size
    $shape.TextFrame.TextRange.Font.Bold = [int]$bold
    $shape.TextFrame.TextRange.Font.Color.RGB = $fontColor
    return $shape
}

function Build-StudentSlides {
    $ppt = New-Object -ComObject PowerPoint.Application
    $ppt.Visible = 1
    try {
        $pres = $ppt.Presentations.Add()
        $pres.PageSetup.SlideWidth = 960
        $pres.PageSetup.SlideHeight = 540
        $colors = @(65535, 52479, 16750848, 10079487, 6737151)

        $slide = $pres.Slides.Add(1, 12)
        $slide.Background.Fill.ForeColor.RGB = 16777215
        Add-PptText $slide "BIOL 2402" 44 32 180 52 24 $true 65535 | Out-Null
        Add-PptText $slide "CH13" 742 34 130 52 24 $true 52479 | Out-Null
        Add-PptText $slide "Endocrine System" 64 120 720 110 48 $true 16750848 | Out-Null
        Add-PptText $slide "Student Flipped Lecture Activities" 94 260 680 62 28 $true 10079487 | Out-Null
        Add-PptText $slide "Slow signals. Big effects. Feedback loops everywhere." 124 350 645 52 22 $false 16777215 | Out-Null

        $slideIndex = 2
        foreach ($a in $activities) {
            $slide = $pres.Slides.Add($slideIndex, 12)
            $slide.Background.Fill.ForeColor.RGB = 16777215
            $accent = $colors[($a.Number - 1) % $colors.Count]
            Add-PptText $slide ("Activity {0}" -f $a.Number) 34 24 165 44 20 $true $accent | Out-Null
            Add-PptText $slide $a.Title 56 82 820 76 34 $true 16777215 | Out-Null
            Add-PptText $slide ("{0} | {1}" -f $a.Duration, $a.Format) 620 24 282 44 18 $true 10079487 | Out-Null
            Add-PptText $slide ("Objective: " + $a.Objective) 58 178 820 64 18 $false 16777215 | Out-Null
            $desc = $a.Description
            if ($desc.Length -gt 360) { $desc = $desc.Substring(0, 357) + "..." }
            Add-PptText $slide $desc 58 260 540 150 19 $false 16777215 | Out-Null
            $prompt = if ($a.Concept.Length -gt 0) { $a.Concept } elseif ($a.Cases.Count -gt 0) { ($a.Cases | Select-Object -First 3) -join "`n" } else { "Build the pathway, label the parts, and be ready to explain the feedback." }
            if ($prompt.Length -gt 260) { $prompt = $prompt.Substring(0, 257) + "..." }
            Add-PptText $slide ("Focus: " + $prompt) 630 260 250 150 18 $true $accent | Out-Null
            Add-PptText $slide ("Bloom: " + $a.Bloom) 58 440 360 42 17 $true 52479 | Out-Null
            Add-PptText $slide "No devices: paper, pens, diagrams, discussion." 440 440 440 42 17 $true 16777215 | Out-Null
            $slideIndex++
        }

        $slide = $pres.Slides.Add($slideIndex, 12)
        $slide.Background.Fill.ForeColor.RGB = 16777215
        Add-PptText $slide "Synthesis Check" 58 58 760 88 44 $true 65535 | Out-Null
        Add-PptText $slide "Can you locate the disrupted level?" 92 180 710 64 30 $true 16750848 | Out-Null
        Add-PptText $slide "Hormone synthesis -> release -> transport -> receptor -> target-cell signaling -> feedback control" 92 280 720 84 24 $true 16777215 | Out-Null
        Add-PptText $slide "Use this sequence on every endocrine case." 240 404 480 50 22 $true 10079487 | Out-Null

        $pres.SaveAs($pptxOut)
        $pres.ExportAsFixedFormat($pdfOut, 2)
        $pres.Close()
    } finally {
        $ppt.Quit()
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($ppt) | Out-Null
    }
}

function Build-Html {
    $cards = New-Object System.Collections.Generic.List[string]
    foreach ($a in $activities) {
        $keyPreview = ""
        if ($a.Concept.Length -gt 0) { $keyPreview = $a.Concept }
        elseif ($a.Cases.Count -gt 0) { $keyPreview = (($a.Cases | Select-Object -First 2) -join " ") }
        else { $keyPreview = "Create a pathway, compare examples, and prepare to explain your reasoning." }
        $cards.Add(@"
<article class="activity-card" data-bloom="$(Escape-Html $a.Bloom)" data-format="$(Escape-Html $a.Format)">
  <div class="card-top">
    <span class="stamp">Activity $($a.Number)</span>
    <span class="duration">$(Escape-Html $a.Duration)</span>
  </div>
  <h3>$(Escape-Html $a.Title)</h3>
  <p class="objective">$(Escape-Html $a.Objective)</p>
  <p>$(Escape-Html $a.Description)</p>
  <div class="meta">
    <span>$(Escape-Html $a.Format)</span>
    <span>$(Escape-Html $a.Bloom)</span>
  </div>
  <details>
    <summary>Student focus</summary>
    <p>$(Escape-Html $keyPreview)</p>
  </details>
</article>
"@)
    }

    $nav = ($activities | ForEach-Object { "<a href='#activity-$($_.Number)'>$($_.Number)</a>" }) -join ""
    $html = @"
<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>BIOL 2402 CH13 Endocrine System | Student Activities</title>
  <style>
    :root {
      --ink: #080808;
      --paper: #fffdf4;
      --hot: #ff4fd8;
      --acid: #d6ff37;
      --cyan: #23d8ff;
      --orange: #ff8b2b;
      --violet: #8a5cff;
    }
    * { box-sizing: border-box; }
    body {
      margin: 0;
      font-family: Arial, Helvetica, sans-serif;
      background:
        linear-gradient(90deg, rgba(0,0,0,.06) 1px, transparent 1px),
        linear-gradient(rgba(0,0,0,.06) 1px, transparent 1px),
        var(--paper);
      background-size: 28px 28px;
      color: var(--ink);
    }
    header {
      min-height: 78vh;
      padding: 34px clamp(18px, 5vw, 68px);
      display: grid;
      align-content: center;
      border-bottom: 5px solid var(--ink);
      background: linear-gradient(135deg, var(--acid) 0 34%, var(--cyan) 34% 68%, var(--hot) 68%);
    }
    .label, .stamp, .duration, .meta span, nav a {
      display: inline-flex;
      align-items: center;
      border: 3px solid var(--ink);
      box-shadow: 5px 5px 0 var(--ink);
      background: white;
      padding: 8px 12px;
      font-weight: 900;
      text-transform: uppercase;
    }
    h1 {
      max-width: 980px;
      margin: 28px 0 18px;
      font-size: clamp(48px, 10vw, 112px);
      line-height: .9;
      letter-spacing: 0;
      text-transform: uppercase;
    }
    .subtitle {
      max-width: 780px;
      border: 4px solid var(--ink);
      background: white;
      box-shadow: 9px 9px 0 var(--ink);
      padding: 20px;
      font-size: clamp(18px, 2.2vw, 26px);
      font-weight: 800;
    }
    nav {
      position: sticky;
      top: 0;
      z-index: 10;
      display: flex;
      gap: 10px;
      overflow-x: auto;
      padding: 14px;
      border-bottom: 4px solid var(--ink);
      background: var(--paper);
    }
    nav a {
      min-width: 42px;
      justify-content: center;
      color: var(--ink);
      text-decoration: none;
      box-shadow: 3px 3px 0 var(--ink);
      background: var(--acid);
    }
    main { padding: clamp(18px, 4vw, 52px); }
    .intro {
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(240px, 1fr));
      gap: 18px;
      margin-bottom: 28px;
    }
    .panel {
      border: 4px solid var(--ink);
      background: white;
      box-shadow: 8px 8px 0 var(--ink);
      padding: 18px;
    }
    .panel h2 { margin: 0 0 10px; font-size: 28px; }
    .activity-grid {
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(290px, 1fr));
      gap: 24px;
    }
    .activity-card {
      border: 4px solid var(--ink);
      background: white;
      box-shadow: 9px 9px 0 var(--ink);
      padding: 18px;
      transition: transform .16s ease, box-shadow .16s ease;
    }
    .activity-card:nth-child(5n+1) { background: #fff; }
    .activity-card:nth-child(5n+2) { background: #fff5a8; }
    .activity-card:nth-child(5n+3) { background: #dffcff; }
    .activity-card:nth-child(5n+4) { background: #ffe1f6; }
    .activity-card:nth-child(5n) { background: #e8ddff; }
    .activity-card:hover {
      transform: translate(-3px, -3px);
      box-shadow: 13px 13px 0 var(--ink);
    }
    .card-top, .meta {
      display: flex;
      flex-wrap: wrap;
      gap: 10px;
      justify-content: space-between;
      align-items: center;
    }
    .stamp { background: var(--orange); box-shadow: 3px 3px 0 var(--ink); }
    .duration { background: var(--cyan); box-shadow: 3px 3px 0 var(--ink); }
    .activity-card h3 {
      font-size: 28px;
      line-height: 1;
      margin: 18px 0 12px;
      text-transform: uppercase;
    }
    .objective {
      font-weight: 900;
      border-left: 8px solid var(--ink);
      padding-left: 12px;
    }
    .meta { justify-content: flex-start; margin: 14px 0; }
    .meta span { background: var(--acid); box-shadow: 3px 3px 0 var(--ink); font-size: 12px; }
    details {
      border-top: 3px solid var(--ink);
      padding-top: 12px;
      font-weight: 700;
    }
    summary { cursor: pointer; font-weight: 900; }
    footer {
      margin-top: 48px;
      border-top: 5px solid var(--ink);
      padding: 24px clamp(18px, 4vw, 52px);
      background: var(--ink);
      color: white;
      font-weight: 800;
    }
    @media print {
      nav { position: static; flex-wrap: wrap; }
      header { min-height: auto; }
      .activity-card { break-inside: avoid; box-shadow: none; }
    }
  </style>
</head>
<body>
  <header>
    <span class="label">BIOL 2402 | Chapter 13</span>
    <h1>Endocrine System</h1>
    <p class="subtitle">Student flipped lecture activities for hormone pathways, target cells, feedback loops, pituitary control, stress physiology, and endocrine disruption.</p>
  </header>
  <nav aria-label="Activity navigation">$nav</nav>
  <main>
    <section class="intro">
      <div class="panel"><h2>Session Flow</h2><p>Start with endocrine language, then move into hormone classes, receptors, feedback, gland pathways, stress responses, and clinical prediction.</p></div>
      <div class="panel"><h2>Materials</h2><p>Paper, pen or pencil, index cards, optional colored pencils, and pathway diagrams. No devices needed during class.</p></div>
      <div class="panel"><h2>Student Goal</h2><p>For every case, locate the stimulus, gland, hormone, target, response, and feedback signal.</p></div>
    </section>
    <section class="activity-grid">
      $($cards -join "`n")
    </section>
  </main>
  <footer>BIOL 2402 - Human Anatomy & Physiology II | CH13 Endocrine System | Student Version</footer>
</body>
</html>
"@
    Set-Content -Path $htmlOut -Value $html -Encoding UTF8
}

Build-InstructorDoc
Build-StudentSlides
Build-Html

Write-Host "Created:"
Write-Host $docxOut
Write-Host $pptxOut
Write-Host $pdfOut
Write-Host $htmlOut
