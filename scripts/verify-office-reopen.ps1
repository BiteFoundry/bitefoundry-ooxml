<#
.SYNOPSIS
Checks that edited .xlsx/.docx/.pptx files reopen cleanly in real Microsoft Office.

.DESCRIPTION
For each path passed, runs `officecli validate` (then `officecli close`) when officecli is on
PATH, and opens the file read-only through Excel / Word / PowerPoint COM (Office16) with alerts
off, printing a short summary. Exits 1 if any file fails.

.EXAMPLE
pwsh -File scripts\verify-office-reopen.ps1 -XlsxPath out\budget_kr.xlsx -DocxPath out\contract_kr.docx -PptxPath out\deck_kr.pptx
#>
param(
    [string]$XlsxPath,
    [string]$DocxPath,
    [string]$PptxPath,
    [switch]$RequireOfficeCli,
    [hashtable]$DocxExpectBookmarks,
    [hashtable]$DocxExpectTableCells,
    [hashtable]$DocxExpectTableDims,
    [hashtable]$DocxExpectCounts,
    [int]$PptxExpectSlides,
    [hashtable]$PptxExpectText,
    [hashtable]$PptxExpectNotes
)

$ErrorActionPreference = 'Stop'

# Returns $true when officecli reports no errors (or is absent unless -RequireOfficeCli is set).
function Invoke-OfficeCliValidate([string]$Path) {
    if (-not (Get-Command officecli -ErrorAction SilentlyContinue)) {
        if ($RequireOfficeCli) {
            throw 'officecli is not on PATH (required by -RequireOfficeCli)'
        }
        Write-Host '  officecli: not on PATH, skipped'
        return $true
    }
    $out = & { $ErrorActionPreference = 'Continue'; officecli validate $Path 2>&1 } | Out-String
    & { $ErrorActionPreference = 'Continue'; officecli close $Path *> $null }
    Write-Host ('  officecli: ' + $out.Trim())
    # officecli exits 0 even for malformed XML, so judge by its report text.
    return $out -match 'no errors found'
}

function Close-OfficeApp($App, [int]$OpenCount) {
    # PowerPoint (and sometimes Word) reuse a running instance; never quit one the user still has documents open in.
    if ($OpenCount -eq 0) { $App.Quit() }
}

function Test-Xlsx([string]$Path) {
    $excel = New-Object -ComObject Excel.Application
    $wb = $null
    try {
        $excel.Visible = $false
        $excel.DisplayAlerts = $false
        $wb = $excel.Workbooks.Open($Path, 0, $true)
        foreach ($ws in $wb.Worksheets) {
            Write-Output ('  sheet {0}: used={1}, values={2}, charts={3}' -f $ws.Name, $ws.UsedRange.Address($false, $false), $excel.WorksheetFunction.CountA($ws.UsedRange), $ws.ChartObjects().Count)
        }
        Write-Output ('  sheets={0}, chartsheets={1}' -f $wb.Worksheets.Count, $wb.Charts.Count)
    } finally {
        if ($wb) { $wb.Close($false) }
        Close-OfficeApp $excel $excel.Workbooks.Count
    }
}

function Test-Docx([string]$Path) {
    $word = New-Object -ComObject Word.Application
    $doc = $null
    try {
        $word.Visible = $false
        $word.DisplayAlerts = 0 # wdAlertsNone
        $doc = $word.Documents.Open($Path, $false, $true, $false)
        $counts = @{
            Paragraphs   = $doc.Paragraphs.Count
            Bookmarks    = $doc.Bookmarks.Count
            Revisions    = $doc.Revisions.Count
            Comments     = $doc.Comments.Count
            Tables       = $doc.Tables.Count
            InlineShapes = $doc.InlineShapes.Count
        }
        Write-Output ('  paragraphs={0}, bookmarks={1}, revisions={2}, comments={3}, tables={4}, inline_shapes={5}' -f $counts.Paragraphs, $counts.Bookmarks, $counts.Revisions, $counts.Comments, $counts.Tables, $counts.InlineShapes)
        if ($DocxExpectCounts) {
            foreach ($k in $DocxExpectCounts.Keys) {
                $actual = $counts[$k]
                $expected = $DocxExpectCounts[$k]
                if ($actual -ne $expected) {
                    throw "docx count mismatch for ${k}: expected $expected, got $actual"
                }
            }
        }
        if ($DocxExpectTableDims) {
            foreach ($tKey in $DocxExpectTableDims.Keys) {
                $t = [int]$tKey
                $tbl = $doc.Tables.Item($t)
                $actual = '{0}x{1}' -f $tbl.Rows.Count, $tbl.Columns.Count
                $expected = $DocxExpectTableDims[$tKey]
                Write-Output ("  table({0}) dims={1}" -f $t, $actual)
                if ($actual -ne $expected) {
                    throw "table($t) dims mismatch: expected '$expected', got '$actual'"
                }
            }
        }
        if ($DocxExpectBookmarks) {
            foreach ($name in $DocxExpectBookmarks.Keys) {
                if (-not $doc.Bookmarks.Exists($name)) {
                    throw "missing expected bookmark '$name'"
                }
                $actual = $doc.Bookmarks.Item($name).Range.Text
                $expected = $DocxExpectBookmarks[$name]
                Write-Output ("  bookmark {0}='{1}'" -f $name, $actual)
                if ($actual -ne $expected) {
                    throw "bookmark '$name' mismatch: expected '$expected', got '$actual'"
                }
            }
        }
        if ($DocxExpectTableCells) {
            foreach ($coord in $DocxExpectTableCells.Keys) {
                $parts = $coord -split ','
                $t = [int]$parts[0]; $r = [int]$parts[1]; $c = [int]$parts[2]
                $actual = ($doc.Tables.Item($t).Cell($r, $c).Range.Text -replace "[\r\a]+$", '')
                $expected = $DocxExpectTableCells[$coord]
                Write-Output ("  table({0})[{1},{2}]='{3}'" -f $t, $r, $c, $actual)
                if ($actual -notlike "*$expected*") {
                    throw "table($t) cell($r,$c) expected to contain '$expected', got '$actual'"
                }
            }
        }
    } finally {
        if ($doc) { $doc.Close($false) }
        Close-OfficeApp $word $word.Documents.Count
    }
}

$checkSlideCount = $PSBoundParameters.ContainsKey('PptxExpectSlides')

function Assert-PptxContent([string]$Kind, [hashtable]$Actual, [hashtable]$Expected) {
    foreach ($key in $Expected.Keys) {
        $index = [int]$key
        if (-not $Actual.ContainsKey($index)) {
            throw "pptx $Kind expectation refers to missing slide $index (1-based)"
        }
        $substring = [string]$Expected[$key]
        if (-not $Actual[$index].Contains($substring)) {
            throw "pptx slide $index $Kind mismatch: expected to contain '$substring', got '$($Actual[$index])'"
        }
    }
}

function Test-Pptx([string]$Path) {
    # PowerPoint refuses Visible = false; WithWindow = 0 keeps the presentation hidden instead.
    $ppt = New-Object -ComObject PowerPoint.Application
    $pres = $null
    try {
        $ppt.DisplayAlerts = 1 # ppAlertsNone
        $pres = $ppt.Presentations.Open($Path, -1, 0, 0)
        $slideText = @{}
        $slideNotes = @{}
        foreach ($slide in $pres.Slides) {
            $text = ($slide.Shapes | Where-Object { $_.HasTextFrame -eq -1 } | ForEach-Object { $_.TextFrame.TextRange.Text }) -join ' | '
            $notes = ''
            if ($slide.HasNotesPage) {
                $notes = ($slide.NotesPage.Shapes | Where-Object { $_.Type -eq 14 -and $_.PlaceholderFormat.Type -eq 2 } | ForEach-Object { $_.TextFrame.TextRange.Text }) -join ' '
            }
            $slideText[$slide.SlideIndex] = $text
            $slideNotes[$slide.SlideIndex] = $notes
            Write-Output ("  slide {0}: text='{1}', notes='{2}'" -f $slide.SlideIndex, $text, $notes)
        }
        Write-Output ('  slides={0}' -f $pres.Slides.Count)
        if ($checkSlideCount -and $pres.Slides.Count -ne $PptxExpectSlides) {
            throw "pptx slide count mismatch: expected $PptxExpectSlides, got $($pres.Slides.Count)"
        }
        Assert-PptxContent 'text' $slideText $PptxExpectText
        Assert-PptxContent 'notes' $slideNotes $PptxExpectNotes
    } finally {
        if ($pres) { $pres.Close() }
        Close-OfficeApp $ppt $ppt.Presentations.Count
    }
}

$checks = @(
    @{ Path = $XlsxPath; Test = ${function:Test-Xlsx} },
    @{ Path = $DocxPath; Test = ${function:Test-Docx} },
    @{ Path = $PptxPath; Test = ${function:Test-Pptx} }
) | Where-Object { $_.Path }

if (-not $checks) {
    Write-Error 'Pass at least one of -XlsxPath, -DocxPath, -PptxPath.' -ErrorAction Continue
    exit 2
}

$failed = 0
foreach ($check in $checks) {
    Write-Output "=== $($check.Path)"
    try {
        $full = (Resolve-Path -LiteralPath $check.Path).Path
        $valid = Invoke-OfficeCliValidate $full
        & $check.Test $full
        if (-not $valid) { throw 'officecli validate reported errors' }
        Write-Output '  PASS'
    } catch {
        Write-Output "  FAIL: $($_.Exception.Message)"
        $failed++
    } finally {
        # Release the COM wrappers the check left behind so the Office process exits now, not at script end.
        [GC]::Collect()
        [GC]::WaitForPendingFinalizers()
    }
}

if ($failed) {
    Write-Output "$failed file(s) failed."
    exit 1
}
Write-Output 'All files reopened cleanly.'
