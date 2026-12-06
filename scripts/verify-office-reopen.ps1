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
    [string]$PptxPath
)

$ErrorActionPreference = 'Stop'

# Returns $true when officecli is absent or reports no errors.
function Invoke-OfficeCliValidate([string]$Path) {
    if (-not (Get-Command officecli -ErrorAction SilentlyContinue)) {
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
        Write-Output ('  paragraphs={0}, bookmarks={1}, revisions={2}, comments={3}, tables={4}' -f $doc.Paragraphs.Count, $doc.Bookmarks.Count, $doc.Revisions.Count, $doc.Comments.Count, $doc.Tables.Count)
    } finally {
        if ($doc) { $doc.Close($false) }
        Close-OfficeApp $word $word.Documents.Count
    }
}

function Test-Pptx([string]$Path) {
    # PowerPoint refuses Visible = false; WithWindow = 0 keeps the presentation hidden instead.
    $ppt = New-Object -ComObject PowerPoint.Application
    $pres = $null
    try {
        $ppt.DisplayAlerts = 1 # ppAlertsNone
        $pres = $ppt.Presentations.Open($Path, -1, 0, 0)
        foreach ($slide in $pres.Slides) {
            $text = ($slide.Shapes | Where-Object { $_.HasTextFrame -eq -1 } | ForEach-Object { $_.TextFrame.TextRange.Text }) -join ' | '
            $notes = ''
            if ($slide.HasNotesPage) {
                $notes = ($slide.NotesPage.Shapes | Where-Object { $_.Type -eq 14 -and $_.PlaceholderFormat.Type -eq 2 } | ForEach-Object { $_.TextFrame.TextRange.Text }) -join ' '
            }
            Write-Output ("  slide {0}: text='{1}', notes='{2}'" -f $slide.SlideIndex, $text, $notes)
        }
        Write-Output ('  slides={0}' -f $pres.Slides.Count)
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
