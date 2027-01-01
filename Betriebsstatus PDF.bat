@echo off
rem ==========================================================================
rem  Betriebsstatus PDF helper
rem
rem  Saves a Betriebsstatus .pptx as PDF with the PowerPoint installed on this
rem  PC, so the PDF looks exactly like the deck.
rem
rem   - Double-click: converts the newest "...Betriebsstatus....pptx" in your
rem     Downloads folder.
rem   - Or drag a .pptx onto this file to convert that one.
rem
rem  The PDF is saved next to the .pptx and opened. Nothing is sent anywhere.
rem ==========================================================================
setlocal
set "BS_FILE=%~1"
set "BS_SELF=%~f0"
echo Saving as PDF with PowerPoint ...
powershell -NoProfile -ExecutionPolicy Bypass -Command "$s = Get-Content -LiteralPath $env:BS_SELF -Raw; Invoke-Expression $s.Substring($s.LastIndexOf('#' + '#POWERSHELL'))"
if errorlevel 1 pause
exit /b

##POWERSHELL
$ErrorActionPreference = 'Stop'
try {
    if ($env:BS_FILE) {
        $pptx = (Resolve-Path -LiteralPath $env:BS_FILE).Path
    } else {
        $downloads = (New-Object -ComObject Shell.Application).NameSpace('shell:Downloads').Self.Path
        $newest = Get-ChildItem -LiteralPath $downloads -Filter '*Betriebsstatus*.pptx' |
            Where-Object { $_.Name -notlike '~$*' -and $_.Name -notmatch 'JJJJ' } |
            Sort-Object LastWriteTime -Descending | Select-Object -First 1
        if (-not $newest) { throw "No Betriebsstatus .pptx found in $downloads" }
        $pptx = $newest.FullName
    }
    if ([IO.Path]::GetExtension($pptx) -ne '.pptx') { throw "Not a .pptx file: $pptx" }
    $pdf = [IO.Path]::ChangeExtension($pptx, '.pdf')

    $ppt = New-Object -ComObject PowerPoint.Application
    $wasOpen = $ppt.Presentations.Count -gt 0       # PowerPoint already in use
    # Open(FileName, ReadOnly = true, Untitled = false, WithWindow = false)
    $pres = $ppt.Presentations.Open($pptx, -1, 0, 0)
    try { $pres.SaveAs($pdf, 32) }                  # 32 = ppSaveAsPDF
    finally { $pres.Close() }
    if (-not $wasOpen) { $ppt.Quit() }
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($ppt)

    Write-Host "PDF saved: $pdf"
    Start-Process -FilePath $pdf
} catch {
    Write-Host ""
    Write-Host "Could not make the PDF: $($_.Exception.Message)" -ForegroundColor Red
    Write-Host "Is PowerPoint installed? Is the PDF still open from an earlier run?"
    exit 1
}
