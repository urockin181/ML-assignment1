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
rem  A log of the last run is written to %TEMP%\Betriebsstatus-PDF.log
rem ==========================================================================
setlocal
title Betriebsstatus PDF
set "BS_FILE=%~1"
set "BS_SELF=%~f0"
set "BS_LOG=%TEMP%\Betriebsstatus-PDF.log"
echo Betriebsstatus PDF helper
echo.
where powershell >nul 2>nul
if errorlevel 1 (
    echo PowerShell was not found on this PC, so the PDF cannot be made here.
    echo Open the .pptx in PowerPoint and use File - Export - Create PDF instead.
    echo.
    pause
    exit /b 1
)
powershell -NoProfile -ExecutionPolicy Bypass -Command "$s = Get-Content -LiteralPath $env:BS_SELF -Raw; Invoke-Expression $s.Substring($s.LastIndexOf('#' + '#POWERSHELL'))"
if errorlevel 1 (
    echo.
    echo The PDF was not made. Details are in %BS_LOG%
)
echo.
pause
exit /b

##POWERSHELL
$ErrorActionPreference = 'Stop'
$log = $env:BS_LOG
function Say([string]$text, [string]$color = 'Gray') {
    Write-Host $text -ForegroundColor $color
    try { Add-Content -LiteralPath $log -Value $text } catch { }
}
try { Set-Content -LiteralPath $log -Value "Betriebsstatus PDF - $(Get-Date)" } catch { }
try {
    Say "PowerShell $($PSVersionTable.PSVersion), language mode: $($ExecutionContext.SessionState.LanguageMode)"
    if ($env:BS_FILE) {
        $pptx = (Resolve-Path -LiteralPath $env:BS_FILE).Path
    } else {
        $downloads = (New-Object -ComObject Shell.Application).NameSpace('shell:Downloads').Self.Path
        Say "Looking in: $downloads"
        $newest = Get-ChildItem -LiteralPath $downloads -Filter '*Betriebsstatus*.pptx' |
            Where-Object { $_.Name -notlike '~$*' -and $_.Name -notmatch 'JJJJ' } |
            Sort-Object LastWriteTime -Descending | Select-Object -First 1
        if (-not $newest) { throw "No Betriebsstatus .pptx found in $downloads - drag the .pptx onto this file instead." }
        $pptx = $newest.FullName
    }
    if ([IO.Path]::GetExtension($pptx) -ne '.pptx') { throw "Not a .pptx file: $pptx" }
    $pdf = [IO.Path]::ChangeExtension($pptx, '.pdf')
    Say "Deck: $pptx"

    # Downloaded files carry a 'from the internet' mark; PowerPoint then
    # opens them in Protected View and refuses to save them as PDF.
    try { Unblock-File -LiteralPath $pptx } catch { Say "(could not unblock the file: $($_.Exception.Message))" }

    Say "Starting PowerPoint ..."
    $ppt = New-Object -ComObject PowerPoint.Application
    $wasOpen = $ppt.Presentations.Count -gt 0       # PowerPoint already in use
    Say "Saving as PDF ..."
    # Open(FileName, ReadOnly = true, Untitled = false, WithWindow = false)
    $pres = $ppt.Presentations.Open($pptx, -1, 0, 0)
    try { $pres.SaveAs($pdf, 32) }                  # 32 = ppSaveAsPDF
    finally { $pres.Close() }
    if (-not $wasOpen) { $ppt.Quit() }
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($ppt)

    if (-not (Test-Path -LiteralPath $pdf)) { throw "PowerPoint finished but no PDF was written." }
    Say "PDF saved: $pdf" 'Green'
    Start-Process -FilePath $pdf
} catch {
    Say ""
    Say "Could not make the PDF: $($_.Exception.Message)" 'Red'
    Say "Is PowerPoint installed? Is the PDF still open from an earlier run?"
    Say "You can always open the .pptx in PowerPoint and use File - Export - Create PDF."
    exit 1
}
