<#
.SYNOPSIS
    Automatically plays a sequence of PowerPoint presentations in slideshow mode.

.DESCRIPTION
    Opens each .pptx file (sorted by name) in full-screen slideshow mode, runs it
    for a configurable duration, then advances to the next. Designed for ignite-style
    sessions, conference tracks, or any scenario where multiple decks need to auto-rotate.

    During playback the console is minimised so the slideshow owns the screen. Interactive
    controls let the operator skip or quit at any time.

.PARAMETER PresentationFolder
    Path to the folder containing .pptx files. Defaults to the script's own directory.

.PARAMETER DurationSeconds
    How many seconds each presentation is shown. Default: 300 (5 minutes).

.PARAMETER TransitionSeconds
    Pause in seconds between presentations. Default: 10.

.PARAMETER ShowTitle
    Banner title shown in the console header. Default: "Auto Slide-Show".

.EXAMPLE
    .\Start-SlideShow.ps1 -PresentationFolder "C:\Talks\Ignite2026"
    Plays all .pptx files in the specified folder, 5 minutes each.

.EXAMPLE
    .\Start-SlideShow.ps1 -DurationSeconds 180 -TransitionSeconds 5
    Plays presentations from the script folder, 3 minutes each, 5-second transitions.
#>

param(
    [string]$PresentationFolder,
    [int]$DurationSeconds   = 300,
    [int]$TransitionSeconds = 10,
    [string]$ShowTitle      = "Auto Slide-Show"
)

# Default to the script's own folder when no path is supplied
if (-not $PresentationFolder) {
    $PresentationFolder = Split-Path -Parent $MyInvocation.MyCommand.Definition
}

# Resolve to an absolute path and validate
$PresentationFolder = (Resolve-Path -Path $PresentationFolder -ErrorAction Stop).Path

$presentations = Get-ChildItem -Path $PresentationFolder -Filter "*.pptx" | Sort-Object Name

if ($presentations.Count -eq 0) {
    Write-Host "No .pptx files found in $PresentationFolder" -ForegroundColor Red
    exit 1
}

# ── Show summary ──────────────────────────────────────────────────────────────
$totalTransitionTime = ($presentations.Count - 1) * $TransitionSeconds
$totalShowSeconds    = ($presentations.Count * $DurationSeconds) + $totalTransitionTime
$totalMins           = [math]::Floor($totalShowSeconds / 60)
$totalSecs           = $totalShowSeconds % 60

Write-Host ""
Write-Host "========================================" -ForegroundColor Cyan
Write-Host "   $ShowTitle" -ForegroundColor Cyan
Write-Host "========================================" -ForegroundColor Cyan
Write-Host ""
Write-Host "  Folder:            $PresentationFolder" -ForegroundColor Yellow
Write-Host "  Found $($presentations.Count) presentations" -ForegroundColor Yellow
Write-Host "  Duration per talk: $($DurationSeconds / 60) minutes" -ForegroundColor Yellow
Write-Host "  Transition delay:  $TransitionSeconds seconds" -ForegroundColor Yellow
Write-Host "  Total show time:   ${totalMins}m ${totalSecs}s" -ForegroundColor Yellow
Write-Host ""

foreach ($p in $presentations) {
    Write-Host "  $($p.Name)" -ForegroundColor Gray
}

Write-Host ""
Write-Host "  Controls during show:" -ForegroundColor DarkCyan
Write-Host "    S = Skip to next presentation" -ForegroundColor DarkCyan
Write-Host "    Q = Quit entire show" -ForegroundColor DarkCyan
Write-Host ""
Write-Host "Press ENTER to start the show..." -ForegroundColor Green
Read-Host

# ── Win32 helpers (console minimize / restore) ────────────────────────────────
$msoTrue  = [int]-1
$msoFalse = [int]0

if (-not ([System.Management.Automation.PSTypeName]'Win32').Type) {
    Add-Type @"
using System;
using System.Runtime.InteropServices;
public class Win32 {
    [DllImport("kernel32.dll")]
    public static extern IntPtr GetConsoleWindow();
    [DllImport("user32.dll")]
    public static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);
}
"@
}
$consoleHwnd = [Win32]::GetConsoleWindow()

# ── Cleanup on unexpected exit ────────────────────────────────────────────────
function Stop-Show {
    Write-Host ""
    Write-Host "  Cleaning up..." -ForegroundColor Red
    [Win32]::ShowWindow($consoleHwnd, 9) | Out-Null
    try {
        if ($pres) {
            try { $pres.SlideShowWindow.View.Exit() } catch {}
            $pres.Close()
            [System.Runtime.InteropServices.Marshal]::ReleaseComObject($pres) | Out-Null
        }
    } catch {}
    try {
        if ($pptApp) {
            $pptApp.Quit()
            [System.Runtime.InteropServices.Marshal]::ReleaseComObject($pptApp) | Out-Null
        }
    } catch {}
    Write-Host "  PowerPoint closed. Show aborted." -ForegroundColor Red
}

$null = Register-EngineEvent -SourceIdentifier PowerShell.Exiting -Action { Stop-Show }
[Console]::TreatControlCAsInput = $true

# ── Start PowerPoint ──────────────────────────────────────────────────────────
$pptApp = New-Object -ComObject PowerPoint.Application
$pptApp.Visible = $msoTrue

$total    = $presentations.Count
$quitShow = $false

for ($i = 0; $i -lt $total; $i++) {
    if ($quitShow) { break }

    $file = $presentations[$i]
    $num  = $i + 1

    Write-Host ""
    Write-Host "[$num/$total] NOW: $($file.BaseName)" -ForegroundColor Green

    # Open presentation read-only
    $pres = $pptApp.Presentations.Open(
        $file.FullName,
        $msoTrue,   # ReadOnly
        $msoFalse,  # Untitled
        $msoTrue    # WithWindow
    )

    $pres.SlideShowSettings.ShowType = 1   # ppShowTypeSpeaker (full screen)

    # Minimize console, start slideshow
    [Win32]::ShowWindow($consoleHwnd, 6) | Out-Null   # SW_MINIMIZE
    $pres.SlideShowSettings.Run() | Out-Null

    Write-Host "  Slideshow started - running for $($DurationSeconds / 60) min..." -ForegroundColor DarkGray
    Write-Host "  Press S=skip, Q=quit" -ForegroundColor DarkGray

    # Countdown
    $stopwatch = [System.Diagnostics.Stopwatch]::StartNew()
    $skipped   = $false

    while ($stopwatch.Elapsed.TotalSeconds -lt $DurationSeconds) {
        if ([Console]::KeyAvailable) {
            $key = [Console]::ReadKey($true)
            if ($key.Key -eq 'S') {
                Write-Host "`r  >> Skipping to next...                " -ForegroundColor Yellow
                $skipped = $true
                break
            }
            elseif ($key.Key -eq 'Q') {
                Write-Host "`r  >> Quitting show...                   " -ForegroundColor Red
                $quitShow = $true
                break
            }
            elseif ($key.Key -eq 'C' -and $key.Modifiers -band [ConsoleModifiers]::Control) {
                Write-Host "`r  >> Aborting...                        " -ForegroundColor Red
                $quitShow = $true
                break
            }
        }

        $remaining = $DurationSeconds - $stopwatch.Elapsed.TotalSeconds
        $mins = [math]::Floor($remaining / 60)
        $secs = [math]::Floor($remaining % 60)
        Write-Host "`r  Time remaining: ${mins}m ${secs}s   " -NoNewline -ForegroundColor DarkGray
        Start-Sleep -Milliseconds 250
    }
    $stopwatch.Stop()
    Write-Host ""

    # End slideshow
    try { $pres.SlideShowWindow.View.Exit() } catch {}

    # Restore console between presentations
    [Win32]::ShowWindow($consoleHwnd, 9) | Out-Null   # SW_RESTORE
    Start-Sleep -Milliseconds 500

    # Close presentation
    $pres.Close()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($pres) | Out-Null
    $pres = $null

    Write-Host "  Done." -ForegroundColor DarkGray

    if (-not $quitShow -and $num -lt $total) {
        Write-Host "  Next up: $($presentations[$i + 1].BaseName)" -ForegroundColor Yellow
        Write-Host "  Starting in $TransitionSeconds seconds... (S=skip, Q=quit)" -ForegroundColor DarkGray

        $tw = [System.Diagnostics.Stopwatch]::StartNew()
        while ($tw.Elapsed.TotalSeconds -lt $TransitionSeconds) {
            if ([Console]::KeyAvailable) {
                $key = [Console]::ReadKey($true)
                if ($key.Key -eq 'S') { break }
                elseif ($key.Key -eq 'Q') { $quitShow = $true; break }
                elseif ($key.Key -eq 'C' -and $key.Modifiers -band [ConsoleModifiers]::Control) {
                    $quitShow = $true; break
                }
            }
            Start-Sleep -Milliseconds 250
        }
        $tw.Stop()
    }
}

# ── Wrap up ───────────────────────────────────────────────────────────────────
[Console]::TreatControlCAsInput = $false

$pptApp.Quit()
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($pptApp) | Out-Null
$pptApp = $null

if ($quitShow) {
    Write-Host ""
    Write-Host "========================================" -ForegroundColor Red
    Write-Host "   Show ended early." -ForegroundColor Red
    Write-Host "========================================" -ForegroundColor Red
} else {
    Write-Host ""
    Write-Host "========================================" -ForegroundColor Cyan
    Write-Host "   All presentations complete!" -ForegroundColor Cyan
    Write-Host "========================================" -ForegroundColor Cyan
}
Write-Host ""
