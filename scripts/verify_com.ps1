param(
    [Parameter(Mandatory = $true)]
    [string]$PptxPath,
    [string]$ExportDir = "",
    [switch]$NoSlideShow,
    [int]$ExpectedSlides = 0,
    [int]$ExpectedClicks = -1
)

$ErrorActionPreference = "Stop"

$absPptx = (Resolve-Path $PptxPath).Path
$beforePids = @(Get-Process POWERPNT -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)

$ppt = $null
$pres = $null
$ssw = $null

$result = [ordered]@{
    ok = $false
    pptx_path = $absPptx
    powerpoint_version = $null
    slide_count = 0
    slide_width_pt = 0
    slide_height_pt = 0
    main_seq_counts = @()
    com_click_triggers = @()
    entry_effects = @()
    total_clicks = 0
    clicks_per_slide = @()
    final_view_state = $null
    exported_pngs = @()
    error = $null
}

try {
    $ppt = New-Object -ComObject PowerPoint.Application
    $result.powerpoint_version = [string]$ppt.Version
    $pres = $ppt.Presentations.Open($absPptx, -1, 0, -1)

    $slideCount = [int]$pres.Slides.Count
    $wPt = [math]::Round([double]$pres.PageSetup.SlideWidth, 2)
    $hPt = [math]::Round([double]$pres.PageSetup.SlideHeight, 2)

    $result.slide_count = $slideCount
    $result.slide_width_pt = $wPt
    $result.slide_height_pt = $hPt

    if ($slideCount -lt 1) {
        throw "Presentation has 0 slides"
    }
    if ($ExpectedSlides -gt 0 -and $slideCount -ne $ExpectedSlides) {
        throw "Expected $ExpectedSlides slides, got $slideCount"
    }
    if ([math]::Abs($wPt - 960.0) -gt 1.0 -or [math]::Abs($hPt - 540.0) -gt 1.0) {
        throw "Expected 960x540pt (16:9) stage, got ${wPt}x${hPt}pt"
    }

    $seqCounts = @()
    $clickTriggers = @()
    $entryEffects = @()
    for ($i = 1; $i -le $slideCount; $i++) {
        $slide = $pres.Slides.Item($i)
        $seq = $slide.TimeLine.MainSequence
        $seqCounts += [int]$seq.Count
        $cTrig = 0
        for ($e = 1; $e -le $seq.Count; $e++) {
            if ([int]$seq.Item($e).Timing.TriggerType -eq 1) {
                $cTrig++
            }
        }
        $clickTriggers += $cTrig
        $entryEffects += [int]$slide.SlideShowTransition.EntryEffect
    }
    $result.main_seq_counts = $seqCounts
    $result.com_click_triggers = $clickTriggers
    $result.entry_effects = $entryEffects

    if (-not [string]::IsNullOrWhiteSpace($ExportDir)) {
        if (-not (Test-Path $ExportDir)) {
            New-Item -ItemType Directory -Path $ExportDir -Force | Out-Null
        }
        $absExport = (Resolve-Path $ExportDir).Path
        $exported = @()
        for ($i = 1; $i -le $slideCount; $i++) {
            $slide = $pres.Slides.Item($i)
            $pngPath = Join-Path $absExport ("slide_{0:D2}.png" -f $i)
            $slide.Export($pngPath, "PNG", 1920, 1080)
            $exported += $pngPath
        }
        $result.exported_pngs = $exported
    }

    if (-not $NoSlideShow) {
        $pres.SlideShowSettings.ShowType = 1
        $ssw = $pres.SlideShowSettings.Run()
        Start-Sleep -Milliseconds 400

        $clicksPerSlide = @()
        $totalClicks = 0
        for ($i = 1; $i -le $slideCount; $i++) {
            for ($w = 0; $w -lt 30; $w++) {
                try {
                    if ([int]$ssw.View.Slide.SlideIndex -eq $i) { break }
                } catch {}
                Start-Sleep -Milliseconds 60
            }
            $curIdx = [int]$ssw.View.Slide.SlideIndex
            if ($curIdx -ne $i) {
                throw "SlideShowView expected slide $i, got $curIdx"
            }

            $clicks = 0
            $expectAnim = ($seqCounts[$i - 1] -gt 0)
            for ($w = 0; $w -lt 25; $w++) {
                Start-Sleep -Milliseconds 60
                $clicks = [int]$ssw.View.GetClickCount()
                if ($clicks -gt 0 -or -not $expectAnim) { break }
            }
            if ($expectAnim -and $clicks -le 0) {
                throw "Slide $i has MainSequence items ($($seqCounts[$i - 1])) but SlideShow GetClickCount() returned 0"
            }
            $clicksPerSlide += $clicks
            $totalClicks += $clicks

            $guard = 0
            $maxSteps = ($clicks * 3) + 12
            while ($guard -lt $maxSteps) {
                $guard++
                $ssw.View.Next()
                Start-Sleep -Milliseconds 80
                $st = [int]$ssw.View.State
                if ($st -ne 1) { break }
                if ($i -lt $slideCount) {
                    try {
                        if ([int]$ssw.View.Slide.SlideIndex -gt $i) { break }
                    } catch {}
                }
            }
        }
        $result.clicks_per_slide = $clicksPerSlide
        $result.total_clicks = $totalClicks
        try {
            $result.final_view_state = [int]$ssw.View.State
        } catch {
            $result.final_view_state = 5
        }

        try {
            $ssw.View.Exit()
        } catch {
            # Already exited at end of show
        }

        if ($ExpectedClicks -ge 0 -and $totalClicks -ne $ExpectedClicks) {
            throw "Expected total_clicks == $ExpectedClicks during SlideShow playback, got $totalClicks"
        }
    }

    $result.ok = $true
} catch {
    $result.error = $_.Exception.Message
} finally {
    if ($null -ne $ssw) {
        try { [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($ssw) } catch {}
    }
    if ($null -ne $pres) {
        try { $pres.Close() } catch {}
        try { [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($pres) } catch {}
    }
    if ($null -ne $ppt) {
        try { $ppt.Quit() } catch {}
        try { [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($ppt) } catch {}
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    Start-Sleep -Milliseconds 1200

    $afterPids = @(Get-Process POWERPNT -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
    foreach ($pidVal in $afterPids) {
        if ($beforePids -notcontains $pidVal) {
            try { Stop-Process -Id $pidVal -Force -ErrorAction SilentlyContinue } catch {}
        }
    }
}

$result | ConvertTo-Json -Depth 4
if (-not $result.ok) {
    exit 1
}
