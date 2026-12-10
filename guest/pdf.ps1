# view-pptx --pdf: save each deck<N>.* on the presentation CD as PDF with PowerPoint's own export
# (File > Export > PDF: fonts embedded, links and bookmarks kept). Runs as the task view-pptx-pdf
# in the autologon user's desktop session, because PowerPoint automation needs one. The host
# uploads this script and pdf-job.json through the guest agent, then collects pdf-out\<N>.json
# (the result) and pdf-out\<N>.pdf as they appear; pdf-out\done marks the end (empty, or the
# reason the run stopped). `view-pptx-setup capture` runs it with no decks and "warmup" set.
$ErrorActionPreference = 'Stop'
$dir = 'C:\view-pptx'
$out = "$dir\pdf-out"
New-Item -ItemType Directory -Force $out | Out-Null
$utf8 = New-Object System.Text.UTF8Encoding $false

function Write-Result($id, $result) {
    # Written whole, then renamed: the host never reads half a result.
    [IO.File]::WriteAllText("$out\$id.tmp", ($result | ConvertTo-Json -Compress), $utf8)
    Move-Item -Force "$out\$id.tmp" "$out\$id.json"
}

$app = $null
$fatal = ''
try {
    $job = [IO.File]::ReadAllText("$dir\pdf-job.json") | ConvertFrom-Json
    $decks = @($job.decks)
    $cd = $null
    if ($decks.Count) {
        for ($i = 0; -not $cd -and $i -lt 30; $i++) {
            $cd = [IO.DriveInfo]::GetDrives() | Where-Object {
                $_.DriveType -eq 'CDRom' -and $_.IsReady -and $_.VolumeLabel -eq 'PPTX' } | Select-Object -First 1
            if (-not $cd) { Start-Sleep 1 }
        }
        if (-not $cd) { throw 'no presentation CD' }
    }
    $app = New-Object -ComObject PowerPoint.Application
    $app.DisplayAlerts = 1  # ppAlertsNone: nothing may wait for a click
    if ($job.warmup) {
        # A blank deck through the same export path, so the snapshot holds it warmed up.
        $pres = $app.Presentations.Add(0)  # msoFalse: no window
        try {
            [void]$pres.Slides.Add(1, 12)  # ppLayoutBlank
            $pres.SaveCopyAs("$env:TEMP\view-pptx-warmup.pdf", 32)
        } finally {
            $pres.Saved = -1
            $pres.Close()
            Remove-Item "$env:TEMP\view-pptx-warmup.pdf" -Force -ErrorAction SilentlyContinue
        }
    }
    foreach ($deck in $decks) {
        $t = Get-Date
        $copy = Join-Path $env:TEMP "view-pptx-$($deck.name)"
        try {
            Copy-Item (Join-Path $cd.RootDirectory $deck.name) $copy -Force
            $pres = $app.Presentations.Open($copy, -1, 0, 0)  # read-only, not untitled, no window
            try {
                $pages = 0
                foreach ($slide in $pres.Slides) {
                    # Hidden slides stay out of the PDF, as in PowerPoint, unless --hidden: then
                    # they are shown in this read-only copy only.
                    if ($job.hidden) { $slide.SlideShowTransition.Hidden = 0 }
                    if ($slide.SlideShowTransition.Hidden -eq 0) { $pages++ }
                }
                # SaveCopyAs, not ExportAsFixedFormat: PowerShell cannot pass the latter's
                # arguments (DISP_E_TYPEMISMATCH). Both use the same PDF export.
                $pres.SaveCopyAs("$out\$($deck.id).pdf", 32)  # ppSaveAsPDF
            } finally {
                $pres.Saved = -1
                $pres.Close()
            }
            Write-Result $deck.id @{ ok = $true; pages = $pages; ms = [int]((Get-Date) - $t).TotalMilliseconds }
        } catch {
            Write-Result $deck.id @{ ok = $false; error = $_.Exception.Message }
        } finally {
            Remove-Item $copy -Force -ErrorAction SilentlyContinue
        }
    }
} catch {
    $fatal = $_.Exception.Message
} finally {
    if ($app) { try { $app.Quit() } catch { } }
    [IO.File]::WriteAllText("$out\done", $fatal, $utf8)
}
