# view-pptx-setup ps: runs ps-script.ps1 (uploaded by the host) as the task view-pptx-ps, in the
# autologon user's desktop session with administrator rights. Its output goes to this window and
# to ps-log.txt, which the host shows as it grows; ps-done receives the exit code at the end.
$dir = 'C:\view-pptx'
$utf8 = New-Object System.Text.UTF8Encoding $false

function Write-Log([string]$text) {
    Write-Host $text
    for ($try = 0; $try -lt 40; $try++) {
        # The host may be reading the file at this moment.
        try { [IO.File]::AppendAllText("$dir\ps-log.txt", "$text`r`n", $utf8); return }
        catch [IO.IOException] { Start-Sleep -Milliseconds 50 }
    }
}

$code = 1
try {
    $global:LASTEXITCODE = 0
    & "$dir\ps-script.ps1" *>&1 | ForEach-Object {
        # Errors and warnings as one line each: their usual view is wrapped to this window's width.
        if ($_ -is [Management.Automation.ErrorRecord]) { Write-Log "ERROR: $($_.Exception.Message)" }
        elseif ($_ -is [Management.Automation.WarningRecord]) { Write-Log "WARNING: $($_.Message)" }
        else { Write-Log ($_ | Out-String -Width 200).TrimEnd() }
    }
    $code = if ($LASTEXITCODE) { $LASTEXITCODE } else { 0 }
} catch {
    Write-Log "ERROR: $($_.Exception.Message)"
    Write-Log $_.InvocationInfo.PositionMessage
    $code = 1
} finally {
    Remove-Item "$dir\ps-script.ps1" -Force -ErrorAction SilentlyContinue
    [IO.File]::WriteAllText("$dir\ps-done", "$code", $utf8)
}
