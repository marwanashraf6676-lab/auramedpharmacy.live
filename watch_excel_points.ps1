$ErrorActionPreference = "Stop"

$repo = Split-Path -Parent $MyInvocation.MyCommand.Path
$xlsx = Join-Path $repo "EDIT_POINTS_NEW.xlsx"
$csv  = Join-Path $repo "points.csv"

Set-Location $repo

Write-Host "========================================="
Write-Host " AURAMED POINTS AUTO-SYNC"
Write-Host " Watching: EDIT_POINTS_NEW.xlsx"
Write-Host " Edit points in Excel, then press Ctrl+S"
Write-Host " Keep this window open."
Write-Host "========================================="
Write-Host ""

function Export-PointsCsv {
    $excel = $null
    $book = $null
    try {
        $excel = New-Object -ComObject Excel.Application
        $excel.Visible = $false
        $excel.DisplayAlerts = $false

        $book = $excel.Workbooks.Open($xlsx, 0, $true)
        $sheet = $book.Worksheets.Item(1)

        $lines = New-Object System.Collections.Generic.List[string]
        $lines.Add("phone,code,points")

        $row = 2
        while ($row -le 1001) {
            $phone = [string]$sheet.Cells.Item($row,1).Text
            $code = [string]$sheet.Cells.Item($row,2).Text
            $points = [string]$sheet.Cells.Item($row,3).Text

            $phone = $phone.Trim()
            $code = $code.Trim()
            $points = $points.Trim()

            if ($phone -ne "" -or $code -ne "" -or $points -ne "") {
                # Keep digits only for these three numeric fields.
                $phone = $phone -replace '[^0-9]', ''
                $code = $code -replace '[^0-9]', ''
                $points = $points -replace '[^0-9-]', ''

                if ($phone -ne "" -and $code -ne "" -and $points -ne "") {
                    $lines.Add("$phone,$code,$points")
                }
            }
            $row++
        }

        [System.IO.File]::WriteAllLines($csv, $lines, (New-Object System.Text.UTF8Encoding($false)))
    }
    finally {
        if ($book -ne $null) { $book.Close($false) | Out-Null }
        if ($excel -ne $null) { $excel.Quit() }
        if ($sheet -ne $null) { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($sheet) | Out-Null }
        if ($book -ne $null) { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($book) | Out-Null }
        if ($excel -ne $null) { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null }
        [GC]::Collect()
        [GC]::WaitForPendingFinalizers()
    }
}

function Sync-ToGitHub {
    Write-Host "Change detected - updating points.csv..."
    Export-PointsCsv

    git add points.csv | Out-Null
    $changes = git diff --cached --name-only
    if ($changes) {
        git commit -m "Auto update points" | Out-Null
        git push
        if ($LASTEXITCODE -eq 0) {
            Write-Host "SUCCESS: points.csv pushed to GitHub."
            Write-Host "Website should update after GitHub Pages deploys."
        } else {
            Write-Host "ERROR: Git push failed. Open GitHub Desktop and check sign-in/internet."
        }
    } else {
        Write-Host "No points changes to upload."
    }
    Write-Host ""
}

if (-not (Test-Path $xlsx)) {
    Write-Host "ERROR: EDIT_POINTS_NEW.xlsx was not found in this folder."
    Write-Host "Put this script beside the Excel file."
    Read-Host "Press Enter to close"
    exit
}

# Initial fingerprint
$lastWrite = (Get-Item $xlsx).LastWriteTimeUtc
$lastLength = (Get-Item $xlsx).Length

while ($true) {
    Start-Sleep -Seconds 2
    try {
        $item = Get-Item $xlsx
        if ($item.LastWriteTimeUtc -ne $lastWrite -or $item.Length -ne $lastLength) {
            $lastWrite = $item.LastWriteTimeUtc
            $lastLength = $item.Length

            # Give Excel time to finish replacing/writing the workbook.
            Start-Sleep -Seconds 3

            $ready = $false
            for ($i=0; $i -lt 10 -and -not $ready; $i++) {
                try {
                    $stream = [System.IO.File]::Open($xlsx, 'Open', 'Read', 'ReadWrite')
                    $stream.Close()
                    $ready = $true
                } catch {
                    Start-Sleep -Seconds 1
                }
            }

            if ($ready) {
                try { Sync-ToGitHub }
                catch { Write-Host "ERROR: $($_.Exception.Message)"; Write-Host "" }
            } else {
                Write-Host "Excel file is still busy. Save again in a moment."
            }
        }
    } catch {
        Start-Sleep -Seconds 2
    }
}
