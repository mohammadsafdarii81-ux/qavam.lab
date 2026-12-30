@echo off
chcp 65001 >nul
set "TARGET_ARG=%~1"
set "SCRIPT_DIR=%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -Command "& ([ScriptBlock]::Create(((Get-Content -LiteralPath '%~f0' -Raw -Encoding UTF8) -split '#:PS_START\r?\n', 2)[1]))"
echo.
pause
exit /b

#:PS_START
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

$target = $env:TARGET_ARG
if ([string]::IsNullOrWhiteSpace($target)) {
    $workDir = $env:SCRIPT_DIR.TrimEnd('\')
} elseif ((Test-Path -LiteralPath $target) -and ($target -match '\.zip$')) {
    $extractDir = Join-Path (Split-Path -Parent $target) ([System.IO.Path]::GetFileNameWithoutExtension($target))
    Write-Host "Extracting ZIP to: $extractDir" -ForegroundColor Cyan
    Expand-Archive -LiteralPath $target -DestinationPath $extractDir -Force
    $workDir = $extractDir
} elseif (Test-Path -LiteralPath $target -PathType Container) {
    $workDir = $target.TrimEnd('\')
} else {
    $workDir = Split-Path -Parent $target
}

$xlsxFiles = Get-ChildItem -LiteralPath $workDir -Filter "*.xlsx" -Recurse | Where-Object { -not $_.Name.StartsWith("~$") }

if ($xlsxFiles.Count -eq 0) {
    Write-Host "No .xlsx files found in: $workDir" -ForegroundColor Yellow
    return
}

Write-Host "Found $($xlsxFiles.Count) Excel file(s). Starting Microsoft Excel..." -ForegroundColor Green

$excel = $null
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.ScreenUpdating = $false

    $i = 0
    foreach ($file in $xlsxFiles) {
        $i++
        $pdfDir = Join-Path $file.DirectoryName "PDF_Output"
        if (-not (Test-Path -LiteralPath $pdfDir)) {
            New-Item -ItemType Directory -Path $pdfDir -Force | Out-Null
        }
        $pdfPath = Join-Path $pdfDir ($file.BaseName + ".pdf")

        Write-Host "[$i/$($xlsxFiles.Count)] Converting: $($file.Name) -> PDF_Output\$($file.BaseName).pdf"
        $wb = $null
        try {
            $wb = $excel.Workbooks.Open($file.FullName, 0, $true)
            $excel.CalculateFull()
            # 0 = xlTypePDF, 0 = xlQualityStandard
            $wb.ExportAsFixedFormat(0, $pdfPath, 0, $true, $false)
        } finally {
            if ($wb -ne $null) {
                $wb.Close($false)
                [System.Runtime.InteropServices.Marshal]::ReleaseComObject($wb) | Out-Null
            }
        }
    }
    Write-Host "Done! All PDFs saved inside 'PDF_Output' folder(s)." -ForegroundColor Green
} catch {
    Write-Host "Error: $($_.Exception.Message)" -ForegroundColor Red
    Write-Host "Make sure Microsoft Excel is installed on this Windows PC." -ForegroundColor Yellow
} finally {
    if ($excel -ne $null) {
        $excel.Quit()
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
