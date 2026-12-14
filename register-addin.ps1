$addinName = "ExcelAiAddin"
$vstoPath = Join-Path $PSScriptRoot "ExcelAiAddin\bin\Debug\ExcelAiAddin.vsto"

if (-not (Test-Path $vstoPath)) {
    Write-Error "VSTO manifest not found at: $vstoPath"
    exit 1
}

# 1. Register the add-in in Excel's addin list
$regPath = "HKCU:\Software\Microsoft\Office\Excel\Addins\$addinName"
if (-not (Test-Path $regPath)) {
    New-Item -Path $regPath -Force | Out-Null
}

Set-ItemProperty -Path $regPath -Name "Description" -Value "Excel AI Addin"
Set-ItemProperty -Path $regPath -Name "FriendlyName" -Value "Excel AI Addin"
Set-ItemProperty -Path $regPath -Name "LoadBehavior" -Value 3 -Type DWord
Set-ItemProperty -Path $regPath -Name "Manifest" -Value "file:///$($vstoPath.Replace('\','/'))"

# 2. Add to VSTO trusted solutions list (avoid trust prompt)
$trustPath = "HKCU:\Software\Microsoft\VSTO\SolutionMetadata\$addinName"
if (-not (Test-Path $trustPath)) {
    New-Item -Path $trustPath -Force | Out-Null
}

Write-Host "Add-in registered successfully!" -ForegroundColor Green
Write-Host "Manifest: file:///$($vstoPath.Replace('\','/'))" -ForegroundColor Cyan
Write-Host ""
Write-Host "Now start Excel and check: File -> Options -> Add-ins -> Excel AI Addin should appear." -ForegroundColor Yellow
Write-Host "Or run: .\test-addin.ps1 to launch Excel directly." -ForegroundColor Yellow
