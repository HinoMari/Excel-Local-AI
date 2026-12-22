[CmdletBinding()]
param([switch]$Uninstall)
$ErrorActionPreference = 'Stop'
if (Get-Process EXCEL -ErrorAction SilentlyContinue) { throw 'Save your work, close Excel, then retry.' }
$directory = Join-Path $env:LOCALAPPDATA 'ExcelLocalAI-2.1-preview'
$target = Join-Path $directory 'ExcelLocalAI21.xlam'
if (!$Uninstall) {
    $null = New-Item -ItemType Directory -Force $directory
    foreach ($name in 'ExcelLocalAI21.xlam','ExcelLocalAI.exe') {
        Copy-Item -LiteralPath (Join-Path $PSScriptRoot $name) -Destination $directory -Force
    }
}
$excel = New-Object -ComObject Excel.Application
try {
    $book = $excel.Workbooks.Add()
    $addin = $excel.AddIns | Where-Object FullName -eq $target | Select-Object -First 1
    if ($Uninstall) {
        if ($addin) { $addin.Installed = $false }
    } else {
        if (!$addin) { $addin = $excel.AddIns.Add($target,$false) }
        $addin.Installed = $true
        if (!$addin.Installed -or $addin.FullName -ne $target) { throw 'Excel did not register the expected add-in.' }
    }
} finally {
    if ($book) { $book.Close($false) }
    $excel.Quit()
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
}
if ($Uninstall) {
    foreach ($name in 'ExcelLocalAI21.xlam','ExcelLocalAI.exe') {
        $path = Join-Path $directory $name
        if (Test-Path -LiteralPath $path) { Remove-Item -LiteralPath $path }
    }
}
