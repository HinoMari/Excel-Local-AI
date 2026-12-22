param([Parameter(Mandatory)][string]$BuildDirectory,[Parameter(Mandatory)][string]$OutputZip)
$ErrorActionPreference='Stop'
$source=(Resolve-Path $BuildDirectory).Path
$stage=Join-Path $env:TEMP ('ExcelLocalAI-package-'+[guid]::NewGuid())
$null=New-Item -ItemType Directory -Path $stage
Copy-Item "$source/ExcelLocalAI2.xlam" "$stage/ExcelLocalAI21.xlam"
Copy-Item "$source/ExcelLocalAI.exe","$source/workflow-results.json","$PSScriptRoot/README.md","$PSScriptRoot/install.ps1","$PSScriptRoot/../examples/Excel-Local-AI-Practice.xlsx" $stage
Push-Location $PSScriptRoot
try {
& "$env:WINDIR/Microsoft.NET/Framework/v4.0.30319/csc.exe" /nologo /target:exe "/out:$stage/Setup.exe" Setup.cs
if ($LASTEXITCODE) {throw 'Installer compilation failed'}
} finally { Pop-Location }
Compress-Archive -Path "$stage/*" -DestinationPath $OutputZip -Force
Get-FileHash $OutputZip
