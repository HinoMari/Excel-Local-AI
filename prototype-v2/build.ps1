param([Parameter(Mandatory)][string]$OutputPath)
$ErrorActionPreference = 'Stop'
$destination = [IO.Path]::GetFullPath($OutputPath)
$null = New-Item -ItemType Directory -Force -Path $destination
$scratch = Join-Path ([IO.Path]::GetTempPath()) ('ExcelLocalAI-build-' + [guid]::NewGuid())
$null = New-Item -ItemType Directory -Path $scratch
py -m PyInstaller --onefile --name ExcelLocalAI --distpath $destination --workpath $scratch --specpath $scratch (Join-Path $PSScriptRoot 'service.py')
if($LASTEXITCODE){throw 'Сборка локального компонента завершилась ошибкой.'}
& (Join-Path $PSScriptRoot '../excel-local/build.ps1') -PrototypeV2 -OutputPath (Join-Path $destination 'ExcelLocalAI2.xlam')
