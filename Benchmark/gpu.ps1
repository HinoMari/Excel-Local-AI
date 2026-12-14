param([int]$Minutes=45)
Set-Location $PSScriptRoot
$limit=(Get-Date).AddMinutes($Minutes)
while((Get-Date) -lt $limit -and !(Test-Path Logs/repeat2-096.json)){
 $watch=[Diagnostics.Stopwatch]::StartNew()
 $load=Get-CimInstance Win32_PerfFormattedData_GPUPerformanceCounters_GPUEngine | Where-Object UtilizationPercentage -gt 0 | Group-Object { $_.Name -replace '^pid_\d+_','' } | ForEach-Object {($_.Group | Measure-Object -Property UtilizationPercentage -Sum).Sum}
 $memory=(Get-CimInstance Win32_PerfFormattedData_GPUPerformanceCounters_GPUAdapterMemory | Measure-Object -Property DedicatedUsage -Sum).Sum
 $peak=($load | Measure-Object -Maximum).Maximum
 "$([DateTimeOffset]::UtcNow.ToUnixTimeMilliseconds()),$([int]$peak),$memory" | Add-Content Logs/gpu.csv
 Start-Sleep -Milliseconds ([Math]::Max(20,500-$watch.ElapsedMilliseconds))
}
