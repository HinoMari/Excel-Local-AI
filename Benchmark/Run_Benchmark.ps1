param([ValidateSet('all','data','pilot','base','final','repeat1','repeat2','report')][string]$Stage='all')
$ErrorActionPreference='Stop'
Set-Location $PSScriptRoot
$null=New-Item -ItemType Directory -Force -Path 'Logs','TestDocuments'
$env:PYTHONUTF8="1"
$lib="$env:TEMP\xlsbenchlibs"
if(!(Test-Path "$lib\psutil")){py -m pip install --target $lib psutil xlsxwriter reportlab pymupdf pywin32 oletools}
$env:PYTHONPATH="$lib;$lib\win32;$lib\win32\lib;$lib\pywin32_system32"
if($Stage -eq 'data'){py data.py;return}
if($Stage -eq 'report'){py report.py;return}
if($Stage -eq 'all'){
    $instances=(Invoke-RestMethod 'http://127.0.0.1:1234/api/v1/models' -TimeoutSec 5).models.loaded_instances.id
    if('excel-qwen3-4b' -notin $instances){throw 'Load excel-qwen3-4b on port 1234 first.'}
    if((Get-ChildItem Logs -Filter '*-???.json').Count -eq 250){
        $archive=New-Item -ItemType Directory -Path ("Archive-"+(Get-Date -Format yyyyMMdd-HHmmss))
        foreach($file in 'Logs','Benchmark_Results.xlsx','Bug_Tracker.xlsx','Report.pdf','Dashboard.html'){
            if(Test-Path -LiteralPath $file){Move-Item -LiteralPath $file -Destination $archive.FullName}
        }
        $null=New-Item -ItemType Directory -Path Logs
    }
    py data.py
    py catalog.py
    $monitor=Start-Job -FilePath "$PSScriptRoot/gpu.ps1"
    try {
        foreach($phase in 'pilot','base','final','repeat1','repeat2'){
            & $PSCommandPath -Stage $phase
            if($LASTEXITCODE){throw "Stopped at $phase. Run again to resume."}
        }
        py report.py
    } finally {Stop-Job $monitor;Remove-Job $monitor}
    return
}
$source=if($Stage -in 'pilot','base'){'Backup/excel-local'}else{'../excel-local'}
$dir=Join-Path $env:TEMP ('bench'+[guid]::NewGuid())
Copy-Item $source $dir -Recurse
$root=(Resolve-Path ..).Path
$pkg="$dir\package.py"
(Get-Content $pkg -Raw).Replace('ROOT = HERE.parent',"ROOT = Path(r'$root')") | Set-Content $pkg -Encoding utf8
@"
Public Sub CloseTrial()
    ForgetAssistantUndo
    Unload frmLocalChat
End Sub

Public Function Trial(ByVal question As String, ByVal edit As Boolean) As String
    frmLocalChat.Show vbModeless
    Trial = frmLocalChat.RunTrial(question, edit)
End Function
"@ | Add-Content "$dir\Ribbon.bas"
@"
Public Function RunTrial(ByVal question As String, ByVal edit As Boolean) As String
    editing = edit
    UpdateMode
    txtChat.Text = ""
    txtRequest.Text = question
    btnSend_Click
    RunTrial = txtChat.Text
    Me.Hide
End Function
"@ | Add-Content "$dir\Chat.vba"
$c="$dir\LocalClient.bas"
(Get-Content $c -Raw).Replace('        http.Send body','        LogBench "payload", body
        http.Send body').Replace('    LocalHttp = http.ResponseText','    LocalHttp = http.ResponseText
    If verb = "POST" Then LogBench "response", LocalHttp') | Set-Content $c -Encoding utf8
@"
Private Sub LogBench(ByVal kind As String, ByVal value As String)
    With CreateObject("ADODB.Stream")
        .Type = 2
        .Charset = "utf-8"
        .Open
        .WriteText value
        .SaveToFile "$dir\" & kind & ".json", 2
        .Close
    End With
End Sub
"@ | Add-Content $c
& "$dir\build.ps1" -OutputPath "$dir\Trial.xlam"
for($attempt=1;$attempt -le 3;$attempt++){
    py bench.py $Stage $dir
    if(!$LASTEXITCODE){break}
    Start-Sleep -Seconds 3
}
if($LASTEXITCODE){throw "Failed at $Stage"}
