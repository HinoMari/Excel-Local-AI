param([int]$first,[int]$last)
[GC]::Collect()
[GC]::WaitForPendingFinalizers()
$ErrorActionPreference='Stop'
$d=Join-Path $PSScriptRoot "run"
$null=New-Item -ItemType Directory -Force -Path $d
$root=(Get-Item "$PSScriptRoot/../..").FullName
$src="$root/examples/Excel-Local-AI-Practice.xlsx"
$addin="$d/TestUI.xlam"
Copy-Item "$root/release/AI_Assistant_Actions_RC1.xlam" $addin -Force
$k='HKCU:\Software\Microsoft\Office\16.0\Excel\Security'
$old=(Get-ItemProperty $k).AccessVBOM
try{
Set-ItemProperty $k AccessVBOM 1
$x=New-Object -ComObject Excel.Application
$x.AutomationSecurity=1
$x.DisplayAlerts=$false
$add=$x.Workbooks.Open($addin)
$f=$add.VBProject.VBComponents.Item('frmLocalChat').CodeModule
$f.AddFromString(@"
Public Function Exercise(ByVal q As String, ByVal editMode As Boolean) As String
    If editing <> editMode Then imgMode_Click
    txtRequest.Text = q
    Me.Repaint
    DoEvents
    btnSend_Click
    Exercise = Mid(txtChat.Text, InStrRev(txtChat.Text, "Ассистент: ") + Len("Ассистент: "))
End Function
"@)
$m=$add.VBProject.VBComponents.Add(1)
$m.CodeModule.AddFromString(@"
Public Function SendExample(ByVal q As String, ByVal e As Boolean) As String
    If Not frmLocalChat.Visible Then frmLocalChat.Show vbModeless
    frmLocalChat.Repaint
    SendExample = frmLocalChat.Exercise(q, e)
End Function
"@)
}finally{if($null -eq $old){Remove-ItemProperty $k AccessVBOM}else{Set-ItemProperty $k AccessVBOM $old}}
try{
$keeper=$x.Workbooks.Add()
$x.Visible=$true
$i=0
foreach($line in (Get-Content "$PSScriptRoot/queries.txt" -Encoding UTF8)){
$i++
if ($i -lt $first -or $i -gt $last){continue}
$s,$q=$line -split '\|',2
if($i -notin 8,9){
if($b){$b.Close($false)}
$p="$d/Проверка.xlsx"
Copy-Item $src $p -Force
$b=$x.Workbooks.Open($p)
$sheet=$b.Worksheets.Item($s)
$sheet.Activate()
$sheet.UsedRange.Select()
}
$edit=($i -in (4..6+13..15+19..24+34..42))
$x.Caption="Проверка $i / 42 — $s"
$x.Visible=$true
$b.Windows.Item(1).Visible=$true
$watch=[Diagnostics.Stopwatch]::StartNew()
$r=$x.Run("'TestUI.xlam'!SendExample",$q,$edit)
$watch.Stop()
[pscustomobject]@{i=$i;sheet=$s;q=$q;r=$r;sec=[math]::Round($watch.Elapsed.TotalSeconds,2);edit=$edit}|ConvertTo-Json -Compress|Add-Content "$d/log.jsonl" -Encoding UTF8
if($edit){$b.SaveCopyAs("$d/test-$i.xlsx")}
Start-Sleep -Milliseconds 50
}
}finally{if($b){$b.Close($false)};$add.Close($false);$x.DisplayAlerts=$false;$x.Quit()}
