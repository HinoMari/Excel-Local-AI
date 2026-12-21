param([Parameter(Mandatory)][string]$Package)
[GC]::Collect()
[GC]::WaitForPendingFinalizers()
$ErrorActionPreference='Stop'
$d=(Resolve-Path $Package).Path
$root=(Get-Item "$PSScriptRoot/..").FullName
$src="$root/examples/Excel-Local-AI-Practice.xlsx"
$addin="$d/EdgeUI.xlam"
Copy-Item "$d/ExcelLocalAI2.xlam" $addin -Force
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
$b=$x.Workbooks.Open($src,0,$true)
$sheet=$b.Worksheets.Item('Анализ');$sheet.Activate();$sheet.UsedRange.Select()
function Ask($q,$edit=$false){$x.Run("'EdgeUI.xlam'!SendExample",$q,$edit)}
$sheet=$b.Worksheets.Item('Сортировка');$sheet.Activate();$sheet.UsedRange.Select()
$before=@{}
for($i=2;$i -le 25;$i++){$before[[string]$sheet.Cells.Item($i,1).Value2]=[string]$sheet.Cells.Item($i,3).Value2+'|'+[string]$sheet.Cells.Item($i,6).Value2}
foreach($q in @('отсортируй в документе строки по размеру скидки по возрастанию','Отсортируй по цене по убыванию')){
$r=Ask $q $true
$r
$col=if($q -match 'скидки'){8}else{6}
for($i=3;$i -le 25;$i++){
$a=$sheet.Cells.Item($i-1,$col).Value2;$v=$sheet.Cells.Item($i,$col).Value2
if(($col -eq 8 -and $a -gt $v) -or ($col -eq 6 -and $a -lt $v)){throw 'Неверный порядок'}
}
for($i=2;$i -le 25;$i++){if($before[[string]$sheet.Cells.Item($i,1).Value2] -ne ([string]$sheet.Cells.Item($i,3).Value2+'|'+[string]$sheet.Cells.Item($i,6).Value2)){throw 'Нарушена связь строк'}}
$x.Run("'EdgeUI.xlam'!UndoAssistantChange")
if($sheet.Range('A2').Value2 -ne 10001){throw 'Отмена не восстановила порядок'}
}
'Сортировка, связи строк и отмена проверены.'
}finally{if($b){$b.Close($false)};$add.Close($false);$x.DisplayAlerts=$false;$x.Quit()}

