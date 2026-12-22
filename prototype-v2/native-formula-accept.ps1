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
$sheet=$b.Worksheets.Item('Арифметика');$sheet.Activate();$sheet.UsedRange.Select()
$r=Ask 'посчитай результат для всех товаров, умножив цену на количество'
$r
$r=Ask 'для всех товаров (всех строк)'
$r
$r=Ask 'заполни этим столбец F' $true
$r
for($i=2;$i -le 23;$i++){if($sheet.Cells.Item($i,6).Value2 -ne $sheet.Cells.Item($i,2).Value2*$sheet.Cells.Item($i,3).Value2){throw 'Неверная стоимость'}}
if($sheet.Range('E2').Value2 -ne 5000){throw 'Изменён лимит'}
if(!$sheet.Range('F3').HasFormula){throw 'Нет формулы'}
$x.Run("'EdgeUI.xlam'!UndoAssistantChange")
if($x.WorksheetFunction.CountA($sheet.Range('F2:F23')) -ne 0){throw 'Отмена не восстановила данные'}
$r=Ask 'умножь цену на количество и запиши результат в столбец F' $true
if(!$sheet.Range('F3').HasFormula){throw 'Нет формулы'}
$sheet.Range('B3').Formula='=200'
if($sheet.Range('F3').Value2 -ne 200){throw 'Пересчёт не работает'}
'22 формулы, отмена и пересчёт проверены.' 
}finally{if($b){$b.Close($false)};$add.Close($false);$x.DisplayAlerts=$false;$x.Quit()}
