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
$sheet.Range('F2:F23').Formula='=B2*C2'
$r=Ask 'удали все записи из F2-F23 БЕЗ КРИТЕРИЕВ ВЫБОРКИ' $true
$r
if($x.WorksheetFunction.CountA($sheet.Range('F2:F23')) -ne 0){throw 'Диапазон не очищен'}
if($sheet.Range('B3').Value2 -ne 177 -or $sheet.Range('F1').Value2 -ne 'Результат'){throw 'Затронуты другие данные'}
$x.Run("'EdgeUI.xlam'!UndoAssistantChange")
if(!$sheet.Range('F3').HasFormula -or $sheet.Range('F3').Value2 -ne 177){throw 'Отмена не восстановила формулу'}
'Очистка, границы и восстановление формул проверены.'
}finally{if($b){$b.Close($false)};$add.Close($false);$x.DisplayAlerts=$false;$x.Quit()}
