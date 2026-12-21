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
$sheet=$b.Worksheets.Add();$sheet.Name='Новые данные'
$sheet.Range('A1').Value2='Товар';$sheet.Range('B1').Value2='Цена';$sheet.Range('C1').Value2='Количество';$sheet.Range('D1').Value2='Результат'
$sheet.Range('A2:A1001').Formula='="Позиция "&ROW()'
$sheet.Range('B2:B1001').Formula='=ROW()*3'
$sheet.Range('C2:C1001').Formula='=MOD(ROW(),9)'
$sheet.Range('A1:D1001').Select()
$r=Ask 'Вычисли для каждой позиции цену умножить на количество';$r.Substring([math]::Max(0,$r.Length-120))
$r=Ask 'Заполни этим столбец D' $true;$r
for($i=2;$i -le 1001;$i++){if($sheet.Cells.Item($i,4).Value2 -ne $i*3*($i%9)){throw 'Неверное значение'}}
$x.Run("'EdgeUI.xlam'!UndoAssistantChange")
if($x.WorksheetFunction.CountA($sheet.Range('D2:D1001')) -ne 0){throw 'Отмена не восстановила пустой столбец'}
'Проверено 1000 значений, исходные данные и отмена.'
}finally{if($b){$b.Close($false)};$add.Close($false);$x.DisplayAlerts=$false;$x.Quit()}
