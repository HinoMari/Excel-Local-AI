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
$code=$f.Lines(1,$f.CountOfLines)
$code=$code.Replace("Public Sub UpdateElapsed()","Public Sub UpdateElapsed()" + "`r`n    If Me.Tag = ""cancel"" Then`r`n        Me.Tag = """"`r`n        btnSend_Click`r`n    End If`r`n    If Me.Tag = ""switch"" Then`r`n        Me.Tag = """"`r`n        Workbooks.Add`r`n    End If")
$f.DeleteLines(1,$f.CountOfLines)
$f.AddFromString($code)
$f.AddFromString(@"
Public Sub PressCancel()
    btnSend_Click
End Sub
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
Public Sub CancelLater()
    frmLocalChat.Tag = "cancel"
End Sub
Public Sub SwitchLater()
    frmLocalChat.Tag = "switch"
End Sub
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
function SaveResult($test,$ok,$reply){[pscustomobject]@{test=$test;ok=[bool]$ok;r=$reply}|ConvertTo-Json -Compress|Add-Content "$d/final.jsonl" -Encoding UTF8;if(!$ok){throw $test}}
$x.Run("'EdgeUI.xlam'!CancelLater")
$r=Ask 'Какой товар имеет максимальную скидку?'
SaveResult 'Отмена через обработчик кнопки во время ожидания' ($r -match 'отменён') $r
$r=Ask 'У какого товара самая большая скидка?'
SaveResult 'Повторный запрос после отмены' ($r -match 'Бумага') $r
$x.Run("'EdgeUI.xlam'!SwitchLater")
$r=Ask 'Добавь цену из прайса по артикулу' $true
SaveResult 'Смена книги блокирует правку' ($r -match 'Область изменилась' -and !$sheet.Range('J1').Value2) $r
$b.Activate();$sheet.Activate();$sheet.UsedRange.Select()
$r=Ask 'У какого товара самая большая скидка?'
SaveResult 'Повторный запрос после смены книги' ($r -match 'Бумага') $r
}finally{if($b){$b.Close($false)};$add.Close($false);$x.DisplayAlerts=$false;$x.Quit()}


