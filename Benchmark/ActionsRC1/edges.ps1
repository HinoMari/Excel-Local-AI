param([int]$first,[int]$last)
[GC]::Collect()
[GC]::WaitForPendingFinalizers()
$ErrorActionPreference='Stop'
$d=Join-Path $PSScriptRoot "run"
$null=New-Item -ItemType Directory -Force -Path $d
$root=(Get-Item "$PSScriptRoot/../..").FullName
$src="$root/examples/Excel-Local-AI-Practice.xlsx"
$addin="$d/EdgeUI.xlam"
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
$b=$x.Workbooks.Open($src,0,$true)
$sheet=$b.Worksheets.Item('Анализ');$sheet.Activate();$sheet.UsedRange.Select()
function Ask($q,$edit=$false){$x.Run("'EdgeUI.xlam'!SendExample",$q,$edit)}
function Check($case,$ok,$reply){[pscustomobject]@{test=$case;ok=[bool]$ok;r=$reply}|ConvertTo-Json -Compress|Add-Content "$d/edge.jsonl" -Encoding UTF8}
$r=Ask 'Где скидка больше всего?';Check 'Свободная формулировка максимума' ($r -match '10009' -and $r -match '24%') $r
$sheet.UsedRange.Sort($sheet.Range('A2'),2,[Type]::Missing,[Type]::Missing,1,[Type]::Missing,1,1)
$r=Ask 'А какая у него цена?';Check 'Поиск по номеру после сортировки' ($r -match '1136' -and $r -match '10009') $r
$sheet.Range('H2').Value2=0.24
$r=Ask 'У какого товара максимальная скидка?';Check 'Две строки с одинаковым максимумом' (([regex]::Matches($r,'24%')).Count -eq 2) $r
$r=Ask 'А какая у него цена?';Check 'Уточнение при равенстве' ($r -match 'Укажите его номер') $r
$sheet=$b.Worksheets.Item('Выборки');$sheet.Activate();$sheet.UsedRange.Select()
$r=Ask 'Сколько строк, где количество больше десяти?';Check 'Число словами' ($r -match '111 из 320') $r
$sheet=$b.Worksheets.Item('Средняя таблица');$sheet.Activate();$sheet.UsedRange.Select()
$prices=$b.Worksheets.Item('Прайс');$prices.Range('A8').Value2='P101'
$r=Ask 'Подтяни цену из прайса по артикулу' $true;Check 'Дубликат ключа' ($r -match 'повторяется' -and !$sheet.Range('J1').Value2) $r
$prices.Range('A8').ClearContents()
$sheet.Range('B2').Value2='X404'
$r=Ask 'Добавь цену по прайсу' $true;Check 'Нет ключа' ($r -match 'X404' -and !$sheet.Range('J1').Value2) $r
$sheet.Range('B2').Value2='P101';$sheet.Range('J501').Value2='занято'
$r=Ask 'Добавь цену по прайсу' $true;Check 'Занятая ячейка в конце назначения' ($r -match 'занят' -and $sheet.Range('J501').Value2 -eq 'занято') $r
$sheet.Range('J501').ClearContents()
$r=Ask 'Добавь цену по прайсу' $true
Check 'Цена и исходное количество' ($sheet.Range('J2').Value2 -eq 23 -and $sheet.Range('G3').Value2 -eq 1) $r
$x.Run("'EdgeUI.xlam'!UndoAssistantChange")
Check 'Отмена через обработчик Ctrl+Z' ($x.WorksheetFunction.CountA($sheet.Range('J1:J501')) -eq 0 -and $sheet.Range('G3').Value2 -eq 1) ''
$r=Ask 'Добавь цену по прайсу' $true
$prices.Range('C2').Formula='=99'
Check 'Пересчёт при изменении прайса' ($sheet.Range('J2').Value2 -eq 99) ''
$r=Ask 'Создай лист «Потребность». По каждому артикулу посчитай суммарное количество в заказах со статусом «Ожидает» из «Средней таблицы», подтяни остаток и покажи, сколько единиц не хватает.' $true
Check 'Новый лист' ($b.Worksheets.Count -eq 17) $r
$x.Run("'EdgeUI.xlam'!UndoAssistantChange")
Check 'Отмена создания листа' ($b.Worksheets.Count -eq 16) ''
}finally{if($b){$b.Close($false)};$add.Close($false);$x.DisplayAlerts=$false;$x.Quit()}
