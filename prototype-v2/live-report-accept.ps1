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
$results=@()
function Pass($name,$ok,$reply){$script:results+=[pscustomobject]@{test=$name;ok=[bool]$ok;r=$reply};$script:results|ConvertTo-Json -Depth 4|Set-Content "$d/workflow-results.json" -Encoding UTF8;if(!$ok){$reply|Write-Output;throw $name}}
$sheet=$b.Worksheets.Item('Анализ');$sheet.Activate();$sheet.UsedRange.Select()
$r=Ask 'У какого товара максимальная скидка?';Pass 'Максимум' ($r -match 'Бумага') $r
$r=Ask 'А сколько он стоит?';Pass 'Цена предыдущего заказа' ($r -match '1136') $r
$r=Ask 'А теперь найди максимальную скидку только среди заказов из Москвы. Верни товар.';Pass 'Изменение условий' ($r -match 'Блокнот' -and $r -match '22%') $r
$sheet=$b.Worksheets.Item('Выборки');$sheet.Activate();$sheet.UsedRange.Select()
$r=Ask 'Покажи номера заказов, где город Москва, статус Готов, цена меньше 3000, количество от 1 до 10 включительно, скидка не меньше 5 процентов.'
Pass 'Пять условий' ($r -match '10157' -and $r -match '10229' -and $r -match '10313' -and $r -match 'Совпадений: 3') $r
$r=Ask 'Вынеси результат на новый лист' $true
Pass 'Экспорт выборки' ($r -match 'Создан лист') $r
$export=$b.Worksheets.Item('Результат AI 1')
Pass 'Содержимое выборки' ($export.UsedRange.Rows.Count -eq 4 -and $export.Range('A2').Value2 -eq 10157 -and $export.Range('A4').Value2 -eq 10313) ''

$x.Run("'EdgeUI.xlam'!UndoAssistantChange")
$sheet=$b.Worksheets.Item('Средняя таблица');$sheet.Activate();$sheet.UsedRange.Select()
$r=Ask 'Добавь цену из прайса по артикулу' $true
Pass 'Сопоставление прайса' ($sheet.Range('J2').Value2 -eq 23 -and $sheet.Range('G3').Value2 -eq 1) $r
$x.Run("'EdgeUI.xlam'!UndoAssistantChange")
Pass 'Отмена сопоставления' (!$sheet.Range('J1').Value2) ''
$sheet=$b.Worksheets.Item('Многоэтапные');$sheet.Activate();$sheet.UsedRange.Select()
$r=Ask 'Посчитай сумму цены умноженной на количество с учетом скидки по каждому городу. Исключи отмененные заказы.'
Pass 'Группировка выручки' ($r -match '1034948' -and $r -match 'Москва') $r
$r=Ask 'Оформи отчет на новом листе' $true
Pass 'Экспорт группировки' ($r -match 'Создан лист') $r
$export=$b.Worksheets.Item('Результат AI 1')
if(!$export.Range('B2').HasFormula -or !$export.Range('C2').HasFormula -or !$export.Range('B6').HasFormula){throw 'В отчете нет формул'}
$prior=$export.Range('B2').Value2
$sheet.Range('F14').Formula='=2000'
if($export.Range('B2').Value2 -eq $prior){throw 'Итог не пересчитывается'}
$sheet.Range('F14').Formula='=1684'
Pass 'Суммы и оформление отчета' ([math]::Abs($export.Range('B2').Value2-1034948.47) -lt 0.01 -and $export.Range('A1').Font.Bold) ''
$x.Run("'EdgeUI.xlam'!UndoAssistantChange")
Pass 'Формулы отчёта сохранены' ($export.Range('B2').HasFormula) ''

$results|ConvertTo-Json -Depth 4|Set-Content "$d/workflow-results.json" -Encoding UTF8
}finally{if($b){$b.Close($false)};$add.Close($false);$x.DisplayAlerts=$false;$x.Quit()}
