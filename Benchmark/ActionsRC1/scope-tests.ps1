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
$r=Ask 'Где скидка больше всего?'
$r=Ask 'А сколько он стоит?'; Check 'Уточнение с местоимением' ($r -match '1136' -and $r -match '10009') $r
$sheet=$b.Worksheets.Item('Средняя таблица');$sheet.Activate();$sheet.UsedRange.Select()
$r=Ask 'Добавь цену по прайсу только для Москвы.' $true
Check 'Условие ограничения правки не проигнорировано' (!$sheet.Range('J1').Value2 -and $r -match 'ограничить правку') $r
$r=Ask 'Добавь цену по прайсу в столбец G.' $true
Check 'Конфликт назначения с существующим столбцом' ($sheet.Range('G1').Value2 -eq 'Количество' -and !$sheet.Range('J1').Value2) $r
}finally{if($b){$b.Close($false)};$add.Close($false);$x.DisplayAlerts=$false;$x.Quit()}
