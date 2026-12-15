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
$sheet=$b.Worksheets.Add();$sheet.Name='Другие заголовки'
foreach($pair in @('B4|Скидка','C4|Цена продажи','D4|Товар','E4|Номер заказа','D5|Стул','D6|Стол','E5|Q-42','E6|Q-17')){$a,$v=$pair -split '\|';$sheet.Range($a).Value2=$v}
$sheet.Range('B5').Formula='=0.15';$sheet.Range('B6').Formula='=0.04';$sheet.Range('C5').Formula='=789';$sheet.Range('C6').Formula='=5000';$sheet.Range('B4:E6').Select()
$r=Ask 'Какой товар с максимальной скидкой?'
Check 'Переставленные столбцы и начало таблицы B4' ($r -match 'Стул' -and $r -match 'Q-42' -and $r -match '15%') $r
$r=Ask 'А сколько он стоит?'; Check 'Другие названия полей и другой заказ' ($r -match '789' -and $r -match 'Q-42') $r
}finally{if($b){$b.Close($false)};$add.Close($false);$x.DisplayAlerts=$false;$x.Quit()}
