param([Parameter(Mandatory)][string]$Package, [int]$First = 1)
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
if(Test-Path (Join-Path $d 'acceptance.jsonl')){throw 'Используйте копию комплекта в новой папке для нового прогона.'}
function Record($group,$n,$q,$r,$ok,$timer){
 $o=[pscustomobject]@{group=$group;n=$n;holdout=($n -gt 10);q=$q;r=$r;ok=[bool]$ok;seconds=[math]::Round($timer.Elapsed.TotalSeconds,2)}
 $o|ConvertTo-Json -Compress|Add-Content "$d/acceptance.jsonl" -Encoding UTF8
}
$sh=$b.Worksheets.Add();$sh.Name='Заказы V2'
foreach($pair in @('B4|Заказ','C4|Товар','D4|Скидка','E4|Цена','F4|Количество','G4|Артикул')){$a,$v=$pair -split '\|';$sh.Range($a).Value2=$v}
for($n=$First;$n -le 15;$n++){
 $size=@(30,500,10000)[($n-1)%3]
 $winner=($n*7)%$size
 $sh.UsedRange.ClearContents()
 $hdr=@('Заказ','Товар','Скидка','Цена','Количество','Артикул')
 for($j=0;$j -lt 6;$j++){$sh.Cells.Item(4,$j+2).Value2=$hdr[$j]}
  $form=@('=ROW()+995','="Изделие "&(ROW()-5)','=MOD(ROW()-5,10)/100','=ROW()+45','=MOD(ROW()-5,7)','="P"&(101+MOD(ROW()-5,6))')
 for($j=0;$j -lt 6;$j++){$sh.Cells.Item(5,$j+2).Resize($size,1).Formula=$form[$j]}
 $sh.Cells.Item(5+$winner,4).Formula='=0.94'
 $sh.Range('D5').Resize($size,1).NumberFormat='0%'
 $sh.Range('B4').Resize(($size+1),6).Select()
 $threshold=$n%5
 $q=@("Сколько строк с количеством больше ${threshold}?","Посчитай заказы, где количество превышает ${threshold}.","Сколько записей с количеством строго больше ${threshold}?")[($n-1)%3]
 if($n -gt 10){$q="Число записей, у которых количество больше $threshold и цена больше 55?"}
 $expected=0
 for($i=0;$i -lt $size;$i++){if(($i%7) -gt $threshold -and ($n -le 10 -or 50+$i -gt 55)){$expected++}}
 $t=[Diagnostics.Stopwatch]::StartNew();$r=Ask $q;Record filter $n $q $r ($r -match "Совпадений: $expected\b") $t
 $q=@('Какой товар имеет максимальную скидку?','Назови товар с самой большой скидкой.','У какого товара скидка выше всего?')[($n-1)%3]
 if($n -gt 10){$q='Кому достался рекорд по скидке? Верни товар для максимального значения.'}
 $t=[Diagnostics.Stopwatch]::StartNew();$r=Ask $q;Record maximum $n $q $r ($r -match "Изделие $winner\b" -and $r -match '94%') $t
 $q=@('Какова цена этого заказа?','А какая у него цена?','Сколько он стоит?','Цена у найденной записи?','Сколько стоит этот товар?','Теперь покажи цену этой строки.','Верни цену у него.','Покажи цену найденного товара.','Какая цена в этом заказе?','Назови цену этой позиции.','Сколько стоит найденная позиция?','Сколько стоит товар из предыдущего ответа?','Назови цену той же позиции.','Интересует стоимость за штуку у найденного товара.','Покажи цену заказа, который мы только что нашли.')[($n-1)]
 $t=[Diagnostics.Stopwatch]::StartNew();$r=Ask $q;Record follow $n $q $r ($r -match "Цена: $(50+$winner)\b") $t
 $verbs=@('Добавь','Подтяни','Подставь','Вставь')
 $suffix=if($n%2){' по артикулу'}else{''}
 if($n -gt 10){$suffix+=' в новый столбец'}
 $q=$verbs[($n-1)%4]+' цену '+@('из прайса','по прайсу','с прайса')[($n-1)%3]+$suffix
 $t=[Diagnostics.Stopwatch]::StartNew();$r=Ask $q $true
 $ok=$sh.Range('H4').Value2 -eq 'Цена по прайсу' -and $sh.Range('H5').Value2 -eq 23 -and $sh.Range('F6').Value2 -eq 1
 $elapsed=$t.Elapsed.TotalSeconds
 if($ok){
   $prices=$sh.Range('H5').Resize($size,1).Value2
   $source=$sh.Range('F5').Resize($size,1).Value2
   for($k=1;$k -le $size;$k++){
     if($prices[$k,1] -ne (23+19*(($k-1)%6)) -or $source[$k,1] -ne (($k-1)%7)){$ok=$false;break}
   }
   $x.Run("'EdgeUI.xlam'!UndoAssistantChange")
   $ok=$ok -and $x.WorksheetFunction.CountA($sh.Range('H4').Resize($size+1,1)) -eq 0
 }
 Record price $n $q $r $ok $t
}
}finally{if($b){$b.Close($false)};$add.Close($false);$x.DisplayAlerts=$false;$x.Quit()}
