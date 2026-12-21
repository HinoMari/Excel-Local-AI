param([string]$OutputPath = (Join-Path $PSScriptRoot '..\outputs\excel-local\AI_Assistant_Local.xlam'), [switch]$PrototypeV2)

$ErrorActionPreference = 'Stop'
$scratch = Join-Path ([IO.Path]::GetTempPath()) ('excel-local-build-' + [guid]::NewGuid().ToString('N'))
$null = New-Item -ItemType Directory -Path $scratch
$output = [IO.Path]::GetFullPath($OutputPath)
$unpacked = Join-Path $scratch 'AI_Assistant_Local.xlam'
$registry = 'HKCU:\Software\Microsoft\Office\16.0\Excel\Security'

function Color([string]$hex) {
    $r = [Convert]::ToInt32($hex.Substring(0,2),16)
    $g = [Convert]::ToInt32($hex.Substring(2,2),16)
    $b = [Convert]::ToInt32($hex.Substring(4,2),16)
    return [int]($r + 256*$g + 65536*$b)
}

function New-Form($project, $name, $caption, $width, $height, $code) {
    $form = $project.VBComponents.Add(3)
    $form.Name = $name
    $form.Properties.Item('Caption').Value = [string]$caption
    $form.Properties.Item('Width').Value = [int]$width
    $form.Properties.Item('Height').Value = [int]$height
    $form.Properties.Item('BackColor').Value = Color 'F5F8F6'
    $form.Properties.Item('StartUpPosition').Value = 2
    $form.CodeModule.AddFromString([IO.File]::ReadAllText((Join-Path $PSScriptRoot $code)))
    return $form.Designer
}

function Control($form, $type, $name, $left, $top, $width, $height, $caption = '', $style = '') {
    $c = $form.Controls.Add("Forms.$type.1", $name, $true)
    $c.Left = $left
    $c.Top = $top
    $c.Width = $width
    $c.Height = $height
    $c.Tag = $style
    if ($type -ne 'Image') { $c.ForeColor = Color '21332D' }
    if ($type -in 'Label','CommandButton','CheckBox','OptionButton') { $c.Caption = $caption }
    if ($type -in 'Label','CheckBox','OptionButton') { $c.BackStyle = 0 }
    if ($type -eq 'Label') { $c.WordWrap = $true }
    if ($type -eq 'CommandButton') { $c.BackColor = Color 'E6F0EB' }
    switch ($style) {
        title { $c.ForeColor = Color '164C37' }
        heading { $c.ForeColor = Color '164C37' }
        primary { $c.BackColor = Color '176B49'; $c.ForeColor = Color 'FFFFFF' }
        multiline { $c.MultiLine = $true; $c.EnterKeyBehavior = $true; $c.ScrollBars = 2 }
        display { $c.MultiLine = $true; $c.Locked = $true; $c.ScrollBars = 2; $c.WordWrap = $true; $c.BackColor = Color 'FFFFFF' }
        picture { $c.BorderStyle = 0; $c.PictureSizeMode = 3; $c.BackColor = Color 'F5F8F6' }
    }
}

py (Join-Path $PSScriptRoot 'package.py') prepare $scratch
if ($LASTEXITCODE -ne 0) { throw 'VBA extraction failed. Install oletools in the Python environment used by this build.' }

$prior = Get-ItemProperty -LiteralPath $registry -ErrorAction SilentlyContinue
$hadTrust = $null -ne $prior -and $null -ne $prior.PSObject.Properties['AccessVBOM']
$app = $null
$book = $null
try {
    if (-not (Test-Path -LiteralPath $registry)) { $null = New-Item -Path $registry }
    Set-ItemProperty -LiteralPath $registry -Name AccessVBOM -Value 1 -Type DWord
    $app = New-Object -ComObject Excel.Application
    $app.DisplayAlerts = $false
    $app.AutomationSecurity = 3
    $book = $app.Workbooks.Add(-4167)
    $project = $book.VBProject
    if ($null -eq $project) { throw 'The Windows Excel build instance could not access its VBA project.' }
    foreach ($name in 'Engine','Selection','Scope','Actions','LocalClient','Preview','Undo','Resize','Transcript','SwitchArt','Ribbon') {
        $mod = $project.VBComponents.Add(1)
        $mod.Name = 'mod' + $name
        $directory = if ($name -in 'Engine','Selection','SwitchArt') { $scratch } else { $PSScriptRoot }
        $mod.CodeModule.AddFromString([IO.File]::ReadAllText((Join-Path $directory "$name.bas")))
    }

    $f = New-Form $project 'frmLocalChat' 'AI-ассистент для Excel' 465 425 'Chat.vba'
    Control $f Label lblTitle       16  10 220 29 'AI-ассистент' title
    Control $f Label lblConnection  16  42 430 25 '' small
    Control $f CommandButton btnSettings 16 68 93 23 'Настройки' small
    Control $f CommandButton btnHelp    116 68 76 23 'Справка' small
    Control $f Label lblAnalysis  16 103  52 17 'Анализ'
    Control $f Image imgMode        72 97  48 24 '' picture
    Control $f Image imgEditing    72 97  48 24 '' picture
    Control $f Label lblEdit      128 103 118 17 'Редактирование'
    Control $f Label lblScope       16 129 430 18 '' heading
    if ($PrototypeV2) {
        $bridge = $project.VBComponents.Add(1)
        $bridge.Name = 'modPrototype'
        $bridge.CodeModule.AddFromString([IO.File]::ReadAllText((Join-Path $PSScriptRoot '../prototype-v2/Bridge.bas')))
        $chat = $project.VBComponents.Item('frmLocalChat').CodeModule
        $code = $chat.Lines(1,$chat.CountOfLines)
        $code = $code.Replace('If Not btnSend.Enabled Then Exit Sub', 'If busy Then' + "`r`n        CancelQuery`r`n        Exit Sub`r`n    End If`r`n    If Not btnSend.Enabled Then Exit Sub")
        $code = $code.Replace('reply = ClarifyAction(request)', @"
If True Then
        btnSend.Caption = "Отменить"
        btnSend.Enabled = True
        reply = QueryV2(request, Me, Not analysisOnly, registerUndo)
        If analysisOnly And contextChangedWhileWaiting Then reply = "Область изменилась. Повторите запрос."
        AppendChat "Ассистент", reply
        GoTo Finished
    End If
    reply = ClarifyAction(request)
"@)
        $code = $code.Replace('Finished:', "Finished:`r`n    btnSend.Caption = ""Отправить""")
        $chat.DeleteLines(1,$chat.CountOfLines)
        $chat.AddFromString($code + "`r`nPublic Property Get ScopeChanged() As Boolean`r`n    ScopeChanged = contextChangedWhileWaiting`r`nEnd Property`r`n")
        $project.VBComponents.Item('frmLocalChat').Properties.Item('Caption').Value = 'AI-ассистент 2.0 для Excel'
    }
    Control $f TextBox txtChat      16 150 430 175 '' display
    Control $f Label lblStatus      16 330 430 16 '' small
    Control $f TextBox txtRequest   16 350 328 41 '' multiline
    Control $f CommandButton btnSend 352 350 98 27 'Отправить' primary

    $f = New-Form $project 'frmLocalSettings' 'Настройки локальной модели' 396 250 'Settings.vba'
    Control $f Label lblTitle       16 12 350 30 'Подключение к LM Studio' title
    Control $f Label lblAddress     16 50 183 18 'Сервер 127.0.0.1' heading
    Control $f Label lblPort       210 50 52 18 'Порт'
    Control $f TextBox txtPort     266 47 100 22
    Control $f Label lblModel       16 83 180 18 'Загруженная модель' heading
    Control $f ComboBox cmbModel   16 103 350 22
    Control $f CommandButton btnRefresh 16 134 160 24 'Обновить и проверить'
    Control $f Label lblResult     16 164 350 25 '' small
    Control $f CommandButton btnClose 176 195 92 23 'Закрыть'
    Control $f CommandButton btnSave 274 195 92 23 'Сохранить' primary

    $f = New-Form $project 'frmLocalHelp' 'Справка AI-ассистента' 420 352 'Help.vba'
    Control $f Label lblTitle 16 13 370 27 'Справка' title
    Control $f TextBox txtHelp 16 49 370 230 '' display
    Control $f CommandButton btnClose 286 291 100 23 'Закрыть' primary

    $book.IsAddin = $true
    $book.SaveAs($unpacked, 55)
} finally {
    try {
        if ($book) { $book.Close($false) }
        if ($app) { $app.Quit() }
    } finally {
        if ($hadTrust) { Set-ItemProperty -LiteralPath $registry -Name AccessVBOM -Value $prior.AccessVBOM -Type DWord }
        else { Remove-ItemProperty -LiteralPath $registry -Name AccessVBOM -ErrorAction SilentlyContinue }
    }
}

$null = New-Item -ItemType Directory -Path (Split-Path $output -Parent) -Force
py (Join-Path $PSScriptRoot 'package.py') package $unpacked $output
if ($LASTEXITCODE -ne 0) { throw 'Ribbon packaging failed.' }
Get-Item -LiteralPath $output | Select-Object FullName,Length
