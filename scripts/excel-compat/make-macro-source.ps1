# マクロ・ボタン入りの .xlsm を Excel 自身（COM）で作る（互換チェックの元ファイル）。
# マクロだけは make-macro-base.mjs が組み立てたもの（-Base）を開いて使い、残りを Excel で足して保存し直す。
# 使い方: powershell -NoProfile -ExecutionPolicy Bypass -File make-macro-source.ps1 -Base <元の .xlsm> -Out <出力 .xlsm>
param([Parameter(Mandatory = $true)][string]$Base, [Parameter(Mandatory = $true)][string]$Out)
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$Base = [IO.Path]::GetFullPath($Base); $Out = [IO.Path]::GetFullPath($Out)
$none = [Type]::Missing
# 前回の出力があると、SaveAs が上書きの確認を（見えないまま）出して止まる
if (Test-Path -LiteralPath $Out) { Remove-Item -LiteralPath $Out }
$x = New-Object -ComObject Excel.Application
$x.DisplayAlerts = $false
try {
  $wb = $x.Workbooks.Open($Base)
  $s = $wb.Worksheets.Item('操作')
  $s.Range('A1').Value2 = '数量'; $s.Range('B1').Value2 = 3; $s.Range('B2').Formula = '=B1*2'
  $s.Range('B3').Formula = '=Twice(B1)'  # マクロの関数を使う数式
  # 別のシート（一覧）と、メモ・ボタンのあるシート、グラフシート
  $m = $wb.Worksheets.Add($none, $s); $m.Name = '一覧'
  foreach ($i in 1..4) { $m.Cells.Item($i, 1).Value2 = "項目$i" }
  $n = $wb.Worksheets.Add($none, $m); $n.Name = 'メモとボタン'
  $n.Range('A1').Value2 = 'x'; [void]$n.Range('A1').AddComment('メモです')
  $cs = $wb.Charts.Add($none, $n); $cs.Name = 'グラフ'; $cs.SetSourceData($m.Range('A1:A4'))
  # フォーム コントロール
  $b = $s.Shapes.AddFormControl(0, 100, 80, 80, 24); $b.Name = '実行ボタン'; $b.OnAction = 'Hello'; $b.TextFrame.Characters().Text = '実行'
  $c = $s.Shapes.AddFormControl(1, 100, 120, 80, 20); $c.Name = 'チェック1'; $c.ControlFormat.LinkedCell = '$D$1'; $c.ControlFormat.Value = 1
  $d = $s.Shapes.AddFormControl(2, 100, 150, 80, 20); $d.Name = '選択1'; $d.ControlFormat.ListFillRange = '一覧!$A$2:$A$4'; $d.ControlFormat.LinkedCell = '一覧!$C$3'
  $b2 = $n.Shapes.AddFormControl(0, 100, 60, 80, 24); $b2.Name = 'ボタン2'; $b2.OnAction = 'Hello'
  # 図形に付けたマクロ（ツールが編集できる図形）
  $r = $s.Shapes.AddShape(1, 220, 100, 80, 30); $r.Name = '四角マクロ'; $r.OnAction = 'Hello'
  # セル範囲でない名前（定数・数式・非表示）と、ヘッダーの画像
  [void]$wb.Names.Add('税率', '=0.1'); [void]$wb.Names.Add('可変範囲', '=OFFSET(一覧!$A$2,0,0,3,1)'); [void]$wb.Names.Add('隠し', '=一覧!$A$1', $false)
  $png = Join-Path (Split-Path $Out) 'ヘッダー.png'
  Add-Type -AssemblyName System.Drawing
  $bmp = New-Object Drawing.Bitmap 24, 12; $bmp.SetPixel(3, 3, [Drawing.Color]::Red); $bmp.Save($png, [Drawing.Imaging.ImageFormat]::Png); $bmp.Dispose()
  $m.PageSetup.LeftHeaderPicture.Filename = $png; $m.PageSetup.LeftHeader = '&G'
  $s.Activate(); [void]$s.Range('A1').Select()
  $wb.SaveAs($Out, 52)  # xlOpenXMLWorkbookMacroEnabled
  $wb.Close($false)
  "作成: $Out"
} finally {
  $x.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($x)
}
