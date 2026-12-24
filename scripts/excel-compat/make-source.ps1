# Excel の互換チェック用の元ファイルを、Excel 自身（COM）で作る。
# ツールで開いて編集・保存したあとも Excel で開けて、ツールが扱わない機能も残っているかを確かめるためのもの。
# 使い方: powershell -NoProfile -ExecutionPolicy Bypass -File make-source.ps1 -Out <出力 .xlsx>
param([Parameter(Mandatory = $true)][string]$Out)
$ErrorActionPreference = 'Stop'
trap { [Console]::Error.WriteLine("行 $($_.InvocationInfo.ScriptLineNumber): $($_.InvocationInfo.Line.Trim())"); break }
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$Out = [IO.Path]::GetFullPath($Out)
New-Item -ItemType Directory -Force (Split-Path $Out) | Out-Null
if (Test-Path $Out) { Remove-Item $Out }

# 画像に使う小さな PNG
Add-Type -AssemblyName System.Drawing
$png = Join-Path (Split-Path $Out) 'compat-pic.png'
$bmp = New-Object Drawing.Bitmap 40, 30
$g = [Drawing.Graphics]::FromImage($bmp); $g.Clear([Drawing.Color]::SteelBlue); $g.Dispose()
$bmp.Save($png, [Drawing.Imaging.ImageFormat]::Png); $bmp.Dispose()
$linkSrc = Join-Path (Split-Path $Out) 'リンク元.xlsx'
if (Test-Path $linkSrc) { Remove-Item $linkSrc }
# 外部データの取り込み（テキスト）の元。保存後に消し、つながっていない状態にする
$csv = Join-Path (Split-Path $Out) 'compat-src.csv'
[IO.File]::WriteAllText($csv, "name,qty`r`napple,3`r`norange,5`r`n", [Text.Encoding]::UTF8)

$x = New-Object -ComObject Excel.Application
$x.DisplayAlerts = $false
try {
  $wb = $x.Workbooks.Add()
  while ($wb.Worksheets.Count -lt 2) { [void]$wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count)) }
  $s1 = $wb.Worksheets.Item(1); $s1.Name = 'データ'
  $s2 = $wb.Worksheets.Item(2); $s2.Name = '単価表'

  # --- 値・数式・表示形式 ---
  $s1.Range('A1:E1').Value2 = @('品名', '数量', '単価', '金額', '日付')
  $rows = @(@('りんご', 3, 120), @('みかん', 5, 80), @('ぶどう', 2, 300), @('もも', 4, 250))
  for ($i = 0; $i -lt $rows.Count; $i++) {
    $r = $i + 2
    $s1.Cells.Item($r, 1).Value2 = $rows[$i][0]
    $s1.Cells.Item($r, 2).Formula = "$($rows[$i][1])"
    $s1.Cells.Item($r, 3).Formula = "=VLOOKUP(A$r,単価表!`$A`$1:`$B`$10,2,FALSE)"
    $s1.Cells.Item($r, 4).Formula = "=B$r*C$r"
    $s1.Cells.Item($r, 5).Formula = "=DATE(2026,12,$r)"
  }
  $s1.Range('A6').Value2 = '合計'
  $s1.Range('D6').Formula = '=SUM(D2:D5)'
  $s1.Range('F2').Formula = '=D2/$D$6'
  $s1.Range('G2').Formula = 'TRUE'
  $s1.Range('D2:D6').NumberFormat = '#,##0'
  $s1.Range('E2:E5').NumberFormat = 'yyyy/mm/dd'
  $s1.Range('F2').NumberFormat = '0.0%'
  for ($i = 0; $i -lt $rows.Count; $i++) { $s2.Cells.Item($i + 1, 1).Value2 = $rows[$i][0]; $s2.Cells.Item($i + 1, 2).Formula = "$($rows[$i][2])" }

  # --- 書式・罫線・列幅・行高・結合・非表示 ---
  $h = $s1.Range('A1:E1'); $h.Font.Bold = $true; $h.Interior.Color = 0xF2DDC6; $h.HorizontalAlignment = -4108
  $s1.Range('A6').Font.Color = 0x0000C0
  $s1.Range('A1:E6').Borders.LineStyle = 1
  $s1.Columns.Item(1).ColumnWidth = 14
  $s1.Rows.Item(1).RowHeight = 24
  $s1.Range('A8:C8').Merge(); $s1.Range('A8').Value2 = '結合したセル'
  $s1.Columns.Item(8).Hidden = $true
  $s1.Rows.Item(10).Hidden = $true

  # --- Excel の機能（ツールは画面に出さないが、残ってほしいもの） ---
  $fc = $s1.Range('D2:D5').FormatConditions.Add(1, 5, '=500'); $fc.Interior.Color = 0x9CC7FF
  $v = $s1.Range('B2:B5').Validation; $v.Add(1, 1, 1, '1', '100')
  $v2 = $s1.Range('G2').Validation; $v2.Add(3, 1, 1, 'はい,いいえ')
  # 別シート（単価表）の範囲をマスタにしたプルダウン
  $v3 = $s1.Range('G4').Validation; $v3.Add(3, 1, 1, '=単価表!$A$1:$A$4')
  [void]$s1.Range('A2').AddComment('メモです')
  # 値の無いセルのメモ（ExcelJS は読み込みで捨てる）
  [void]$s1.Range('J15').AddComment('空のセルのメモ')
  [void]$wb.Names.Add('合計金額', '=データ!$D$6')
  [void]$s1.Hyperlinks.Add($s1.Range('A12'), 'https://example.com/', '', '説明文', 'リンク')
  # ExcelJS が落とす・中身を変えるリンク：同じファイルの中、数式・数値のセル、結合したセル、複数のセル
  $s1.Range('A13').Value2 = '単価表へ'; [void]$s1.Hyperlinks.Add($s1.Range('A13'), '', '単価表!A1:B4', '単価表を開く')
  $s1.Range('B13').Formula = '=B2+1'; [void]$s1.Hyperlinks.Add($s1.Range('B13'), 'https://example.com/f', 'sec')
  $s1.Range('C13').Formula = '7'; [void]$s1.Hyperlinks.Add($s1.Range('C13'), 'https://example.com/?a=1&b=2')
  $s1.Range('A14:B14').Merge(); $s1.Range('A14').Value2 = '結合'; [void]$s1.Hyperlinks.Add($s1.Range('A14'), 'https://example.com/m')
  $s1.Range('D13:E14').Value2 = '範囲'; [void]$s1.Hyperlinks.Add($s1.Range('D13:E14'), 'https://example.com/r')
  $s1.Tab.Color = 0x50B000
  $s1.PageSetup.Orientation = 2
  $s1.PageSetup.PrintArea = '$A$1:$F$8'
  $s1.PageSetup.CenterHeader = '売上'
  [void]$s1.Range('A1:G6').AutoFilter(1)
  $s1.Activate(); $x.ActiveWindow.SplitRow = 1; $x.ActiveWindow.SplitColumn = 0; $x.ActiveWindow.FreezePanes = $true
  # テーブル（ListObject）は別シートに置く（オートフィルターと範囲が重なると作れない）
  $s2.Range('D1:E1').Value2 = @('区分', '件数')
  $s2.Range('D2').Value2 = '甲'; $s2.Range('E2').Formula = '1'; $s2.Range('D3').Value2 = '乙'; $s2.Range('E3').Formula = '2'
  $lo = $s2.ListObjects.Add(1, $s2.Range('D1:E3'), [Type]::Missing, 1); $lo.Name = '区分表'
  # 列の書式（Excel は dataDxfId として styles.xml の dxf を指す。ツールは dxf を足して番号を付け替える）
  $lo.ListColumns.Item(2).DataBodyRange.NumberFormat = '0.0'
  # ピボットテーブル（元のデータはデータ!A1:E5。単価表の行・列の操作と交わらない A8 に置く）
  $pc = $wb.PivotCaches().Create(1, 'データ!R1C1:R5C5')
  $pt = $pc.CreatePivotTable('単価表!R8C1', '品名別')
  $pt.PivotFields('品名').Orientation = 1  # xlRowField
  [void]$pt.AddDataField($pt.PivotFields('数量'), '合計 / 数量', -4157)  # xlSum
  # スライサー（テーブルの区分・ピボットの品名）とタイムライン（ピボットの日付）。ツールは部品ごと書き戻す
  $ts = $wb.SlicerCaches.Add2($lo, '区分')
  [void]$ts.Slicers.Add($s2, [Type]::Missing, '区分スライサー', '区分', 660, 10, 100, 120)
  $ps = $wb.SlicerCaches.Add2($pt, '品名')
  [void]$ps.Slicers.Add($s2, [Type]::Missing, '品名スライサー', '品名', 660, 140, 100, 120)
  $tl = $wb.SlicerCaches.Add2($pt, '日付', [Type]::Missing, 2)  # xlTimeline
  [void]$tl.Slicers.Add($s2, [Type]::Missing, '日付タイムライン', '日付', 660, 270, 260, 110)

  # --- 図形・画像 ---
  $r1 = $s1.Shapes.AddShape(1, 400, 30, 100, 40); $r1.Name = '四角1'; $r1.TextFrame2.TextRange.Text = '四角'
  $c1 = $s1.Shapes.AddShape(106, 400, 100, 120, 50); $c1.Name = '吹き出し1'; $c1.TextFrame2.TextRange.Text = '吹き出し'
  $ln = $s1.Shapes.AddLine(400, 180, 500, 220); $ln.Name = '線1'
  $ov = $s1.Shapes.AddShape(9, 520, 30, 60, 40); $ov.Name = '楕円1'
  $pic = $s1.Shapes.AddPicture($png, 0, 1, 520, 100, 40, 30); $pic.Name = '画像1'
  # シートの上のグラフ（単価表の品名と単価）。行・列の操作で系列の参照がずれるかも比べる
  $uc = $s2.ChartObjects().Add(400, 120, 240, 150); $uc.Name = '単価グラフ'
  $uc.Chart.ChartType = 51  # xlColumnClustered
  $uc.Chart.SetSourceData($s2.Range('A1:B4'))
  # グラフシート（データと単価表の間）。後ろの単価表の印刷範囲（名前の localSheetId）がずれないか、行・列の操作で系列の参照がずれるかも比べる
  $cs = $wb.Charts.Add([Type]::Missing, $s1); $cs.Name = '単価の推移'
  $cs.ChartType = 4  # xlLine
  $cs.SetSourceData($s2.Range('A1:B4'))
  $s2.PageSetup.PrintArea = '$A$1:$B$4'

  # --- 他のブックへのリンク（保存後にリンク元を消し、つながっていない状態にする） ---
  $lb = $x.Workbooks.Add()
  $l1 = $lb.Worksheets.Item(1); $l1.Name = 'Price'
  $l1.Range('A1').Formula = '100'; $l1.Range('A2').Formula = '200'
  $l2 = $lb.Worksheets.Add([Type]::Missing, $l1); $l2.Name = 'My Sheet'; $l2.Range('B3').Formula = '7'
  $lb.SaveAs($linkSrc, 51)
  $s1.Range('I2').Formula = '=[リンク元.xlsx]Price!$A$1*2'
  $s1.Range('I3').Formula = '=SUM([リンク元.xlsx]Price!$A$1:$A$2)+B2'
  $s1.Range('I4').Formula = "='[リンク元.xlsx]My Sheet'!`$B`$3+1"
  $s2.Range('G1').Formula = '=[リンク元.xlsx]Price!$A$2+B1'
  [void]$wb.Names.Add('外部単価', '=[リンク元.xlsx]Price!$A$2')
  [void]$wb.Names.Add('外部空白', "='[リンク元.xlsx]My Sheet'!`$B`$3")
  $lb.Close($false)

  # --- クエリ・接続（取込シート）。ツールは接続・queryTable・Power Query の部品ごと書き戻す ---
  $s3 = $wb.Worksheets.Add([Type]::Missing, $s2); $s3.Name = '取込'
  # テキストの取り込み（テーブルなしの外部データ範囲。名前 取込 → ExternalData_ の名前が付く）
  $qt = $s3.QueryTables.Add("TEXT;$csv", $s3.Range('A1'))
  $qt.TextFileCommaDelimiter = $true
  $qt.TextFileParseType = 1
  $qt.Name = '取込'
  [void]$qt.Refresh($false)
  # Power Query（固定の表を読み込むクエリと、その結果のテーブル）
  $m = "let`r`n    T = #table({`"区分`",`"件数`"},{{`"甲`",1},{`"乙`",2}})`r`nin`r`n    T"
  [void]$wb.Queries.Add('固定表', $m)
  $pq = $s3.ListObjects.Add(0, 'OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location=固定表;Extended Properties=""', [Type]::Missing, 1, $s3.Range('E1'))
  $pq.QueryTable.CommandType = 2
  $pq.QueryTable.CommandText = 'SELECT * FROM [固定表]'
  $pq.QueryTable.ListObject.DisplayName = '固定表'
  [void]$pq.QueryTable.Refresh($false)

  $s1.Activate(); $s1.Range('A1').Select()
  $wb.SaveAs($Out, 51)
  $wb.Close($false)
  "作成: $Out"
} finally {
  $x.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($x)
  Remove-Item $png -ErrorAction SilentlyContinue
  Remove-Item $linkSrc -ErrorAction SilentlyContinue
  Remove-Item $csv -ErrorAction SilentlyContinue
}
