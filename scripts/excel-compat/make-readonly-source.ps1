# 読み取り専用になる部品（条件付き書式付きのピボットテーブルと、そのスライサー・ピボットグラフのグラフシート）と、書き戻せるシートの上のグラフを含む元ファイルを、Excel 自身（COM）で作る。
# 「この部分を除いた別名のファイル」を作って、Excel で修復なしに開けるか・ほかが変わらないかを確かめるためのもの。
# make-source.ps1 の元ファイルに、部品を足して保存し直す。
# 使い方: powershell -NoProfile -ExecutionPolicy Bypass -File make-readonly-source.ps1 -Out <出力 .xlsx>
param([Parameter(Mandatory = $true)][string]$Out)
$ErrorActionPreference = 'Stop'
trap { [Console]::Error.WriteLine("行 $($_.InvocationInfo.ScriptLineNumber): $($_.InvocationInfo.Line.Trim())"); break }
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$Out = [IO.Path]::GetFullPath($Out)
& (Join-Path $PSScriptRoot 'make-source.ps1') -Out $Out | Out-Null

$x = New-Object -ComObject Excel.Application
$x.DisplayAlerts = $false
try {
  $wb = $x.Workbooks.Open($Out)
  $s1 = $wb.Worksheets.Item('データ')

  # シートの上のグラフ（データの品名と金額）
  $co = $s1.ChartObjects().Add(30, 260, 240, 150); $co.Name = '金額グラフ'
  $co.Chart.ChartType = 51  # xlColumnClustered
  $co.Chart.SetSourceData($s1.Range('A1:A5,D1:D5'))

  # ピボットテーブル（新しいシートに）
  $pv = $wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item('単価表')); $pv.Name = '集計'
  $pc = $wb.PivotCaches().Create(1, 'データ!R1C1:R5C4')
  $pt = $pc.CreatePivotTable('集計!R3C1', '品名別')
  $pt.PivotFields('品名').Orientation = 1  # xlRowField
  [void]$pt.AddDataField($pt.PivotFields('金額'), '合計 / 金額', -4157)  # xlSum
  # ピボットの条件付き書式（データバー）。ツールは書き戻せないので、ピボット（とピボットグラフ）が読み取り専用の理由になる
  [void]$pt.DataBodyRange.FormatConditions.AddDatabar()
  # そのピボットのスライサー（指す先を書き戻せないので、ブックのスライサー・タイムラインがすべて読み取り専用の理由になる）
  $sc = $wb.SlicerCaches.Add2($pt, '品名')
  [void]$sc.Slicers.Add($pv, [Type]::Missing, '集計スライサー', '品名', 300, 10, 100, 120)

  # ピボットグラフのグラフシート（最後に置く）。ふつうのグラフシートは書き戻せるので、ピボットグラフだけが読み取り専用の理由になる
  $cs = $wb.Charts.Add([Type]::Missing, $wb.Sheets.Item($wb.Sheets.Count)); $cs.Name = '数量グラフ'
  $cs.ChartType = 5  # xlPie
  $cs.SetSourceData($pt.TableRange1)

  $s1.Activate(); [void]$s1.Range('A1').Select()
  $wb.Save()
  $wb.Close($false)
  "作成: $Out"
} finally {
  $x.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($x)
}
