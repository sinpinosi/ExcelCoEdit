# .xlsx を Excel（COM）で開き、互換チェックで比べる中身を JSON にして書き出す。
# Excel が開けなかったら（修復の確認が出るものも含めて）{"open": false, "error": ...} を書く。
# 使い方: powershell -NoProfile -ExecutionPolicy Bypass -File dump.ps1 -Path <.xlsx> -Out <.json>
param([Parameter(Mandatory = $true)][string]$Path, [Parameter(Mandatory = $true)][string]$Out)
$ErrorActionPreference = 'Stop'
$Path = [IO.Path]::GetFullPath($Path)
$Out = [IO.Path]::GetFullPath($Out)

function Safe([scriptblock]$f) { try { & $f } catch { $null } }

$x = New-Object -ComObject Excel.Application
$x.DisplayAlerts = $false
$res = [ordered]@{ file = (Split-Path $Path -Leaf); open = $false }
try {
  try {
    # CorruptLoad は既定（修復しない）。壊れていれば例外になる
    $wb = $x.Workbooks.Open($Path, 0, $true)
  } catch {
    $res.error = $_.Exception.Message
    $wb = $null
  }
  if ($wb) {
    $res.open = $true
    $res.names = @(foreach ($n in $wb.Names) { [ordered]@{ name = $n.Name; ref = $n.RefersTo } })
    # 他のブックへのリンク（1 = xlExcelLinks）。ファイル名だけ比べる
    $res.links = @(foreach ($l in @(Safe { $wb.LinkSources(1) })) { if ($l) { Split-Path $l -Leaf } })
    # シートの並び（グラフシートも含む）と、グラフシートのグラフの系列の式
    $res.order = @(foreach ($s in $wb.Sheets) { $s.Name })
    $res.chartsheets = @(foreach ($c in $wb.Charts) {
        [ordered]@{
          name = $c.Name; type = $c.ChartType; visible = $c.Visible
          series = @(Safe { $sc = $c.SeriesCollection(); for ($i = 1; $i -le $sc.Count; $i++) { $sc.Item($i).Formula } })
        }
      })
    # スライサー・タイムライン（キャッシュの名前:種類（1 = スライサー、2 = タイムライン）:スライサーの名前）
    $res.slicers = @(foreach ($sc in $wb.SlicerCaches) { "$($sc.Name):$($sc.SlicerCacheType):$(@(foreach ($sl in $sc.Slicers) { $sl.Name }) -join ',')" })
    # 接続（名前:種類）・Power Query（名前:式）
    $res.connections = @(foreach ($c in $wb.Connections) { "$($c.Name):$($c.Type)" })
    $res.queries = @(foreach ($q in $wb.Queries) { "$($q.Name):$($q.Formula)" })
    $sheets = @()
    foreach ($s in $wb.Worksheets) {
      $sh = [ordered]@{ name = $s.Name }
      $cells = [ordered]@{}
      foreach ($c in $s.Range('A1:J15').Cells) {
        $f = $c.Formula
        if ($f -eq '' -and $c.Interior.ColorIndex -eq -4142 -and -not $c.Font.Bold) { continue }
        $cells[$c.Address(0, 0)] = [ordered]@{
          f = $f; text = $c.Text; fmt = $c.NumberFormat
          bold = [bool]$c.Font.Bold; color = $c.Font.Color; fill = $(if ($c.Interior.ColorIndex -eq -4142) { $null } else { $c.Interior.Color })
          h = $c.HorizontalAlignment; border = $c.Borders.Item(9).LineStyle
        }
      }
      $sh.cells = $cells
      $sh.colWidths = @(1..10 | ForEach-Object { $s.Columns.Item($_).ColumnWidth })
      $sh.colHidden = @(1..10 | ForEach-Object { [bool]$s.Columns.Item($_).Hidden })
      $sh.rowHeights = @(1..15 | ForEach-Object { $s.Rows.Item($_).RowHeight })
      $sh.rowHidden = @(1..15 | ForEach-Object { [bool]$s.Rows.Item($_).Hidden })
      $merges = @{}
      foreach ($c in $s.Range('A1:J15').Cells) { if ($c.MergeCells) { $merges[$c.MergeArea.Address(0, 0)] = 1 } }
      $sh.merges = @($merges.Keys | Sort-Object)
      $sh.condFormats = $s.Cells.FormatConditions.Count
      $sh.validations = @(foreach ($c in $s.Range('A1:J15').Cells) { $t = Safe { $c.Validation.Type }; if ($null -ne $t) { "$($c.Address(0,0)):${t}:$(Safe { $c.Validation.Formula1 })" } })
      $sh.comments = @(foreach ($cm in $s.Comments) { "$($cm.Parent.Address(0,0)):$($cm.Text())" })
      $sh.hyperlinks = @(foreach ($hl in $s.Hyperlinks) { "$($hl.Range.Address(0,0)):$($hl.Address):$($hl.SubAddress):$($hl.ScreenTip)" })
      $sh.tables = @(foreach ($lo in $s.ListObjects) { "$($lo.Name):$($lo.Range.Address(0,0))" })
      $sh.pivots = @(foreach ($pt in $s.PivotTables()) { "$($pt.Name):$($pt.TableRange2.Address(0,0)):$(Safe { $pt.SourceData })" })
      # 外部データの範囲（テーブルなしのもの:範囲:接続の文字列。テーブルのものは ListObject.QueryTable）
      $sh.queryTables = @(foreach ($q in $s.QueryTables) { "$($q.Name):$($q.ResultRange.Address(0,0)):$(Safe { $q.Connection })" })
      $sh.tableQueries = @(foreach ($lo in $s.ListObjects) { if ($lo.SourceType -eq 0 -or $lo.SourceType -eq 3) { "$($lo.Name):$(Safe { $lo.QueryTable.CommandText }):$(Safe { $lo.QueryTable.WorkbookConnection.Name })" } })
      $sh.autoFilter = [bool]$s.AutoFilterMode
      $sh.tabColor = $s.Tab.Color
      $sh.orientation = $s.PageSetup.Orientation
      $sh.printArea = $s.PageSetup.PrintArea
      $sh.header = $s.PageSetup.CenterHeader
      $s.Activate()
      $sh.freeze = "$([bool]$x.ActiveWindow.FreezePanes):$($x.ActiveWindow.SplitRow):$($x.ActiveWindow.SplitColumn)"
      $sh.shapes = @(foreach ($p in $s.Shapes) {
          [ordered]@{
            name = $p.Name; type = $p.Type; auto = (Safe { $p.AutoShapeType })
            left = [math]::Round($p.Left, 1); top = [math]::Round($p.Top, 1); w = [math]::Round($p.Width, 1); h = [math]::Round($p.Height, 1)
            text = (Safe { $p.TextFrame2.TextRange.Text })
            # グラフ（3 = msoChart）は系列の式（=SERIES(...)）を比べる。行・列の操作で参照がずれるかを見る
            series = $(if ($p.Type -eq 3) { @(Safe { $sc = $p.Chart.SeriesCollection(); for ($i = 1; $i -le $sc.Count; $i++) { $sc.Item($i).Formula } }) } else { $null })
          }
        })
      $sheets += $sh
    }
    $res.sheets = $sheets
    $wb.Close($false)
  }
} finally {
  $x.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($x)
}
[IO.File]::WriteAllText($Out, ($res | ConvertTo-Json -Depth 8), (New-Object Text.UTF8Encoding $false))
"書き出し: $Out（開けた: $($res.open)）"
