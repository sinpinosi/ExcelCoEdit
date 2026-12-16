# 行・列の挿入・削除を Excel（COM）自身で行い、別名で保存する（ツールの結果と比べるための「正解」）。
# 使い方: powershell -NoProfile -ExecutionPolicy Bypass -File struct-ops.ps1 -Path <元 .xlsx> -Out <出力 .xlsx> -Ops "row:1:2,row:4:-1,col:1:1"
#   Ops は「行か列:位置:数」をカンマで並べたもの。数が正なら挿入（位置の前に入れる）、負なら削除（位置から）。対象は 単価表 シート
param(
  [Parameter(Mandatory = $true)][string]$Path,
  [Parameter(Mandatory = $true)][string]$Out,
  [Parameter(Mandatory = $true)][string]$Ops
)
$ErrorActionPreference = 'Stop'
trap { [Console]::Error.WriteLine("行 $($_.InvocationInfo.ScriptLineNumber): $($_.InvocationInfo.Line.Trim())"); break }
$Path = [IO.Path]::GetFullPath($Path)
$Out = [IO.Path]::GetFullPath($Out)
if (Test-Path $Out) { Remove-Item $Out }

$x = New-Object -ComObject Excel.Application
$x.DisplayAlerts = $false
try {
  # 他のブックへのリンクは読み直さない（リンク元は消してある）
  $wb = $x.Workbooks.Open($Path, 0)
  $s = $wb.Worksheets.Item('単価表')
  foreach ($op in $Ops.Split(',')) {
    $axis, $at, $n = $op.Split(':')
    $at = [int]$at; $n = [int]$n
    $last = $at + [math]::Abs($n) - 1
    if ($axis -eq 'row') { $rg = $s.Range("$($at):$($last)").EntireRow }
    else { $rg = $s.Range($s.Cells.Item(1, $at), $s.Cells.Item(1, $last)).EntireColumn }
    if ($n -gt 0) { [void]$rg.Insert() } else { [void]$rg.Delete() }
  }
  $wb.Worksheets.Item(1).Activate()
  $wb.SaveAs($Out, 51)
  $wb.Close($false)
  "作成: $Out"
} finally {
  $x.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($x)
}
