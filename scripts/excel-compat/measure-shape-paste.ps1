# 図形の複製・貼り付けで、Excel が新しい図形をどこに置くかを測る（ツールの置き方を合わせるため）。
# Excel を表示し、キー入力（SendKeys）で Ctrl+D・Ctrl+C → Ctrl+V を送って、増えた図形の位置（pt）を出す。
# 使い方: powershell -NoProfile -ExecutionPolicy Bypass -File measure-shape-paste.ps1
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Windows.Forms
Add-Type @'
using System; using System.Runtime.InteropServices;
public static class W { [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr h); }
'@
$x = New-Object -ComObject Excel.Application
$x.Visible = $true
$x.DisplayAlerts = $false
function Keys($k) {
  [void][W]::SetForegroundWindow([IntPtr]$x.Hwnd)
  Start-Sleep -Milliseconds 400
  [System.Windows.Forms.SendKeys]::SendWait($k)
  Start-Sleep -Milliseconds 1200
}
function Clean { for ($i = $s.Shapes.Count; $i -ge 1; $i--) { if ($s.Shapes.Item($i).Name -ne $a.Name) { $s.Shapes.Item($i).Delete() } } }
function Last($s) { $s.Shapes.Item($s.Shapes.Count) }
function Show($label, $sh, $base) {
  '{0}: left={1} top={2} (元から dx={3} dy={4}) 左上のセル={5} 件数={6}' -f $label, $sh.Left, $sh.Top, ($sh.Left - $base.Left), ($sh.Top - $base.Top), $sh.TopLeftCell.Address($false, $false), $sh.Parent.Shapes.Count
}
try {
  $wb = $x.Workbooks.Add()
  $s = $wb.Worksheets.Item(1)
  $x.ActiveWindow.Zoom = 100
  $a = $s.Shapes.AddShape(1, 100, 100, 80, 40)  # 四角

  # 1) Ctrl+D を2回（2回目は複製した図形を選んだまま）
  $a.Select(); Keys '^d'
  $d1 = Last $s; Show 'Ctrl+D 1回目' $d1 $a
  Keys '^d'
  $d2 = Last $s; Show 'Ctrl+D 2回目（1回目の図形から）' $d2 $d1
  Clean

  # 2) 図形を選んで Ctrl+C → そのまま Ctrl+V を3回
  $a.Select(); Keys '^c'
  Keys '^v'; $p1 = Last $s; Show 'Ctrl+V 1回目（図形を選んだまま）' $p1 $a
  Keys '^v'; $p2 = Last $s; Show 'Ctrl+V 2回目' $p2 $a
  Keys '^v'; $p3 = Last $s; Show 'Ctrl+V 3回目' $p3 $a
  Clean

  # 2b) 1回貼った後、元の図形を選び直してもう一度貼る（ずれの基準が「選んでいる図形」か「貼った回数」か）
  $a.Select(); Keys '^c'
  Keys '^v'; $q1 = Last $s; Show '2b 1回目' $q1 $a
  $a.Select(); Keys '^v'; $q2 = Last $s; Show '2b 元を選び直して2回目' $q2 $a
  # 遠くの別の図形を選んで貼る
  $b = $s.Shapes.AddShape(1, 400, 300, 50, 50)
  $b.Select(); Keys '^v'; $q3 = Last $s; Show '2b 別の図形（400,300）を選んで3回目' $q3 $a
  Clean

  # 2c) 図形を選んで貼った後、セルを選んで貼り、また図形を選んで貼る
  $a.Select(); Keys '^c'
  Keys '^v'; $r1 = Last $s; Show '2c 1回目' $r1 $a
  $s.Range('H3').Select(); Keys '^v'; $r2 = Last $s; Show '2c セル H3 で' $r2 $a
  $a.Select(); Keys '^v'; $r3 = Last $s; Show '2c 元を選んで' $r3 $a
  Clean

  # 3) コピー後にセル D10 を選んで Ctrl+V
  $a.Select(); Keys '^c'
  $s.Range('D10').Select(); Keys '^v'
  $c1 = Last $s; Show 'セル D10 を選んで Ctrl+V' $c1 $a
  'D10 の left={0} top={1}' -f $s.Range('D10').Left, $s.Range('D10').Top
  Clean

  # 4) 元の図形が見えない所までスクロールしてから、図形を選んだまま貼る（コピー → 下へスクロール → Ctrl+V）
  $a.Select(); Keys '^c'
  $x.ActiveWindow.ScrollRow = 200
  Keys '^v'; $f1 = Last $s; Show '元が見えない所で Ctrl+V（図形を選んだまま）' $f1 $a
  '見えている左上のセル={0} left={1} top={2}' -f $x.ActiveWindow.VisibleRange.Cells.Item(1, 1).Address($false, $false), $x.ActiveWindow.VisibleRange.Left, $x.ActiveWindow.VisibleRange.Top
  Clean

  # 5) 一度切り取ってから貼る（Ctrl+X → Ctrl+V。セルは A1 を選んだまま）
  $s.Range('F20').Select(); $x.ActiveWindow.ScrollRow = 1
  $a.Select(); Keys '^x'
  Keys '^v'; $x1 = Last $s; '{0}: left={1} top={2} 左上のセル={3}' -f 'Ctrl+X 直後に Ctrl+V', $x1.Left, $x1.Top, $x1.TopLeftCell.Address($false, $false)
} finally {
  if ($wb) { $wb.Close($false) }
  $x.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($x)
}
