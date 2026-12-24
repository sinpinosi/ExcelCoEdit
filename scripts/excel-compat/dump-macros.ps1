# マクロ付きブックを Excel（COM）で開き、マクロ・コード名・ボタンの状態を JSON にし、マクロを実際に動かして確かめる。
# 使い方: powershell -NoProfile -ExecutionPolicy Bypass -File dump-macros.ps1 -Path <.xlsm> -Out <.json>
param([Parameter(Mandatory = $true)][string]$Path, [Parameter(Mandatory = $true)][string]$Out)
$ErrorActionPreference = 'Stop'
$Path = [IO.Path]::GetFullPath($Path); $Out = [IO.Path]::GetFullPath($Out)
function Safe([scriptblock]$f) { try { & $f } catch { $null } }
$x = New-Object -ComObject Excel.Application
$x.DisplayAlerts = $false
$res = [ordered]@{ open = $false }
try {
  try { $wb = $x.Workbooks.Open($Path, 0, $true) } catch { $res.error = $_.Exception.Message; $wb = $null }
  if ($wb) {
    $res.open = $true
    $res.vba = $wb.HasVBProject
    $res.codeNames = @("ブック:$($wb.CodeName)") + @(foreach ($s in $wb.Sheets) { "$($s.Name):$($s.CodeName)" })
    $res.controls = @(foreach ($s in $wb.Worksheets) { foreach ($p in $s.Shapes) {
          [ordered]@{
            sheet = $s.Name; name = $p.Name; type = $p.Type; form = (Safe { $p.FormControlType }); macro = (Safe { $p.OnAction }) -replace '^.*!', ''
            link = (Safe { $p.ControlFormat.LinkedCell }); list = (Safe { $p.ControlFormat.ListFillRange }); value = (Safe { $p.ControlFormat.Value })
            text = $(if ($p.Type -eq 8) { Safe { $p.TextFrame.Characters().Text } } else { $null }); at = "$($p.TopLeftCell.Address(0,0)):$($p.BottomRightCell.Address(0,0))"
            prog = $(if ($p.Type -eq 12 -or $p.Type -eq 7) { Safe { $p.OLEFormat.ProgId } } else { $null })
          } } })
    $res.names = @(foreach ($n in $wb.Names) { "$($n.Name):$($n.RefersTo):$($n.Visible)" })
    $res.headers = @(foreach ($s in $wb.Worksheets) { if ($s.PageSetup.LeftHeader) { $g = $s.PageSetup.LeftHeaderPicture; "$($s.Name):$($s.PageSetup.LeftHeader):$([math]::Round($g.Width, 1))x$([math]::Round($g.Height, 1))" } })
    $res.comments = @(foreach ($s in $wb.Worksheets) { foreach ($c in $s.Comments) { "$($s.Name)!$($c.Parent.Address(0,0)):$($c.Text())" } })
    if ($res.vba) {
      $s1 = $wb.Worksheets.Item('操作'); $s1.Activate()
      $res.udf = $s1.Range('B3').Text
      $res.twice = Safe { $x.Run('Twice', 21) }
      [void](Safe { $x.Run('Hello') }); $res.hello = $s1.Range('F1').Text
      # シートのモジュールの Me が、そのシートを指すか（コード名で結び付いているか）
      [void](Safe { $x.Run('Sheet1.WhoAmI') }); $res.whoAmI = $s1.Range('G1').Text
    }
    $wb.Close($false)
  }
} finally {
  $x.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($x)
}
[IO.File]::WriteAllText($Out, ($res | ConvertTo-Json -Depth 6), (New-Object Text.UTF8Encoding $false))
