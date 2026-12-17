# (개발용, 엑셀이 설치된 Windows) xlsx 파일을 엑셀로 열어, 다시 계산한 값을 JSON으로 내놓는다.
# 엑셀이 파일을 고쳐서(복구해서) 열었으면 repaired가 true다 (엑셀은 복구할 때 임시 폴더에 error*.xml을 남긴다).
#   powershell -File scripts/excel-check.ps1 -Path a.xlsx [-Pdf a.pdf]
param([Parameter(Mandatory = $true)][string]$Path, [string]$Pdf = "")
$ErrorActionPreference = "Stop"
$full = (Resolve-Path $Path).Path
$before = @(Get-ChildItem $env:TEMP -Filter "error*.xml" -ErrorAction SilentlyContinue | ForEach-Object { $_.FullName })
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
$result = [ordered]@{ ok = $false; repaired = $false; error = $null; sheets = @() }
try {
  # UpdateLinks 0(외부 연결 안 고침), ReadOnly
  $wb = $excel.Workbooks.Open($full, 0, $true)
  $excel.CalculateFull()
  foreach ($ws in $wb.Worksheets) {
    $used = $ws.UsedRange
    $cells = [ordered]@{}
    $rows = [Math]::Min($used.Rows.Count, 200)
    $cols = [Math]::Min($used.Columns.Count, 20)
    for ($r = 1; $r -le $rows; $r++) {
      for ($c = 1; $c -le $cols; $c++) {
        $cell = $used.Cells.Item($r, $c)
        $value = $cell.Value2
        if ($null -ne $value -and "$value" -ne "") {
          $entry = [ordered]@{ value = $value; text = $cell.Text }
          if ($cell.HasFormula) { $entry.formula = $cell.Formula }
          $cells[$cell.Address($false, $false)] = $entry
        }
      }
    }
    # 숨긴 행(자동 필터로 거른 행 포함), 자동 필터 범위와 조건이 걸린 열, 차트·조건부 서식 수
    $hidden = @()
    for ($r = 1; $r -le [Math]::Min($used.Row + $used.Rows.Count, 300); $r++) { if ($ws.Rows.Item($r).Hidden) { $hidden += $r } }
    $filter = $null
    if ($ws.AutoFilterMode) {
      $af = $ws.AutoFilter
      $on = @()
      for ($i = 1; $i -le $af.Filters.Count; $i++) { if ($af.Filters.Item($i).On) { $on += $i } }
      $filter = [ordered]@{ range = $af.Range.Address($false, $false); on = $on }
    }
    $result.sheets += [ordered]@{ name = $ws.Name; used = $used.Address($false, $false); cells = $cells; hidden = $hidden; filter = $filter; charts = $ws.ChartObjects().Count; formats = $ws.Cells.FormatConditions.Count }
  }
  if ($Pdf) { $wb.ExportAsFixedFormat(0, $Pdf) }
  $wb.Close($false)
  $result.ok = $true
} catch {
  $result.error = "$_"
} finally {
  $excel.Quit()
  [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
}
$after = @(Get-ChildItem $env:TEMP -Filter "error*.xml" -ErrorAction SilentlyContinue | ForEach-Object { $_.FullName })
$new = $after | Where-Object { $before -notcontains $_ }
if ($new) {
  $result.repaired = $true
  $result.repairLog = (Get-Content $new[0] -Raw -Encoding UTF8)
}
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$result | ConvertTo-Json -Depth 6 -Compress
