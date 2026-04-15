# Build creditSys_risk_from_collateral.js from Desktop risk CSV (UTF-8).
# G1,G2 -> A; G3 -> B; G4 -> C; G5 -> D; G6 -> E; G7+ -> BLOCK
# Column indices (0-based): 0=code, 1=name, 7=risk group number
# Picks CSV where first data row col0 is digits (excludes customer-id CSV).
$ErrorActionPreference = 'Stop'
$desktop = [Environment]::GetFolderPath('Desktop')
$outPath = Join-Path $desktop 'creditSys_risk_from_collateral.js'

function Test-IsRiskStockCsv([string]$path) {
  $lines = Get-Content -LiteralPath $path -Encoding UTF8 -TotalCount 3
  if ($lines.Count -lt 2) { return $false }
  $p0 = ($lines[1] -split ',')[0].Trim()
  return ($p0 -match '^\d{4,8}$')
}

function Find-RiskCsv([string]$root) {
  foreach ($f in (Get-ChildItem -LiteralPath $root -Filter '*.csv' -File)) {
    if (Test-IsRiskStockCsv $f.FullName) { return $f.FullName }
  }
  return $null
}

function RowCells([string]$line) {
  return @($line.Split(','))
}

$csvPath = Find-RiskCsv $desktop
if (-not $csvPath) { Write-Error 'No risk stock CSV on Desktop (first data row must start with numeric code).' }

$lines = Get-Content -LiteralPath $csvPath -Encoding UTF8
if ($lines.Count -lt 2) { Write-Error 'Risk CSV empty' }

$ICode = 0
$IName = 1
$IRisk = 7

function PadCode6([string]$raw) {
  $d = ($raw -replace '\D', '')
  if (-not $d) { return '' }
  if ($d.Length -ge 6) { return $d.Substring($d.Length - 6) }
  return $d.PadLeft(6, [char]'0')
}

function MapGToLetter([int]$g) {
  if ($g -le 2) { return 'A' }
  if ($g -eq 3) { return 'B' }
  if ($g -eq 4) { return 'C' }
  if ($g -eq 5) { return 'D' }
  if ($g -eq 6) { return 'E' }
  return $null
}

$grp = [ordered]@{}
$blk = [ordered]@{}

function Add-Keys($ht, [string]$key, $val) {
  if ([string]::IsNullOrWhiteSpace($key)) { return }
  if (-not $ht.Contains($key)) { $ht[$key] = $val }
}

for ($i = 1; $i -lt $lines.Count; $i++) {
  $cells = RowCells $lines[$i]
  if ($cells.Count -le $IRisk) { continue }
  $name = $cells[$IName].Trim()
  if (-not $name) { continue }
  $codeRaw = $cells[$ICode].Trim()
  $rn = 0
  [void][int]::TryParse($cells[$IRisk].Trim(), [ref]$rn)
  if ($rn -lt 1) { continue }

  $code6 = PadCode6 $codeRaw
  $composite = if ($code6) { '(' + $code6 + ')' + $name } else { '' }

  if ($rn -ge 7) {
    Add-Keys $blk $name 1
    if ($composite) { Add-Keys $blk $composite 1 }
    $nB = 0
    if ([int]::TryParse($codeRaw, [ref]$nB) -and $nB -gt 0) {
      $alt = '(' + [string]$nB + ')' + $name
      if ($alt -ne $composite) { Add-Keys $blk $alt 1 }
    }
  } else {
    $letter = MapGToLetter $rn
    if (-not $letter) { continue }
    Add-Keys $grp $name $letter
    if ($composite) { Add-Keys $grp $composite $letter }
    $nAlt = 0
    if ([int]::TryParse($codeRaw, [ref]$nAlt) -and $nAlt -gt 0) {
      $alt = '(' + [string]$nAlt + ')' + $name
      if ($alt -ne $composite) { Add-Keys $grp $alt $letter }
    }
  }
}

$grpJson = ($grp | ConvertTo-Json -Depth 3 -Compress)
$blkJson = ($blk | ConvertTo-Json -Depth 3 -Compress)
$sb = New-Object System.Text.StringBuilder
[void]$sb.AppendLine('/** Auto-generated risk map: G1~2=A,G3=B,G4=C,G5=D,G6=E,G7~9=BLOCK */')
[void]$sb.AppendLine('window.CREDIT_SYS_RISK_FROM_COLLATERAL = {')
[void]$sb.AppendLine('  GRP: ' + $grpJson + ',')
[void]$sb.AppendLine('  BLOCK: ' + $blkJson)
[void]$sb.AppendLine('};')
[System.IO.File]::WriteAllText($outPath, $sb.ToString(), [System.Text.UTF8Encoding]::new($false))
Write-Host "OK $outPath grp=$($grp.Count) block=$($blk.Count) source=$csvPath"
