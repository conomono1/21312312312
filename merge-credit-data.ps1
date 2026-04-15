# Build creditSys_merged_data.js from Desktop CSV (Korean filename) + optional legacy JS
# Source is ASCII-only; Korean strings come from the CSV at runtime.
$ErrorActionPreference = 'Stop'
$desktop = [Environment]::GetFolderPath('Desktop')
$csvPath = Get-ChildItem -LiteralPath $desktop -Filter '*.csv' |
  Where-Object { $_.Length -gt 500000 } |
  Sort-Object Length -Descending |
  Select-Object -First 1 -ExpandProperty FullName
if (-not $csvPath) {
  $csvPath = Get-ChildItem -LiteralPath $desktop -Filter '*.csv' | Sort-Object Length -Descending | Select-Object -First 1 -ExpandProperty FullName
}
if (-not $csvPath) { Write-Error 'No CSV on Desktop.' }
$outPath = Join-Path $desktop 'creditSys_merged_data.js'

$rows = Import-Csv -LiteralPath $csvPath -Encoding UTF8
if (-not $rows -or $rows.Count -lt 1) { Write-Error 'CSV empty' }

$cols = @($rows[0].PSObject.Properties | ForEach-Object { $_.Name })
function RowVal($row, [int]$ix) {
  if ($ix -lt 0 -or $ix -ge $cols.Count) { return '' }
  return $row.($cols[$ix])
}

function ParseNum([string]$v) {
  if ([string]::IsNullOrWhiteSpace($v)) { return 0.0 }
  $x = 0.0
  [void][double]::TryParse($v.Trim(), [ref]$x)
  return $x
}

function GradeToGrp([string]$rankRaw) {
  $s = [string]$rankRaw
  if ($s -match 'G1') { return 'A' }
  if ($s -match 'G2') { return 'B' }
  if ($s -match 'G3') { return 'C' }
  if ($s -match 'G4') { return 'D' }
  if ($s -match 'G5') { return 'E' }
  if ($s -match 'G6') { return 'E' }
  return 'C'
}

function GrpRank([string]$g) {
  switch ($g) {
    'A' { return 5 }
    'B' { return 4 }
    'C' { return 3 }
    'D' { return 2 }
    'E' { return 1 }
    default { return 3 }
  }
}

function WorstGrp([string]$a, [string]$b) {
  if ((GrpRank $a) -le (GrpRank $b)) { return $b } else { return $a }
}

$c0 = $cols[0]; $c1 = $cols[1]; $c2 = $cols[2]; $c3 = $cols[3]; $c4 = $cols[4]
$c5 = $cols[5]; $c6 = $cols[6]; $c7 = $cols[7]; $c8 = $cols[8]; $c9 = $cols[9]; $c11 = $cols[11]

$nonParen = $rows | Where-Object { -not ([string]$_.$c3).StartsWith('(') } | Select-Object -First 1
$cashKw = [string]$nonParen.$c4
$cashKw = $cashKw.Trim()
$uniq4 = @($rows | ForEach-Object { ([string]$_.$c4).Trim() } | Select-Object -Unique)
$creditKw = ($uniq4 | Where-Object { $_ -and $_ -ne $cashKw } | Select-Object -First 1)
if (-not $creditKw) { Write-Error 'Could not detect credit vs cash column values.' }

$stockSample = $rows | Where-Object { ([string]$_.$c3).StartsWith('(') } | Select-Object -First 1
$stockTypeVal = [string]$stockSample.$c2
$stockTypeVal = $stockTypeVal.Trim()

$CustPrefix = -join @([char]0xACE0, [char]0xAC1D, [char]0x005F)
function BuildCustId([string]$custName, [int]$fallbackIndex) {
  $m = [regex]::Match([string]$custName, '(\d+)$')
  if ($m.Success) {
    $digits = $m.Groups[1].Value
    $n = 0
    if ([int]::TryParse($digits, [ref]$n)) {
      $w = [Math]::Max(4, $digits.Length)
      return $CustPrefix + $n.ToString().PadLeft($w, '0')
    }
  }
  return $CustPrefix + $fallbackIndex.ToString().PadLeft(4, '0')
}

$stockMap = @{}

foreach ($r in $rows) {
  if (([string]$r.$c2).Trim() -ne $stockTypeVal) { continue }
  $name = [string]$r.$c3.Trim()
  if (-not $name) { continue }
  $eval = [int64][Math]::Floor((ParseNum (RowVal $r 6)))
  $isCredit = (([string]$r.$c4).Trim() -eq $creditKw)
  $cust = ([string]$r.$c0).Trim()
  $g = GradeToGrp ([string]$r.$c9)
  $halt = [bool]([string]$r.$c9 -match 'G6')
  $pnl = (ParseNum (RowVal $r 8)) / 100.0

  if (-not $stockMap.ContainsKey($name)) {
    $stockMap[$name] = @{
      used    = [int64]0
      custSet = New-Object 'System.Collections.Generic.HashSet[string]'
      pnlSum  = [double]0
      n       = 0
      grp     = 'C'
      halt    = $false
    }
  }
  $e = $stockMap[$name]
  if ($isCredit) { $e.used = [int64]$e.used + $eval }
  [void]$e.custSet.Add($cust)
  $e.pnlSum += $pnl
  $e.n++
  $e.grp = WorstGrp $e.grp $g
  if ($halt) { $e.halt = $true }
}

$byCust = $rows | Group-Object { ([string]$_.$c0).Trim() }
$db = [ordered]@{}
$custIndex = 0
$fallbackSeq = 1

foreach ($grp in ($byCust | Sort-Object Name)) {
  $custIndex++
  $first = $grp.Group[0]
  $custName = [string]$first.$c1
  $cid = BuildCustId $custName $custIndex
  if ($db.Contains($cid)) {
    while ($db.Contains($CustPrefix + $fallbackSeq.ToString().PadLeft(4, '0'))) { $fallbackSeq++ }
    $cid = $CustPrefix + $fallbackSeq.ToString().PadLeft(4, '0')
    $fallbackSeq++
  }
  $extNo = ([string]$first.$c0).Trim()

  $creditRows = @($grp.Group | Where-Object { ([string]$_.$c4).Trim() -eq $creditKw -and ([string]$_.$c2).Trim() -eq $stockTypeVal })
  $loan = [int64]0
  $holdings = New-Object System.Collections.ArrayList
  $hi = 0
  foreach ($cr in $creditRows) {
    $hi++
    $eval = [int64][Math]::Floor((ParseNum $cr.$c6))
    $ltv = ParseNum $cr.$c11
    $amt = [int64][Math]::Floor($eval * $ltv / 100.0)
    if ($amt -lt 1) { $amt = [int64][Math]::Max([int64]1, [int64]($eval * 0.5)) }
    $loan += $amt
    $qty = [int64][Math]::Floor((ParseNum $cr.$c5))
    if ($qty -lt 1) { $qty = 1 }
    $avg = ParseNum $cr.$c7
    if ($avg -lt 1) { $avg = 1 }
    $flYear = 2023 + ($hi % 3)
    $fl = ('{0:0000}-01-{1:00}' -f $flYear, (($hi % 28) + 1))
    $mat = ('{0:0000}-12-{1:00}' -f ($flYear + 1), (($hi % 28) + 1))
    [void]$holdings.Add(@{
        stock      = [string]$cr.$c3.Trim()
        amount     = $amt
        first_loan = $fl
        maturity   = $mat
        eval_amt   = $eval
        qty        = $qty
        avg_price  = $avg
        pnl        = ((ParseNum $cr.$c8) / 100.0)
      })
  }

  $cashRows = @($grp.Group | Where-Object { ([string]$_.$c4).Trim() -eq $cashKw -and ([string]$_.$c2).Trim() -eq $stockTypeVal })
  $cashList = New-Object System.Collections.ArrayList
  foreach ($xr in $cashRows) {
    $eval = [int64][Math]::Floor((ParseNum $xr.$c6))
    $qty = [int64][Math]::Floor((ParseNum $xr.$c5))
    if ($qty -lt 1) { $qty = 1 }
    $avg = ParseNum $xr.$c7
    if ($avg -lt 1) { $avg = 1 }
    [void]$cashList.Add(@{
        stock     = [string]$xr.$c3.Trim()
        qty       = $qty
        avg_price = $avg
        eval_amt  = $eval
        pnl       = ((ParseNum $xr.$c8) / 100.0)
      })
  }

  # Non-stock cash: deposit tab = Hangul-only same type/name, no '(', short; names with '(' (e.g. other financial) -> other; else -> other (not deposit).
  $depWon = [int64]0
  $depList = New-Object System.Collections.ArrayList
  $othWon = [int64]0
  $othList = New-Object System.Collections.ArrayList
  $nonStockCash = @($grp.Group | Where-Object { ([string]$_.$c4).Trim() -eq $cashKw -and ([string]$_.$c2).Trim() -ne $stockTypeVal })
  foreach ($r in $nonStockCash) {
    $v2 = [string]$r.$c2
    $v3 = [string]$r.$c3
    $ev = [int64][Math]::Floor((ParseNum $r.$c6))
    $qty = [int64][Math]::Floor((ParseNum $r.$c5))
    if ($qty -lt 1) { $qty = 1 }
    $avg = ParseNum $r.$c7
    if ($avg -lt 1) { $avg = [double][Math]::Max($ev, 1) }
    $t2 = $v2.Trim()
    $t3 = $v3.Trim()
    $dispName = if ($t3) { $t3 } else { $t2 }
    $rowObj = @{
      stock     = $dispName
      qty       = $qty
      avg_price = $avg
      eval_amt  = $ev
      pnl       = ((ParseNum $r.$c8) / 100.0)
    }
    # Use shape-based rule to avoid encoding-dependent Korean literals.
    $isExplicitOther = (
      ($t2 -match '\(') -or ($t3 -match '\(') -or
      ($t2 -match '^(MMDA|CMA|RP|MMF|ELS|DLS)$') -or ($t3 -match '^(MMDA|CMA|RP|MMF|ELS|DLS)$') -or
      ($t2 -match '^(Trust|Fund|CD|CP)\b') -or ($t3 -match '^(Trust|Fund|CD|CP)\b')
    )
    $isExplicitDeposit = (
      ($t2 -eq $t3) -and
      ($t2 -notmatch '\(') -and
      ($qty -le 1) -and
      ([Math]::Abs($avg - $ev) -le 1.0) -and
      ([Math]::Abs((ParseNum $r.$c8)) -le 0.0001)
    )
    if ($isExplicitOther) {
      $othWon += $ev
      [void]$othList.Add($rowObj)
    }
    elseif ($isExplicitDeposit) {
      $depWon += $ev
      $rowObj.pnl = 0.0
      if ($rowObj.avg_price -lt 1) { $rowObj.avg_price = [double][Math]::Max($ev, 1) }
      [void]$depList.Add($rowObj)
    }
    else {
      $othWon += $ev
      [void]$othList.Add($rowObj)
    }
  }

  $cashStockEvalSum = [int64]0
  foreach ($x in $cashList) { $cashStockEvalSum += [int64]$x.eval_amt }
  $creditEvalSum = [int64]0
  foreach ($x in $creditRows) { $creditEvalSum += [int64][Math]::Floor((ParseNum $x.$c6)) }
  $netCalc = $depWon + $cashStockEvalSum + $creditEvalSum + $othWon

  $db[$cid] = @{
    net_asset             = $netCalc
    loan_balance          = $loan
    credit_holdings       = @($holdings.ToArray())
    cash_holdings         = @($cashList.ToArray())
    deposit_cash_won      = $depWon
    other_financial_won   = $othWon
    deposit_holdings      = @($depList.ToArray())
    other_financial_holdings = @($othList.ToArray())
    external_cust_no      = $extNo
    display_name          = $custName
  }
}

$legacyPath = Join-Path $desktop 'customer-data.js'
if (Test-Path -LiteralPath $legacyPath) {
  $raw = Get-Content -LiteralPath $legacyPath -Raw -Encoding UTF8
  if ($raw -match 'CUSTOMER_DB\s*=\s*(\{[\s\S]*?\})\s*;') {
    $jsonText = $matches[1]
    try {
      $legacy = $jsonText | ConvertFrom-Json
      foreach ($p in $legacy.PSObject.Properties) {
        if (-not $db.Contains($p.Name)) {
          $db[$p.Name] = $p.Value
        }
      }
    } catch { Write-Warning "customer-data.js not merged: $_" }
  }
}

$stockList = foreach ($kv in $stockMap.GetEnumerator()) {
  $nm = $kv.Key
  $e = $kv.Value
  $custN = $e.custSet.Count
  $pnlAvg = if ($e.n -gt 0) { $e.pnlSum / $e.n } else { 0.0 }
  [PSCustomObject]@{
    s    = $nm
    used = [int64]$e.used
    cust = [int]$custN
    pnl  = [Math]::Round([double]$pnlAvg, 4)
    grp  = [string]$e.grp
    halt = [bool]$e.halt
  }
}
$stockList = @($stockList | Sort-Object used -Descending)

$sb = New-Object System.Text.StringBuilder
[void]$sb.AppendLine('/** Generated by merge-credit-data.ps1 */')
[void]$sb.AppendLine('window.CREDIT_SYS_MERGED = window.CREDIT_SYS_MERGED || {};')
[void]$sb.AppendLine('window.CREDIT_SYS_MERGED.CUSTOMER_DB = ')
[void]$sb.AppendLine(($db | ConvertTo-Json -Depth 25 -Compress) + ';')
[void]$sb.AppendLine('window.CREDIT_SYS_MERGED.STOCKS = ')
[void]$sb.AppendLine(($stockList | ConvertTo-Json -Depth 12 -Compress) + ';')
[System.IO.File]::WriteAllText($outPath, $sb.ToString(), [System.Text.UTF8Encoding]::new($false))
Write-Host "OK $outPath customers=$($db.Count) stocks=$($stockList.Count) source=$csvPath"
