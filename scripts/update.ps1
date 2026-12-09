# Daily Meesho update for "Meesho Snapshot - Riga"
# Usage:  powershell -File scripts\update.ps1            (uses newest Orders_*.csv in Downloads)
#         powershell -File scripts\update.ps1 -Csv <path> [-NoPush]
#         powershell -File scripts\update.ps1 -Dashboard franchise   (only orders from 1 Dec 2026 -> riga-meesho-franchise)
param([string]$Csv, [switch]$NoPush, [string]$Inventory, [ValidateSet("main","franchise")][string]$Dashboard = "main")
$ErrorActionPreference = "Stop"
$srcRepo = Split-Path $PSScriptRoot -Parent          # the design (template) always comes from here
$configs = @{
  main      = @{ repo = $srcRepo; from = ""; url = "https://danishhfz99.github.io/riga-meesho-bible/"
                 eyebrow = "RIGA · Meesho · Sales Intelligence"; title = "Meesho Snapshot - Riga" }
  franchise = @{ repo = (Join-Path (Split-Path $srcRepo -Parent) "riga-meesho-franchise"); from = "2026-12-01"; url = "https://danishhfz99.github.io/riga-meesho-franchise/"
                 eyebrow = "RIGA · Meesho · Franchise Partnership · from 1 Dec 2026"; title = "Meesho Snapshot - Riga · Franchise" }
}
$cfg = $configs[$Dashboard]
$repo = $cfg.repo
Write-Output "DASHBOARD: $Dashboard"
$priv = Join-Path $repo "private"
New-Item -ItemType Directory -Force (Join-Path $priv "raw") | Out-Null

if (-not $Csv) {
  $f = Get-ChildItem "$env:USERPROFILE\Downloads" -Filter "Orders_*.csv" | Sort-Object LastWriteTime -Descending | Select-Object -First 1
  if (-not $f) { throw "No Orders_*.csv found in Downloads." }
  $Csv = $f.FullName
}
Write-Output "FILE: $(Split-Path $Csv -Leaf)"
Copy-Item $Csv (Join-Path $priv "raw") -Force   # private archive, never pushed

# merge one Meesho CSV into a master table (one line per order, newest status wins)
function Merge-Csv($path, $master, $stats) {
  $rows = @(Import-Csv $path)
  if ($rows.Count -eq 0) { throw "The CSV is empty: $(Split-Path $path -Leaf)" }
  $cols = $rows[0].PSObject.Properties.Name
  $fc = { param($like) $cols | Where-Object { $_ -like $like } | Select-Object -First 1 }
  $cId = & $fc "Sub Order No*"; $cDate = & $fc "Order Date*"; $cSrc = & $fc "Order source*"
  $cStat = & $fc "Reason for Credit*"; $cState = & $fc "Customer State*"; $cSku = & $fc "SKU"
  $cPrice = & $fc "*Discounted Price*"; $cQty = & $fc "Quantity*"
  foreach ($c in @($cId, $cDate, $cState, $cSku)) { if (-not $c) { throw "This does not look like a Meesho orders CSV (missing a key column)." } }
  foreach ($r in $rows) {
    $id = $r.$cId; if (-not $id) { continue }
    if ($cfg.from -and ($r.$cDate).Substring(0, 10) -lt $cfg.from) { $stats.skipped++; continue }
    $o = [pscustomobject]@{
      id = $id; date = ($r.$cDate).Substring(0, 10)
      src = $(if ($cSrc -and $r.$cSrc) { "Ad" } else { "Organic" })
      status = $(if ($cStat) { $r.$cStat } else { "" }); state = $r.$cState; sku = $r.$cSku
      price = $(if ($cPrice) { $r.$cPrice } else { "0" }); qty = $(if ($cQty) { $r.$cQty } else { "1" })
    }
    if ($master.ContainsKey($id)) { $old = $master[$id].status; if ($old -ne $o.status) { $k = "$old -> $($o.status)"; $stats.changed[$k] = 1 + [int]$stats.changed[$k] } } else { $stats.new++ }
    $master[$id] = $o
  }
}
# public form of the data: no order IDs
function To-Json($rows) {
  $arr = foreach ($m in @($rows | Sort-Object date, id)) { , @($m.date, $m.src, $m.status, $m.state, $m.sku, ($m.price -as [double]), ($m.qty -as [int])) }
  if (-not $arr) { return "[]" }
  ConvertTo-Json -InputObject @($arr) -Compress -Depth 3
}
$fmt = { param($d) ([datetime]::ParseExact($d, "yyyy-MM-dd", $null)).ToString("d MMM yyyy") }

$masterPath = Join-Path $priv "master.csv"
$prevPath = Join-Path $priv "prev.json"; $prevLabelPath = Join-Path $priv "prev-label.txt"; $lastUpPath = Join-Path $priv "last-upload.txt"
$master = @{}
if (Test-Path $masterPath) { Import-Csv $masterPath | ForEach-Object { $master[$_.id] = $_ } }
$oldRows = @($master.Values)
$before = $master.Count
$stats = @{ new = 0; skipped = 0; changed = @{} }
Merge-Csv $Csv $master $stats
$new = $stats.new; $skipped = $stats.skipped; $changed = $stats.changed
if ($master.Count -eq 0) { Write-Output "NO_ORDERS: this file has no orders on/after $($cfg.from). Nothing to update."; exit 0 }
$all = @($master.Values | Sort-Object date, id)
$all | Export-Csv $masterPath -NoTypeInformation -Encoding UTF8

# "previous upload" snapshot for the forecast's change-since-last-upload numbers.
# Only moves forward when this file actually changed something, so re-running the same file keeps the comparison.
if (($new -gt 0 -or $changed.Count -gt 0) -and $oldRows.Count -gt 0) {
  [IO.File]::WriteAllText($prevPath, (To-Json $oldRows), (New-Object Text.UTF8Encoding $false))
  $lastUp = if (Test-Path $lastUpPath) { (Get-Content $lastUpPath -Raw).Trim() } else { "" }
  $oldLast = ($oldRows | Sort-Object date | Select-Object -Last 1).date
  $pl = "data to $(& $fmt $oldLast)" + $(if ($lastUp) { ", uploaded $lastUp" } else { "" })
  [IO.File]::WriteAllText($prevLabelPath, $pl, (New-Object Text.UTF8Encoding $false))
}
elseif (-not (Test-Path $prevPath)) {
  # first run with this feature: rebuild the previous state by replaying every archived file except this one
  $pm = @{}; $ps = @{ new = 0; skipped = 0; changed = @{} }
  $leaf = Split-Path $Csv -Leaf
  $olds = @(Get-ChildItem (Join-Path $priv "raw") -Filter "*.csv" | Where-Object { $_.Name -ne $leaf } | Sort-Object LastWriteTime)
  foreach ($o in $olds) { Merge-Csv $o.FullName $pm $ps }
  if ($pm.Count -gt 0) {
    [IO.File]::WriteAllText($prevPath, (To-Json $pm.Values), (New-Object Text.UTF8Encoding $false))
    $oldLast = ($pm.Values | Sort-Object date | Select-Object -Last 1).date
    [IO.File]::WriteAllText($prevLabelPath, "data to $(& $fmt $oldLast), uploaded $($olds[-1].LastWriteTime.ToString('d MMM, h:mm tt'))", (New-Object Text.UTF8Encoding $false))
  }
}
if ($new -gt 0 -or $changed.Count -gt 0 -or -not (Test-Path $lastUpPath)) { [IO.File]::WriteAllText($lastUpPath, (Get-Date).ToString('d MMM, h:mm tt')) }
$prevJson = if (Test-Path $prevPath) { [IO.File]::ReadAllText($prevPath) } else { "[]" }
$prevLabel = if (Test-Path $prevLabelPath) { [IO.File]::ReadAllText($prevLabelPath).Trim() } else { "" }

# Inventory from "Riga Inventory.xlsx" (OneDrive, filled by Avik) for the forecast's stock plan.
# Only SKU, stock, in transit, arrival date and lead time go into the public page - never cost prices.
$invJson = "null"; $prevInvJson = "null"
if ($Dashboard -eq "main") {
  $lastInvPath = Join-Path $priv "last-inv.json"; $prevInvPath = Join-Path $priv "prev-inv.json"
  # when this upload moved the "previous" snapshot forward, the inventory used last time becomes the previous inventory too
  if (($new -gt 0 -or $changed.Count -gt 0) -and (Test-Path $lastInvPath)) { Copy-Item $lastInvPath $prevInvPath -Force }
  if (-not $Inventory) { $Inventory = Join-Path $(if ($env:OneDrive) { $env:OneDrive } else { $env:USERPROFILE }) "Riga Inventory.xlsx" }
  if (Test-Path -LiteralPath $Inventory) {
    try {
      . (Join-Path $PSScriptRoot "read-xlsx.ps1")
      $inv = @(Read-XlsxSheet -Path $Inventory -Sheet "Inventory")
      $hdr = $inv[0].PSObject.Properties.Name
      $hc = { param($like) $hdr | Where-Object { $_ -like $like } | Select-Object -First 1 }
      $hS = & $hc "SKU*"; $hSt = & $hc "Current stock*"; $hTr = & $hc "In transit*"; $hAr = & $hc "Expected arrival*"; $hLd = & $hc "Supplier lead*"
      $num = { param($v) if ($null -eq $v -or "$v".Trim() -eq "") { $null } else { [math]::Round([double]$v) } }
      $items = [ordered]@{}
      foreach ($r in $inv) {
        $k = ("" + $r.$hS).Trim(); if (-not $k) { continue }
        $st = & $num $r.$hSt; $tr = & $num $r.$hTr; $ld = & $num $r.$hLd
        $ar = ("" + $r.$hAr).Trim()
        if ($ar -match '^\d+(\.\d+)?$') { $ar = [datetime]::FromOADate([double]$ar).ToString("yyyy-MM-dd") }   # Excel stores dates as numbers
        if ($null -eq $st -and $null -eq $tr) { continue }   # SKU listed but not filled yet
        if ($items.Contains($k)) { continue }                 # duplicate row: first filled one wins
        $items[$k] = @($st, $tr, $ar, $ld)
      }
      $asOf = (Get-Item -LiteralPath $Inventory).LastWriteTime.ToString("d MMM, h:mm tt")
      $invJson = ConvertTo-Json -InputObject ([ordered]@{ asOf = $asOf; items = $items }) -Compress -Depth 4
      [IO.File]::WriteAllText($lastInvPath, $invJson, (New-Object Text.UTF8Encoding $false))
      Write-Output "INVENTORY: $($items.Count) SKUs from $(Split-Path $Inventory -Leaf) (saved $asOf)"
      $noTransit = @($items.Values | Where-Object { $null -eq $_[1] }).Count
      if ($noTransit -eq $items.Count) { Write-Output "INVENTORY_NOTE: 'In transit' is empty for every SKU." }
    } catch { Write-Output "INVENTORY_FAILED: $($_.Exception.Message) (the page falls back to typed-in stock)" }
  } else { Write-Output "INVENTORY_MISSING: $Inventory not found (the page falls back to typed-in stock)" }
  if (Test-Path $prevInvPath) { $prevInvJson = [IO.File]::ReadAllText($prevInvPath) } elseif ($invJson -ne "null") { $prevInvJson = $invJson }
}

# Unit Economics from "Riga Unit Economics.xlsx" (OneDrive) for per-SKU cost data
$ueJson = "null"; $prevUeJson = "null"
if ($Dashboard -eq "main") {
  $lastUePath = Join-Path $priv "last-ue.json"; $prevUePath = Join-Path $priv "prev-ue.json"
  if (($new -gt 0 -or $changed.Count -gt 0) -and (Test-Path $lastUePath)) { Copy-Item $lastUePath $prevUePath -Force }
  $UeFile = Join-Path $(if ($env:OneDrive) { $env:OneDrive } else { $env:USERPROFILE }) "Riga Unit Economics.xlsx"
  if (Test-Path -LiteralPath $UeFile) {
    try {
      . (Join-Path $PSScriptRoot "read-xlsx.ps1")
      $ue = @(Read-XlsxSheet -Path $UeFile -Sheet "UnitEconomics")
      $hdr = $ue[0].PSObject.Properties.Name
      $hc = { param($like) $hdr | Where-Object { $_ -like $like } | Select-Object -First 1 }
      $hS = & $hc "SKU*"
      $hCogs = & $hc "COGS*"
      $hShip = & $hc "Shipping*"
      $hPack = & $hc "Packaging*"
      $hAdCost = & $hc "Ad*Cost*"   # "Ad Cost" or "AdCost"
      $num = { param($v) if ($null -eq $v -or "$v".Trim() -eq "") { $null } else { [double]$v } }
      $items = [ordered]@{}
      foreach ($r in $ue) {
        $k = ("" + $r.$hS).Trim(); if (-not $k) { continue }
        $cogs = & $num $r.$hCogs
        $ship = & $num $r.$hShip
        $pack = & $num $r.$hPack
        $adcost = & $num $r.$hAdCost
        if ($null -eq $cogs -and $null -eq $ship -and $null -eq $pack -and $null -eq $adcost) { continue }
        if ($items.Contains($k)) { continue }
        $items[$k] = @($cogs, $ship, $pack, $adcost)
      }
      $asOf = (Get-Item -LiteralPath $UeFile).LastWriteTime.ToString("d MMM, h:mm tt")
      $ueJson = ConvertTo-Json -InputObject ([ordered]@{ asOf = $asOf; items = $items }) -Compress -Depth 4
      [IO.File]::WriteAllText($lastUePath, $ueJson, (New-Object Text.UTF8Encoding $false))
      Write-Output "UNIT_ECONOMICS: $($items.Count) SKUs from $(Split-Path $UeFile -Leaf) (saved $asOf)"
    } catch { Write-Output "UNIT_ECONOMICS_FAILED: $($_.Exception.Message)" }
  } else { Write-Output "UNIT_ECONOMICS_MISSING: $UeFile not found" }
  if (Test-Path $prevUePath) { $prevUeJson = [IO.File]::ReadAllText($prevUePath) } elseif ($ueJson -ne "null") { $prevUeJson = $ueJson }
}

$json = To-Json $all
# franchise page: pre-start orders from the MAIN master (state blanked, no IDs), only for the payout forecast base
$fcPreJson = "[]"
if ($Dashboard -eq "franchise") {
  $mainMaster = Join-Path $srcRepo "private\master.csv"
  if (Test-Path $mainMaster) {
    $pre = @(Import-Csv $mainMaster | Where-Object { $_.date -lt $cfg.from } | ForEach-Object { $_.state = ""; $_ })
    if ($pre.Count) { $fcPreJson = To-Json $pre }
    Write-Output "FORECAST_BASE: $($pre.Count) pre-$($cfg.from) orders from main master"
  } else { Write-Output "FORECAST_BASE_MISSING: main master not found, forecast uses December only" }
}
$from =& $fmt $all[0].date; $to = & $fmt $all[-1].date
$label = "Data: Meesho orders · $from – $to · updated $((Get-Date).ToString('d MMM yyyy, h:mm tt'))"
$tpl = [IO.File]::ReadAllText((Join-Path $srcRepo "src\template.html"))
$html = $tpl.Replace("__PREV_INV__", $prevInvJson).Replace("__INV__", $invJson).Replace("__PREV_UE__", $prevUeJson).Replace("__UE__", $ueJson).Replace("__PREV_ROWS__", $prevJson).Replace("__PREV_LABEL__", $prevLabel).Replace("__FC_PRE__", $fcPreJson).Replace("__ROWS__", $json).Replace("__LABEL__", $label).Replace("__FROM__", $cfg.from).Replace("__EYEBROW__", $cfg.eyebrow).Replace("__DOCTITLE__", $cfg.title)
[IO.File]::WriteAllText((Join-Path $repo "index.html"), $html, (New-Object Text.UTF8Encoding $false))

# summary for Claude to explain
Write-Output "TOTAL_ORDERS: $($all.Count) (was $before)"
Write-Output "NEW_ORDERS: $new"
if ($skipped) { Write-Output "SKIPPED_BEFORE_$($cfg.from): $skipped (older than this dashboard's start date)" }
Write-Output "STATUS_CHANGES: $(($changed.GetEnumerator() | ForEach-Object { "$($_.Key) x$($_.Value)" }) -join '; ')"
Write-Output "RANGE: $from to $to"
Write-Output "BY_DATE:"; $all | Group-Object date | Sort-Object Name | ForEach-Object { "  $($_.Name): $($_.Count)" }
Write-Output "BY_STATUS:"; $all | Group-Object status | Sort-Object Count -Descending | ForEach-Object { "  $($_.Name): $($_.Count)" }
Write-Output "BY_CATEGORY:"; $all | Group-Object { switch ($_.sku.Substring(1,1)) { "E" {"Earrings"} "B" {"Bracelets"} "P" {"Pendants"} default {"Other"} } } | ForEach-Object { "  $($_.Name): $($_.Count)" }
Write-Output "TOP_SKUS:"; $all | Group-Object sku | Sort-Object Count -Descending | Select-Object -First 5 | ForEach-Object { "  $($_.Name): $($_.Count)" }
Write-Output "TOP_STATES:"; $all | Group-Object state | Sort-Object Count -Descending | Select-Object -First 5 | ForEach-Object { "  $($_.Name): $($_.Count)" }

if (-not $NoPush) {
  $ErrorActionPreference = "Continue"   # git writes progress to stderr; don't treat it as failure
  Push-Location $repo
  if ($Dashboard -eq "main") { git add index.html src scripts assets .gitignore } else { git add index.html assets .gitignore }
  git commit -q -m "Data update $((Get-Date).ToString('yyyy-MM-dd')): $($all.Count) orders ($new new)" -m "Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>"
  cmd /c "git push -q 2>&1"
  if ($LASTEXITCODE -ne 0) { Write-Output "PUSH_FAILED"; Pop-Location; exit 1 }
  Pop-Location
  Write-Output "PUSHED: $($cfg.url)"
}
