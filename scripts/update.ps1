# Daily Meesho update for "Meesho Snapshot - Riga"
# Usage:  powershell -File scripts\update.ps1            (uses newest Orders_*.csv in Downloads)
#         powershell -File scripts\update.ps1 -Csv <path> [-NoPush]
#         powershell -File scripts\update.ps1 -Dashboard franchise   (only orders from 1 Dec 2026 -> riga-meesho-franchise)
param([string]$Csv, [switch]$NoPush, [ValidateSet("main","franchise")][string]$Dashboard = "main")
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

$rows = @(Import-Csv $Csv)
if ($rows.Count -eq 0) { throw "The CSV is empty." }
$cols = $rows[0].PSObject.Properties.Name
function Find-Col($like) { $cols | Where-Object { $_ -like $like } | Select-Object -First 1 }
$cId = Find-Col "Sub Order No*"; $cDate = Find-Col "Order Date*"; $cSrc = Find-Col "Order source*"
$cStat = Find-Col "Reason for Credit*"; $cState = Find-Col "Customer State*"; $cSku = Find-Col "SKU"
$cPrice = Find-Col "*Discounted Price*"; $cQty = Find-Col "Quantity*"
foreach ($c in @($cId, $cDate, $cState, $cSku)) { if (-not $c) { throw "This does not look like a Meesho orders CSV (missing a key column)." } }

# master list: one line per order, newest status wins (private, keeps order IDs for de-duplication)
$masterPath = Join-Path $priv "master.csv"
$master = @{}
if (Test-Path $masterPath) { Import-Csv $masterPath | ForEach-Object { $master[$_.id] = $_ } }
$before = $master.Count; $new = 0; $skipped = 0; $changed = @{}
foreach ($r in $rows) {
  $id = $r.$cId; if (-not $id) { continue }
  if ($cfg.from -and ($r.$cDate).Substring(0, 10) -lt $cfg.from) { $skipped++; continue }
  $o = [pscustomobject]@{
    id = $id; date = ($r.$cDate).Substring(0, 10)
    src = $(if ($cSrc -and $r.$cSrc) { "Ad" } else { "Organic" })
    status = $(if ($cStat) { $r.$cStat } else { "" }); state = $r.$cState; sku = $r.$cSku
    price = $(if ($cPrice) { $r.$cPrice } else { "0" }); qty = $(if ($cQty) { $r.$cQty } else { "1" })
  }
  if ($master.ContainsKey($id)) { $old = $master[$id].status; if ($old -ne $o.status) { $k = "$old -> $($o.status)"; $changed[$k] = 1 + [int]$changed[$k] } } else { $new++ }
  $master[$id] = $o
}
if ($master.Count -eq 0) { Write-Output "NO_ORDERS: this file has no orders on/after $($cfg.from). Nothing to update."; exit 0 }
$all = @($master.Values | Sort-Object date, id)
$all | Export-Csv $masterPath -NoTypeInformation -Encoding UTF8

# public data: no order IDs
$arr = foreach ($m in $all) { , @($m.date, $m.src, $m.status, $m.state, $m.sku, ($m.price -as [double]), ($m.qty -as [int])) }
$json = ConvertTo-Json -InputObject @($arr) -Compress -Depth 3
$fmt = { param($d) ([datetime]::ParseExact($d, "yyyy-MM-dd", $null)).ToString("d MMM yyyy") }
$from = & $fmt $all[0].date; $to = & $fmt $all[-1].date
$label = "Data: Meesho orders · $from – $to · updated $((Get-Date).ToString('d MMM yyyy, h:mm tt'))"
$tpl = [IO.File]::ReadAllText((Join-Path $srcRepo "src\template.html"))
$html = $tpl.Replace("__ROWS__", $json).Replace("__LABEL__", $label).Replace("__FROM__", $cfg.from).Replace("__EYEBROW__", $cfg.eyebrow).Replace("__DOCTITLE__", $cfg.title)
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
