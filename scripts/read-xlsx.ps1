# Read one sheet of an .xlsx file into objects (first row = headers). No Excel needed.
# Usage: . .\read-xlsx.ps1; Read-XlsxSheet -Path <file.xlsx> -Sheet "Inventory"
function Read-XlsxSheet([string]$Path, [string]$Sheet) {
  Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
  $tmp = Join-Path ([IO.Path]::GetTempPath()) ("inv_" + [guid]::NewGuid().ToString("N") + ".xlsx")
  Copy-Item -LiteralPath $Path $tmp   # copy first, so a file open in Excel/OneDrive is not locked
  $zip = [IO.Compression.ZipFile]::OpenRead($tmp)
  try {
    $read = { param($n) $e = $zip.GetEntry($n); if (-not $e) { return $null }; $r = New-Object IO.StreamReader($e.Open()); try { [xml]$r.ReadToEnd() } finally { $r.Close() } }
    $ss = @(); $sx = & $read "xl/sharedStrings.xml"
    if ($sx) { foreach ($si in $sx.sst.si) { $ss += ($si.SelectNodes(".//*[local-name()='t']") | ForEach-Object { $_.InnerText }) -join "" } }
    # find the sheet's file through workbook.xml + its relationships
    $wb = & $read "xl/workbook.xml"; $rels = & $read "xl/_rels/workbook.xml.rels"
    $sh = @($wb.workbook.sheets.sheet) | Where-Object { -not $Sheet -or $_.name -eq $Sheet } | Select-Object -First 1
    if (-not $sh) { throw "Sheet '$Sheet' not found in $(Split-Path $Path -Leaf)" }
    $rid = $sh.GetAttribute("id", "http://schemas.openxmlformats.org/officeDocument/2006/relationships")
    $target = (@($rels.Relationships.Relationship) | Where-Object { $_.Id -eq $rid }).Target
    $target = $target.TrimStart("/"); if ($target -notlike "xl/*") { $target = "xl/" + $target }
    $sx = & $read $target
    $colIdx = { param($ref) $l = ($ref -replace '\d', ''); $n = 0; foreach ($ch in $l.ToCharArray()) { $n = $n * 26 + ([int][char]$ch - 64) }; $n - 1 }
    $grid = @()
    foreach ($row in @($sx.worksheet.sheetData.row)) {
      $vals = @{}
      foreach ($c in @($row.c)) {
        if (-not $c) { continue }
        $v = $null
        if ($c.t -eq "s") { $v = $ss[[int]$c.v] }
        elseif ($c.t -eq "inlineStr") { $v = ($c.SelectNodes(".//*[local-name()='t']") | ForEach-Object { $_.InnerText }) -join "" }
        else { $v = $c.v }
        $vals[(& $colIdx $c.r)] = $v
      }
      $grid += , $vals
    }
    if ($grid.Count -eq 0) { return @() }
    $hdr = $grid[0]; $max = ($hdr.Keys | Measure-Object -Maximum).Maximum
    $out = foreach ($g in $grid[1..($grid.Count - 1)]) {
      if ($grid.Count -lt 2) { break }
      $o = [ordered]@{}; for ($i = 0; $i -le $max; $i++) { if ($hdr[$i]) { $o[[string]$hdr[$i]] = $g[$i] } }
      [pscustomobject]$o
    }
    @($out)
  } finally { $zip.Dispose(); Remove-Item $tmp -ErrorAction SilentlyContinue }
}
