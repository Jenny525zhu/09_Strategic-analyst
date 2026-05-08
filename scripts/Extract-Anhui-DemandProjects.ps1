Set-StrictMode -Off
$ErrorActionPreference = "Stop"

function From-B64 {
  param([string]$Value)
  return [System.Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($Value))
}

function Get-ZipEntryText {
  param([System.IO.Compression.ZipArchive]$Zip, [string]$EntryName)
  $entry = $Zip.GetEntry($EntryName)
  if ($null -eq $entry) { return $null }
  $reader = New-Object System.IO.StreamReader($entry.Open(), [Text.Encoding]::UTF8)
  try { return $reader.ReadToEnd() } finally { $reader.Dispose() }
}

function Get-NodesByName {
  param([xml]$Xml, [string]$Name)
  return $Xml.SelectNodes("//*[local-name()='$Name']")
}

function Convert-ColToNumber {
  param([string]$Letters)
  $n = 0
  foreach ($ch in $Letters.ToUpperInvariant().ToCharArray()) {
    $n = ($n * 26) + ([int][char]$ch - [int][char]'A' + 1)
  }
  return $n
}

function Normalize-Header {
  param([string]$Text)
  return ("$Text" -replace "\s+", "").Trim()
}

function Read-XlsxRows {
  param([string]$Path)

  Add-Type -AssemblyName System.IO.Compression.FileSystem
  Add-Type -AssemblyName System.IO.Compression
  $fs = [System.IO.File]::Open($Path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
  try {
    $zip = New-Object System.IO.Compression.ZipArchive($fs, [System.IO.Compression.ZipArchiveMode]::Read, $false)
    try {
      $shared = New-Object System.Collections.ArrayList
      $sharedXmlText = Get-ZipEntryText $zip "xl/sharedStrings.xml"
      if ($sharedXmlText) {
        [xml]$sharedXml = $sharedXmlText
        foreach ($si in (Get-NodesByName $sharedXml "si")) {
          [void]$shared.Add((($si.SelectNodes(".//*[local-name()='t']") | ForEach-Object { $_.InnerText }) -join ""))
        }
      }

      [xml]$workbook = Get-ZipEntryText $zip "xl/workbook.xml"
      [xml]$rels = Get-ZipEntryText $zip "xl/_rels/workbook.xml.rels"
      $relMap = @{}
      foreach ($rel in (Get-NodesByName $rels "Relationship")) { $relMap[$rel.Id] = $rel.Target }

      $rows = New-Object System.Collections.ArrayList
      foreach ($sheet in (Get-NodesByName $workbook "sheet")) {
        $rid = $sheet.GetAttribute("id", "http://schemas.openxmlformats.org/officeDocument/2006/relationships")
        if (-not $rid) { $rid = $sheet.GetAttribute("r:id") }
        $target = $relMap[$rid]
        if (-not $target) { continue }
        if (-not $target.StartsWith("/")) { $target = "xl/$target" }
        $sheetText = Get-ZipEntryText $zip $target.TrimStart("/")
        if (-not $sheetText) { continue }
        [xml]$sheetXml = $sheetText

        foreach ($row in (Get-NodesByName $sheetXml "row")) {
          $values = @{}
          foreach ($c in $row.SelectNodes("./*[local-name()='c']")) {
            $ref = $c.GetAttribute("r")
            if (-not $ref) { continue }
            $letters = ([regex]::Match($ref, "^[A-Z]+")).Value
            $idx = Convert-ColToNumber $letters
            $type = $c.GetAttribute("t")
            $value = ""
            if ($type -eq "s") {
              $v = $c.SelectSingleNode("./*[local-name()='v']")
              if ($v -and $v.InnerText -ne "") { $value = $shared[[int]$v.InnerText] }
            } elseif ($type -eq "inlineStr") {
              $value = (($c.SelectNodes(".//*[local-name()='t']") | ForEach-Object { $_.InnerText }) -join "")
            } else {
              $v = $c.SelectSingleNode("./*[local-name()='v']")
              if ($v) { $value = $v.InnerText }
            }
            $values[$idx] = ($value -replace "`r|`n", " ").Trim()
          }
          if ($values.Count -gt 0) {
            $max = ($values.Keys | Measure-Object -Maximum).Maximum
            $arr = New-Object object[] $max
            foreach ($k in $values.Keys) { $arr[$k - 1] = $values[$k] }
            [void]$rows.Add([pscustomobject]@{ sheet = $sheet.GetAttribute("name"); row = [int]$row.GetAttribute("r"); values = $arr })
          }
        }
      }
      return @($rows)
    } finally { $zip.Dispose() }
  } finally { $fs.Dispose() }
}

function Read-XlsRows {
  param([string]$Path)

  $rawPath = Join-Path (Get-Location).Path "data\plan_rows_raw.json"
  $profilePath = Join-Path (Get-Location).Path "data\plan_profile.json"
  $rawBackup = "$rawPath.anhui_extract_bak"
  $profileBackup = "$profilePath.anhui_extract_bak"
  if (Test-Path -LiteralPath $rawPath) { Copy-Item -LiteralPath $rawPath -Destination $rawBackup -Force }
  if (Test-Path -LiteralPath $profilePath) { Copy-Item -LiteralPath $profilePath -Destination $profileBackup -Force }
  try {
    & node scripts/parse-xls-plan.mjs $Path | Out-Null
    $json = [System.IO.File]::ReadAllText($rawPath, [Text.Encoding]::UTF8).TrimStart([char]0xFEFF) | ConvertFrom-Json
    return @($json.rows | ForEach-Object { [pscustomobject]@{ sheet = $_.sheet; row = $_.row; values = $_.values } })
  } finally {
    if (Test-Path -LiteralPath $rawBackup) { Move-Item -LiteralPath $rawBackup -Destination $rawPath -Force }
    if (Test-Path -LiteralPath $profileBackup) { Move-Item -LiteralPath $profileBackup -Destination $profilePath -Force }
  }
}

function Add-ProjectsByHeaders {
  param($Rows, [string]$SourceName, [hashtable]$HeaderMap, [System.Collections.ArrayList]$Projects)

  $targetCols = @{}
  foreach ($row in $Rows) {
    for ($i = 0; $i -lt $row.values.Count; $i++) {
      $header = Normalize-Header "$($row.values[$i])"
      if ($HeaderMap.ContainsKey($header)) { $targetCols[$i] = $HeaderMap[$header] }
    }
  }
  if ($targetCols.Count -eq 0) { return }

  foreach ($row in $Rows) {
    foreach ($idx in $targetCols.Keys) {
      if ($row.values.Count -le $idx) { continue }
      $name = "$($row.values[$idx])".Trim()
      if (-not $name) { continue }
      if ($HeaderMap.ContainsKey((Normalize-Header $name))) { continue }
      if ($name.Length -lt 6) { continue }
      if ($name -match "详见|资格|业绩|评分|权重|保证金|限价|金额") { continue }
      [void]$Projects.Add([pscustomobject]@{
        region = "安徽"
        project = $name
        header = $targetCols[$idx]
        sheet = $row.sheet
        row = $row.row
        source = $SourceName
      })
    }
  }
}

$headerMap = @{}
@(
  "6aG555uu5ZCN56ew",
  "5YyF5ZCN56ewKOmhueebruWQjeensCk=",
  "5YyF5ZCN56ew77ya5pyN5Yqh5ZCN56ew77yI5pyN5Yqh57G777yJ",
  "6aG555uu5ZCN56ew77yI5ZCI5ZCM562+6K6i5ZCN56ew77yJ",
  "6aG555uu5ZCN56ewL+WMheWQjeensA==",
  "5YiG5YyF5ZCN56ewIO+8iOWMheauteWQjeensO+8iQ==",
  "5YiG5YyF5ZCN56ew77yI5YyF5q615ZCN56ew77yJ"
) | ForEach-Object {
  $text = From-B64 $_
  $headerMap[(Normalize-Header $text)] = $text
}

$sources = @(
  (From-B64 "RDpcRuebmFwwOF9BSVzmg4XmiqXns7vnu59c5rqQ5pWw5o2uXOaLm+aKleagh+aVsOaNrlzmi5vmoIfmlofku7bkuK3pnIDmsYLkuIDop4jooahc5a6J5b69LemcgOaxguS4gOiniOihqC0wMjAzLeWuieW+vS54bHN4"),
  (From-B64 "RDpcRuebmFwwOF9BSVzmg4XmiqXns7vnu59c5rqQ5pWw5o2uXOaLm+aKleagh+aVsOaNrlzmi5vmoIfmlofku7bkuK3pnIDmsYLkuIDop4jooahc5a6J5b69LemZhOS7tjHvvJrlm73nvZHlronlvr3nlLXlipvnrKzkuozniYfljLoyMDI25bm056ys5LqM5qyh5pyN5Yqh57G75Yy65Z+f6IGU5ZCI5o6I5p2D56ue5LqJ5oCn6LCI5Yik6YeH6LSt6ZyA5rGC5LiA6KeI6KGo77yIMTJGTTAxKS54bHM=")
)

$outDir = Join-Path (Get-Location).Path "data"
$outPath = Join-Path $outDir "anhui_demand_projects.json"
$projects = New-Object System.Collections.ArrayList
$missing = New-Object System.Collections.ArrayList

foreach ($source in $sources) {
  if (-not (Test-Path -LiteralPath $source)) {
    [void]$missing.Add($source)
    continue
  }
  $rows = if ([System.IO.Path]::GetExtension($source).ToLowerInvariant() -eq ".xls") { Read-XlsRows $source } else { Read-XlsxRows $source }
  Add-ProjectsByHeaders -Rows $rows -SourceName ([System.IO.Path]::GetFileName($source)) -HeaderMap $headerMap -Projects $projects
}

if ($projects.Count -eq 0 -and (Test-Path -LiteralPath $outPath)) {
  Write-Host "Anhui demand source files not found; reused existing data/anhui_demand_projects.json"
  exit 0
}
if ($projects.Count -eq 0) {
  throw "No Anhui demand project names extracted. Missing files: $($missing -join '; ')"
}

$unique = @($projects | Group-Object project | ForEach-Object { $_.Group | Select-Object -First 1 })
New-Item -ItemType Directory -Force -Path $outDir | Out-Null
$utf8NoBom = New-Object System.Text.UTF8Encoding($false)
[System.IO.File]::WriteAllText($outPath, (($unique | ConvertTo-Json -Depth 6) + "`n"), $utf8NoBom)
Write-Host ("wrote {0} Anhui demand project names from {1} source rows" -f $unique.Count, $projects.Count)
