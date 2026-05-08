Set-StrictMode -Off
$ErrorActionPreference = "Stop"

function From-B64 { param([string]$Value) [Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($Value)) }
function Get-ZipEntryText {
  param([System.IO.Compression.ZipArchive]$Zip, [string]$EntryName)
  $entry = $Zip.GetEntry($EntryName)
  if ($null -eq $entry) { return $null }
  $reader = New-Object IO.StreamReader($entry.Open(), [Text.Encoding]::UTF8)
  try { $reader.ReadToEnd() } finally { $reader.Dispose() }
}
function Get-NodesByName { param([xml]$Xml, [string]$Name) $Xml.SelectNodes("//*[local-name()='$Name']") }
function Convert-ColToNumber {
  param([string]$Letters)
  $n = 0
  foreach ($ch in $Letters.ToUpperInvariant().ToCharArray()) { $n = ($n * 26) + ([int][char]$ch - [int][char]'A' + 1) }
  $n
}
function Normalize-Header { param([string]$Text) ("$Text" -replace "\s+", "").Trim() }

function Is-ZipWorkbook {
  param([string]$Path)
  $fs = [IO.File]::Open($Path, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::ReadWrite)
  try {
    if ($fs.Length -lt 2) { return $false }
    return ($fs.ReadByte() -eq 0x50 -and $fs.ReadByte() -eq 0x4B)
  } finally { $fs.Dispose() }
}

function Read-XlsxRows {
  param([string]$Path)
  Add-Type -AssemblyName System.IO.Compression.FileSystem
  Add-Type -AssemblyName System.IO.Compression
  $fs = [IO.File]::Open($Path, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::ReadWrite)
  try {
    $zip = New-Object System.IO.Compression.ZipArchive($fs, [System.IO.Compression.ZipArchiveMode]::Read, $false)
    try {
      $shared = New-Object Collections.ArrayList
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
      $rows = New-Object Collections.ArrayList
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
            $idx = Convert-ColToNumber (([regex]::Match($ref, "^[A-Z]+")).Value)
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
      @($rows)
    } finally { $zip.Dispose() }
  } finally { $fs.Dispose() }
}

function Read-XlsRows {
  param([string]$Path)
  $rawPath = Join-Path (Get-Location).Path "data\plan_rows_raw.json"
  $profilePath = Join-Path (Get-Location).Path "data\plan_profile.json"
  $rawBackup = "$rawPath.regional_extract_bak"
  $profileBackup = "$profilePath.regional_extract_bak"
  if (Test-Path -LiteralPath $rawPath) { Copy-Item -LiteralPath $rawPath -Destination $rawBackup -Force }
  if (Test-Path -LiteralPath $profilePath) { Copy-Item -LiteralPath $profilePath -Destination $profileBackup -Force }
  try {
    & node scripts/parse-xls-plan.mjs $Path | Out-Null
    if ($LASTEXITCODE -ne 0) { throw "parse-xls-plan failed with exit code $LASTEXITCODE" }
    $json = [IO.File]::ReadAllText($rawPath, [Text.Encoding]::UTF8).TrimStart([char]0xFEFF) | ConvertFrom-Json
    @($json.rows | ForEach-Object { [pscustomobject]@{ sheet = $_.sheet; row = $_.row; values = $_.values } })
  } finally {
    if (Test-Path -LiteralPath $rawBackup) { Move-Item -LiteralPath $rawBackup -Destination $rawPath -Force }
    if (Test-Path -LiteralPath $profileBackup) { Move-Item -LiteralPath $profileBackup -Destination $profilePath -Force }
  }
}

function Add-ProjectsByHeaders {
  param($Rows, [string]$SourceName, [string]$Region, [hashtable]$HeaderMap, [Collections.ArrayList]$Projects)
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
      [void]$Projects.Add([pscustomobject]@{ region = $Region; project = $name; header = $targetCols[$idx]; sheet = $row.sheet; row = $row.row; source = $SourceName })
    }
  }
}

function Add-ProjectsFromColumn {
  param($Rows, [string]$SourceName, [string]$Region, [int]$ColumnIndex, [string]$HeaderLabel, [hashtable]$HeaderMap, [Collections.ArrayList]$Projects)
  foreach ($row in $Rows) {
    if ($row.values.Count -lt $ColumnIndex) { continue }
    $name = "$($row.values[$ColumnIndex - 1])".Trim()
    if (-not $name) { continue }
    if ($HeaderMap.ContainsKey((Normalize-Header $name))) { continue }
    if ($name.Length -lt 6) { continue }
    [void]$Projects.Add([pscustomobject]@{ region = $Region; project = $name; header = $HeaderLabel; sheet = $row.sheet; row = $row.row; source = $SourceName })
  }
}

$headerMap = @{}
@(
  "6aG555uu5ZCN56ew", "5YyF5ZCN56ewKOmhueebruWQjeensCk=", "5YyF5ZCN56ew77ya5pyN5Yqh5ZCN56ew77yI5pyN5Yqh57G777yJ",
  "6aG555uu5ZCN56ew77yI5ZCI5ZCM562+6K6i5ZCN56ew77yJ", "6aG555uu5ZCN56ewL+WMheWQjeensA==",
  "5YiG5YyF5ZCN56ewIO+8iOWMheauteWQjeensO+8iQ==", "5YiG5YyF5ZCN56ew", "5YyF5q615ZCN56ew", "5YyF5ZCN56ew",
  "5oub5qCH6aG555uu5ZCN56ew77yI5YyF5ZCN56ew77yJ", "54mp6LWE5ZCN56ew", "5bel56iL5ZCN56ew", "6aG555uu5ZCN56ew77yI5YyF5ZCN56ew77yJ"
) | ForEach-Object { $text = From-B64 $_; $headerMap[(Normalize-Header $text)] = $text }

$sources = @(
  @("5Zub5bed","RDpcRuebmFwwOF9BSVzmg4XmiqXns7vnu59c5rqQ5pWw5o2uXOaLm+aKleagh+aVsOaNrlzmi5vmoIfmlofku7bkuK3pnIDmsYLkuIDop4jooahc5Zub5bedLemZhOS7tjEt6ZmE5Lu2MyAxOUZYQUEtSlAg6YeH6LSt5YWs5ZGK6ZmE5Lu277yI5pyN5Yqh77yJLnhscw=="),
  @("5Lit5YW0","RDpcRuebmFwwOF9BSVzmg4XmiqXns7vnu59c5rqQ5pWw5o2uXOaLm+aKleagh+aVsOaNrlzmi5vmoIfmlofku7bkuK3pnIDmsYLkuIDop4jooahc5Zu9572R5Lit5YW0Lei0p+eJqea4heWNlV81MzI2MTVf5Lq65Yqb6LWE5rqQ5pyN5YqhMjAyNjAyMTNfMTYwNzA1XzU3Ny0wMzA5LeWbvee9keS4reWFtC54bHN4"),
  @("5rKz5Y2X","RDpcRuebmFwwOF9BSVzmg4XmiqXns7vnu59c5rqQ5pWw5o2uXOaLm+aKleagh+aVsOaNrlzmi5vmoIfmlofku7bkuK3pnIDmsYLkuIDop4jooahc5rKz5Y2XLei0p+eJqea4heWNlV8xN0ZMMDJf57u85ZCI5pyN5YqhLeS6uuWKm+i1hOa6kOacjeWKoTIwMjYwMzIzXzE5NDQyOV83NDYueGxzeA=="),
  @("5oqA5pyv5a2m6Zmi","RDpcRuebmFwwOF9BSVzmg4XmiqXns7vnu59c5rqQ5pWw5o2uXOaLm+aKleagh+aVsOaNrlzmi5vmoIfmlofku7bkuK3pnIDmsYLkuIDop4jooahc5oqA5pyv5a2m6ZmiLemZhOS7tjEu6ZyA5rGC5LiA6KeI6KGoOTIxNjFCLnhscw==",7,"6aG555uu5ZCN56ew"),
  @("5YaA5YyX","RDpcRuebmFwwOF9BSVzmg4XmiqXns7vnu59c5rqQ5pWw5o2uXOaLm+aKleagh+aVsOaNrlzmi5vmoIfmlofku7bkuK3pnIDmsYLkuIDop4jooahc5YaA5YyXLemZhOS7tjEt5oub5qCH6ZyA5rGC5LiA6KeI6KGoLeWbvee9keWGgOWMl+eUteWKm+aciemZkOWFrOWPuDIwMjblubTmnI3liqHmoYbmnrbnrKzkuozmrKHlhazlvIDmi5vmoIfph4fotK0ueGxz",6,"5oub5qCH6aG555uu5ZCN56ew77yI5YyF5ZCN56ew77yJ"),
  @("5YaA5YyX","RDpcRuebmFwwOF9BSVzmg4XmiqXns7vnu59c5rqQ5pWw5o2uXOaLm+aKleagh+aVsOaNrlzmi5vmoIfmlofku7bkuK3pnIDmsYLkuIDop4jooahc5YaA5YyXLemZhOS7tjEt5oub5qCH6ZyA5rGC5LiA6KeI6KGoLeWbvee9keWGgOWMl+eUteWKm+aciemZkOWFrOWPuDIwMjblubTpm7bmmJ/mnI3liqHnrKzkuozmrKHlhazlvIDmi5vmoIfph4fotK0ueGxz",6,"5oub5qCH6aG555uu5ZCN56ew77yI5YyF5ZCN56ew77yJ"),
  @("5rGf6IuP","RDpcRuebmFwwOF9BSVzmg4XmiqXns7vnu59c5rqQ5pWw5o2uXOaLm+aKleagh+aVsOaNrlzmi5vmoIfmlofku7bkuK3pnIDmsYLkuIDop4jooahc5rGf6IuPLTAzMTUt6LSn54mp5riF5Y2VX+axn+iLj+aXoOmUoTIwMjblubTljp/pm4bkvZPkvIHkuJrnrKzkuozmrKHmnI3liqHmjojmnYPosIjliKTph4fotK0yMDI2MDMwNl8xNjQ0MTdfNzUxLnhsc3g="),
  @("5rGf6IuP","RDpcRuebmFwwOF9BSVzmg4XmiqXns7vnu59c5rqQ5pWw5o2uXOaLm+aKleagh+aVsOaNrlzmi5vmoIfmlofku7bkuK3pnIDmsYLkuIDop4jooahc5rGf6IuPLemHh+i0remcgOaxguS4gOiniOihqC0tMTBGTjBBLeWuv+i/gS3msZ/oi48gLnhscw=="),
  @("5rGf6IuP","RDpcRuebmFwwOF9BSVzmg4XmiqXns7vnu59c5rqQ5pWw5o2uXOaLm+aKleagh+aVsOaNrlzmi5vmoIfmlofku7bkuK3pnIDmsYLkuIDop4jooahc5rGf6IuPLemHh+i0remcgOaxguS4gOiniOihqC3nlLXnp5HpmaItMDExMi3msZ/oi48ueGxz"),
  @("5rGf6IuP","RDpcRuebmFwwOF9BSVzmg4XmiqXns7vnu59c5rqQ5pWw5o2uXOaLm+aKleagh+aVsOaNrlzmi5vmoIfmlofku7bkuK3pnIDmsYLkuIDop4jooahc5rGf6IuPLei0p+eJqea4heWNlV/msZ/oi4/pkavpoboyMDI25bm05Y6f6ZuG5L2T5LyB5Lia56ys5LiA5qyh5pyN5Yqh5o6I5p2D5qGG5p626LCI5Yik6YeH6LStMjAyNjAyMDZfMTcwMTQ3XzMzMC3msZ/oi48ueGxzeA=="),
  @("5rGf6IuP","RDpcRuebmFwwOF9BSVzmg4XmiqXns7vnu59c5rqQ5pWw5o2uXOaLm+aKleagh+aVsOaNrlzmi5vmoIfmlofku7bkuK3pnIDmsYLkuIDop4jooahc5rGf6IuPLei0p+eJqea4heWNlV/msZ/oi4/nm5Dln44yMDI15bm05Y6f6ZuG5L2T5LyB5Lia56ys5Y2B5LqM5qyh5bel56iL5pyN5Yqh5o6I5p2D5YWs5byA56ue6LCI6YeH6LStMjAyNjAxMjVf5rGf6IuPLnhsc3g="),
  @("6JKZ5Lic","RDpcRuebmFwwOF9BSVzmg4XmiqXns7vnu59c5rqQ5pWw5o2uXOaLm+aKleagh+aVsOaNrlzmi5vmoIfmlofku7bkuK3pnIDmsYLkuIDop4jooahc6JKZ5LicLSDlm73nvZHokpnkuJznlLXlipsyMDI25bm056ys5LqM5qyh5pyN5Yqh5YWs5byA5oub5qCH6YeH6LSt5oub5qCH5YWs5ZGKLTAzMDIt6JKZ5LicLnhsc3g="),
  @("6JKZ5Lic","RDpcRuebmFwwOF9BSVzmg4XmiqXns7vnu59c5rqQ5pWw5o2uXOaLm+aKleagh+aVsOaNrlzmi5vmoIfmlofku7bkuK3pnIDmsYLkuIDop4jooahc6JKZ5LicLeW3peS9nOihqCDph4fotK3lhazlkYot5Zu9572R6JKZ5Lic55S15YqbMjAyNuW5tOesrOS6jOasoemdnueJqei1hOWMuuWfn+iBlOWQiOaOiOadg+ernuS6ieaAp+iwiOWIpOmHh+i0remhueebri54bHN4"),
  @("5a6B5aSP","RDpcRuebmFwwOF9BSVzmg4XmiqXns7vnu59c5rqQ5pWw5o2uXOaLm+aKleagh+aVsOaNrlzmi5vmoIfmlofku7bkuK3pnIDmsYLkuIDop4jooahc5a6B5aSPLei0p+eJqea4heWNlV9GV1NRQ0ctWUMtMjAyNi0yOUYxMDFf5oqA5pyv5ZKo6K+i5pyN5YqhMjAyNjAxMjNfMTgxMDM5XzAyMDNf5a6B5aSPLnhsc3g="),
  @("5LiK5rW3","RDpcRuebmFwwOF9BSVzmg4XmiqXns7vnu59c5rqQ5pWw5o2uXOaLm+aKleagh+aVsOaNrlzmi5vmoIfmlofku7bkuK3pnIDmsYLkuIDop4jooahc5LiK5rW3Lei0p+eJqea4heWNlV8wOUZEMDFf5oqA5pyv5pyN5YqhLeaKgOacr+W8gOWPkeacjeWKoTIwMjYwMzMwXzE0MzE1M18yMzgueGxzeA=="),
  @("5LiK5rW3","RDpcRuebmFwwOF9BSVzmg4XmiqXns7vnu59c5rqQ5pWw5o2uXOaLm+aKleagh+aVsOaNrlzmi5vmoIfmlofku7bkuK3pnIDmsYLkuIDop4jooahc5LiK5rW3LemcgOaxguS4gOiniOihqC0yMDI2MDEwNi3kuIrmtbcueGxzeA=="),
  @("5LiK5rW3","RDpcRuebmFwwOF9BSVzmg4XmiqXns7vnu59c5rqQ5pWw5o2uXOaLm+aKleagh+aVsOaNrlzmi5vmoIfmlofku7bkuK3pnIDmsYLkuIDop4jooahc5LiK5rW3LemcgOaxguS4gOiniOihqC0yMDI2MDEyNy3kuIrmtbcueGxzeA=="),
  @("6YeN5bqG","RDpcRuebmFwwOF9BSVzmg4XmiqXns7vnu59c5rqQ5pWw5o2uXOaLm+aKleagh+aVsOaNrlzmi5vmoIfmlofku7bkuK3pnIDmsYLkuIDop4jooahc6YeN5bqGLei0p+eJqea4heWNlV8yMEY3MjFf5Z+56K6t5Lit5b+D5pWw5a2X5YyW6L+Q57u05L+h5oGv57O757uf6L+Q57u0MjAyNjAzMTJfMTU0NzU2XzgwNS54bHN4"),
  @("6YeN5bqG","RDpcRuebmFwwOF9BSVzmg4XmiqXns7vnu59c5rqQ5pWw5o2uXOaLm+aKleagh+aVsOaNrlzmi5vmoIfmlofku7bkuK3pnIDmsYLkuIDop4jooahc6YeN5bqGLemHh+i0reWFrOWRiumZhOS7tu+8mumcgOaxguS4gOiniOihqOWPiuS4k+eUqOi1hOi0qOadoeS7ti1DWTIwMjZTMkY0NS54bHN4"),
  @("6YeN5bqG","RDpcRuebmFwwOF9BSVzmg4XmiqXns7vnu59c5rqQ5pWw5o2uXOaLm+aKleagh+aVsOaNrlzmi5vmoIfmlofku7bkuK3pnIDmsYLkuIDop4jooahc6YeN5bqGLei0p+eJqea4heWNlV8yMEY1MjFf5biC5YyX5YWs5Y+457u85ZCI5pyN5YqhLeaKgOacr+acjeWKoTIwMjYwMzEzXzE1NDMwOV83MTUueGxzeA==")
) | ForEach-Object {
  [pscustomobject]@{
    region = From-B64 $_[0]
    path = From-B64 $_[1]
    column = if ($_.Count -ge 3) { [int]$_[2] } else { 0 }
    columnHeader = if ($_.Count -ge 4) { From-B64 $_[3] } else { "" }
  }
}

$outDir = Join-Path (Get-Location).Path "data"
$outPath = Join-Path $outDir "regional_demand_projects.json"
$projects = New-Object Collections.ArrayList
$missing = New-Object Collections.ArrayList
foreach ($source in $sources) {
  if (-not (Test-Path -LiteralPath $source.path)) { [void]$missing.Add($source.path); continue }
  try {
    $rows = if (([IO.Path]::GetExtension($source.path).ToLowerInvariant() -eq ".xls") -and -not (Is-ZipWorkbook $source.path)) { Read-XlsRows $source.path } else { Read-XlsxRows $source.path }
    Add-ProjectsByHeaders -Rows $rows -SourceName ([IO.Path]::GetFileName($source.path)) -Region $source.region -HeaderMap $headerMap -Projects $projects
    if ($source.column -gt 0) {
      Add-ProjectsFromColumn -Rows $rows -SourceName ([IO.Path]::GetFileName($source.path)) -Region $source.region -ColumnIndex $source.column -HeaderLabel $source.columnHeader -HeaderMap $headerMap -Projects $projects
    }
  } catch {
    Write-Warning ("Skipped unreadable demand file: {0}; {1}" -f ([IO.Path]::GetFileName($source.path)), $_.Exception.Message)
  }
}
if ($projects.Count -eq 0 -and (Test-Path -LiteralPath $outPath)) {
  Write-Host "Regional demand source files not found; reused existing data/regional_demand_projects.json"
  exit 0
}
if ($projects.Count -eq 0) { throw "No regional demand project names extracted. Missing files: $($missing -join '; ')" }
$unique = @($projects | Group-Object region,project | ForEach-Object { $_.Group | Select-Object -First 1 })
New-Item -ItemType Directory -Force -Path $outDir | Out-Null
$utf8NoBom = New-Object Text.UTF8Encoding($false)
[IO.File]::WriteAllText($outPath, (($unique | ConvertTo-Json -Depth 6) + "`n"), $utf8NoBom)
Write-Host ("wrote {0} regional demand project names from {1} source rows" -f $unique.Count, $projects.Count)
