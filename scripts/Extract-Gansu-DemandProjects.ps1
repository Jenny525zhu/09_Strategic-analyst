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

function Add-ProjectsFromColumn {
  param($Rows, [int]$ColumnIndex, [string]$SourceName, [System.Collections.ArrayList]$Projects)
  $headerNames = @(
    (From-B64 "6aG555uu5ZCN56ew"),
    (From-B64 "5YyF5ZCN56ew"),
    (From-B64 "5YyF5ZCN56ewKOmhueebruWQjeensCk="),
    (From-B64 "5YyF5ZCN56ew77yI6aG555uu5ZCN56ew77yJ")
  )
  foreach ($row in $Rows) {
    if ($row.values.Count -lt $ColumnIndex) { continue }
    $name = "$($row.values[$ColumnIndex - 1])".Trim()
    if (-not $name) { continue }
    if ($headerNames -contains $name) { continue }
    if ($name.Length -lt 6) { continue }
    [void]$Projects.Add([pscustomobject]@{ region = "甘肃"; project = $name; sheet = $row.sheet; row = $row.row; source = $SourceName })
  }
}

$sources = @(
  [pscustomobject]@{
    path = From-B64 "RDpcRuebmFwwOF9BSVzmg4XmiqXns7vnu59c5rqQ5pWw5o2uXOaLm+aKleagh+aVsOaNrlzmi5vmoIfmlofku7bkuK3pnIDmsYLkuIDop4jooahc55SY6IKDLei0p+eJqea4heWNlV8yNzI2MzJf57u85ZCI5pyN5Yqh5qCH5q615LqMMjAyNjAzMDdfMDAyNDQxXzU3MC54bHN4"
    column = 6
  },
  [pscustomobject]@{
    path = From-B64 "RDpcRuebmFwwOF9BSVzmg4XmiqXns7vnu59c5rqQ5pWw5o2uXOaLm+aKleagh+aVsOaNrlzmi5vmoIfmlofku7bkuK3pnIDmsYLkuIDop4jooahc55SY6IKDLeaLm+agh+WFrOWRiumZhOS7tjHvvJoyNzI2SzLpnIDmsYLooagueGxzeA=="
    column = 2
  }
)

$outDir = Join-Path (Get-Location).Path "data"
$outPath = Join-Path $outDir "gansu_demand_projects.json"
$projects = New-Object System.Collections.ArrayList
$missing = New-Object System.Collections.ArrayList

foreach ($source in $sources) {
  if (-not (Test-Path -LiteralPath $source.path)) {
    [void]$missing.Add($source.path)
    continue
  }
  Add-ProjectsFromColumn -Rows (Read-XlsxRows $source.path) -ColumnIndex $source.column -SourceName ([System.IO.Path]::GetFileName($source.path)) -Projects $projects
}

if ($projects.Count -eq 0 -and (Test-Path -LiteralPath $outPath)) {
  Write-Host "Gansu demand source files not found; reused existing data/gansu_demand_projects.json"
  exit 0
}
if ($projects.Count -eq 0) {
  throw "No Gansu demand project names extracted. Missing files: $($missing -join '; ')"
}

$unique = @($projects | Group-Object project | ForEach-Object { $_.Group | Select-Object -First 1 })
New-Item -ItemType Directory -Force -Path $outDir | Out-Null
$utf8NoBom = New-Object System.Text.UTF8Encoding($false)
[System.IO.File]::WriteAllText($outPath, (($unique | ConvertTo-Json -Depth 5) + "`n"), $utf8NoBom)
Write-Host ("wrote {0} Gansu demand project names" -f $unique.Count)
