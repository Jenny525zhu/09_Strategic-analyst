Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

function From-B64 {
  param([string]$Value)
  return [System.Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($Value))
}

$SourceRoot = From-B64 "RDpcRuebmFwwOF9BSVzmg4XmiqXns7vnu59c5rqQ5pWw5o2u"
$OutDir = Join-Path (Get-Location) "data"
New-Item -ItemType Directory -Force -Path $OutDir | Out-Null

Add-Type -AssemblyName System.IO.Compression.FileSystem
Add-Type -AssemblyName System.IO.Compression

function Get-ZipEntryText {
  param([string]$Path, [string]$EntryName)
  $fs = [System.IO.File]::Open($Path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
  try {
    $zip = New-Object System.IO.Compression.ZipArchive($fs, [System.IO.Compression.ZipArchiveMode]::Read, $false, [Text.Encoding]::UTF8)
    try {
      $entry = $zip.GetEntry($EntryName)
      if ($null -eq $entry) { return $null }
      $reader = New-Object System.IO.StreamReader($entry.Open(), [Text.Encoding]::UTF8)
      try { return $reader.ReadToEnd() } finally { $reader.Dispose() }
    } finally { $zip.Dispose() }
  } finally { $fs.Dispose() }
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

function Get-XlsxWorkbook {
  param([string]$Path)

  $shared = @()
  $sharedXmlText = Get-ZipEntryText $Path "xl/sharedStrings.xml"
  if ($sharedXmlText) {
    [xml]$sharedXml = $sharedXmlText
    foreach ($si in (Get-NodesByName $sharedXml "si")) {
      $shared += (($si.SelectNodes(".//*[local-name()='t']") | ForEach-Object { $_.InnerText }) -join "")
    }
  }

  [xml]$workbook = Get-ZipEntryText $Path "xl/workbook.xml"
  [xml]$rels = Get-ZipEntryText $Path "xl/_rels/workbook.xml.rels"
  $relMap = @{}
  foreach ($rel in (Get-NodesByName $rels "Relationship")) {
    $relMap[$rel.Id] = $rel.Target
  }

  $sheets = @()
  foreach ($sheet in (Get-NodesByName $workbook "sheet")) {
    $rid = $sheet.GetAttribute("id", "http://schemas.openxmlformats.org/officeDocument/2006/relationships")
    if (-not $rid) { $rid = $sheet.GetAttribute("r:id") }
    $target = $relMap[$rid]
    if (-not $target) { continue }
    if (-not $target.StartsWith("/")) { $target = "xl/$target" }
    $target = $target.TrimStart("/")
    $sheetText = Get-ZipEntryText $Path $target
    if (-not $sheetText) { continue }
    [xml]$sheetXml = $sheetText

    $rows = @()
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
        $rows += ,$arr
      }
    }

    $headerRow = $null
    $headerIndex = -1
    for ($i = 0; $i -lt [Math]::Min($rows.Count, 20); $i++) {
      $filled = @($rows[$i] | Where-Object { $_ -and "$_".Trim() -ne "" }).Count
      if ($filled -ge 2) { $headerRow = $rows[$i]; $headerIndex = $i; break }
    }
    $sheets += [pscustomobject]@{
      name = $sheet.GetAttribute("name")
      rowCount = $rows.Count
      headerIndex = $headerIndex
      headers = @($headerRow | ForEach-Object { "$_" })
      samples = @($rows | Select-Object -Skip ($headerIndex + 1) -First 3)
    }
  }
  return $sheets
}

$files = @(
  "RDpcRuebmFwwOF9BSVzmg4XmiqXns7vnu59c5rqQ5pWw5o2uXOWuouaIt+aVsOaNrlzpmYTku7Yx77yaMjAyNeW5tOaLm+agh+mhueebrumHh+i0reWPsOi0pi0tMjXlubTlrabpmaLmiYDmnInnmoTpobnnm67lj4rkvpvlupTllYbkv6Hmga8ueGxzeA==",
  "RDpcRuebmFwwOF9BSVzmg4XmiqXns7vnu59c5rqQ5pWw5o2uXOaLm+aKleagh+aVsOaNrlwyMDIz5bm05oqV5qCH5L+h5oGv5Y+N6aaI6KGoMjAyNDAxMjQueGxzeA==",
  "RDpcRuebmFwwOF9BSVzmg4XmiqXns7vnu59c5rqQ5pWw5o2uXOaLm+aKleagh+aVsOaNrlwyMDI05bm05oqV5qCH5L+h5oGv5Y+N6aaI6KGoMjAyNTAxMTMueGxzeA==",
  "RDpcRuebmFwwOF9BSVzmg4XmiqXns7vnu59c5rqQ5pWw5o2uXOaLm+aKleagh+aVsOaNrlwyMDI15bm05oqV5qCH5L+h5oGv5Y+N6aaI6KGoMjAyNjAxMDkueGxzeA==",
  "RDpcRuebmFwwOF9BSVzmg4XmiqXns7vnu59c5rqQ5pWw5o2uXOaLm+aKleagh+aVsOaNrlwyMDI25bm05oqV5qCH5L+h5oGv5Y+N6aaI6KGoMjAyNjA0MjgueGxzeA=="
)

$profile = foreach ($rel in $files) {
  $path = From-B64 $rel
  if (Test-Path -LiteralPath $path) {
    [pscustomobject]@{
      file = $path.Replace($SourceRoot + "\", "")
      size = (Get-Item -LiteralPath $path).Length
      sheets = Get-XlsxWorkbook $path
    }
  }
}

$zipPath = From-B64 "RDpcRuebmFwwOF9BSVzmg4XmiqXns7vnu59c5rqQ5pWw5o2uXDIwMjMtMjAyNuW5tOaOqOi/m+ihqC56aXA="
$zipFiles = @()
if (Test-Path -LiteralPath $zipPath) {
  $fs = [System.IO.File]::Open($zipPath, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
  try {
    $zip = New-Object System.IO.Compression.ZipArchive($fs, [System.IO.Compression.ZipArchiveMode]::Read, $false)
    foreach ($e in $zip.Entries) {
      if ($e.FullName -like "*.xlsx") { $zipFiles += $e.FullName }
    }
  } finally { if ($zip) { $zip.Dispose() }; $fs.Dispose() }
}

$result = [pscustomobject]@{
  generatedAt = (Get-Date).ToString("s")
  sourceRoot = $SourceRoot
  workbooks = $profile
  pipelineZipXlsxCount = $zipFiles.Count
  pipelineZipFirstFiles = @($zipFiles | Select-Object -First 20)
  notes = @("The 2026 customer plan is an OLE2 .xls file. The zero-dependency parser cannot read legacy .xls yet; convert it to .xlsx or install an xls parser for full ingestion.")
}

$json = $result | ConvertTo-Json -Depth 10
$out = Join-Path $OutDir "source_profile.json"
[System.IO.File]::WriteAllText($out, $json, [Text.Encoding]::UTF8)
Write-Host "Wrote $out"
