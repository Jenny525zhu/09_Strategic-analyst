Set-StrictMode -Off
$ErrorActionPreference = "Stop"

function From-B64 {
  param([string]$Value)
  return [System.Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($Value))
}

$SourceRoot = From-B64 "RDpcRuebmFwwOF9BSVzmg4XmiqXns7vnu59c5rqQ5pWw5o2u"
$WorkRoot = (Get-Location).Path
$DataDir = Join-Path $WorkRoot "data"
$AppDir = Join-Path $WorkRoot "app"
$TmpDir = Join-Path $DataDir "_pipeline_extract"
New-Item -ItemType Directory -Force -Path $DataDir, $AppDir, $TmpDir | Out-Null
if ($env:FULL_PIPELINE -ne "1") {
  Get-ChildItem -LiteralPath $TmpDir -Filter "*.xlsx" -ErrorAction SilentlyContinue | Remove-Item -Force
}

Add-Type -AssemblyName System.IO.Compression.FileSystem
Add-Type -AssemblyName System.IO.Compression

$kwTraining = From-B64 "5Z+56K6t"
$kwEval = From-B64 "6K+E5Lu3"
$kwResource = From-B64 "6LWE5rqQ5byA5Y+R"
$kwCourseware = From-B64 "6K++5Lu2"
$kwTextbook = From-B64 "5pWZ5p2Q"
$kwQuestion = From-B64 "6aKY5bqT"
$kwCase = From-B64 "5qGI5L6L"
$kwSpec = From-B64 "6KeE6IyD"
$kwStandard = From-B64 "5qCH5YeG"
$customerTraining = From-B64 "6IGM5bel5Z+56K6t6aG555uu"
$customerEval = From-B64 "5Lq65omN6K+E5Lu36aG555uu"
$customerDev = From-B64 "5Z+56K6t5byA5Y+R6aG555uu"
$ourAliases = @(
  (From-B64 "5bm/5bee5Y2a5pel5L+h5oGv56eR5oqA5pyJ6ZmQ5YWs5Y+4"),
  (From-B64 "5bm/5bee5Y2a5pel"),
  (From-B64 "5Y2a5pel5L+h5oGv"),
  (From-B64 "QlJLSg==")
)

function Get-ZipEntryText {
  param([string]$Path, [string]$EntryName)
  $fs = [System.IO.File]::Open($Path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
  try {
    $zip = New-Object System.IO.Compression.ZipArchive($fs, [System.IO.Compression.ZipArchiveMode]::Read, $false)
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

function Read-XlsxRows {
  param([string]$Path)
  $shared = New-Object System.Collections.ArrayList
  $sharedXmlText = Get-ZipEntryText $Path "xl/sharedStrings.xml"
  if ($sharedXmlText) {
    [xml]$sharedXml = $sharedXmlText
    foreach ($si in (Get-NodesByName $sharedXml "si")) {
      [void]$shared.Add((($si.SelectNodes(".//*[local-name()='t']") | ForEach-Object { $_.InnerText }) -join ""))
    }
  }

  [xml]$workbook = Get-ZipEntryText $Path "xl/workbook.xml"
  [xml]$rels = Get-ZipEntryText $Path "xl/_rels/workbook.xml.rels"
  $relMap = @{}
  foreach ($rel in (Get-NodesByName $rels "Relationship")) { $relMap[$rel.Id] = $rel.Target }

  $tables = New-Object System.Collections.ArrayList
  foreach ($sheet in (Get-NodesByName $workbook "sheet")) {
    $rid = $sheet.GetAttribute("id", "http://schemas.openxmlformats.org/officeDocument/2006/relationships")
    if (-not $rid) { $rid = $sheet.GetAttribute("r:id") }
    $target = $relMap[$rid]
    if (-not $target) { continue }
    if (-not $target.StartsWith("/")) { $target = "xl/$target" }
    $sheetText = Get-ZipEntryText $Path $target.TrimStart("/")
    if (-not $sheetText) { continue }
    [xml]$sheetXml = $sheetText

    $rows = New-Object System.Collections.ArrayList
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
        [void]$rows.Add($arr)
      }
    }
    [void]$tables.Add([pscustomobject]@{ sheet = $sheet.GetAttribute("name"); rows = @($rows) })
  }
  return @($tables)
}

function Get-Cell {
  param($Row, [int]$Index)
  $i = $Index - 1
  if ($null -eq $Row -or $Row.Count -le $i) { return "" }
  return "$($Row[$i])".Trim()
}

function Parse-Amount {
  param([string]$Text)
  if (-not $Text) { return $null }
  $m = [regex]::Match($Text, "[-+]?\d+(\.\d+)?")
  if (-not $m.Success) { return $null }
  return [double]$m.Value
}

function Parse-DateValue {
  param([string]$Text)
  if (-not $Text) { return $null }
  $t = $Text.Trim()
  $num = 0.0
  if ([double]::TryParse($t, [ref]$num) -and $num -gt 20000 -and $num -lt 70000) {
    return ([datetime]"1899-12-30").AddDays($num).ToString("yyyy-MM-dd")
  }
  $m = [regex]::Match($t, "20\d{2}[./-]\d{1,2}[./-]\d{1,2}")
  if ($m.Success) {
    $parts = $m.Value -split "[./-]"
    return ("{0:D4}-{1:D2}-{2:D2}" -f [int]$parts[0], [int]$parts[1], [int]$parts[2])
  }
  $m = [regex]::Match($t, "20\d{6}")
  if ($m.Success) {
    return ("{0}-{1}-{2}" -f $m.Value.Substring(0,4), $m.Value.Substring(4,2), $m.Value.Substring(6,2))
  }
  return $null
}

function Get-YearFromText {
  param([string]$Text)
  $m = [regex]::Match($Text, "20\d{2}")
  if ($m.Success) { return [int]$m.Value }
  return $null
}

function Is-OurCompany {
  param([string]$Name)
  if (-not $Name) { return $false }
  foreach ($a in $ourAliases) {
    if ($Name.IndexOf($a, [StringComparison]::OrdinalIgnoreCase) -ge 0) { return $true }
  }
  return $false
}

function Classify-Business {
  param([string]$Text)
  $t = "$Text"
  if ($t.Contains($kwEval)) { return "evaluation" }
  if ($t.Contains($kwResource) -or $t.Contains($kwCourseware) -or $t.Contains($kwTextbook) -or $t.Contains($kwQuestion) -or $t.Contains($kwCase) -or $t.Contains($kwSpec) -or $t.Contains($kwStandard)) { return "resource_development" }
  if ($t.Contains($kwTraining)) { return "training" }
  return "other"
}

function Customer-Type {
  param([string]$Business)
  if ($Business -eq "resource_development") { return $customerDev }
  if ($Business -eq "training") { return $customerTraining }
  if ($Business -eq "evaluation") { return $customerEval }
  return ""
}

function Quote-Ratio {
  param([string]$Quote, [string]$Ratio)
  $r = Parse-Amount $Ratio
  if ($null -ne $r) {
    if ($r -le 1.2) { return [math]::Round($r * 100, 2) }
    return [math]::Round($r, 2)
  }
  $q = Parse-Amount $Quote
  if ($null -eq $q) { return $null }
  if ($Quote -like "*%*") { return [math]::Round($q, 2) }
  if ($q -le 1.2) { return [math]::Round($q * 100, 2) }
  if ($q -le 100) { return [math]::Round($q, 2) }
  return $null
}

function Read-PptxSlides {
  param([string]$Path)
  $slides = New-Object System.Collections.ArrayList
  if (-not (Test-Path -LiteralPath $Path)) { return @($slides) }
  $fs = [System.IO.File]::Open($Path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
  try {
    $zip = New-Object System.IO.Compression.ZipArchive($fs, [System.IO.Compression.ZipArchiveMode]::Read, $false)
    $entries = @($zip.Entries | Where-Object { $_.FullName -match "^ppt/slides/slide\d+\.xml$" } | Sort-Object {
      [int]([regex]::Match($_.FullName, "\d+").Value)
    })
    foreach ($entry in $entries) {
      $reader = New-Object System.IO.StreamReader($entry.Open(), [Text.Encoding]::UTF8)
      try { [xml]$xml = $reader.ReadToEnd() } finally { $reader.Dispose() }
      $text = (($xml.SelectNodes("//*[local-name()='t']") | ForEach-Object { $_.InnerText }) -join " ").Trim()
      if ($text) {
        [void]$slides.Add([pscustomobject]@{
          slide = [int]([regex]::Match($entry.FullName, "\d+").Value)
          text = ($text -replace "\s+", " ")
        })
      }
    }
  } finally { if ($zip) { $zip.Dispose() }; $fs.Dispose() }
  return @($slides)
}

$bidPaths = @(
  (From-B64 "RDpcRuebmFwwOF9BSVzmg4XmiqXns7vnu59c5rqQ5pWw5o2uXOaLm+aKleagh+aVsOaNrlwyMDIz5bm05oqV5qCH5L+h5oGv5Y+N6aaI6KGoMjAyNDAxMjQueGxzeA=="),
  (From-B64 "RDpcRuebmFwwOF9BSVzmg4XmiqXns7vnu59c5rqQ5pWw5o2uXOaLm+aKleagh+aVsOaNrlwyMDI05bm05oqV5qCH5L+h5oGv5Y+N6aaI6KGoMjAyNTAxMTMueGxzeA=="),
  (From-B64 "RDpcRuebmFwwOF9BSVzmg4XmiqXns7vnu59c5rqQ5pWw5o2uXOaLm+aKleagh+aVsOaNrlwyMDI15bm05oqV5qCH5L+h5oGv5Y+N6aaI6KGoMjAyNjAxMDkueGxzeA==")
)
$bid2026Path = From-B64 "RDpcRuebmFwwOF9BSVzmg4XmiqXns7vnu59c5rqQ5pWw5o2uXOaLm+aKleagh+aVsOaNrlwyMDI25bm05oqV5qCH5L+h5oGv5Y+N6aaI6KGoMjAyNjA0MjgueGxzeA=="
$customerLedgerPath = From-B64 "RDpcRuebmFwwOF9BSVzmg4XmiqXns7vnu59c5rqQ5pWw5o2uXOWuouaIt+aVsOaNrlzpmYTku7Yx77yaMjAyNeW5tOaLm+agh+mhueebrumHh+i0reWPsOi0pi0tMjXlubTlrabpmaLmiYDmnInnmoTpobnnm67lj4rkvpvlupTllYbkv6Hmga8ueGxzeA=="
$pipelineZip = From-B64 "RDpcRuebmFwwOF9BSVzmg4XmiqXns7vnu59c5rqQ5pWw5o2uXDIwMjMtMjAyNuW5tOaOqOi/m+ihqC56aXA="
$managementPdfPath = From-B64 "RDpcRuebmFwwOF9BSVzmg4XmiqXns7vnu59c5rqQ5pWw5o2uXOWuouaIt+aVsOaNrlzlm73lrrbnlLXnvZHmnInpmZDlhazlj7jmlZnogrLln7norq3pobnnm67nrqHnkIbln7norq3nj63lrabkuaDnoJTorqjotYTmlpkucGRm"
$processPptxPath = From-B64 "RDpcRuebmFwwOF9BSVzmg4XmiqXns7vnu59c5rqQ5pWw5o2uXOWuouaIt+aVsOaNrlwwLeWbvee9keaVmeiCsuWfueiuremhueebrueuoeeQhua1geeoi+WPiuimgeeCuS5wcHR4"
$planXlsPath = From-B64 "RDpcRuebmFwwOF9BSVzmg4XmiqXns7vnu59c5rqQ5pWw5o2uXOWuouaIt+aVsOaNrlzlm73nvZEyMDI25bm05LiL5Y+R5Z+56K6t5byA5Y+R6K6h5YiS5riF5Y2VLnhscw=="

$bids = New-Object System.Collections.ArrayList
foreach ($path in $bidPaths) {
  $year = Get-YearFromText ([System.IO.Path]::GetFileName($path))
  foreach ($table in (Read-XlsxRows $path)) {
    $last = @{}
    foreach ($row in ($table.rows | Select-Object -Skip 4)) {
      $region = Get-Cell $row 2; if ($region) { $last.region = $region } else { $region = $last.region }
      $sales = Get-Cell $row 3; if ($sales) { $last.sales = $sales } else { $sales = $last.sales }
      $project = Get-Cell $row 4; if ($project) { $last.project = $project } else { $project = $last.project }
      $budget = Get-Cell $row 5; if ($budget) { $last.budget = $budget } else { $budget = $last.budget }
      $date = Get-Cell $row 6; if ($date) { $last.date = $date } else { $date = $last.date }
      $bidType = Get-Cell $row 7; if ($bidType) { $last.bidType = $bidType } else { $bidType = $last.bidType }
      $method = Get-Cell $row 8; if ($method) { $last.method = $method } else { $method = $last.method }
      $winner = Get-Cell $row 13; if ($winner) { $last.winner = $winner } else { $winner = $last.winner }
      $participant = Get-Cell $row 9
      if (-not $participant -or -not $project) { continue }
      $quote = Get-Cell $row 10
      $ratio = if ($year -ge 2025) { Get-Cell $row 12 } else { "" }
      $business = Classify-Business "$project $bidType"
      [void]$bids.Add([pscustomobject]@{
        year = $year; region = "$region"; sales = "$sales"; project = "$project"; budget = Parse-Amount "$budget";
        bidDate = Parse-DateValue "$date"; bidType = "$bidType"; method = "$method";
        company = "$participant"; quote = "$quote"; quoteRatio = Quote-Ratio "$quote" "$ratio"; winner = "$winner";
        isWinner = ($winner -and $participant -eq $winner); isOurCompany = Is-OurCompany "$participant"; isOurWin = Is-OurCompany "$winner";
        business = $business; customerType = Customer-Type $business
      })
    }
  }
}

$customerRows = New-Object System.Collections.ArrayList
foreach ($table in (Read-XlsxRows $customerLedgerPath)) {
  foreach ($row in ($table.rows | Select-Object -Skip 1)) {
    $project = Get-Cell $row 2
    if (-not $project) { continue }
    $business = Classify-Business "$project $(Get-Cell $row 4) $(Get-Cell $row 6)"
    [void]$customerRows.Add([pscustomobject]@{
      project = $project; supplier = Get-Cell $row 3; service = Get-Cell $row 4; department = Get-Cell $row 5;
      projectType = Get-Cell $row 6; entity = Get-Cell $row 7; business = $business; customerType = Customer-Type $business
    })
  }
}

$pipeline = New-Object System.Collections.ArrayList
if ($env:FULL_PIPELINE -eq "1" -and (Test-Path -LiteralPath $pipelineZip)) {
  $fs = [System.IO.File]::Open($pipelineZip, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
  try {
    $zip = New-Object System.IO.Compression.ZipArchive($fs, [System.IO.Compression.ZipArchiveMode]::Read, $false)
    $allEntries = @($zip.Entries | Where-Object { $_.FullName -like "*.xlsx" } | ForEach-Object {
      [pscustomobject]@{ entry = $_; date = Parse-DateValue $_.FullName; year = Get-YearFromText $_.FullName }
    })
    $selectedEntries = @()
    foreach ($g in ($allEntries | Where-Object { $_.year } | Group-Object year)) {
      $dated = @($g.Group | Where-Object { $_.date } | Sort-Object date)
      $selectedEntries += @($dated | Select-Object -First 1)
      $selectedEntries += @($dated | Sort-Object date -Descending | Select-Object -First 3)
    }
    $selectedEntries = @($selectedEntries | Sort-Object { $_.entry.FullName } -Unique)
    $idx = 0
    foreach ($selected in $selectedEntries) {
      $entry = $selected.entry
      $idx++
      $tmp = Join-Path $TmpDir ("pipeline_{0}.xlsx" -f $idx)
      $out = [System.IO.File]::Create($tmp)
      try { $entry.Open().CopyTo($out) } finally { $out.Dispose() }
      $fileDate = Parse-DateValue $entry.FullName
      $year = Get-YearFromText $entry.FullName
      foreach ($table in (Read-XlsxRows $tmp)) {
        foreach ($row in ($table.rows | Select-Object -Skip 2)) {
          $project = Get-Cell $row 5
          if (-not $project) { continue }
          $bizText = "$(Get-Cell $row 46) $project $(Get-Cell $row 10)"
          $business = Classify-Business $bizText
          [void]$pipeline.Add([pscustomobject]@{
            snapshotDate = $fileDate; year = $year; sales = Get-Cell $row 2; month = Get-Cell $row 3;
            bidDate = Parse-DateValue (Get-Cell $row 4); project = $project; customer = Get-Cell $row 8;
            detail = Get-Cell $row 10; ourEntity = Get-Cell $row 11; tracked = Get-Cell $row 12; grade = Get-Cell $row 13;
            quoteOwner = Get-Cell $row 26; quote = Get-Cell $row 27; quoteDate = Parse-DateValue (Get-Cell $row 28);
            wonFlag = Get-Cell $row 31; winAmount = Parse-Amount (Get-Cell $row 32); awardDate = Parse-DateValue (Get-Cell $row 33);
            region = Get-Cell $row 45; rawBusiness = Get-Cell $row 46; business = $business; customerType = Customer-Type $business;
            sourceFile = $entry.FullName
          })
        }
      }
    }
  } finally { if ($zip) { $zip.Dispose() }; $fs.Dispose() }
}

$bid2026 = New-Object System.Collections.ArrayList
if (Test-Path -LiteralPath $bid2026Path) {
  foreach ($table in (Read-XlsxRows $bid2026Path)) {
    foreach ($row in ($table.rows | Select-Object -Skip 2)) {
      $project = Get-Cell $row 5
      if (-not $project) { continue }
      $business = Classify-Business "$project $(Get-Cell $row 46) $(Get-Cell $row 10)"
      [void]$bid2026.Add([pscustomobject]@{
        sales = Get-Cell $row 2; month = Get-Cell $row 3; bidDate = Parse-DateValue (Get-Cell $row 4); project = $project;
        customer = Get-Cell $row 8; detail = Get-Cell $row 10; quote = Get-Cell $row 27; region = Get-Cell $row 45;
        rawBusiness = Get-Cell $row 46; business = $business; customerType = Customer-Type $business
      })
    }
  }
}

function Group-Stats {
  param($Rows, [string]$Key)
  @($Rows | Group-Object $Key | ForEach-Object {
    $items = @($_.Group)
    $wins = @($items | Where-Object { $_.isWinner })
    $ourBids = @($items | Where-Object { $_.isOurCompany })
    $ourWins = @($items | Where-Object { $_.isOurWin } | Select-Object -Property project -Unique)
    [pscustomobject]@{
      name = $_.Name; bidRows = $items.Count; projects = @($items | Select-Object -Property project -Unique).Count;
      winners = $wins.Count; ourBidRows = $ourBids.Count; ourWins = $ourWins.Count;
      ourWinRate = if ($ourBids.Count -gt 0) { [math]::Round($ourWins.Count / $ourBids.Count * 100, 1) } else { 0 }
      avgQuoteRatio = [math]::Round((@($items | Where-Object { $null -ne $_.quoteRatio } | Measure-Object quoteRatio -Average).Average + 0), 2)
    }
  } | Sort-Object projects -Descending)
}

$competitors = @($bids | Group-Object company | ForEach-Object {
  $items = @($_.Group)
  $wins = @($items | Where-Object { $_.isWinner })
  [pscustomobject]@{
    company = $_.Name; bidRows = $items.Count; wins = $wins.Count;
    avgQuoteRatio = [math]::Round((@($items | Where-Object { $null -ne $_.quoteRatio } | Measure-Object quoteRatio -Average).Average + 0), 2);
    minQuoteRatio = [math]::Round((@($items | Where-Object { $null -ne $_.quoteRatio } | Measure-Object quoteRatio -Minimum).Minimum + 0), 2);
    maxQuoteRatio = [math]::Round((@($items | Where-Object { $null -ne $_.quoteRatio } | Measure-Object quoteRatio -Maximum).Maximum + 0), 2);
    regions = @($items | Group-Object region | Sort-Object Count -Descending | Select-Object -First 3 | ForEach-Object { $_.Name })
    businesses = @($items | Group-Object business | Sort-Object Count -Descending | Select-Object -First 3 | ForEach-Object { $_.Name })
  }
} | Sort-Object wins,bidRows -Descending | Select-Object -First 30)

$salesStats = @($pipeline | Group-Object sales | Where-Object { $_.Name } | ForEach-Object {
  $items = @($_.Group)
  $quoted = @($items | Where-Object { $_.quote })
  $won = @($items | Where-Object { $_.wonFlag -or ($_.winAmount -and $_.winAmount -gt 0) })
  $leadDays = @()
  foreach ($it in $items) {
    if ($it.snapshotDate -and $it.bidDate) {
      $leadDays += ([datetime]$it.bidDate - [datetime]$it.snapshotDate).Days
    }
  }
  [pscustomobject]@{
    sales = $_.Name; projectRows = $items.Count; uniqueProjects = @($items | Select-Object -Property project -Unique).Count;
    quotedRows = $quoted.Count; wonRows = $won.Count;
    quoteCoverage = if ($items.Count) { [math]::Round($quoted.Count / $items.Count * 100, 1) } else { 0 }
    avgLeadDays = if ($leadDays.Count) { [math]::Round(($leadDays | Measure-Object -Average).Average, 1) } else { $null }
    mainRegions = @($items | Group-Object region | Sort-Object Count -Descending | Select-Object -First 3 | ForEach-Object { $_.Name })
  }
} | Sort-Object uniqueProjects -Descending)

$monthlyRhythm = @($pipeline | Where-Object { $_.snapshotDate } | Group-Object { ([datetime]$_.snapshotDate).ToString("yyyy-MM") } | ForEach-Object {
  [pscustomobject]@{ month = $_.Name; rows = $_.Count; projects = @($_.Group | Select-Object -Property project -Unique).Count }
} | Sort-Object month)

$opportunities2026 = @($bid2026 | Where-Object { $_.business -ne "other" } | Sort-Object bidDate | Select-Object -First 300)
$latestPipeline2026 = @($pipeline | Where-Object { $_.year -eq 2026 } | Sort-Object snapshotDate -Descending | Select-Object -First 500)
$processSlides = @(Read-PptxSlides $processPptxPath)
$processHits = @($processSlides | Where-Object {
  $_.text.Contains($kwTraining) -or $_.text.Contains("项目") -or $_.text.Contains("流程") -or $_.text.Contains("储备") -or $_.text.Contains("立项")
} | Select-Object -First 18)
$planXlsxCandidate = [System.IO.Path]::ChangeExtension($planXlsPath, ".xlsx")
$planStatus = if (Test-Path -LiteralPath $planXlsxCandidate) { "found_xlsx_candidate" } else { "legacy_xls_unparsed" }
$opportunityByType = @($opportunities2026 | Group-Object business | ForEach-Object {
  [pscustomobject]@{
    business = $_.Name
    customerType = Customer-Type $_.Name
    count = $_.Count
    regions = @($_.Group | Group-Object region | Sort-Object Count -Descending | Select-Object -First 5 | ForEach-Object { [pscustomobject]@{ name = $_.Name; count = $_.Count } })
  }
})
$opportunityByRegion = @($opportunities2026 | Group-Object region | Sort-Object Count -Descending | Select-Object -First 20 | ForEach-Object {
  [pscustomobject]@{ region = $_.Name; count = $_.Count; businesses = @($_.Group | Group-Object business | Sort-Object Count -Descending | ForEach-Object { [pscustomobject]@{ business = $_.Name; count = $_.Count } }) }
})

$model = [pscustomobject]@{
  generatedAt = (Get-Date).ToString("s")
  sourceStatus = [pscustomobject]@{
    bidRows = $bids.Count; customerLedgerRows = $customerRows.Count; pipelineRows = $pipeline.Count; bid2026Rows = $bid2026.Count;
    legacyXlsNotice = "2026 customer training plan is .xls/OLE2 and was not parsed in zero-dependency mode."
  }
  framework = [pscustomobject]@{
    parts = @(
      [pscustomobject]@{ id = "opportunity"; name = "Opportunity analysis"; status = "current"; description = "customer materials plus customer data to estimate the market opportunity basket" },
      [pscustomobject]@{ id = "competition"; name = "Market competition analysis"; status = "next"; description = "historical bidding data, share captured by type, competitor quote habits" },
      [pscustomobject]@{ id = "sales_market"; name = "Sales-visible market analysis"; status = "next"; description = "historical sales pipeline, opportunity sensitivity, quote capability" },
      [pscustomobject]@{ id = "closed_loop"; name = "Possibility closed loop"; status = "next"; description = "connect opportunity, competition and sales action rhythm" }
    )
  }
  opportunityAnalysis = [pscustomobject]@{
    chain = @(
      [pscustomobject]@{ step = 1; name = "Management rules"; source = [System.IO.Path]::GetFileName($managementPdfPath); role = "project category, reserve, approval, execution and acceptance boundaries"; status = "pdf_text_pending" },
      [pscustomobject]@{ step = 2; name = "Customer project process"; source = [System.IO.Path]::GetFileName($processPptxPath); role = "process nodes from training demand to procurement execution"; status = "parsed"; excerpts = @($processHits | Select-Object slide,text) },
      [pscustomobject]@{ step = 3; name = "2026 training plan"; source = [System.IO.Path]::GetFileName($planXlsPath); role = "official 2026 internal opportunity basket"; status = $planStatus }
    )
    mapping = @(
      [pscustomobject]@{ salesBusiness = "resource development"; customerLevel1 = $customerDev; customerLevel3 = @((From-B64 "5Z+56K6t6KeE6IyD5qCH5YeG5byA5Y+R"), (From-B64 "5Z+56K6t6K++5Lu25byA5Y+R"), (From-B64 "5Z+56K6t5pWZ5p2Q5byA5Y+R"), (From-B64 "5Z+56K6t5qGI5L6L5byA5Y+R"), (From-B64 "5Z+56K6t6aKY5bqT5byA5Y+R")); modelKey = "resource_development" },
      [pscustomobject]@{ salesBusiness = "training"; customerLevel1 = $customerTraining; customerLevel3 = @(); modelKey = "training" },
      [pscustomobject]@{ salesBusiness = "evaluation"; customerLevel1 = $customerEval; customerLevel3 = @(); modelKey = "evaluation" }
    )
    basket = [pscustomobject]@{
      byType = $opportunityByType
      byRegion = $opportunityByRegion
      projects = $opportunities2026
      dataLimitation = "The official 2026 training-development plan is a legacy .xls file and is not yet parsed. Current basket uses parsed 2026 bidding/opportunity rows plus material-derived mapping."
    }
  }
  market = [pscustomobject]@{
    byRegion = Group-Stats $bids "region"
    byBusiness = Group-Stats $bids "business"
    competitors = $competitors
    customerLedgerSuppliers = @($customerRows | Group-Object supplier | Sort-Object Count -Descending | Select-Object -First 25 | ForEach-Object { [pscustomobject]@{ supplier = $_.Name; count = $_.Count } })
  }
  sales = [pscustomobject]@{ stats = $salesStats; rhythm = $monthlyRhythm }
  opportunities = [pscustomobject]@{ bid2026 = $opportunities2026; pipeline2026 = $latestPipeline2026 }
  samples = [pscustomobject]@{ bids = @($bids | Select-Object -First 20); customerLedger = @($customerRows | Select-Object -First 20); pipeline = @($pipeline | Select-Object -First 20) }
}

[System.IO.File]::WriteAllText((Join-Path $DataDir "intelligence_model.json"), ($model | ConvertTo-Json -Depth 12), [Text.Encoding]::UTF8)
Copy-Item -LiteralPath (Join-Path $DataDir "intelligence_model.json") -Destination (Join-Path $AppDir "intelligence_model.json") -Force
$inlineJson = [System.IO.File]::ReadAllText((Join-Path $AppDir "intelligence_model.json"), [Text.Encoding]::UTF8).TrimStart([char]0xFEFF)
[System.IO.File]::WriteAllText((Join-Path $AppDir "data-inline.js"), ("window.INTELLIGENCE_MODEL = " + $inlineJson + ";`n"), [Text.Encoding]::UTF8)
Write-Host "Wrote data/intelligence_model.json, app/intelligence_model.json and app/data-inline.js"
