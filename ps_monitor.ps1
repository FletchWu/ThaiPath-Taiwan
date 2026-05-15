param(
    $InputPath,
    $OutputDir,
    $SalaryThreshold,
    [switch]$ExcludeTaiwanManagers,
    [switch]$ValidateLinks,
    [switch]$SendEmail,
    [switch]$EmailAttachOutputs,
    $EmailTo,
    $EmailCc,
    $EmailFrom,
    $SmtpHost,
    $SmtpPort,
    $SmtpUser,
    $SmtpPassword,
    [switch]$SmtpNoTls
)

if (-not $InputPath) { $InputPath = "inputs" }
if (-not $SalaryThreshold) { $SalaryThreshold = 47971 }
if (-not $EmailTo) { $EmailTo = $env:JOB_ALERT_EMAIL_TO }
if (-not $EmailCc) { $EmailCc = $env:JOB_ALERT_EMAIL_CC }
if (-not $EmailFrom) { $EmailFrom = $env:JOB_ALERT_EMAIL_FROM }
if (-not $SmtpHost) { $SmtpHost = $env:SMTP_HOST }
if (-not $SmtpPort) { $SmtpPort = $env:SMTP_PORT }
if (-not $SmtpUser) { $SmtpUser = $env:SMTP_USER }
if (-not $SmtpPassword) { $SmtpPassword = $env:SMTP_PASSWORD }
if (-not $SmtpPort) { $SmtpPort = 587 }

$ErrorActionPreference = "Stop"

function Normalize-UrlForBlocklist {
    param([Parameter(Mandatory = $true)][string]$Url)
    try {
        $uri = [Uri]$Url
        $normalized = "{0}://{1}{2}" -f $uri.Scheme.ToLowerInvariant(), $uri.Host.ToLowerInvariant(), $uri.AbsolutePath
        return $normalized.TrimEnd("/")
    } catch {
        return ($Url.Trim() -replace "[#?].*$", "").TrimEnd("/")
    }
}

function Load-UrlList {
    param([Parameter(Mandatory = $true)][string]$Path)
    if (-not (Test-Path -LiteralPath $Path)) { return @{} }
    $set = @{}
    Get-Content -LiteralPath $Path | ForEach-Object {
        $line = ("" + $_).Trim()
        if (-not $line) { return }
        if ($line.StartsWith("#")) { return }
        $set[(Normalize-UrlForBlocklist $line)] = $true
    }
    return $set
}

function First-NonEmpty {
    param([Parameter(ValueFromRemainingArguments = $true)]$Values)
    foreach ($v in $Values) {
        if ($null -eq $v) { continue }
        $s = ("" + $v).Trim()
        if ($s) { return $s }
    }
    return ""
}

function Parse-InputPostings {
    param([Parameter(Mandatory = $true)][string]$InputPath)

    $files = @()
    if (Test-Path -LiteralPath $InputPath -PathType Leaf) {
        $files = @(Get-Item -LiteralPath $InputPath)
    } elseif (Test-Path -LiteralPath $InputPath -PathType Container) {
        $files = @(
            Get-ChildItem -LiteralPath $InputPath -File |
                Where-Object { $_.Extension -in @(".txt", ".csv") } |
                Sort-Object Name
        )
    } else {
        throw "Input path not found: $InputPath"
    }

    $postings = New-Object System.Collections.Generic.List[object]
    foreach ($f in $files) {
        if ($f.Extension -eq ".csv") {
            foreach ($row in (Import-Csv -LiteralPath $f.FullName)) {
                $jobUrl = $row."Job URL"
                if (-not $jobUrl) { $jobUrl = $row."JobUrl" }
                if (-not $jobUrl) { $jobUrl = $row."URL" }
                if (-not $jobUrl) { continue }

                $postings.Add([pscustomobject]@{
                    SourceFile  = $f.Name
                    Platform    = (First-NonEmpty $row.Platform $row.Source $row.Site)
                    DateFound   = (First-NonEmpty $row."Date Found" $row.DateFound $row.Date)
                    JobTitle    = (First-NonEmpty $row."Job Title" $row.JobTitle $row.Title)
                    Company     = (First-NonEmpty $row.Company $row.Employer)
                    Location    = (First-NonEmpty $row.Location $row.City)
                    Salary      = (First-NonEmpty $row.Salary $row.Compensation)
                    JobUrl      = ("" + $jobUrl).Trim()
                    Languages   = (First-NonEmpty $row."Required Languages" $row.Languages)
                    Industry    = (First-NonEmpty $row.Industry $row.Category)
                    WorkPermit  = (First-NonEmpty $row."Work Permit Mentioned" $row.WorkPermit)
                    Description = (First-NonEmpty $row.Description $row.Summary)
                }) | Out-Null
            }
            continue
        }

        $raw = Get-Content -LiteralPath $f.FullName -Raw
        $blocks = $raw -split "(\r?\n)---(\r?\n)"
        foreach ($block in $blocks) {
            $b = ("" + $block).Trim()
            if (-not $b) { continue }
            $h = [ordered]@{
                SourceFile  = $f.Name
                Platform    = ""
                DateFound   = ""
                JobTitle    = ""
                Company     = ""
                Location    = ""
                Salary      = ""
                JobUrl      = ""
                Languages   = ""
                Industry    = ""
                WorkPermit  = ""
                Description = ""
            }
            foreach ($line in ($b -split "\r?\n")) {
                if ($line -match '^(?<k>[^:]+):\s*(?<v>.*)$') {
                    $k = $Matches.k.Trim()
                    $v = $Matches.v.Trim()
                    switch ($k) {
                        "Platform" { $h.Platform = $v; break }
                        "Date Found" { $h.DateFound = $v; break }
                        "Job Title" { $h.JobTitle = $v; break }
                        "Company" { $h.Company = $v; break }
                        "Location" { $h.Location = $v; break }
                        "Salary" { $h.Salary = $v; break }
                        "Job URL" { $h.JobUrl = $v; break }
                        "Required Languages" { $h.Languages = $v; break }
                        "Industry" { $h.Industry = $v; break }
                        "Work Permit Mentioned" { $h.WorkPermit = $v; break }
                        "Description" { $h.Description = $v; break }
                    }
                }
            }
            if ($h.JobUrl) { $postings.Add([pscustomobject]$h) | Out-Null }
        }
    }
    return $postings
}

function Get-MonthlySalaryMax {
    param([string]$SalaryText)
    $text = ("" + $SalaryText)
    if (-not $text) { return $null }

    $lower = $text.ToLowerInvariant()
    $isAnnual = $lower -match "per year|annually|annual|year|/year|年薪"
    $isHourly = $lower -match "per hour|hourly|/hour|時薪|每小時|hr\b"
    if ($isHourly) { return 0 }

    $matches = [regex]::Matches($text, "(\d{1,3}(?:,\d{3})+|\d+(?:\.\d+)?)\s*([kKmM萬]?)")
    if ($matches.Count -eq 0) { return $null }

    $values = @()
    foreach ($m in $matches) {
        $num = [double]($m.Groups[1].Value -replace ",", "")
        $suffix = $m.Groups[2].Value
        if ($suffix -match '^[kK]$') { $num *= 1000 }
        elseif ($suffix -match '^[mM]$') { $num *= 1000000 }
        elseif ($suffix -eq "萬") { $num *= 10000 }
        if ($num -ge 100) { $values += [int]$num }
    }
    if ($values.Count -eq 0) { return $null }

    $max = ($values | Measure-Object -Maximum).Maximum
    if ($isAnnual -and $max -gt 120000) { return [int]([math]::Floor($max / 12)) }
    return [int]$max
}

function Score-Posting {
    param(
        [Parameter(Mandatory = $true)]$Posting,
        [int]$SalaryThreshold = 47971
    )
    $text = ("{0} {1} {2} {3} {4}" -f $Posting.JobTitle, $Posting.Company, $Posting.Location, $Posting.Industry, $Posting.Description).ToLowerInvariant()
    $title = ("" + $Posting.JobTitle).ToLowerInvariant()

    $score = 0

    if ($text -match "\bthai\b|\bthailand\b|泰語|泰文|泰國") { $score += 25 }
    if ($text -match "\bsea\b|southeast asia|south-east asia|東南亞|东南亚|apac") { $score += 14 }
    if ($text -match "\b(strategy|strategic|business development|partnership|growth|go[- ]?to[- ]?market|gtm|international sales|export sales|account manager|country manager|regional|market expansion)\b") { $score += 18 }
    if ($title -match "\b(manager|senior|lead|head|director)\b") { $score += 10 }
    if ($text -match "\b(saas|fintech|e-?commerce|marketplace|travel|app|platform|martech|crm|enterprise)\b") { $score += 8 }
    if ($text -match "\b(remote|hybrid)\b|遠端|居家") { $score += 4 }

    $monthlyMax = Get-MonthlySalaryMax -SalaryText $Posting.Salary
    if ($monthlyMax -and $monthlyMax -ge $SalaryThreshold) { $score += 6 }
    elseif ($monthlyMax -and $monthlyMax -gt 0 -and $monthlyMax -lt $SalaryThreshold) { $score -= 30 }

    $risk = "Medium"
    if (-not $Posting.Salary -or $Posting.Salary -match "negotiable|面議|unclear") { $risk = "Medium" } else { $risk = "Low" }
    if ($monthlyMax -eq $null) { $risk = "High" }
    if ($monthlyMax -eq 0) { $risk = "High" }

    return [pscustomobject]@{
        Score = $score
        Risk  = $risk
        MonthlySalaryMax = $monthlyMax
    }
}

function Get-ExclusionReasons {
    param(
        [Parameter(Mandatory = $true)]$Posting,
        [hashtable]$ExcludedUrls,
        [hashtable]$ClosedRoleUrls,
        [int]$SalaryThreshold = 47971,
        [switch]$ExcludeTaiwanManagers
    )

    $reasons = New-Object System.Collections.Generic.List[string]
    $urlNorm = Normalize-UrlForBlocklist $Posting.JobUrl
    if ($ExcludedUrls.ContainsKey($urlNorm)) { $reasons.Add("URL on excluded_urls.txt"); }
    if ($ClosedRoleUrls.ContainsKey($urlNorm)) { $reasons.Add("URL on closed_role_urls.txt"); }

    if (-not $Posting.JobUrl) { $reasons.Add("Missing job URL") }
    if ($Posting.JobUrl -match "/jobs/search|/companies\?|/badges/|/careers/?$") { $reasons.Add("Generic search/category/careers URL (not a job detail page)") }

    $text = ("{0} {1} {2} {3}" -f $Posting.JobTitle, $Posting.Location, $Posting.Industry, $Posting.Description).ToLowerInvariant()
    $title = ("" + $Posting.JobTitle).ToLowerInvariant()

    if ($text -match "\bintern(ship)?\b|trainee|student|實習") { $reasons.Add("Internship/trainee") }
    if ($text -match "\bpart[- ]?time\b|hourly|per hour|時薪|/hour") { $reasons.Add("Part-time/hourly") }
    if ($title -match "\bassistant\b" -and $title -notmatch "assistant manager") { $reasons.Add("Assistant role") }

    if ($text -match "customer support|customer service|客服|support" -and $text -notmatch "customer success manager|csm") {
        $reasons.Add("Customer-support-only scope")
    }
    if ($text -match "translator|translation|editor|proofread|翻譯|校對|編輯" -and $text -notmatch "localization strategy|market") {
        $reasons.Add("Translator/editor-only scope")
    }
    if ($text -match "restaurant|cashier|counter") { $reasons.Add("Service/restaurant/counter role") }

    $isTaiwan = ("" + $Posting.Location) -match "Taiwan|Taipei|New Taipei|Hsinchu|Taoyuan|Taichung|Tainan|Kaohsiung|台北|新北|台灣|臺灣"
    if (-not $isTaiwan) { $reasons.Add("Not Taiwan-based or Taiwan-remote") }

    $isTaiwanPhysical = ("" + $Posting.Location) -match "Taiwan|Taipei|New Taipei|Hsinchu|Taoyuan|Taichung|Tainan|Kaohsiung|台北|新北|台灣|臺灣"
    if ($ExcludeTaiwanManagers -and $title -match "\bmanager\b" -and $isTaiwanPhysical) {
        $reasons.Add("Manager-title role located in Taiwan")
    }

    $monthlyMax = Get-MonthlySalaryMax -SalaryText $Posting.Salary
    if ($monthlyMax -and $monthlyMax -gt 0 -and $monthlyMax -lt $SalaryThreshold) { $reasons.Add("Salary below threshold") }
    if ($monthlyMax -eq 0) { $reasons.Add("Hourly salary detected") }

    $hasImba = $text -match "strategy|strategic|business development|partnership|growth|go[- ]?to[- ]?market|gtm|international sales|export sales|enterprise sales|regional|market expansion|country manager|product manager|marketing operations|e-?commerce operations"
    if (-not $hasImba) { $reasons.Add("No clear IMBA-level strategy/BD/growth/sales signal") }

    return ,$reasons
}

function Write-SimpleCsv {
    param(
        $Rows,
        [Parameter(Mandatory = $true)][string[]]$Columns,
        [Parameter(Mandatory = $true)][string]$Path
    )
    if ($null -eq $Rows) { $Rows = @() }
    $dir = Split-Path -Parent $Path
    if ($dir -and -not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir | Out-Null }
    if ($Rows.Count -eq 0) {
        Set-Content -LiteralPath $Path -Value ($Columns -join ",") -Encoding UTF8
        return
    }
    $Rows | Select-Object $Columns | Export-Csv -LiteralPath $Path -NoTypeInformation -Encoding UTF8
}

function Escape-Xml {
    param([string]$Text)
    if ($null -eq $Text) { return "" }
    return [System.Security.SecurityElement]::Escape([string]$Text)
}

function Get-ExcelColumnName {
    param([int]$Index)
    $name = ""
    $i = $Index
    while ($i -gt 0) {
        $mod = ($i - 1) % 26
        $name = ([char](65 + $mod)) + $name
        $i = [int](($i - 1) / 26)
    }
    return $name
}

function Write-SimpleXlsx {
    param(
        $Rows,
        [Parameter(Mandatory = $true)][string[]]$Columns,
        [Parameter(Mandatory = $true)][string]$Path,
        [string]$SheetName = "Sheet1"
    )
    if ($null -eq $Rows) { $Rows = @() }

    Add-Type -AssemblyName System.IO.Compression.FileSystem

    $tmp = Join-Path ([IO.Path]::GetTempPath()) ("imba_xlsx_" + [Guid]::NewGuid().ToString("N"))
    New-Item -ItemType Directory -Path $tmp | Out-Null
    try {
        $relsDir = Join-Path $tmp "_rels"
        $xlDir = Join-Path $tmp "xl"
        $xlRelsDir = Join-Path $xlDir "_rels"
        $wsDir = Join-Path $xlDir "worksheets"
        New-Item -ItemType Directory -Path $relsDir, $xlDir, $xlRelsDir, $wsDir | Out-Null

        $contentTypes = @"
<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>
"@
        Set-Content -LiteralPath (Join-Path $tmp "[Content_Types].xml") -Value $contentTypes -Encoding UTF8

        $rootRels = @"
<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>
"@
        Set-Content -LiteralPath (Join-Path $relsDir ".rels") -Value $rootRels -Encoding UTF8

        $workbook = @"
<?xml version="1.0" encoding="UTF-8"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="$(Escape-Xml $SheetName)" sheetId="1" r:id="rId1"/>
  </sheets>
</workbook>
"@
        Set-Content -LiteralPath (Join-Path $xlDir "workbook.xml") -Value $workbook -Encoding UTF8

        $wbRels = @"
<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>
"@
        Set-Content -LiteralPath (Join-Path $xlRelsDir "workbook.xml.rels") -Value $wbRels -Encoding UTF8

        $allRows = @()
        $allRows += ,(@($Columns))
        foreach ($r in $Rows) {
            $rowVals = @()
            foreach ($c in $Columns) {
                $rowVals += ,([string]($r.$c))
            }
            $allRows += ,$rowVals
        }

        $sb = New-Object System.Text.StringBuilder
        [void]$sb.AppendLine('<?xml version="1.0" encoding="UTF-8"?>')
        [void]$sb.AppendLine('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">')
        [void]$sb.AppendLine('  <sheetData>')
        for ($ri = 0; $ri -lt $allRows.Count; $ri++) {
            $excelRow = $ri + 1
            [void]$sb.AppendLine(("    <row r=""{0}"">" -f $excelRow))
            $row = $allRows[$ri]
            for ($ci = 0; $ci -lt $row.Count; $ci++) {
                $excelCol = Get-ExcelColumnName ($ci + 1)
                $ref = "{0}{1}" -f $excelCol, $excelRow
                $val = Escape-Xml ($row[$ci])
                [void]$sb.AppendLine(("      <c r=""{0}"" t=""inlineStr""><is><t xml:space=""preserve"">{1}</t></is></c>" -f $ref, $val))
            }
            [void]$sb.AppendLine("    </row>")
        }
        [void]$sb.AppendLine('  </sheetData>')
        [void]$sb.AppendLine('</worksheet>')
        Set-Content -LiteralPath (Join-Path $wsDir "sheet1.xml") -Value $sb.ToString() -Encoding UTF8

        if (Test-Path -LiteralPath $Path) { Remove-Item -LiteralPath $Path -Force }
        [IO.Compression.ZipFile]::CreateFromDirectory($tmp, $Path)
    } finally {
        Remove-Item -LiteralPath $tmp -Recurse -Force -ErrorAction SilentlyContinue
    }
}

function Test-JobUrl {
    param(
        [Parameter(Mandatory = $true)][string]$Url,
        [int]$TimeoutSec = 15
    )

    if (-not $Url) {
        return [pscustomobject]@{ Valid = $false; Reason = "Missing job URL" }
    }

    $closedPatterns = @(
        "no longer accepting applicants",
        "no longer accepting applications",
        "not accepting applications",
        "applications closed",
        "application closed",
        "\bexpired\b",
        "\bposition filled\b",
        "\bjob is no longer available\b",
        "職缺已關閉",
        "職缺已下架",
        "已關閉",
        "已截止",
        "停止徵才",
        "暫停徵才",
        "募集終了",
        "応募受付終了",
        "受付終了"
    )

    try {
        $resp = Invoke-WebRequest -Uri $Url -Method Get -MaximumRedirection 5 -TimeoutSec $TimeoutSec -UserAgent "Mozilla/5.0 job-alert-link-checker" -UseBasicParsing
        $status = [int]$resp.StatusCode
        if ($status -lt 200 -or $status -ge 400) {
            return [pscustomobject]@{ Valid = $false; Reason = "URL not reachable (HTTP $status)" }
        }
        $body = ("" + $resp.Content).ToLowerInvariant()
        foreach ($pat in $closedPatterns) {
            if ($body -match $pat) {
                return [pscustomobject]@{ Valid = $false; Reason = "closed role: page shows closed/no longer accepting applications" }
            }
        }
        return [pscustomobject]@{ Valid = $true; Reason = "" }
    } catch {
        return [pscustomobject]@{ Valid = $false; Reason = ("URL request failed: " + $_.Exception.Message) }
    }
}

if (-not $OutputDir) {
    $stamp = (Get-Date).ToString("yyyy-MM-dd")
    $OutputDir = Join-Path (Split-Path -Parent $MyInvocation.MyCommand.Path) ("output\\imba_{0}" -f $stamp)
}

$excluded = Load-UrlList -Path (Join-Path (Split-Path -Parent $MyInvocation.MyCommand.Path) "excluded_urls.txt")
$closed = Load-UrlList -Path (Join-Path (Split-Path -Parent $MyInvocation.MyCommand.Path) "closed_role_urls.txt")
$postings = Parse-InputPostings -InputPath $InputPath

$included = New-Object System.Collections.Generic.List[object]
$excludedRows = New-Object System.Collections.Generic.List[object]

foreach ($p in $postings) {
    $reasons = Get-ExclusionReasons -Posting $p -ExcludedUrls $excluded -ClosedRoleUrls $closed -SalaryThreshold $SalaryThreshold -ExcludeTaiwanManagers:$ExcludeTaiwanManagers
    $scored = Score-Posting -Posting $p -SalaryThreshold $SalaryThreshold

    $validated = $false
    if ($reasons.Count -eq 0 -and ($ValidateLinks -or $SendEmail)) {
        $check = Test-JobUrl -Url $p.JobUrl
        if (-not $check.Valid) {
            $reasons.Add($check.Reason) | Out-Null
        } else {
            $validated = $true
        }
    }

    $row = [pscustomobject]@{
        "Date Found" = $p.DateFound
        "Platform" = $p.Platform
        "Job Title" = $p.JobTitle
        "Company" = $p.Company
        "Location" = $p.Location
        "Salary" = $p.Salary
        "URL" = $p.JobUrl
        "Match Score" = $scored.Score
        "Risk Level" = $scored.Risk
        "Notes" = ($(if ($validated) { ((First-NonEmpty $p.Description) + " (link validated)") } else { $p.Description }))
    }

    if ($reasons.Count -gt 0) {
        $excludedRows.Add([pscustomobject]@{
            "Date Found" = $p.DateFound
            "Platform" = $p.Platform
            "Job Title" = $p.JobTitle
            "Company" = $p.Company
            "Location" = $p.Location
            "Salary" = $p.Salary
            "URL" = $p.JobUrl
            "Match Score" = $scored.Score
            "Risk Level" = $scored.Risk
            "Excluded Reasons" = ($reasons -join "; ")
        }) | Out-Null
    } else {
        $included.Add($row) | Out-Null
    }
}

$includedSorted = $included | Sort-Object -Property @{ Expression = "Match Score"; Descending = $true }, @{ Expression = "Date Found"; Descending = $true }
$excludedSorted = $excludedRows | Sort-Object -Property @{ Expression = "Match Score"; Descending = $true }, @{ Expression = "Date Found"; Descending = $true }

$rankedCsv = Join-Path $OutputDir "ranked_jobs.csv"
$rankedXlsx = Join-Path $OutputDir "ranked_jobs.xlsx"
$excludedCsv = Join-Path $OutputDir "excluded_jobs.csv"
$excludedXlsx = Join-Path $OutputDir "excluded_jobs.xlsx"

$rankCols = @("Date Found","Platform","Job Title","Company","Location","Salary","URL","Match Score","Risk Level","Notes")
$exclCols = @("Date Found","Platform","Job Title","Company","Location","Salary","URL","Match Score","Risk Level","Excluded Reasons")

Write-SimpleCsv -Rows $includedSorted -Columns $rankCols -Path $rankedCsv
Write-SimpleCsv -Rows $excludedSorted -Columns $exclCols -Path $excludedCsv

Write-SimpleXlsx -Rows $includedSorted -Columns $rankCols -Path $rankedXlsx -SheetName "Ranked"
Write-SimpleXlsx -Rows $excludedSorted -Columns $exclCols -Path $excludedXlsx -SheetName "Excluded"

Write-Host "Wrote: $rankedCsv"
Write-Host "Wrote: $rankedXlsx"
Write-Host "Wrote: $excludedCsv"
Write-Host "Wrote: $excludedXlsx"

if ($SendEmail) {
    $missing = @()
    if (-not $EmailTo) { $missing += "EmailTo / JOB_ALERT_EMAIL_TO" }
    if (-not $SmtpHost) { $missing += "SmtpHost / SMTP_HOST" }
    if (-not $SmtpUser) { $missing += "SmtpUser / SMTP_USER" }
    if (-not $SmtpPassword) { $missing += "SmtpPassword / SMTP_PASSWORD" }
    if ($missing.Count -gt 0) {
        Write-Error ("Email mode missing: " + ($missing -join ", "))
        exit 2
    }

    $stamp = (Get-Date).ToString("yyyy-MM-dd")
    $subject = "Thai Taiwan IMBA job alert - $stamp"

    $lines = New-Object System.Collections.Generic.List[string]
    $lines.Add("Thai Taiwan job alert - $stamp") | Out-Null
    $lines.Add("") | Out-Null
    $lines.Add("Profile: IMBA graduate roles only") | Out-Null
    $lines.Add("Criteria: business/strategy/growth scope, no entry-level or hourly roles, no clear below-threshold salaries, Taiwan/remote focus.") | Out-Null
    if ($ExcludeTaiwanManagers) {
        $lines.Add("") | Out-Null
        $lines.Add("Additional exclusion: manager-title positions located in Taiwan are excluded.") | Out-Null
    }
    $lines.Add("") | Out-Null

    if (-not $includedSorted -or $includedSorted.Count -eq 0) {
        $lines.Add("No suitable IMBA-level non-manager roles with validated open links found.") | Out-Null
    } else {
        $lines.Add(("{0} role(s) passed the current filter:" -f $includedSorted.Count)) | Out-Null
        $lines.Add("") | Out-Null
        $maxRows = 10
        $idx = 0
        foreach ($r in $includedSorted) {
            $idx++
            if ($idx -gt $maxRows) { break }
            $lines.Add(("{0}. {1}" -f $idx, $r."Job Title")) | Out-Null
            $lines.Add(("   Platform: {0}" -f $r.Platform)) | Out-Null
            $lines.Add(("   Company: {0}" -f $r.Company)) | Out-Null
            $lines.Add(("   Location: {0}" -f $r.Location)) | Out-Null
            $lines.Add(("   Salary: {0}" -f $r.Salary)) | Out-Null
            $lines.Add(("   Score/Risk: {0} / {1}" -f $r."Match Score", $r."Risk Level")) | Out-Null
            $lines.Add(("   URL: {0}" -f $r.URL)) | Out-Null
            $lines.Add(("   Notes: {0}" -f $r.Notes)) | Out-Null
            $lines.Add("") | Out-Null
        }
    }

    if ($excludedSorted -and $excludedSorted.Count -gt 0) {
        $lines.Add(("{0} role(s) were excluded by the stricter filters." -f $excludedSorted.Count)) | Out-Null
    }

    $lines.Add("") | Out-Null
    $lines.Add("This is an automated ranking assistant, not legal advice. Verify salary, work permit eligibility, and job details before applying.") | Out-Null

    $msg = New-Object System.Net.Mail.MailMessage
    $client = New-Object System.Net.Mail.SmtpClient($SmtpHost, [int]$SmtpPort)
    try {
        $msg.From = $EmailFrom
        if (-not $msg.From) { $msg.From = $SmtpUser }
        [void]$msg.To.Add($EmailTo)
        if ($EmailCc) {
            foreach ($cc in (($EmailCc -split ",") | ForEach-Object { $_.Trim() } | Where-Object { $_ })) {
                [void]$msg.CC.Add($cc)
            }
        }
        $msg.Subject = $subject
        $msg.Body = ($lines -join "`n")

        if ($EmailAttachOutputs) {
            foreach ($p in @($rankedCsv, $rankedXlsx, $excludedCsv, $excludedXlsx)) {
                if (Test-Path -LiteralPath $p) {
                    $att = New-Object System.Net.Mail.Attachment($p)
                    [void]$msg.Attachments.Add($att)
                }
            }
        }

        $client.EnableSsl = (-not $SmtpNoTls)
        $client.Credentials = New-Object System.Net.NetworkCredential($SmtpUser, $SmtpPassword)
        $client.Send($msg)
        Write-Host "Email alert sent to: $EmailTo"
    } finally {
        $msg.Dispose()
        $client.Dispose()
    }
}
