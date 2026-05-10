<#
.SYNOPSIS
    Nemesida -- Download data from nemez1da.ru via Wayback Machine CDX API.
.DESCRIPTION
    Discovers archived pages of nemez1da.ru via CDX API, downloads person data
    and photos, saves to CSV and photo folders. Detailed diagnostic log is created.
    After download use Update-NemesidaDB.ps1 to import into database.

    По умолчанию подбирается бесплатный HTTP-прокси из России (список через ProxyScrape),
    проверяется открытие https://nemez1da.ru/ — так можно работать, если сайт недоступен
    без российского IP. Указание -Proxy или -SkipRussianProxy отключает автоподбор.
.PARAMETER DelayMs
    Delay between HTTP requests in ms (default 1500).
.PARAMETER MaxPersons
    Maximum persons to download (0 = no limit).
.PARAMETER Proxy
    Явный HTTP-прокси, например http://host:port — имеет приоритет над автоподбором RU.
.PARAMETER SkipRussianProxy
    Не запрашивать список бесплатных RU-прокси (прямое подключение).
.PARAMETER RussianProxyMaxTest
    Сколько адресов из списка проверить до отказа (по умолчанию 30).
.PARAMETER Force
    Overwrite existing data.
.EXAMPLE
    .\Download-NemesidaData.ps1
    .\Download-NemesidaData.ps1 -MaxPersons 5
    .\Download-NemesidaData.ps1 -Force
.EXAMPLE
    .\Download-NemesidaData.ps1 -SkipRussianProxy
    .\Download-NemesidaData.ps1 -Proxy "http://123.45.67.89:8080"
#>

param(
    [int]$DelayMs    = 1500,
    [int]$MaxPersons = 0,
    [string]$Proxy   = "",
    [switch]$SkipRussianProxy,
    [int]$RussianProxyMaxTest = 30,
    [switch]$Force
)

$ErrorActionPreference = "Continue"
[System.Net.ServicePointManager]::SecurityProtocol = [System.Net.SecurityProtocolType]::Tls12

# Глобальный прокси для WebClient и HttpWebRequest (задаётся в Initialize-Proxy)
$script:proxyObj = $null

$script:ScriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$script:DataDir   = Join-Path (Split-Path -Parent $script:ScriptDir) "DATA"
$script:LogDir    = Join-Path $script:ScriptDir "Logs"
$script:LogFile   = $null

$script:TotalPersons = 0
$script:TotalPhotos  = 0
$script:TotalErrors  = 0
# ============================================================
#  Categories
# ============================================================
$script:Categories = @(
    @{ ID=1; PathKey="voennye-prestupniki";             Name="Военные преступники";    DangerLevel=5; Subfolder="01_VoennyePrestupniki";       Description="Военные преступники, сотрудники СБУ, ГУР, ЦИПСО" },
    @{ ID=2; PathKey="naczistskie-podrazdeleniya";      Name="Нацистские подразделения"; DangerLevel=4; Subfolder="02_NaczistskiePodrazdeleniya"; Description="Полк Азов, Айдар, Донбасс, Правый Сектор" },
    @{ ID=3; PathKey="posobniki";                       Name="Пособники и радикалы";   DangerLevel=3; Subfolder="03_Posobniki";               Description="Пособники, сетевые террористы" },
    @{ ID=4; PathKey="inostrannye-posobniki-i-naemniki"; Name="Иностранные наёмники";   DangerLevel=2; Subfolder="04_InostrannyeNaemniki";     Description="Иностранные пособники, наёмники, инструктора" },
    @{ ID=5; PathKey="ustanavlivaemye";                 Name="Устанавливаемые лица";   DangerLevel=1; Subfolder="05_Ustanavlivaemye";         Description="Устанавливаемые лица, расследования" }
)

$script:SkipImagePatterns = @("stok","shapochka","logo","banner","cropped-favicon","cropped-unnamed","placeholder")
# ============================================================
#  Logging (writes to console AND log file)
# ============================================================
function Write-Log {
    param([string]$Message, [string]$Level = "INFO")
    $ts = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    $line = "[$ts] [$Level] $Message"
    switch ($Level) {
        "ERROR"   { Write-Host $line -ForegroundColor Red }
        "WARNING" { Write-Host $line -ForegroundColor Yellow }
        "SUCCESS" { Write-Host $line -ForegroundColor Green }
        "DEBUG"   { Write-Host $line -ForegroundColor DarkGray }
        default   { Write-Host $line -ForegroundColor Gray }
    }
    if ($script:LogFile) {
        try { [System.IO.File]::AppendAllText($script:LogFile, "$line`r`n", [System.Text.Encoding]::UTF8) } catch {}
    }
}

# ============================================================
#  Proxy: явный URL или бесплатный HTTP RU (ProxyScrape + проверка nemez1da.ru)
# ============================================================
function Get-RussianHttpProxyLines {
    $endpoint = "https://api.proxyscrape.com/v2/?request=get&protocol=http&timeout=15000&country=RU&ssl=all&anonymity=all"
    $text = $null
    for ($attempt = 1; $attempt -le 3; $attempt++) {
        try {
            $wc = New-Object System.Net.WebClient
            $wc.Headers.Add("User-Agent", "Mozilla/5.0 (Windows NT 10.0; Win64; x64)")
            $wc.Encoding = [System.Text.Encoding]::UTF8
            $wc.Proxy = $null
            $text = $wc.DownloadString($endpoint)
            if ($text -and $text.Length -gt 10) { break }
        } catch {
            Write-Log "Proxy list download attempt $attempt/3: $($_.Exception.Message)" "WARNING"
            Start-Sleep -Seconds (2 * $attempt)
        }
    }
    if (-not $text) { return @() }
    $out = @()
    foreach ($line in ($text -split "`r?`n")) {
        $t = $line.Trim()
        if ($t -match '^\d{1,3}(?:\.\d{1,3}){3}:\d{2,5}$') { $out += $t }
    }
    return $out
}

function Test-NemesidaViaProxy {
    param([System.Net.WebProxy]$WebProxy, [int]$TimeoutMs = 22000)
    $url = "https://nemez1da.ru/"
    try {
        $req = [System.Net.HttpWebRequest]::Create($url)
        $req.Proxy = $WebProxy
        $req.Timeout = $TimeoutMs
        $req.ReadWriteTimeout = $TimeoutMs
        $req.UserAgent = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36"
        $req.AllowAutoRedirect = $true
        $req.Method = "GET"
        $resp = $req.GetResponse()
        $code = [int]$resp.StatusCode
        $stream = $resp.GetResponseStream()
        $buf = New-Object byte[] 4096
        $read = $stream.Read($buf, 0, $buf.Length)
        $stream.Close()
        $resp.Close()
        return ($code -ge 200 -and $code -lt 500 -and $read -gt 0)
    } catch {
        return $false
    }
}

function Initialize-Proxy {
    if ($Proxy) {
        try {
            $script:proxyObj = New-Object System.Net.WebProxy($Proxy)
            $script:proxyObj.UseDefaultCredentials = $true
            Write-Host "Задан явный прокси: $Proxy" -ForegroundColor Cyan
            Write-Log "Explicit proxy: $Proxy" "SUCCESS"
        } catch {
            Write-Log "Invalid -Proxy: $($_.Exception.Message)" "ERROR"
        }
        return
    }
    if ($SkipRussianProxy) {
        Write-Log "Russian proxy auto-selection skipped (-SkipRussianProxy)" "INFO"
        return
    }
    Write-Log "Fetching free HTTP proxy list (country=RU, ProxyScrape public API)..." "INFO"
    $candidates = @(Get-RussianHttpProxyLines)
    if ($candidates.Count -eq 0) {
        Write-Log "Could not download RU proxy list; continuing without proxy" "WARNING"
        return
    }
    $max = [Math]::Min([Math]::Max(1, $RussianProxyMaxTest), $candidates.Count)
    Write-Log "RU proxy lines: $($candidates.Count); testing first $max against https://nemez1da.ru/ ..." "INFO"
    for ($i = 0; $i -lt $max; $i++) {
        $line = $candidates[$i]
        $uri = "http://$line"
        try {
            $p = New-Object System.Net.WebProxy($uri)
            $p.UseDefaultCredentials = $false
            if (Test-NemesidaViaProxy -WebProxy $p) {
                $script:proxyObj = $p
                Write-Log "Using Russian proxy: $uri (nemez1da.ru OK)" "SUCCESS"
                Write-Host "Используется прокси: $uri" -ForegroundColor Green
                return
            }
        } catch { }
        Write-Log "  probe failed: $uri" "DEBUG"
    }
    Write-Log "No working Russian proxy in first $max candidates; continuing WITHOUT proxy (Wayback may still be reachable)" "WARNING"
}

# ============================================================
#  Initialize folders
# ============================================================
function Initialize-Folders {
    foreach ($dir in @($script:DataDir, $script:LogDir)) {
        if (-not (Test-Path $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
    }
    foreach ($cat in $script:Categories) {
        $d1 = Join-Path $script:DataDir $cat.Subfolder
        $d2 = Join-Path $d1 "photos"
        if (-not (Test-Path $d1)) { New-Item -ItemType Directory -Path $d1 -Force | Out-Null }
        if (-not (Test-Path $d2)) { New-Item -ItemType Directory -Path $d2 -Force | Out-Null }
    }
    $script:LogFile = Join-Path $script:LogDir ("Download_{0}.log" -f (Get-Date -Format "yyyyMMdd_HHmmss"))

    $catCsv = Join-Path $script:DataDir "categories.csv"
    $lines = @("Subfolder;Name;DangerLevel;Description")
    foreach ($c in $script:Categories) { $lines += "$($c.Subfolder);$($c.Name);$($c.DangerLevel);$($c.Description)" }
    [System.IO.File]::WriteAllLines($catCsv, $lines, [System.Text.Encoding]::GetEncoding(1251))
    Write-Log "categories.csv created" "SUCCESS"

    # Create empty persons.csv in each category folder
    foreach ($cat in $script:Categories) {
        $csvPath = Join-Path (Join-Path $script:DataDir $cat.Subfolder) "persons.csv"
        if (-not (Test-Path $csvPath)) {
            [System.IO.File]::WriteAllText($csvPath, "LastName;FirstName;MiddleName;Description;SourceURL;PhotoFile`r`n", [System.Text.Encoding]::GetEncoding(1251))
            Write-Log "  Created empty persons.csv in $($cat.Subfolder)" "DEBUG"
        }
    }
}
# ============================================================
#  CDX API: discover archived person pages
# ============================================================
function Get-ArchivedPersonPages {
    Write-Log "Querying Wayback CDX API..." "INFO"

    $cdxUrl = "https://web.archive.org/cdx/search/cdx?url=nemez1da.ru&matchType=prefix&output=json&fl=timestamp,original,statuscode&filter=statuscode:200&collapse=urlkey&limit=1000"

    $json = $null
    for ($attempt = 1; $attempt -le 3; $attempt++) {
        try {
            $wc = New-Object System.Net.WebClient
            $wc.Headers.Add("User-Agent", "Mozilla/5.0 (Windows NT 10.0; Win64; x64)")
            $wc.Encoding = [System.Text.Encoding]::UTF8
            if ($script:proxyObj) { $wc.Proxy = $script:proxyObj }
            $json = $wc.DownloadString($cdxUrl)
            Write-Log "CDX API response: $($json.Length) chars" "DEBUG"
            break
        } catch {
            Write-Log "CDX attempt $attempt/3: $($_.Exception.Message)" "WARNING"
            Start-Sleep -Seconds (5 * $attempt)
        }
    }

    if (-not $json) {
        Write-Log "CDX API failed after 3 attempts" "ERROR"
        return @()
    }

    $data = ConvertFrom-Json $json
    Write-Log "CDX records: $($data.Count - 1)" "INFO"

    $results = @()
    for ($i = 1; $i -lt $data.Count; $i++) {
        $ts  = $data[$i][0]
        $url = $data[$i][1]

        if ($url -match '(wp-content|wp-json|wp-includes|ddos-guard|well-known|feed|xmlrpc|robots|sitemap|favicon|\.css|\.js|\.png|\.jpg|\.gif|\.svg|\.woff)') { continue }

        if ($url -match 'nemez1da\.ru/([^/]+)/([^/]+)/([^/]+)') {
            $cat1 = $Matches[1]; $cat2 = $Matches[2]; $slug = $Matches[3]
            if ($cat1 -eq 'spravochnik' -or $cat1 -eq 'page' -or $slug -eq 'page') { continue }

            $catInfo = $null
            foreach ($c in $script:Categories) { if ($c.PathKey -eq $cat1) { $catInfo = $c; break } }

            if ($catInfo) {
                $results += [PSCustomObject]@{
                    Timestamp=$ts; OriginalUrl=$url; PathKey=$cat1
                    Subfolder=$catInfo.Subfolder; Subcategory=$cat2; Slug=$slug
                }
            } else {
                Write-Log "  Unknown category: $cat1 (URL: $url)" "DEBUG"
            }
        }
    }

    Write-Log "Person pages found: $($results.Count)" "SUCCESS"
    $results | Group-Object PathKey | ForEach-Object { Write-Log "  $($_.Name): $($_.Count)" "INFO" }
    return $results
}
# ============================================================
#  Fetch person page from Wayback and extract name + photo URL
# ============================================================
function Get-PersonData {
    param([string]$Timestamp, [string]$OriginalUrl)

    $waybackUrl = "https://web.archive.org/web/$Timestamp/$OriginalUrl"
    Write-Log "    Fetching: $waybackUrl" "DEBUG"

    $html = $null
    try {
        $wc = New-Object System.Net.WebClient
        $wc.Headers.Add("User-Agent", "Mozilla/5.0 (Windows NT 10.0; Win64; x64)")
        $wc.Encoding = [System.Text.Encoding]::UTF8
        if ($script:proxyObj) { $wc.Proxy = $script:proxyObj }
        $html = $wc.DownloadString($waybackUrl)
    } catch {
        Write-Log "    HTTP ERROR: $($_.Exception.Message)" "ERROR"
        $script:TotalErrors++
        return $null
    }

    if (-not $html -or $html.Length -lt 500) {
        Write-Log "    Page too short: $($html.Length) chars" "WARNING"
        return $null
    }
    Write-Log "    Page loaded: $($html.Length) chars" "DEBUG"

    # --- Parse HTML to extract data ---
    $fullName = $null
    try {
        $doc = New-Object System.Xml.XmlDocument
        $doc.LoadXml("<root>$html</root>")
    } catch {
        Write-Log "    XML parse failed, using regex fallback" "DEBUG"
        $doc = $null
    }

    # --- Extract name from <title> or <h1> ---
    if ($doc) {
        # Try title tag first
        $titleNode = $doc.SelectSingleNode('//title')
        if ($titleNode) {
            $rawTitle = $titleNode.InnerText.Trim()
            Write-Log "    Raw title (via XPath): $rawTitle" "DEBUG"
            $fullName = $rawTitle -replace '\s*[\—\–\-]+\s*Немезида.*$', '' -replace '\s*[\—\–\-]+\s*Nemezida.*$', ''
            $fullName = $fullName.Trim()
        }

        # Fallback to h1
        if (-not $fullName -or $fullName.Length -lt 3) {
            $h1Nodes = $doc.SelectNodes('//h1')
            foreach ($h1 in $h1Nodes) {
                $candidate = $h1.InnerText.Trim()
                if ($candidate -and $candidate.Length -gt 2 -and $candidate -notmatch 'Архив|Категория|Поиск|404') {
                    $fullName = $candidate
                    Write-Log "    Name from h1 (via XPath): $fullName" "DEBUG"
                    break
                }
            }
        }
    }

    # Fallback to regex if XML parsing failed
    if (-not $fullName -or $fullName.Length -lt 3) {
        $titleMatch = [regex]::Match($html, '<title>([^<]+)</title>')
        if ($titleMatch.Success) {
            $rawTitle = $titleMatch.Groups[1].Value.Trim()
            Write-Log "    Raw title (via regex): $rawTitle" "DEBUG"
            $fullName = $rawTitle -replace '\s*[\—\–\-]+\s*Немезида.*$', '' -replace '\s*[\—\–\-]+\s*Nemezida.*$', ''
            $fullName = $fullName.Trim()
        }
    }

    # Last fallback: h1 regex
    if (-not $fullName -or $fullName.Length -lt 3) {
        $h1m = [regex]::Match($html, '<h1[^>]*>([^<]+)</h1>')
        if ($h1m.Success) {
            $fullName = $h1m.Groups[1].Value.Trim()
            Write-Log "    Name from h1 (via regex): $fullName" "DEBUG"
        }
    }

    if (-not $fullName -or $fullName.Length -lt 3) {
        Write-Log "    SKIP: no name extracted" "WARNING"
        return $null
    }

    # --- Find photo URL using multiple methods ---
    $photoUrl = $null
    
    # Method 1: XPath parsing (most reliable)
    if ($doc) {
        $imgNodes = $doc.SelectNodes('//img[@src]')
        Write-Log "    Images found via XPath: $($imgNodes.Count)" "DEBUG"
        
        foreach ($img in $imgNodes) {
            $src = $img.GetAttribute('src')
            if (-not $src -or $src.Length -eq 0) { continue }
            
            $skip = $false
            foreach ($pat in $script:SkipImagePatterns) {
                if ($src -match [regex]::Escape($pat)) { $skip = $true; break }
            }
            if ($skip) {
                Write-Log "    Skip placeholder img: $src" "DEBUG"
                continue
            }
            
            if ($src -match 'wp-content/uploads') {
                $photoUrl = $src
                Write-Log "    Photo URL (via XPath): $photoUrl" "DEBUG"
                break
            }
        }
    }
    
    # Method 2: Regex fallback if XPath didn't find anything
    if (-not $photoUrl) {
        $allImgs = [regex]::Matches($html, 'src="([^"]*wp-content/uploads/[^"]*\.(?:jpg|jpeg|png|webp))"', [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)
        Write-Log "    Images found via regex: $($allImgs.Count)" "DEBUG"

        foreach ($im in $allImgs) {
            $src = $im.Groups[1].Value
            $skip = $false
            foreach ($pat in $script:SkipImagePatterns) {
                if ($src -match [regex]::Escape($pat)) { $skip = $true; break }
            }
            if ($skip) {
                Write-Log "    Skip placeholder img: $src" "DEBUG"
                continue
            }
            $photoUrl = $src
            Write-Log "    Photo URL (via regex): $photoUrl" "DEBUG"
            break
        }
    }
    
    # Normalize photo URL to absolute and convert to Wayback archived URL when needed
    if ($photoUrl) {
        try {
            if ($photoUrl.StartsWith('//')) { $photoUrl = 'https:' + $photoUrl }
            if (-not ($photoUrl -match '^https?://')) {
                $u = [Uri]::new($OriginalUrl)
                if ($photoUrl.StartsWith('/')) { $photoUrl = "$($u.Scheme)://$($u.Host)$photoUrl" } else { $photoUrl = "$($u.Scheme)://$($u.Host)/$photoUrl" }
            }
            if ($photoUrl -notmatch 'web\.archive\.org') { $photoUrl = "https://web.archive.org/web/$Timestamp/$photoUrl" }
        } catch {
            Write-Log "    Photo normalization error: $($_.Exception.Message)" "DEBUG"
        }

        Write-Log "    Photo URL (normalized): $photoUrl" "DEBUG"
    }

    if (-not $photoUrl) {
        Write-Log "    No real photo found" "DEBUG"
    }

    return @{ FullName=$fullName; PhotoUrl=$photoUrl; SourceUrl=$OriginalUrl }
}
# ============================================================
#  Download photo bytes
# ============================================================
function Download-Photo {
    param([string]$PhotoUrl)
    $downloadUrl = $PhotoUrl

    # Convert Wayback URL to use im_ flag (gets original image without toolbar)
    if ($PhotoUrl -match 'web\.archive\.org/web/(\d+)(?:im_)?/(.+)$') {
        $downloadUrl = "https://web.archive.org/web/$($Matches[1])im_/$($Matches[2])"
    }

    Write-Log "      Photo download: $downloadUrl" "DEBUG"

    for ($attempt = 1; $attempt -le 4; $attempt++) {
        try {
            $req = [System.Net.HttpWebRequest]::Create($downloadUrl)
            $req.UserAgent = "Mozilla/5.0 (Windows NT 10.0; Win64; x64)"
            $req.Timeout = 20000
            $req.ReadWriteTimeout = 20000
            $req.KeepAlive = $false
            $req.AllowAutoRedirect = $true
            $req.AutomaticDecompression = [System.Net.DecompressionMethods]::GZip -bor [System.Net.DecompressionMethods]::Deflate
            if ($script:proxyObj) { $req.Proxy = $script:proxyObj }
            $resp = $req.GetResponse()
            $stream = $resp.GetResponseStream()
            $ms = New-Object System.IO.MemoryStream
            $buffer = New-Object byte[] 8192
            while (($read = $stream.Read($buffer, 0, $buffer.Length)) -gt 0) { $ms.Write($buffer, 0, $read) }
            $bytes = $ms.ToArray()
            $resp.Close()
            Write-Log "      Photo bytes: $($bytes.Length)" "DEBUG"
            if ($bytes.Length -gt 200) { return $bytes }
            Write-Log "      Photo too small ($($bytes.Length) bytes), skipping" "WARNING"
            return $null
        } catch {
            Write-Log "      Photo attempt $attempt ERROR: $($_.Exception.Message)" "WARNING"
            Start-Sleep -Seconds (2 * $attempt)
        }
    }

    Write-Log "      Photo ERROR: failed after retries" "ERROR"
    $script:TotalErrors++
    return $null
}

# ============================================================
#  Helper functions
# ============================================================
function Split-FullName {
    param([string]$FullName)
    $name = ($FullName.Trim() -replace '\s+', ' ') -replace '\s*\([^)]*\)', ''
    $name = $name.Trim()
    $parts = $name -split '\s+'
    $r = @{ LastName=""; FirstName=""; MiddleName="" }
    switch ($parts.Count) {
        0       { $r.LastName = $FullName }
        1       { $r.LastName = $parts[0] }
        2       { $r.LastName = $parts[0]; $r.FirstName = $parts[1] }
        default { $r.LastName = $parts[0]; $r.FirstName = $parts[1]; $r.MiddleName = $parts[2] }
    }
    return $r
}

function Get-SafeFileName {
    param([string]$Name, [string]$Extension)
    $safe = $Name -replace '[\\/:*?"<>|\x00-\x1F]', '_'
    $safe = ($safe -replace '\s+', '_') -replace '_{2,}', '_'
    if ($safe.Length -gt 100) { $safe = $safe.Substring(0, 100) }
    return "$safe$Extension"
}

function Escape-CsvField {
    param([string]$Value)
    if (-not $Value) { return "" }
    $Value = $Value -replace '"', '""'
    if ($Value -match '[;",\r\n]') { return """$Value""" }
    return $Value
}
# ============================================================
#  Main download function
# ============================================================
function Start-Download {
    Write-Host ""
    Write-Host "  ================================================" -ForegroundColor Cyan
    Write-Host "    NEMESIDA -- Download (Wayback Machine CDX API)" -ForegroundColor Cyan
    Write-Host "  ================================================" -ForegroundColor Cyan
    Write-Host ""

    Initialize-Folders

    Initialize-Proxy
    if ($script:proxyObj) {
        Write-Log "HTTP traffic uses proxy (CDX, Wayback, photos)" "INFO"
    } else {
        Write-Log "HTTP traffic: direct (no proxy)" "INFO"
    }

    Write-Log "=========================================="
    Write-Log "  Nemesida Download"
    Write-Log "  $(Get-Date -Format 'dd.MM.yyyy HH:mm:ss')"
    Write-Log "  PowerShell: $($PSVersionTable.PSVersion)"
    Write-Log "  TLS: $([System.Net.ServicePointManager]::SecurityProtocol)"
    Write-Log "=========================================="
    Write-Log "DelayMs=$DelayMs  MaxPersons=$(if($MaxPersons -gt 0){$MaxPersons}else{'all'})  Force=$Force"
    Write-Log "DataDir=$($script:DataDir)"
    Write-Log ""

    $sw = [System.Diagnostics.Stopwatch]::StartNew()

    # ---- Step 1: CDX API ----
    Write-Log "=== STEP 1: CDX API ===" "INFO"
    $archivedPages = @(Get-ArchivedPersonPages)

    if ($archivedPages.Count -eq 0) {
        Write-Log "NO PAGES FOUND! Check internet (no VPN)." "ERROR"
        return
    }

    # ---- Step 2: Group by category ----
    $catData = @{}
    foreach ($cat in $script:Categories) {
        $catData[$cat.PathKey] = @{
            Cat=$cat; Pages=@(); CsvLines=[System.Collections.ArrayList]@(); Processed=@{}
        }
        $catData[$cat.PathKey].CsvLines.Add("LastName;FirstName;MiddleName;Description;SourceURL;PhotoFile") | Out-Null
    }

    foreach ($page in $archivedPages) {
        if ($catData.ContainsKey($page.PathKey)) {
            $catData[$page.PathKey].Pages += $page
        }
    }

    # Load existing CSVs for incremental mode
    if (-not $Force) {
        foreach ($key in @($catData.Keys)) {
            $g = $catData[$key]
            $csvPath = Join-Path (Join-Path $script:DataDir $g.Cat.Subfolder) "persons.csv"
            if (Test-Path $csvPath) {
                $old = [System.IO.File]::ReadAllLines($csvPath, [System.Text.Encoding]::GetEncoding(1251))
                for ($i = 1; $i -lt $old.Length; $i++) {
                    if ($old[$i].Trim().Length -eq 0) { continue }
                    $g.CsvLines.Add($old[$i]) | Out-Null
                    $flds = $old[$i] -split ";"
                    if ($flds.Count -ge 2) { $g.Processed["$($flds[0])_$($flds[1])".ToLower()] = $true }
                }
                if ($old.Length -gt 1) { Write-Log "  $($g.Cat.Name): $($old.Length-1) already loaded" "INFO" }
            }
        }
    }

    # ---- Step 3: Download ----
    Write-Log ""
    Write-Log "=== STEP 2: DOWNLOAD PERSON PAGES ===" "INFO"
    Write-Log ""

    $total = $archivedPages.Count
    $cur   = 0
    $done  = $false

    foreach ($cat in $script:Categories) {
        if ($done) { break }
        $g = $catData[$cat.PathKey]
        if ($g.Pages.Count -eq 0) {
            Write-Log "[$($cat.Name)] 0 pages, skipping" "WARNING"
            continue
        }
        Write-Log "=========================================="
        Write-Log "[$($cat.Name)] $($g.Pages.Count) pages"
        Write-Log "=========================================="
        $cp = 0; $cph = 0

        foreach ($page in $g.Pages) {
            if ($done) { break }
            $cur++
            Write-Log "  [$cur/$total] $($page.Subcategory)/$($page.Slug)" "INFO"

            $pd = Get-PersonData -Timestamp $page.Timestamp -OriginalUrl $page.OriginalUrl
            if (-not $pd) {
                Write-Log "    -> SKIPPED (no data)" "WARNING"
                Start-Sleep -Milliseconds ([Math]::Max(500, $DelayMs / 2))
                continue
            }

            $np = Split-FullName -FullName $pd.FullName
            $nk = "$($np.LastName)_$($np.FirstName)".ToLower()

            if ($g.Processed.ContainsKey($nk) -and -not $Force) {
                Write-Log "    -> SKIP duplicate: $($pd.FullName)" "INFO"
                Start-Sleep -Milliseconds 500
                continue
            }
            $g.Processed[$nk] = $true

            # Download photo
            $photoFile = ""
            if ($pd.PhotoUrl) {
                Start-Sleep -Milliseconds ([Math]::Max(300, $DelayMs / 3))
                $photoBytes = Download-Photo -PhotoUrl $pd.PhotoUrl
                if ($photoBytes) {
                    $ext = ".jpg"
                    if ($pd.PhotoUrl -match '\.(\w{3,4})(?:\?|$|-\d)') {
                        $cand = ".$($Matches[1].ToLower())"
                        if ($cand -in @(".jpg",".jpeg",".png",".webp")) { $ext = $cand }
                    }
                    $photoFile = Get-SafeFileName -Name "$($np.LastName)_$($np.FirstName)" -Extension $ext
                    $phDir  = Join-Path (Join-Path $script:DataDir $cat.Subfolder) "photos"
                    $phPath = Join-Path $phDir $photoFile
                    $cnt = 1
                    while (Test-Path $phPath) {
                        $photoFile = Get-SafeFileName -Name "$($np.LastName)_$($np.FirstName)_$cnt" -Extension $ext
                        $phPath = Join-Path $phDir $photoFile
                        $cnt++
                    }
                    try {
                        [System.IO.File]::WriteAllBytes($phPath, $photoBytes)
                        $cph++; $script:TotalPhotos++
                        Write-Log "    Photo saved: $photoFile ($($photoBytes.Length) bytes)" "SUCCESS"
                    } catch {
                        Write-Log "    Photo SAVE error: $_" "ERROR"
                        $photoFile = ""; $script:TotalErrors++
                    }
                }
            }

            # Build CSV line
            $srcUrl = $pd.SourceUrl
            if ($srcUrl -match 'web\.archive\.org/web/\d+/(.+)$') { $srcUrl = $Matches[1] }
            $csvLine = "$(Escape-CsvField $np.LastName);$(Escape-CsvField $np.FirstName);$(Escape-CsvField $np.MiddleName);$(Escape-CsvField $cat.Name);$(Escape-CsvField $srcUrl);$(Escape-CsvField $photoFile)"
            $g.CsvLines.Add($csvLine) | Out-Null
            $cp++; $script:TotalPersons++

            $mark = if ($photoFile) { " [PHOTO]" } else { " [no photo]" }
            Write-Log "    +++ $($pd.FullName)$mark" "SUCCESS"

            if ($MaxPersons -gt 0 -and $script:TotalPersons -ge $MaxPersons) {
                Write-Log "LIMIT REACHED: $MaxPersons" "WARNING"
                $done = $true; break
            }

            Start-Sleep -Milliseconds $DelayMs
        }

        # Save CSV after each category
        $csvPath = Join-Path (Join-Path $script:DataDir $cat.Subfolder) "persons.csv"
        $csvArr = $g.CsvLines.ToArray()
        [System.IO.File]::WriteAllLines($csvPath, $csvArr, [System.Text.Encoding]::GetEncoding(1251))
        Write-Log ""
        Write-Log "  >> SAVED $($cat.Subfolder)/persons.csv : persons=$cp photos=$cph lines=$($csvArr.Length)" "SUCCESS"
        Write-Log "  >> File exists: $(Test-Path $csvPath) Size: $((Get-Item $csvPath -ErrorAction SilentlyContinue).Length) bytes" "DEBUG"
    }

    $sw.Stop()
    Write-Log ""
    Write-Log "=========================================="
    Write-Log "          DOWNLOAD COMPLETE"
    Write-Log "=========================================="
    Write-Log "  Persons: $($script:TotalPersons)" "SUCCESS"
    Write-Log "  Photos:  $($script:TotalPhotos)" "SUCCESS"
    Write-Log "  Errors:  $($script:TotalErrors)" $(if($script:TotalErrors -gt 0){"ERROR"}else{"SUCCESS"})
    Write-Log "  Time:    $($sw.Elapsed.ToString('hh\:mm\:ss'))"
    Write-Log "  Data:    $($script:DataDir)"
    Write-Log "  Log:     $($script:LogFile)"
    Write-Log "=========================================="
    Write-Log ""

    # Verify output
    Write-Log "=== VERIFICATION ===" "INFO"
    foreach ($cat in $script:Categories) {
        $csvP = Join-Path (Join-Path $script:DataDir $cat.Subfolder) "persons.csv"
        $phD  = Join-Path (Join-Path $script:DataDir $cat.Subfolder) "photos"
        $csvExists = Test-Path $csvP
        $csvSize = if ($csvExists) { (Get-Item $csvP).Length } else { 0 }
        $phCount = if (Test-Path $phD) { @(Get-ChildItem $phD -File -ErrorAction SilentlyContinue).Count } else { 0 }
        Write-Log "  $($cat.Subfolder): CSV=$csvExists ($csvSize bytes), Photos=$phCount" "INFO"
    }
    Write-Log ""
    Write-Log "Send log file to developer: $($script:LogFile)" "SUCCESS"
}

Start-Download