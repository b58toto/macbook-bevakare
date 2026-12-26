# Bevakar Powers outlet efter MacBook Air/Pro under maxpriset i config.json.
#   bevaka.ps1              en skanning, notis om nya fynd
#   bevaka.ps1 -Testnotis   skickar bara en testnotis
#   bevaka.ps1 -DataFil x   läser produktdata från fil i stället för från Power
param([switch]$Testnotis, [string]$DataFil)

$ErrorActionPreference = 'Stop'
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
$bas         = 'https://www.power.se'
$outletSida  = "$bas/outlet/?brand=%5BApple%5D&category=%5B4301%5D"
$statusFil   = Join-Path $PSScriptRoot 'status.json'
$loggFil     = Join-Path $PSScriptRoot 'logg.txt'
$felForeLarm = 6
$elgiganten  = 'https://www.elgiganten.se/outlet/outlet-apple/outlet-apple-macbook-laptops'
$amne        = $env:NTFY_AMNE      # hemligt ämnesnamn, ligger inte i koden
$cfg = Get-Content (Join-Path $PSScriptRoot 'config.json') -Raw -Encoding UTF8 | ConvertFrom-Json

if (-not $amne) { throw 'Miljövariabeln NTFY_AMNE saknas.' }

function Write-Logg([string]$text) {
    if ((Test-Path $loggFil) -and (Get-Item $loggFil).Length -gt 1MB) {
        Move-Item $loggFil "$loggFil.gammal" -Force
    }
    $rad = '{0:yyyy-MM-dd HH:mm:ss}  {1}' -f (Get-Date), $text
    Add-Content $loggFil $rad -Encoding UTF8
    Write-Host $rad
}

function Get-Webbtext([string]$url) {
    $req = [Net.HttpWebRequest]::Create($url)
    $req.AutomaticDecompression = 'GZip, Deflate'   # Power kan svara med gzip oavsett
    $req.Accept = 'application/json'
    $req.UserAgent = 'outlet-bevakare/1.0'
    $req.Timeout = 30000
    $svar = $req.GetResponse()
    try {
        $lasare = New-Object IO.StreamReader($svar.GetResponseStream(), [Text.Encoding]::UTF8)
        $lasare.ReadToEnd()
    } finally { $svar.Close() }
}

function Get-PowerProdukter {
    if ($DataFil) { return @((Get-Content $DataFil -Raw -Encoding UTF8 | ConvertFrom-Json).products) }
    $alla = @(); $fran = 0
    do {
        $sida = Get-Webbtext ("$bas/api/v2/productlists?size=36&s=5&from=$fran&o=true&cd=false" +
            '&f=BasicCategories%3C%3E4301%7C%7CBasicBrand%3C%3EApple') | ConvertFrom-Json
        if ($null -eq $sida.PSObject.Properties['products']) { throw 'Oväntat svar från Power (products saknas).' }
        $nya = @($sida.products | Where-Object { $_ })
        $alla += $nya; $fran += 36
    } until ($sida.isLastPage -or $nya.Count -eq 0 -or $fran -ge 720)
    $alla
}

function Test-Fynd($p) {
    if (-not $p.outletId -or -not $p.price -or $p.price -gt $cfg.maxPris) { return $false }
    foreach ($ord in $cfg.uteslut)  { if ($p.title -match "\b$([regex]::Escape($ord))\b") { return $false } }
    foreach ($m   in $cfg.modeller) { if ($p.title -match "\b$([regex]::Escape($m))\b")   { return $true } }
    $false
}

# Sant om notisen gick fram, så att ett fynd aldrig markeras som sett utan notis.
function Send-Notis([string]$titel, [string]$text, [string]$lank, [int]$prioritet = 5) {
    $json = @{ topic = $amne; title = $titel; message = $text; click = $lank; priority = $prioritet } | ConvertTo-Json
    try {
        [void](Invoke-RestMethod $cfg.ntfyServer -Method Post -TimeoutSec 30 `
            -ContentType 'application/json; charset=utf-8' -Body ([Text.Encoding]::UTF8.GetBytes($json)))
        $true
    } catch { Write-Logg "Notis misslyckades: $_"; $false }
}

# Elgiganten blockerar automatisk läsning, så där påminns du om att titta själv.
# Returnerar senaste passerade påminnelsetid (svensk tid), eller $null om ingen är aktuell.
function Get-Paminnelse {
    $zon = foreach ($id in 'Europe/Stockholm', 'W. Europe Standard Time') {
        try { [TimeZoneInfo]::FindSystemTimeZoneById($id); break } catch { }
    }
    $nu = [TimeZoneInfo]::ConvertTimeFromUtc([DateTime]::UtcNow, $zon)
    $cfg.elgigantenPaminnelser | Sort-Object -Descending | ForEach-Object {
        $tid = $nu.Date + [TimeSpan]::Parse($_)
        if ($nu -ge $tid -and $nu -lt $tid.AddHours(3)) { $tid.ToString('yyyyMMdd-HHmm') }
    } | Select-Object -First 1
}

function Format-Kr($belopp) { ('{0:N0}' -f [double]$belopp) -replace '[^\d]', ' ' }

if ($Testnotis) {
    if (Send-Notis 'Testnotis från MacBook-bevakaren' 'Notiserna fungerar. Klicka för att öppna Powers outlet.' $outletSida) {
        Write-Logg 'Testnotis skickad.'; exit 0
    }
    exit 1
}

$sedda = @{}; $felIRad = 0; $senastPamind = ''
if (Test-Path $statusFil) {
    try {
        $status = Get-Content $statusFil -Raw -Encoding UTF8 | ConvertFrom-Json
        $felIRad = [int]$status.felIRad
        $senastPamind = [string]$status.senastPamind
        foreach ($e in $status.sedda.PSObject.Properties) { $sedda[$e.Name] = [double]$e.Value }
    } catch { Write-Logg "Kunde inte läsa status.json, börjar om: $_"; $sedda = @{}; $felIRad = 0 }
}

$slutkod = 0
try {
    $produkter = @(Get-PowerProdukter)
    $fynd = @($produkter | Where-Object { Test-Fynd $_ })
    $kvar = @{}; $antalNya = 0      # sålda exemplar faller bort ur listan
    foreach ($p in $fynd) {
        $id = [string]$p.outletId
        $pris = [double]$p.price
        if ($sedda.ContainsKey($id) -and $pris -ge $sedda[$id]) { $kvar[$id] = $sedda[$id]; continue }
        $rubrik = "$(Format-Kr $pris) kr: $($p.title)"
        if ($sedda.ContainsKey($id)) { $rubrik = "PRISSÄNKT $rubrik" }
        $rader = @()
        if ($p.outletProductNormalPrice) { $rader += "Ord. $(Format-Kr $p.outletProductNormalPrice) kr" }
        if ($p.outletStoreShort) { $rader += $p.outletStoreShort }
        if ($p.outletReason) { $rader += $p.outletReason }
        $vag = if ($p.outletUrl) { $p.outletUrl } else { $p.url }
        if (Send-Notis $rubrik ($rader -join ' | ') "$bas$vag") {
            $kvar[$id] = $pris; $antalNya++
            Write-Logg "FYND: $rubrik | $($rader -join ' | ') | $bas$vag"
        } elseif ($sedda.ContainsKey($id)) { $kvar[$id] = $sedda[$id] }
    }
    $sedda = $kvar; $felIRad = 0
    Write-Logg "Skannade $($produkter.Count) st, $($fynd.Count) matchar, $antalNya nya."
} catch {
    $felIRad++; $slutkod = 1
    Write-Logg "FEL ($felIRad i rad): $_"
    if ($felIRad -eq $felForeLarm) {
        [void](Send-Notis 'MacBook-bevakaren får inget svar' "Power har inte gått att läsa $felIRad gånger i rad. Se logg.txt." $outletSida)
    }
}
$paminnelse = Get-Paminnelse
if ($paminnelse -and $paminnelse -ne $senastPamind) {
    if (Send-Notis 'Kolla Elgigantens outlet' "MacBook Air/Pro, max $(Format-Kr $cfg.maxPris) kr. Tryck för att öppna." $elgiganten 3) {
        $senastPamind = $paminnelse
        Write-Logg "Påminnelse om Elgiganten skickad ($paminnelse)."
    }
}
@{ sedda = $sedda; felIRad = $felIRad; senastPamind = $senastPamind } | ConvertTo-Json | Set-Content "$statusFil.tmp" -Encoding UTF8
Move-Item "$statusFil.tmp" $statusFil -Force
exit $slutkod
