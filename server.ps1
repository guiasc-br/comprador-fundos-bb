<#
.SYNOPSIS
  Servidor HTTP local para o Comparador de Fundos Banco do Brasil.
.DESCRIPTION
  Serve o dashboard SPA em http://localhost:8787 e disponibiliza APIs locais:
    - GET  /api/funds                 -> Todos os fundos BB + metadados
    - GET  /api/indices               -> Series diarias CDI, IPCA, Poupanca, Ibovespa, IMA-B, Dolar
    - GET  /api/fund-history?codigo=N -> Historico diario de cotas (Mais Retorno/CVM + fallback BB)
    - POST /api/sync                  -> Forca atualizacao imediata dos dados
    - GET  /api/status                -> Status da sincronizacao e agendamento diario
#>
param(
    [int]$Port = 8787,
    [switch]$OpenBrowser,
    [switch]$SkipAutoSync
)

$ErrorActionPreference = 'Stop'
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

$RootDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$PublicDir = Join-Path $RootDir "public"
$DataDir = Join-Path $RootDir "data"
$HistoryDir = Join-Path $DataDir "history"
$SyncScript = Join-Path $RootDir "sync-data.ps1"
$Utf8NoBom = New-Object System.Text.UTF8Encoding $false

if (-not (Test-Path $DataDir)) { New-Item -ItemType Directory -Path $DataDir -Force | Out-Null }
if (-not (Test-Path $HistoryDir)) { New-Item -ItemType Directory -Path $HistoryDir -Force | Out-Null }

function Invoke-Utf8Get {
    param([string]$Url, [int]$TimeoutSec = 15)
    $req = [System.Net.HttpWebRequest]::Create($Url)
    $req.Method = "GET"
    $req.Timeout = $TimeoutSec * 1000
    $req.ReadWriteTimeout = $TimeoutSec * 1000
    $req.UserAgent = "BBFundosComparador/1.0 (Windows)"
    $req.AutomaticDecompression = [System.Net.DecompressionMethods]::GZip -bor [System.Net.DecompressionMethods]::Deflate
    $resp = $req.GetResponse()
    try {
        $stream = $resp.GetResponseStream()
        $ms = New-Object System.IO.MemoryStream
        $stream.CopyTo($ms)
        return [System.Text.Encoding]::UTF8.GetString($ms.ToArray())
    } finally {
        $resp.Close()
    }
}

function Invoke-Utf8PostJson {
    param([string]$Url, [string]$JsonBody, [int]$TimeoutSec = 15)
    $req = [System.Net.HttpWebRequest]::Create($Url)
    $req.Method = "POST"
    $req.ContentType = "application/json;charset=UTF-8"
    $req.Timeout = $TimeoutSec * 1000
    $req.ReadWriteTimeout = $TimeoutSec * 1000
    $req.UserAgent = "BBFundosComparador/1.0 (Windows)"
    $req.AutomaticDecompression = [System.Net.DecompressionMethods]::GZip -bor [System.Net.DecompressionMethods]::Deflate
    $bytes = [System.Text.Encoding]::UTF8.GetBytes($JsonBody)
    $req.ContentLength = $bytes.Length
    $reqStream = $req.GetRequestStream()
    $reqStream.Write($bytes, 0, $bytes.Length)
    $reqStream.Close()
    $resp = $req.GetResponse()
    try {
        $stream = $resp.GetResponseStream()
        $ms = New-Object System.IO.MemoryStream
        $stream.CopyTo($ms)
        return [System.Text.Encoding]::UTF8.GetString($ms.ToArray())
    } finally {
        $resp.Close()
    }
}

function Ensure-FreshData {
    $fundsPath = Join-Path $DataDir "funds.json"
    $indicesPath = Join-Path $DataDir "indices.json"
    $today = (Get-Date).ToString("yyyy-MM-dd")
    $needSync = (-not (Test-Path $fundsPath)) -or (-not (Test-Path $indicesPath))
    if (-not $needSync) {
        $lastWriteDay = (Get-Item $fundsPath).LastWriteTime.ToString("yyyy-MM-dd")
        if ($lastWriteDay -ne $today) { $needSync = $true }
    }
    if ($needSync -and -not $SkipAutoSync) {
        Write-Host "[Sync] Atualizando dados diarios do Banco do Brasil e indices..." -ForegroundColor Cyan
        & $SyncScript
    }
}

# Load fund lookup map in memory for fast history lookups
$script:FundsLookup = @{}
function Reload-FundsLookup {
    $script:FundsLookup = @{}
    $fundsPath = Join-Path $DataDir "funds.json"
    if (Test-Path $fundsPath) {
        try {
            $parsed = [System.IO.File]::ReadAllText($fundsPath, [System.Text.Encoding]::UTF8) | ConvertFrom-Json
            foreach ($f in $parsed.funds) {
                $script:FundsLookup["$($f.codigoFundo)"] = $f
            }
        } catch {}
    }
}

function Get-FundHistoryJson {
    param([string]$Codigo)
    $today = (Get-Date).ToString("yyyy-MM-dd")
    $cachePath = Join-Path $HistoryDir "fund_$Codigo.json"

    if (Test-Path $cachePath) {
        $cacheDay = (Get-Item $cachePath).LastWriteTime.ToString("yyyy-MM-dd")
        if ($cacheDay -eq $today) {
            return [System.IO.File]::ReadAllText($cachePath, [System.Text.Encoding]::UTF8)
        }
    }

    if (-not $script:FundsLookup.ContainsKey($Codigo)) {
        Reload-FundsLookup
    }
    $fund = $script:FundsLookup[$Codigo]
    if ($null -eq $fund) {
        return '{"error":"Fundo nao encontrado"}'
    }

    $minDate = (Get-Date).AddYears(-5).ToString("yyyy-MM-dd")
    $quotes = $null
    $source = "bb-milestones"
    $verified = $false

    # 1. Try full multi-year daily quotes via Mais Retorno (CVM official daily quotas) if CNPJ is mapped
    if ($null -ne $fund.cnpj -and $fund.cnpj.Length -eq 14) {
        try {
            $mrUrl = "https://data.maisretorno.com/mr-data/v4/general/quotes/$($fund.cnpj):fi?adjusted=true"
            $rawMr = Invoke-Utf8Get -Url $mrUrl -TimeoutSec 12
            $mrObj = $rawMr | ConvertFrom-Json
            if ($mrObj.quotes -and $mrObj.quotes.Count -ge 20) {
                $filtered = @($mrObj.quotes | Where-Object { $_.d -ge $minDate -and $_.c -gt 0 } | ForEach-Object {
                    [ordered]@{ d = $_.d; c = [double]$_.c }
                })
                if ($filtered.Count -ge 20) {
                    # Cross-validate against BB's official cotaAtual or rent12m to prevent any CNPJ mismatch
                    $lastCota = [double]$filtered[$filtered.Count - 1].c
                    $cotaMatch = $false
                    if ($null -ne $fund.cotaAtual -and $fund.cotaAtual -gt 0) {
                        $diffPct = [Math]::Abs(($lastCota - [double]$fund.cotaAtual) / [double]$fund.cotaAtual) * 100.0
                        if ($diffPct -le 5.0) { $cotaMatch = $true }
                    }
                    $ret12Match = $false
                    if ($null -ne $fund.rent12m) {
                        $lastDt = [datetime]::ParseExact($filtered[$filtered.Count - 1].d, 'yyyy-MM-dd', $null)
                        $target12 = $lastDt.AddMonths(-12).ToString('yyyy-MM-dd')
                        $q12 = $null
                        foreach ($item in $filtered) {
                            if ($item.d -le $target12) { $q12 = $item } else { break }
                        }
                        if ($null -ne $q12 -and $q12.c -gt 0) {
                            $calc12 = (($lastCota / $q12.c) - 1.0) * 100.0
                            if ([Math]::Abs($calc12 - [double]$fund.rent12m) -le 2.5) {
                                $ret12Match = $true
                            }
                        }
                    }

                    if ($cotaMatch -or $ret12Match) {
                        $quotes = $filtered
                        $source = "cvm-maisretorno"
                        $verified = $true
                    }
                }
            }
        } catch {}
    }

    # 2. Fetch BB's official recent daily quotes (/v1/cotas/valor) if full daily series wasn't available
    if ($null -eq $quotes) {
        try {
            $bbBody = "{`"codigoFundo`":$Codigo,`"quantidadeMesAnterior`":2}"
            $rawBb = Invoke-Utf8PostJson -Url "https://api-web-portal.gfi.bb.com.br/v1/cotas/valor" -JsonBody $bbBody -TimeoutSec 12
            $bbObj = $rawBb | ConvertFrom-Json
            if ($bbObj.listaOcorrencia -and $bbObj.listaOcorrencia.Count -gt 0) {
                $bbList = @()
                foreach ($row in $bbObj.listaOcorrencia) {
                    if ($row.dataCota -match '^(\d{2})\.(\d{2})\.(\d{4})$') {
                        $iso = "$($Matches[3])-$($Matches[2])-$($Matches[1])"
                        $bbList += [ordered]@{ d = $iso; c = [double]$row.valorCota }
                    }
                }
                $quotes = @($bbList | Sort-Object -Property d)
                $source = "bb-recent-plus-milestones"
            }
        } catch {
            $quotes = @()
            $source = "bb-milestones-only"
        }
    }

    $resultObj = [ordered]@{
        codigoFundo = [int]$Codigo
        nome        = $fund.nome
        cnpj        = $fund.cnpjFormatado
        source      = $source
        verified    = $verified
        fetchedAt   = (Get-Date).ToString("yyyy-MM-ddTHH:mm:ssK")
        quotes      = $quotes
    }
    $outJson = $resultObj | ConvertTo-Json -Depth 5 -Compress
    [System.IO.File]::WriteAllText($cachePath, $outJson, $Utf8NoBom)
    return $outJson
}

function Get-MimeType {
    param([string]$FilePath)
    switch ([System.IO.Path]::GetExtension($FilePath).ToLowerInvariant()) {
        ".html" { "text/html; charset=utf-8" }
        ".css"  { "text/css; charset=utf-8" }
        ".js"   { "application/javascript; charset=utf-8" }
        ".json" { "application/json; charset=utf-8" }
        ".svg"  { "image/svg+xml" }
        ".png"  { "image/png" }
        ".ico"  { "image/x-icon" }
        default { "application/octet-stream" }
    }
}

function Send-Response {
    param(
        [System.Net.HttpListenerResponse]$Resp,
        [byte[]]$Bytes,
        [string]$ContentType = "application/json; charset=utf-8",
        [int]$StatusCode = 200
    )
    $Resp.StatusCode = $StatusCode
    $Resp.ContentType = $ContentType
    $Resp.Headers.Add("Cache-Control", "no-cache")
    $Resp.ContentLength64 = $Bytes.Length
    $Resp.OutputStream.Write($Bytes, 0, $Bytes.Length)
    $Resp.OutputStream.Close()
}

# Initial daily check
Ensure-FreshData
Reload-FundsLookup

# Check if our server is already running on the target port
try {
    $existing = Invoke-Utf8Get -Url "http://localhost:$Port/api/status" -TimeoutSec 2
    if ($existing -match '"fundsLoaded"') {
        Write-Host "O BB Fundos Analytics ja esta rodando em http://localhost:$Port/" -ForegroundColor Green
        if ($OpenBrowser) {
            Write-Host "Abrindo o painel no navegador..." -ForegroundColor Cyan
            Start-Process "http://localhost:$Port/"
        }
        exit 0
    }
} catch {}

# Start listener, falling back to next available port if needed
$listener = $null
$boundPort = $Port
for ($tryPort = $Port; $tryPort -lt ($Port + 10); $tryPort++) {
    $candidate = New-Object System.Net.HttpListener
    $candidate.Prefixes.Add("http://localhost:$tryPort/")
    try {
        $candidate.Start()
        $listener = $candidate
        $boundPort = $tryPort
        break
    } catch {
        try { $candidate.Close() } catch {}
    }
}

if ($null -eq $listener) {
    Write-Host "Erro ao iniciar servidor nas portas $Port-$($Port+9)." -ForegroundColor Red
    exit 1
}

$Port = $boundPort
$prefix = "http://localhost:$Port/"

Write-Host ""
Write-Host "==================================================================" -ForegroundColor Green
Write-Host "  BB Fundos Analytics - Comparador & Portfolio" -ForegroundColor Green
Write-Host "  Acesse no navegador: $prefix" -ForegroundColor White
Write-Host "  Pressione Ctrl+C nesta janela para encerrar o servidor." -ForegroundColor Gray
Write-Host "==================================================================" -ForegroundColor Green
Write-Host ""

if ($OpenBrowser) {
    Start-Process $prefix
}

try {
    while ($listener.IsListening) {
        $ctx = $listener.GetContext()
        $req = $ctx.Request
        $resp = $ctx.Response
        $path = $req.Url.AbsolutePath

        try {
            if ($path -eq "/api/funds") {
                $p = Join-Path $DataDir "funds.json"
                if (-not (Test-Path $p)) {
                    Send-Response -Resp $resp -Bytes ($Utf8NoBom.GetBytes('{"error":"Dados nao sincronizados"}')) -StatusCode 503
                } else {
                    $bytes = [System.IO.File]::ReadAllBytes($p)
                    Send-Response -Resp $resp -Bytes $bytes -ContentType "application/json; charset=utf-8"
                }
            }
            elseif ($path -eq "/api/indices") {
                $p = Join-Path $DataDir "indices.json"
                if (-not (Test-Path $p)) {
                    Send-Response -Resp $resp -Bytes ($Utf8NoBom.GetBytes('{"error":"Indices nao sincronizados"}')) -StatusCode 503
                } else {
                    $bytes = [System.IO.File]::ReadAllBytes($p)
                    Send-Response -Resp $resp -Bytes $bytes -ContentType "application/json; charset=utf-8"
                }
            }
            elseif ($path -eq "/api/fund-history") {
                $codigo = $req.QueryString["codigo"]
                if ([string]::IsNullOrWhiteSpace($codigo) -or $codigo -notmatch '^\d+$') {
                    Send-Response -Resp $resp -Bytes ($Utf8NoBom.GetBytes('{"error":"Parametro codigo invalido"}')) -StatusCode 400
                } else {
                    $json = Get-FundHistoryJson -Codigo $codigo
                    Send-Response -Resp $resp -Bytes ($Utf8NoBom.GetBytes($json)) -ContentType "application/json; charset=utf-8"
                }
            }
            elseif ($path -eq "/api/sync" -and $req.HttpMethod -eq "POST") {
                Write-Host "[API] Solicitada sincronizacao manual..." -ForegroundColor Cyan
                & $SyncScript -Quiet
                Reload-FundsLookup
                $fundsPath = Join-Path $DataDir "funds.json"
                $meta = ([System.IO.File]::ReadAllText($fundsPath, [System.Text.Encoding]::UTF8) | ConvertFrom-Json).meta
                $payload = ([ordered]@{ ok = $true; meta = $meta } | ConvertTo-Json -Depth 5 -Compress)
                Send-Response -Resp $resp -Bytes ($Utf8NoBom.GetBytes($payload)) -ContentType "application/json; charset=utf-8"
            }
            elseif ($path -eq "/api/status") {
                $fundsPath = Join-Path $DataDir "funds.json"
                $hasTask = $false
                try {
                    $t = Get-ScheduledTask -TaskName "BBFundosComparador_SyncDiario" -ErrorAction SilentlyContinue
                    if ($null -ne $t) { $hasTask = $true }
                } catch {}
                $lastUpd = if (Test-Path $fundsPath) { (Get-Item $fundsPath).LastWriteTime.ToString("dd/MM/yyyy HH:mm") } else { "Nunca" }
                $statusJson = ([ordered]@{
                    ok = $true
                    port = $Port
                    lastUpdated = $lastUpd
                    scheduledTaskInstalled = $hasTask
                    fundsLoaded = $script:FundsLookup.Count
                } | ConvertTo-Json -Compress)
                Send-Response -Resp $resp -Bytes ($Utf8NoBom.GetBytes($statusJson)) -ContentType "application/json; charset=utf-8"
            }
            else {
                # Static files from /public
                $relPath = if ($path -eq "/" -or [string]::IsNullOrWhiteSpace($path)) { "index.html" } else { $path.TrimStart('/') }
                $relPath = $relPath -replace '/', '\'
                $fullPath = [System.IO.Path]::GetFullPath((Join-Path $PublicDir $relPath))
                $pubFull = [System.IO.Path]::GetFullPath($PublicDir)

                if (-not $fullPath.StartsWith($pubFull, [System.StringComparison]::OrdinalIgnoreCase)) {
                    Send-Response -Resp $resp -Bytes ($Utf8NoBom.GetBytes("Forbidden")) -ContentType "text/plain" -StatusCode 403
                } elseif (Test-Path $fullPath -PathType Leaf) {
                    $bytes = [System.IO.File]::ReadAllBytes($fullPath)
                    $mime = Get-MimeType $fullPath
                    Send-Response -Resp $resp -Bytes $bytes -ContentType $mime
                } else {
                    Send-Response -Resp $resp -Bytes ($Utf8NoBom.GetBytes("Not Found")) -ContentType "text/plain" -StatusCode 404
                }
            }
        } catch {
            $errMsg = @{ error = $_.Exception.Message } | ConvertTo-Json -Compress
            try {
                Send-Response -Resp $resp -Bytes ($Utf8NoBom.GetBytes($errMsg)) -ContentType "application/json; charset=utf-8" -StatusCode 500
            } catch {}
        }
    }
} finally {
    $listener.Stop()
    $listener.Close()
}
