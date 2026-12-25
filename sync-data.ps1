<#
.SYNOPSIS
  Sincronizador diario de fundos do Banco do Brasil e indices de mercado (CDI, IPCA, Poupanca, Ibovespa, IMA-B, Dolar).
.DESCRIPTION
  Busca todos os fundos diretamente da API oficial do portal GFI do Banco do Brasil,
  mapeia CNPJs via base aberta da CVM (para historico diario completo), e atualiza
  todos os indices de referencia via Mais Retorno com fallback automatico para API SGS do Banco Central.
#>
param(
    [switch]$ForceCvmMap,
    [switch]$Quiet
)

$ErrorActionPreference = 'Stop'
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

$RootDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$DataDir = Join-Path $RootDir "data"
$HistoryDir = Join-Path $DataDir "history"
if (-not (Test-Path $DataDir)) { New-Item -ItemType Directory -Path $DataDir -Force | Out-Null }
if (-not (Test-Path $HistoryDir)) { New-Item -ItemType Directory -Path $HistoryDir -Force | Out-Null }

$Utf8NoBom = New-Object System.Text.UTF8Encoding $false

function Write-Log {
    param([string]$Msg)
    if (-not $Quiet) {
        $ts = (Get-Date).ToString("HH:mm:ss")
        Write-Host "[$ts] $Msg"
    }
}

function Invoke-Utf8Get {
    param([string]$Url, [int]$TimeoutSec = 25)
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
    param([string]$Url, [string]$JsonBody, [int]$TimeoutSec = 25)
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

function Parse-PtBrNumber {
    param([string]$Raw)
    if ([string]::IsNullOrWhiteSpace($Raw)) { return $null }
    $clean = $Raw.Trim().Replace('%', '').Replace(' ', '')
    if ($clean -eq '-' -or $clean -eq '' -or $clean -eq 'N/D') { return $null }
    $clean = $clean.Replace('.', '').Replace(',', '.')
    $val = 0.0
    if ([double]::TryParse($clean, [System.Globalization.NumberStyles]::Any, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$val)) {
        return $val
    }
    return $null
}

function Parse-BrDateToIso {
    param([string]$Raw)
    if ([string]::IsNullOrWhiteSpace($Raw)) { return $null }
    $clean = $Raw.Trim()
    if ($clean -match '^(\d{2})[/\.](\d{2})[/\.](\d{4})$') {
        return "$($Matches[3])-$($Matches[2])-$($Matches[1])"
    }
    return $null
}

function Normalize-Text {
    param([string]$Text)
    if ([string]::IsNullOrWhiteSpace($Text)) { return "" }
    $formD = $Text.Normalize([System.Text.NormalizationForm]::FormD)
    $sb = New-Object System.Text.StringBuilder
    foreach ($ch in $formD.ToCharArray()) {
        $cat = [System.Globalization.CharUnicodeInfo]::GetUnicodeCategory($ch)
        if ($cat -ne [System.Globalization.UnicodeCategory]::NonSpacingMark) {
            [void]$sb.Append($ch)
        }
    }
    $s = $sb.ToString().ToUpperInvariant()
    $s = [regex]::Replace($s, '[^A-Z0-9\s]', ' ')
    $s = [regex]::Replace($s, '\s+', ' ').Trim()
    return $s
}

function Expand-BbNameTokens {
    param([string]$Name)
    $n = Normalize-Text $Name
    $map = @{
        'RF' = 'RENDA FIXA'
        'MM' = 'MULTIMERCADO'
        'LP' = 'LONGO PRAZO'
        'CP' = 'CURTO PRAZO'
        'REF' = 'REFERENCIADO'
        'PVT' = 'PRIVATE'
        'EST' = 'ESTILO'
        'CRED' = 'CREDITO'
        'PRIV' = 'PRIVADO'
        'PRV' = 'PRIVADO'
        'GOV' = 'GOVERNO'
        'EMP' = 'EMPRESARIAL'
        'EMPR' = 'EMPRESARIAL'
        'SOV' = 'SOBERANO'
        'DIV' = 'DIVIDENDOS'
        'ALOC' = 'ALOCACAO'
        'INFL' = 'INFLACAO'
        'PRE' = 'PRE'
        'PREVID' = 'PREVIDENCIA'
        'DINAM' = 'DINAMICO'
        'MODER' = 'MODERADO'
        'CONSERV' = 'CONSERVADOR'
        'ARROJ' = 'ARROJADO'
        'AUTOM' = 'AUTOMATICO'
        'SET' = 'SETOR'
        'PUBL' = 'PUBLICO'
        'PUB' = 'PUBLICO'
        'EXT' = 'EXTERIOR'
        'INTERN' = 'INTERNACIONAL'
        'GLOB' = 'GLOBAL'
        'ESTR' = 'ESTRATEGIA'
        'ESTRAT' = 'ESTRATEGIA'
        'BALANC' = 'BALANCEADO'
        'CAMB' = 'CAMBIAL'
        'DOLAR' = 'DOLAR'
        'EURO' = 'EURO'
        'ACOES' = 'ACOES'
        'IBOV' = 'IBOVESPA'
        'SMLL' = 'SMALL'
        'SUST' = 'SUSTENTABILIDADE'
        'AGRO' = 'AGRONEGOCIO'
        'INFRA' = 'INFRAESTRUTURA'
        'TEC' = 'TECNOLOGIA'
        'MULT' = 'MULTIMERCADO'
        'MULTIG' = 'MULTIGESTOR'
        'AC' = 'ACOES'
        'A' = ''
    }
    $tokens = @()
    foreach ($t in ($n -split ' ')) {
        if ($t.Length -eq 0) { continue }
        if ($map.ContainsKey($t)) {
            $exp = $map[$t]
            if ($exp -ne '') {
                foreach ($et in ($exp -split ' ')) { $tokens += $et }
            }
        } else {
            $tokens += $t
        }
    }
    return ($tokens | Where-Object { $_ -notin @('DE','DA','DO','DOS','DAS','E','EM','COM','PARA','BB','FI','FIC','FIF','FM','RL','LP','CP') -and $_.Length -ge 2 } | Select-Object -Unique)
}

function Get-GrupoFromFamCode {
    param([int]$FamCode, [int]$TipoReg, [string]$FamName)
    if ($TipoReg -eq 7 -or $FamCode -eq 3240 -or $FamName -eq 'Ações') {
        return "Ações"
    }
    if ($FamCode -ge 1000 -and $FamCode -lt 2000) {
        return "Curto Prazo"
    }
    if ($FamCode -ge 2000 -and $FamCode -lt 3000) {
        return "Longo Prazo"
    }
    if ($FamCode -ge 3000) {
        return "Ações"
    }
    return "Longo Prazo"
}

function Get-TributacaoFromGrupo {
    param([string]$Grupo)
    switch ($Grupo) {
        "Curto Prazo" { return "Curto Prazo" }
        "Ações"       { return "Renda Variável" }
        default       { return "Longo Prazo" }
    }
}

# ==============================================================================
# 1. BUSCAR TODOS OS FUNDOS DO BANCO DO BRASIL (TODAS AS CATEGORIAS E SEGMENTOS)
# ==============================================================================
Write-Log "1/3 Buscando lista completa de fundos no portal oficial do Banco do Brasil..."

$segmentPairs = @(
    @{ tipo = 1; nivel = 500; label = "PF Estilo" },
    @{ tipo = 1; nivel = 400; label = "PF Private" },
    @{ tipo = 2; nivel = 500; label = "PJ" },
    @{ tipo = 2; nivel = 400; label = "PJ Private" },
    @{ tipo = 2; nivel = 3500; label = "PJ Corporate" },
    @{ tipo = 3; nivel = 400; label = "Setor Público" },
    @{ tipo = 3; nivel = 1000; label = "Governo" }
)

$fundsById = @{}
$metaPeriod = @{
    anoAtual = (Get-Date).Year.ToString()
    anoPrevio = ((Get-Date).Year - 1).ToString()
    mesAtual = ""
    mesAnterior = ""
}

$bbUrl = "https://api-web-portal.gfi.bb.com.br/v1/tabelaRentabilidade/rentabilidade"

foreach ($sp in $segmentPairs) {
    $seq = 0
    $curTipoReg = 1
    $curFamCode = 2019
    $curFamName = "Renda Fixa"
    $pageGuard = 0

    do {
        $pageGuard++
        if ($pageGuard -gt 30) { break }
        $body = "{`"codigoTipoSegmento`":$($sp.tipo),`"codigoNivelRelacionamento`":$($sp.nivel),`"numeroSequencial`":$seq}"
        $rawJson = Invoke-Utf8PostJson -Url $bbUrl -JsonBody $body -TimeoutSec 25
        $resp = $rawJson | ConvertFrom-Json

        if (-not [string]::IsNullOrWhiteSpace($resp.textoAnoAtual)) { $metaPeriod.anoAtual = $resp.textoAnoAtual.Trim() }
        if (-not [string]::IsNullOrWhiteSpace($resp.textoAnoPrevio)) { $metaPeriod.anoPrevio = $resp.textoAnoPrevio.Trim() }
        if (-not [string]::IsNullOrWhiteSpace($resp.textoMesAtual)) { $metaPeriod.mesAtual = $resp.textoMesAtual.Trim() }
        if (-not [string]::IsNullOrWhiteSpace($resp.textoMesAnterior)) { $metaPeriod.mesAnterior = $resp.textoMesAnterior.Trim() }

        foreach ($item in $resp.listaRentabilidadeFundo) {
            if ($item.codigoFundo -eq 0) {
                $curTipoReg = [int]$item.codigoTipoRegistro
                if ($item.codigoTipoFamiliaFundo -gt 0) {
                    $curFamCode = [int]$item.codigoTipoFamiliaFundo
                }
                if (-not [string]::IsNullOrWhiteSpace($item.textoTipoFamiliaFundo)) {
                    $curFamName = $item.textoTipoFamiliaFundo.Trim()
                }
                continue
            }

            $id = [int]$item.codigoFundo
            $segCode = [int]$item.codigoSegmentoFundo
            $segName = switch ($segCode) {
                1 { "PF" }
                2 { "PJ" }
                3 { "Governo" }
                default { "Geral" }
            }

            $grupo = Get-GrupoFromFamCode -FamCode $curFamCode -TipoReg $curTipoReg -FamName $curFamName

            if (-not $fundsById.ContainsKey($id)) {
                $fundsById[$id] = [ordered]@{
                    codigoFundo      = $id
                    nome             = $item.nomeFundo.Trim()
                    observacao       = if ($item.textoObservacaoFundo) { $item.textoObservacaoFundo.Trim() } else { "" }
                    grupoCarteira    = $grupo
                    tributacao       = Get-TributacaoFromGrupo -Grupo $grupo
                    codigoFamilia    = $curFamCode
                    classe           = $curFamName
                    segmentos        = @($segName)
                    rentDia          = Parse-PtBrNumber $item.textoRentabilidadeDia
                    rentMesAtual     = Parse-PtBrNumber $item.textoMesAtualRentabilidade
                    rentMesAnterior  = Parse-PtBrNumber $item.textoMesAnteriorRentabilidade
                    rentAno          = Parse-PtBrNumber $item.textoAnoAtualRentabilidade
                    rent12m          = Parse-PtBrNumber $item.textoAnoRentabilidade
                    rent24m          = Parse-PtBrNumber $item.textoDoisAnoRentabilidade
                    rent36m          = Parse-PtBrNumber $item.textoTresAnoRentabilidade
                    plMedio12m       = Parse-PtBrNumber $item.textoValorPatrimonioLiquido
                    taxaAdm          = Parse-PtBrNumber $item.textoTaxaAdministracao
                    cotaAtual        = Parse-PtBrNumber $item.textoValorCotaAtual
                    dataCota         = $item.dataCotaAtual.Trim()
                    dataCotaIso      = Parse-BrDateToIso $item.dataCotaAtual
                    dataInicio       = $item.dataInicioFundo.Trim()
                    dataInicioIso    = Parse-BrDateToIso $item.dataInicioFundo
                    cnpj             = $null
                    razaoSocialCvm   = $null
                    urlBbPagina      = "https://fundos.bb.com.br/fundo?gfi=$id"
                    urlBbHistorico   = "https://gfi-portal-web.apps.bb.com.br/fundo-investimento/historico-cota-fundo?tipo=$segCode&fundo=$id"
                }
            } else {
                $existing = $fundsById[$id]
                if ($existing.segmentos -notcontains $segName) {
                    $existing.segmentos += $segName
                }
                # Prefer PF/standard family label over Governo-specific label if fund appears in PF too
                if ($sp.tipo -eq 1 -and $existing.classe -eq 'Curto Prazo Governo' -and $curFamName -ne 'Curto Prazo Governo') {
                    $existing.classe = $curFamName
                    $existing.codigoFamilia = $curFamCode
                    $existing.grupoCarteira = $grupo
                    $existing.tributacao = Get-TributacaoFromGrupo -Grupo $grupo
                }
            }
        }

        $seq = [int]$resp.numeroProximoSequencial
    } while ($resp.indicadorContinuidade -eq 'S')
}

Write-Log "Encontrados $($fundsById.Count) fundos unicos do Banco do Brasil."

# ==============================================================================
# 2. MAPEAR CNPJs VIA CADASTRO ABERTO DA CVM (CACHE DE 7 DIAS)
# ==============================================================================
$cnpjMapPath = Join-Path $DataDir "cnpj-map.json"
$cnpjMap = @{}
$needCvmDownload = $ForceCvmMap -or (-not (Test-Path $cnpjMapPath))
if (-not $needCvmDownload) {
    $ageDays = ((Get-Date) - (Get-Item $cnpjMapPath).LastWriteTime).TotalDays
    if ($ageDays -gt 7) { $needCvmDownload = $true }
}

if (-not $needCvmDownload) {
    try {
        $loadedMap = [System.IO.File]::ReadAllText($cnpjMapPath, [System.Text.Encoding]::UTF8) | ConvertFrom-Json
        foreach ($prop in $loadedMap.PSObject.Properties) {
            $cnpjMap[$prop.Name] = $prop.Value
        }
        Write-Log "2/3 Mapa de CNPJs CVM carregado do cache ($($cnpjMap.Count) fundos mapeados)."
    } catch {
        $needCvmDownload = $true
    }
}

if ($needCvmDownload) {
    Write-Log "2/3 Baixando cadastro oficial CVM 175 (registro_fundo_classe.zip) para mapear CNPJs e metadados ANBIMA..."
    try {
        Add-Type -AssemblyName System.IO.Compression.FileSystem
        $zipTmp = Join-Path $DataDir "reg175_tmp.zip"
        $wc = New-Object System.Net.WebClient
        $wc.Headers.Add("User-Agent", "BBFundosComparador/1.0")
        $wc.DownloadFile("https://dados.cvm.gov.br/dados/FI/CAD/DADOS/registro_fundo_classe.zip", $zipTmp)

        $arch = [System.IO.Compression.ZipFile]::OpenRead($zipTmp)
        $enc1252 = [System.Text.Encoding]::GetEncoding(1252)

        # Step 2a: Collect all active BB Asset / Banco do Brasil / Brasilprev fund IDs from registro_fundo.csv
        $bbFundIds = @{}
        $entryFundo = $arch.GetEntry("registro_fundo.csv")
        $srF = New-Object System.IO.StreamReader($entryFundo.Open(), $enc1252)
        $hdrF = ($srF.ReadLine()) -split ';'
        $fIdIdx = [Array]::IndexOf($hdrF, 'ID_Registro_Fundo')
        $fCnpjIdx = [Array]::IndexOf($hdrF, 'CNPJ_Fundo')
        $fDenomIdx = [Array]::IndexOf($hdrF, 'Denominacao_Social')
        $fSitIdx = [Array]::IndexOf($hdrF, 'Situacao')
        $fCnpjAdmIdx = [Array]::IndexOf($hdrF, 'CNPJ_Administrador')
        $fAdmIdx = [Array]::IndexOf($hdrF, 'Administrador')
        $fGestIdx = [Array]::IndexOf($hdrF, 'Gestor')
        $fDtConstIdx = [Array]::IndexOf($hdrF, 'Data_Constituicao')

        while (-not $srF.EndOfStream) {
            $line = $srF.ReadLine()
            if ([string]::IsNullOrEmpty($line)) { continue }
            if ($line.IndexOf('30.822.936', [System.StringComparison]::OrdinalIgnoreCase) -lt 0 -and
                $line.IndexOf('BB GESTAO', [System.StringComparison]::OrdinalIgnoreCase) -lt 0 -and
                $line.IndexOf('BB ASSET', [System.StringComparison]::OrdinalIgnoreCase) -lt 0 -and
                $line.IndexOf('BRASILPREV', [System.StringComparison]::OrdinalIgnoreCase) -lt 0 -and
                $line.IndexOf(';BB ', [System.StringComparison]::OrdinalIgnoreCase) -lt 0) {
                continue
            }
            $p = $line -split ';'
            if ($p.Length -le $fGestIdx) { continue }
            if ($p[$fSitIdx] -notmatch 'Funcionamento Normal') { continue }
            $fid = $p[$fIdIdx]
            $bbFundIds[$fid] = [pscustomobject]@{
                cnpjFundo = ($p[$fCnpjIdx] -replace '\D', '')
                cnpjFundoFmt = $p[$fCnpjIdx]
                denomFundo = $p[$fDenomIdx]
                dtConstFundo = $p[$fDtConstIdx]
            }
        }
        $srF.Close()

        # Step 2b: Read matching classes from registro_classe.csv
        $cvmBbFunds = New-Object System.Collections.ArrayList
        $seenCnpj = @{}
        $entryClasse = $arch.GetEntry("registro_classe.csv")
        $srC = New-Object System.IO.StreamReader($entryClasse.Open(), $enc1252)
        $hdrC = ($srC.ReadLine()) -split ';'
        $cFidIdx = [Array]::IndexOf($hdrC, 'ID_Registro_Fundo')
        $cCnpjIdx = [Array]::IndexOf($hdrC, 'CNPJ_Classe')
        $cDtConstIdx = [Array]::IndexOf($hdrC, 'Data_Constituicao')
        $cDtIniIdx = [Array]::IndexOf($hdrC, 'Data_Inicio')
        $cDenomIdx = [Array]::IndexOf($hdrC, 'Denominacao_Social')
        $cSitIdx = [Array]::IndexOf($hdrC, 'Situacao')
        $cBenchIdx = [Array]::IndexOf($hdrC, 'Indicador_Desempenho')
        $cAnbimaIdx = [Array]::IndexOf($hdrC, 'Classificacao_Anbima')
        $cPubIdx = [Array]::IndexOf($hdrC, 'Publico_Alvo')
        $cPlIdx = [Array]::IndexOf($hdrC, 'Patrimonio_Liquido')

        while (-not $srC.EndOfStream) {
            $line = $srC.ReadLine()
            if ([string]::IsNullOrEmpty($line)) { continue }
            $p = $line -split ';'
            if ($p.Length -le $cPubIdx) { continue }
            $fid = $p[$cFidIdx]
            if (-not $bbFundIds.ContainsKey($fid)) { continue }
            if ($p[$cSitIdx] -notmatch 'Funcionamento Normal') { continue }

            $parent = $bbFundIds[$fid]
            $cnpjRaw = if (-not [string]::IsNullOrWhiteSpace($p[$cCnpjIdx])) { $p[$cCnpjIdx] } else { $parent.cnpjFundoFmt }
            $cnpjDigits = $cnpjRaw -replace '\D', ''
            if ($cnpjDigits.Length -ne 14 -or $seenCnpj.ContainsKey($cnpjDigits)) { continue }
            $seenCnpj[$cnpjDigits] = $true

            $denom = if (-not [string]::IsNullOrWhiteSpace($p[$cDenomIdx])) { $p[$cDenomIdx] } else { $parent.denomFundo }
            $dtIni = $p[$cDtIniIdx]
            $dtConst = if (-not [string]::IsNullOrWhiteSpace($p[$cDtConstIdx])) { $p[$cDtConstIdx] } else { $parent.dtConstFundo }
            $normDenom = Normalize-Text $denom
            $tokens = Expand-BbNameTokens $denom

            [void]$cvmBbFunds.Add([pscustomobject]@{
                cnpj       = $cnpjDigits
                cnpjFmt    = $cnpjRaw
                denom      = $denom
                normDenom  = $normDenom
                tokens     = $tokens
                dtIni      = $dtIni
                dtConst    = $dtConst
                anbima     = $p[$cAnbimaIdx]
                benchmark  = $p[$cBenchIdx]
                publico    = $p[$cPubIdx]
            })
        }
        $srC.Close()
        $arch.Dispose()
        Remove-Item $zipTmp -Force -ErrorAction SilentlyContinue

        Write-Log "CVM 175 filtrada: $($cvmBbFunds.Count) classes ativas ligadas ao BB/BB Asset."

        # Index CVM funds by Data_Inicio and Data_Constituicao for fast exact-date matching
        $byDate = @{}
        foreach ($cf in $cvmBbFunds) {
            foreach ($d in @($cf.dtIni, $cf.dtConst)) {
                if (-not [string]::IsNullOrWhiteSpace($d)) {
                    if (-not $byDate.ContainsKey($d)) { $byDate[$d] = New-Object System.Collections.ArrayList }
                    [void]$byDate[$d].Add($cf)
                }
            }
        }

        $matchedCount = 0
        foreach ($f in $fundsById.Values) {
            $bbTokens = Expand-BbNameTokens $f.nome
            $bbIso = $f.dataInicioIso
            $candidates = New-Object System.Collections.ArrayList

            if ($bbIso -and $byDate.ContainsKey($bbIso)) {
                foreach ($c in $byDate[$bbIso]) { [void]$candidates.Add($c) }
            }
            if ($candidates.Count -eq 0 -and $bbIso) {
                try {
                    $dt = [datetime]::ParseExact($bbIso, 'yyyy-MM-dd', $null)
                    for ($offset = -7; $offset -le 7; $offset++) {
                        if ($offset -eq 0) { continue }
                        $key = $dt.AddDays($offset).ToString('yyyy-MM-dd')
                        if ($byDate.ContainsKey($key)) {
                            foreach ($c in $byDate[$key]) { [void]$candidates.Add($c) }
                        }
                    }
                } catch {}
            }

            $best = $null
            $bestScore = -1.0

            foreach ($cand in $candidates) {
                $score = 0.0
                if ($cand.dtIni -eq $bbIso) { $score += 6.0 }
                elseif ($cand.dtConst -eq $bbIso) { $score += 3.5 }
                else { $score += 1.5 }

                $overlap = 0
                foreach ($bt in $bbTokens) {
                    if ($cand.tokens -contains $bt -or $cand.normDenom.Contains($bt)) {
                        $overlap++
                    }
                }
                if ($bbTokens.Count -gt 0) {
                    $score += ($overlap / [double]$bbTokens.Count) * 10.0
                }
                if ($cand.normDenom -match 'MASTER|ESPELHO|MSTR' -and $f.nome -notmatch 'Master|Espelho') {
                    $score -= 3.0
                }
                if ($cand.normDenom -match 'PRIVATE' -and $f.nome -match 'Pvt|Private') { $score += 1.5 }
                if ($cand.normDenom -match 'ESTILO' -and $f.nome -match 'Estilo') { $score += 1.5 }

                if ($score -gt $bestScore) {
                    $bestScore = $score
                    $best = $cand
                }
            }

            if ($null -eq $best -or $bestScore -lt 6.5) {
                foreach ($cand in $cvmBbFunds) {
                    if ($bbTokens.Count -lt 2) { continue }
                    $overlap = 0
                    foreach ($bt in $bbTokens) {
                        if ($cand.tokens -contains $bt -or $cand.normDenom.Contains($bt)) { $overlap++ }
                    }
                    $ratio = $overlap / [double]$bbTokens.Count
                    if ($ratio -ge 0.85) {
                        $sc = $ratio * 8.5
                        if ($cand.normDenom -match 'MASTER|ESPELHO' -and $f.nome -notmatch 'Master|Espelho') { $sc -= 2.5 }
                        if ($sc -gt $bestScore) {
                            $bestScore = $sc
                            $best = $cand
                        }
                    }
                }
            }

            if ($null -ne $best -and $bestScore -ge 6.5) {
                $cnpjMap["$($f.codigoFundo)"] = [ordered]@{
                    cnpj = $best.cnpj
                    cnpjFmt = $best.cnpjFmt
                    denom = $best.denom
                    anbima = $best.anbima
                    benchmark = $best.benchmark
                    publico = $best.publico
                    score = [Math]::Round($bestScore, 2)
                }
                $matchedCount++
            }
        }

        $mapJson = $cnpjMap | ConvertTo-Json -Depth 4
        [System.IO.File]::WriteAllText($cnpjMapPath, $mapJson, $Utf8NoBom)
        Write-Log "Mapeamento CVM 175 concluido: $matchedCount de $($fundsById.Count) fundos vinculados a CNPJ oficial."
    } catch {
        Write-Log "Aviso: Nao foi possivel atualizar cadastro CVM agora ($($_.Exception.Message)). Seguindo com dados oficiais BB."
    }
}

# Attach matched CNPJ metadata to each fund
foreach ($f in $fundsById.Values) {
    $k = "$($f.codigoFundo)"
    if ($cnpjMap.ContainsKey($k)) {
        $m = $cnpjMap[$k]
        $f.cnpj = $m.cnpj
        $f.cnpjFormatado = $m.cnpjFmt
        $f.razaoSocialCvm = $m.denom
        $f.classeAnbima = $m.anbima
        $f.benchmarkCvm = $m.benchmark
        $f.publicoAlvo = $m.publico
    } else {
        $f.cnpjFormatado = $null
        $f.classeAnbima = $null
        $f.benchmarkCvm = $null
        $f.publicoAlvo = $null
    }
}

# ==============================================================================
# 3. BUSCAR INDICES DE MERCADO (CDI, IPCA, POUPANCA, IBOVESPA, IMA-B, DOLAR)
#    Fonte principal: Mais Retorno | Fallback automatico: API SGS Banco Central
# ==============================================================================
Write-Log "3/3 Atualizando indices de mercado (CDI, IPCA, Poupanca, Ibovespa, IMA-B, Dolar)..."

$indexDefs = @(
    @{ id = "cdi";   slug = "cdi";   name = "CDI";      fullName = "Certificado de Depósito Interbancário"; color = "#00C853"; bcbCode = 12;  defaultVisible = $true },
    @{ id = "ipca";  slug = "ipca";  name = "IPCA";     fullName = "Índice de Preços ao Consumidor Amplo";  color = "#F59E0B"; bcbCode = 433; defaultVisible = $true },
    @{ id = "poup";  slug = "poup";  name = "Poupança"; fullName = "Caderneta de Poupança (Nova Regra)";    color = "#8B5CF6"; bcbCode = 195; defaultVisible = $true },
    @{ id = "ibov";  slug = "ibov";  name = "Ibovespa"; fullName = "Índice Bovespa (B3)";                   color = "#2563EB"; bcbCode = $null; defaultVisible = $true },
    @{ id = "ima-b"; slug = "ima-b"; name = "IMA-B";    fullName = "Índice de Mercado ANBIMA (NTN-B)";      color = "#EC4899"; bcbCode = $null; defaultVisible = $false },
    @{ id = "dolar"; slug = "dolar"; name = "Dólar";    fullName = "Dólar Comercial (PTAX / BRL)";          color = "#14B8A6"; bcbCode = 1;   defaultVisible = $false }
)

$minDateStr = (Get-Date).AddYears(-6).ToString("yyyy-MM-dd")
$todayIso = (Get-Date).ToString("yyyy-MM-dd")
$indicesOut = [ordered]@{}

function Compute-IndexSummary {
    param([array]$Quotes, [string]$CutoffIso)
    # Filter quotes up to today (IPCA on Mais Retorno includes projection up to next month)
    $valid = @($Quotes | Where-Object { $_.d -le $CutoffIso })
    if ($valid.Count -lt 2) { $valid = $Quotes }
    $last = $valid[$valid.Count - 1]
    $lastDt = [datetime]::ParseExact($last.d, 'yyyy-MM-dd', $null)
    $lastVal = [double]$last.c

    function Find-QuoteAtOrBefore {
        param([array]$Arr, [string]$TargetIso)
        $lo = 0; $hi = $Arr.Count - 1; $ans = -1
        while ($lo -le $hi) {
            $mid = [int](($lo + $hi) / 2)
            if ($Arr[$mid].d -le $TargetIso) { $ans = $mid; $lo = $mid + 1 }
            else { $hi = $mid - 1 }
        }
        if ($ans -ge 0) { return $Arr[$ans] }
        return $Arr[0]
    }

    function Calc-Ret {
        param([array]$Arr, [string]$TargetIso, [double]$Curr)
        $q = Find-QuoteAtOrBefore -Arr $Arr -TargetIso $TargetIso
        if ($null -eq $q -or [double]$q.c -eq 0) { return $null }
        return [Math]::Round((($Curr / [double]$q.c) - 1.0) * 100.0, 3)
    }

    $prevDay = if ($valid.Count -ge 2) { [Math]::Round((($lastVal / [double]$valid[$valid.Count - 2].c) - 1.0) * 100.0, 4) } else { 0.0 }
    $startOfMonth = (New-Object datetime($lastDt.Year, $lastDt.Month, 1)).AddDays(-1).ToString('yyyy-MM-dd')
    $startOfYear = (New-Object datetime($lastDt.Year, 1, 1)).AddDays(-1).ToString('yyyy-MM-dd')
    $m12 = $lastDt.AddMonths(-12).ToString('yyyy-MM-dd')
    $m24 = $lastDt.AddMonths(-24).ToString('yyyy-MM-dd')
    $m36 = $lastDt.AddMonths(-36).ToString('yyyy-MM-dd')
    $m60 = $lastDt.AddMonths(-60).ToString('yyyy-MM-dd')

    return [ordered]@{
        lastDate = $last.d
        lastValue = $lastVal
        retDia = $prevDay
        retMes = Calc-Ret -Arr $valid -TargetIso $startOfMonth -Curr $lastVal
        retAno = Calc-Ret -Arr $valid -TargetIso $startOfYear -Curr $lastVal
        ret12m = Calc-Ret -Arr $valid -TargetIso $m12 -Curr $lastVal
        ret24m = Calc-Ret -Arr $valid -TargetIso $m24 -Curr $lastVal
        ret36m = Calc-Ret -Arr $valid -TargetIso $m36 -Curr $lastVal
        ret60m = Calc-Ret -Arr $valid -TargetIso $m60 -Curr $lastVal
    }
}

foreach ($idx in $indexDefs) {
    $quotes = $null
    $source = "Mais Retorno"

    try {
        $mrUrl = "https://data.maisretorno.com/mr-data/v4/general/quotes/$($idx.slug):idx?adjusted=true"
        $raw = Invoke-Utf8Get -Url $mrUrl -TimeoutSec 20
        $parsed = $raw | ConvertFrom-Json
        if ($parsed.quotes -and $parsed.quotes.Count -gt 10) {
            $filtered = @($parsed.quotes | Where-Object { $_.d -ge $minDateStr -and $_.d -le $todayIso } | ForEach-Object {
                [ordered]@{ d = $_.d; c = [double]$_.c }
            })
            if ($filtered.Count -gt 10) {
                $quotes = $filtered
            }
        }
    } catch {
        Write-Log "Aviso: Mais Retorno indisponivel para $($idx.name) ($($_.Exception.Message)). Tentando fallback BCB..."
    }

    # Automatic fallback to Banco Central SGS API for CDI/IPCA/Poupanca/Dolar
    if ($null -eq $quotes -and $null -ne $idx.bcbCode) {
        try {
            $dIni = (Get-Date).AddYears(-6).ToString("dd/MM/yyyy")
            $dFim = (Get-Date).ToString("dd/MM/yyyy")
            $bcbUrl = "https://api.bcb.gov.br/dados/serie/bcdata.sgs.$($idx.bcbCode)/dados?formato=json&dataInicial=$dIni&dataFinal=$dFim"
            $rawBcb = Invoke-Utf8Get -Url $bcbUrl -TimeoutSec 20
            $bcbArr = $rawBcb | ConvertFrom-Json
            $acc = 100.0
            $list = New-Object System.Collections.ArrayList
            foreach ($row in $bcbArr) {
                $iso = Parse-BrDateToIso $row.data
                $v = [double]::Parse($row.valor, [System.Globalization.CultureInfo]::InvariantCulture)
                if ($idx.id -eq 'dolar') {
                    [void]$list.Add([ordered]@{ d = $iso; c = $v })
                } else {
                    $acc = $acc * (1.0 + ($v / 100.0))
                    [void]$list.Add([ordered]@{ d = $iso; c = [Math]::Round($acc, 6) })
                }
            }
            if ($list.Count -gt 10) {
                $quotes = $list.ToArray()
                $source = "Banco Central (SGS $($idx.bcbCode))"
            }
        } catch {
            Write-Log "Erro no fallback BCB para $($idx.name): $($_.Exception.Message)"
        }
    }

    if ($null -ne $quotes) {
        $summary = Compute-IndexSummary -Quotes $quotes -CutoffIso $todayIso
        $indicesOut[$idx.id] = [ordered]@{
            id             = $idx.id
            name           = $idx.name
            fullName       = $idx.fullName
            color          = $idx.color
            defaultVisible = $idx.defaultVisible
            source         = $source
            summary        = $summary
            quotes         = $quotes
        }
        Write-Log "  -> $($idx.name) ($source): $($quotes.Count) pontos | 12M: $($summary.ret12m)% | 24M: $($summary.ret24m)% | 36M: $($summary.ret36m)%"
    }
}

# ==============================================================================
# 4. ENRIQUECER FUNDOS COM % DO CDI E SALVAR JSONs NORMALIZADOS
# ==============================================================================
$cdi12 = if ($indicesOut.Contains("cdi")) { $indicesOut["cdi"].summary.ret12m } else { $null }
$cdi24 = if ($indicesOut.Contains("cdi")) { $indicesOut["cdi"].summary.ret24m } else { $null }
$cdi36 = if ($indicesOut.Contains("cdi")) { $indicesOut["cdi"].summary.ret36m } else { $null }
$ipca12 = if ($indicesOut.Contains("ipca")) { $indicesOut["ipca"].summary.ret12m } else { $null }

$fundsList = @($fundsById.Values | Sort-Object -Property @{Expression={ if ($null -ne $_.rent12m) { $_.rent12m } else { -9999 } }; Descending=$true})
foreach ($f in $fundsList) {
    $f.pctCdi12m = if ($null -ne $f.rent12m -and $null -ne $cdi12 -and $cdi12 -ne 0) { [Math]::Round(($f.rent12m / $cdi12) * 100.0, 2) } else { $null }
    $f.pctCdi24m = if ($null -ne $f.rent24m -and $null -ne $cdi24 -and $cdi24 -ne 0) { [Math]::Round(($f.rent24m / $cdi24) * 100.0, 2) } else { $null }
    $f.pctCdi36m = if ($null -ne $f.rent36m -and $null -ne $cdi36 -and $cdi36 -ne 0) { [Math]::Round(($f.rent36m / $cdi36) * 100.0, 2) } else { $null }
    $f.real12m = if ($null -ne $f.rent12m -and $null -ne $ipca12) {
        [Math]::Round((((1.0 + $f.rent12m / 100.0) / (1.0 + $ipca12 / 100.0)) - 1.0) * 100.0, 2)
    } else { $null }
}

# Build category summary metadata (use hashtable key scriptblocks for PowerShell 5.1 compatibility)
$classesList = @($fundsList | Group-Object -Property { $_['classe'] } | ForEach-Object {
    [ordered]@{ name = $_.Name; count = $_.Count }
} | Sort-Object -Property { $_['count'] } -Descending)

$gruposList = @($fundsList | Group-Object -Property { $_['grupoCarteira'] } | ForEach-Object {
    [ordered]@{ name = $_.Name; count = $_.Count }
} | Sort-Object -Property { $_['count'] } -Descending)

$nowIso = (Get-Date).ToString("yyyy-MM-ddTHH:mm:ssK")
$nowBr = (Get-Date).ToString("dd/MM/yyyy HH:mm")

$fundsPayload = [ordered]@{
    meta = [ordered]@{
        lastUpdatedIso = $nowIso
        lastUpdatedBr  = $nowBr
        lastUpdatedDay = $todayIso
        totalFunds     = $fundsList.Count
        mappedCnpjCount = @($fundsList | Where-Object { $null -ne $_.cnpj }).Count
        periodLabels   = $metaPeriod
        source         = "Portal Oficial Banco do Brasil (GFI)"
        sourceUrl      = "https://gfi-portal-web.apps.bb.com.br/fundo-investimento/rentabilidade-fundo"
        grupos         = $gruposList
        classes        = $classesList
    }
    funds = $fundsList
}

$indicesPayload = [ordered]@{
    meta = [ordered]@{
        lastUpdatedIso = $nowIso
        lastUpdatedBr  = $nowBr
        lastUpdatedDay = $todayIso
        source         = "Mais Retorno / Banco Central do Brasil"
    }
    indices = $indicesOut
}

$fundsPath = Join-Path $DataDir "funds.json"
$indicesPath = Join-Path $DataDir "indices.json"

[System.IO.File]::WriteAllText($fundsPath, ($fundsPayload | ConvertTo-Json -Depth 6 -Compress), $Utf8NoBom)
[System.IO.File]::WriteAllText($indicesPath, ($indicesPayload | ConvertTo-Json -Depth 6 -Compress), $Utf8NoBom)

Write-Log "Sincronizacao concluida com sucesso! $($fundsList.Count) fundos salvos em $fundsPath"
