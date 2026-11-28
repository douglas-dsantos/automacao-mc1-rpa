# deploy_worker.ps1 - Publica o Servidor Central RPA no Cloudflare
# Uso (PowerShell):  .\deploy_worker.ps1   (ou clique duas vezes em PUBLICAR_WORKER_CLOUDFLARE.bat)

$ErrorActionPreference = "Continue"
Set-Location -Path $PSScriptRoot

function Passo($t) { Write-Host "`n=== $t ===" -ForegroundColor Cyan }

Passo "1/6 Verificando Wrangler"
if (-not (Test-Path (Join-Path $PSScriptRoot "node_modules\wrangler"))) {
    npm install --no-fund --no-audit
    if ($LASTEXITCODE -ne 0) { throw "npm install falhou" }
}

Passo "2/6 Login no Cloudflare (abre o navegador se necessario)"
$who = (npx wrangler whoami 2>&1 | Out-String)
if ($who -match "not authenticated|You are not") {
    Write-Host "Abrindo navegador para login na sua conta Cloudflare..." -ForegroundColor Yellow
    npx wrangler login
    if ($LASTEXITCODE -ne 0) { throw "Login cancelado" }
}
npx wrangler whoami

Passo "3/6 Vinculando KV INCIDENTES_KV"
$cfgPath = Join-Path $PSScriptRoot "wrangler.jsonc"
$cfg = Get-Content $cfgPath -Raw
if ($cfg -match "PREENCHER_KV_ID") {
    $lista = npx wrangler kv namespace list 2>$null | Out-String
    $kvId = $null
    try {
        $ini = $lista.IndexOf("["); $fim = $lista.LastIndexOf("]")
        if ($ini -ge 0 -and $fim -gt $ini) {
            $existente = ($lista.Substring($ini, $fim - $ini + 1) | ConvertFrom-Json) |
                Where-Object { $_.title -match "INCIDENTES_KV" } | Select-Object -First 1
            if ($existente) { $kvId = $existente.id; Write-Host "Usando KV existente: $($existente.title) ($kvId)" }
        }
    } catch { }
    if (-not $kvId) {
        $saida = npx wrangler kv namespace create INCIDENTES_KV 2>&1 | Out-String
        Write-Host $saida
        if ($saida -match '"?id"?\s*[:=]\s*"([0-9a-f]{32})"') { $kvId = $Matches[1] }
    }
    if (-not $kvId) { throw "Nao consegui obter o id do KV. Rode 'npx wrangler kv namespace list' e cole o id em wrangler.jsonc." }
    [IO.File]::WriteAllText($cfgPath, ($cfg -replace "PREENCHER_KV_ID", $kvId), (New-Object Text.UTF8Encoding $false))
    Write-Host "wrangler.jsonc atualizado com o KV $kvId" -ForegroundColor Green
} else {
    Write-Host "KV ja configurado em wrangler.jsonc."
}

Passo "4/6 Publicando o Worker (GLM-4.7-Flash + Fallback Gemini)"
npx wrangler deploy
if ($LASTEXITCODE -ne 0) { throw "Deploy falhou" }

Passo "5/6 Configurando Secrets no Cloudflare (GEMINI_API_KEY e RESEND_API_KEY)"
$rootDir = (Resolve-Path (Join-Path $PSScriptRoot "..\..")).Path
$cfgJsonPath = Join-Path $rootDir "config_automacao.json"
$gemKeyAtual = ""
$resKeyAtual = ""
if (Test-Path $cfgJsonPath) {
    try {
        $cObj = Get-Content $cfgJsonPath -Raw | ConvertFrom-Json
        $gemKeyAtual = [string]$cObj.gemini_api_key
        if ($cObj.email_notificacao) { $resKeyAtual = [string]$cObj.email_notificacao.resend_api_key }
    } catch { }
}

$inpGem = Read-Host "Cole uma nova GEMINI_API_KEY ou pressione ENTER para enviar a chave atual para o Worker"
$gemFinal = if ($inpGem.Trim()) { $inpGem.Trim() } else { $gemKeyAtual.Trim() }
if ($gemFinal) {
    $gemFinal | npx wrangler secret put GEMINI_API_KEY
}

$inpRes = Read-Host "Cole uma nova RESEND_API_KEY ou pressione ENTER para enviar a chave atual para o Worker"
$resFinal = if ($inpRes.Trim()) { $inpRes.Trim() } else { $resKeyAtual.Trim() }
if ($resFinal) {
    $resFinal | npx wrangler secret put RESEND_API_KEY
}

Passo "6/6 Teste ao vivo do Worker e limpeza de chaves locais"
$url = Read-Host "Informe a URL do seu Worker publicado (ex: https://seu-worker.workers.dev)"
$secret = $env:OTA_AUTH_SECRET
if (-not $secret) { $secret = Read-Host "Informe o OTA_AUTH_SECRET configurado no Worker" }
if (-not $url -or -not $secret) {
    Write-Host "URL ou OTA_AUTH_SECRET nao informados; pulando teste ao vivo." -ForegroundColor Yellow
    exit 0
}
$h = @{ "X-OTA-Secret" = $secret; "User-Agent" = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) Chrome/124.0.0.0" }
try {
    $st = Invoke-RestMethod -Uri "$($url.TrimEnd('/'))/api/status" -Headers $h -TimeoutSec 20
    $st | Format-List
    $body = @{ mensagem = "Qual modelo de IA voce e? Responda em uma frase."; historico = @() } | ConvertTo-Json
    $resp = Invoke-RestMethod -Uri "$($url.TrimEnd('/'))/api/chat" -Method Post -Headers $h -ContentType "application/json; charset=utf-8" -Body ([Text.Encoding]::UTF8.GetBytes($body)) -TimeoutSec 90
    Write-Host "Modelo ativo no Worker: $($resp.modelo_nome)" -ForegroundColor Green
    Write-Host "Resposta: $($resp.resposta)" -ForegroundColor Green

    # Como o Worker ja esta respondendo na nuvem, limpamos as chaves locais do config_automacao.json
    $caminhosCfg = @(
        $cfgJsonPath,
        (Join-Path $rootDir "dist\AutomacaoMC1_RPA\config_automacao.json")
    )
    foreach ($p in $caminhosCfg) {
        if (Test-Path $p) {
            try {
                $j = Get-Content $p -Raw | ConvertFrom-Json
                $j.gemini_api_key = ""
                if ($j.email_notificacao) { $j.email_notificacao.resend_api_key = "" }
                $j.provedor_ia = "servidor_central"
                [IO.File]::WriteAllText($p, ($j | ConvertTo-Json -Depth 6), (New-Object Text.UTF8Encoding $false))
                Write-Host "Chaves locais removidas de: $p" -ForegroundColor Cyan
            } catch { }
        }
    }
} catch {
    Write-Host "Teste falhou: $($_.Exception.Message)" -ForegroundColor Red
    Write-Host "Veja os logs com: npx wrangler tail"
}
