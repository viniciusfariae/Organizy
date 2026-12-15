<#
.SYNOPSIS
    Valida testes, recompila Organizy.exe, verifica ausência de dados pessoais e envia atualização limpa ao GitHub.
.EXAMPLE
    .\sync_github.ps1 -Message "Melhoria no painel de cartões"
    .\sync_github.ps1 -Message "Atualização" -SkipBuild
#>
param(
    [string]$Message = "Atualização do Organizy",
    [switch]$SkipTests,
    [switch]$SkipBuild,
    [switch]$NoPush,
    [string]$PersonalAppDir = ""
)

$ErrorActionPreference = "Stop"
$RepoRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
Set-Location $RepoRoot

$VenvPython = Join-Path $RepoRoot ".venv\Scripts\python.exe"
$PythonExe = if (Test-Path $VenvPython) { $VenvPython } else { "python" }

if (-not $SkipTests) {
    Write-Host "[1/5] Executando testes automatizados..." -ForegroundColor Cyan
    & $PythonExe -m pytest -v tests\test_system.py
    if ($LASTEXITCODE -ne 0) { throw "Os testes automatizados falharam. Abortando atualização." }
}

if (-not $SkipBuild) {
    Write-Host "[2/5] Recompilando Organizy.exe..." -ForegroundColor Cyan
    & $PythonExe build_exe.py
    if ($LASTEXITCODE -ne 0) { throw "Falha ao compilar Organizy.exe." }
}

# Opcionalmente sincroniza com a pasta pessoal instalada no Desktop (preservando Banco_de_Dados e config.json)
$TargetPersonal = $PersonalAppDir
if (-not $TargetPersonal -and $env:ORGANIZY_PERSONAL_DIR) {
    $TargetPersonal = $env:ORGANIZY_PERSONAL_DIR
}
if (-not $TargetPersonal) {
    $DesktopCandidate = Join-Path ([Environment]::GetFolderPath("Desktop")) "Organizy"
    if ((Test-Path $DesktopCandidate) -and ((Resolve-Path $DesktopCandidate).Path -ne (Resolve-Path $RepoRoot).Path)) {
        $TargetPersonal = $DesktopCandidate
    }
}
if ($TargetPersonal -and (Test-Path $TargetPersonal)) {
    Write-Host "[3/5] Atualizando instalação pessoal em '$TargetPersonal' (preservando seus dados)..." -ForegroundColor Cyan
    robocopy $RepoRoot $TargetPersonal /E /XD ".git" ".venv" "build" "dist" ".pytest_cache" "__pycache__" "Banco_de_Dados" "imagens" "_smoke_tmp" /XF "config.json" "Organizy.spec" /R:2 /W:1 | Out-Null
    if ($LASTEXITCODE -ge 8) { throw "Falha no robocopy para a instalação pessoal (código $LASTEXITCODE)." }
}

Write-Host "[4/5] Verificando segurança do repositório Git (zero dados pessoais)..." -ForegroundColor Cyan
if (-not (Get-Command git -ErrorAction SilentlyContinue)) {
    throw "Git não encontrado no PATH. Instale o Git para sincronizar com o GitHub."
}
if (-not (Test-Path (Join-Path $RepoRoot ".git"))) {
    throw "Repositório Git não inicializado nesta pasta."
}

git add -A
$staged = git diff --cached --name-only
if (-not $staged) {
    Write-Host "Nenhuma alteração pendente para commit." -ForegroundColor Yellow
    exit 0
}

# Trava de segurança anti-vazamento: impede qualquer arquivo financeiro/configuração pessoal de entrar no commit
$forbiddenPatterns = @(
    '(^|/)config\.json$',
    '(^|/)profile\.json$',
    '(^|/)Banco_de_Dados/',
    '\.xlsx$',
    '\.xls$',
    '\.log$',
    '\.spec$',
    '\.pyc$',
    '(^|/)\.env(\.|$)'
)
foreach ($file in $staged) {
    foreach ($pat in $forbiddenPatterns) {
        if ($file -match $pat) {
            git reset | Out-Null
            throw "BLOQUEADO POR SEGURANÇA: o arquivo sensível '$file' não pode ser enviado ao GitHub!"
        }
    }
}

git commit -m $Message
if ($LASTEXITCODE -ne 0) { throw "Falha ao criar commit Git." }

if (-not $NoPush) {
    $remotes = git remote
    if ($remotes -contains "origin") {
        Write-Host "[5/5] Enviando alterações para o GitHub (origin main)..." -ForegroundColor Cyan
        git push -u origin main
        if ($LASTEXITCODE -ne 0) { throw "Falha ao enviar (git push) para o GitHub." }
        Write-Host "Repositório GitHub atualizado com sucesso!" -ForegroundColor Green
    } else {
        Write-Host "Commit criado localmente! Configure o repositório remoto uma única vez com:" -ForegroundColor Yellow
        Write-Host "  git remote add origin https://github.com/<SEU_USUARIO>/Organizy.git" -ForegroundColor White
        Write-Host "  git push -u origin main" -ForegroundColor White
    }
}
