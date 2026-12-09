param(
    [string]$RepositoryName = 'Gerador-de-relat-rio-de-vendas-em-Excel',
    [ValidateSet('public', 'private')]
    [string]$Visibility = 'private'
)

$ErrorActionPreference = 'Stop'
Set-Location -LiteralPath $PSScriptRoot

function Invoke-NativeCommand {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Program,
        [Parameter(Mandatory = $true)]
        [string[]]$Arguments
    )

    & $Program @Arguments
    if ($LASTEXITCODE -ne 0) {
        throw "O comando '$Program $($Arguments -join ' ')' falhou com código $LASTEXITCODE."
    }
}

function Commit-StagedFiles {
    param([Parameter(Mandatory = $true)][string]$Message)

    & git diff --cached --quiet
    if ($LASTEXITCODE -eq 1) {
        Invoke-NativeCommand -Program 'git' -Arguments @('commit', '-m', $Message)
    }
    elseif ($LASTEXITCODE -ne 0) {
        throw 'Não foi possível verificar os arquivos preparados para commit.'
    }
}

if (-not (Get-Command git -ErrorAction SilentlyContinue)) {
    throw 'Instale Git for Windows e abra um novo PowerShell antes de executar este script.'
}
if (-not (Get-Command gh -ErrorAction SilentlyContinue)) {
    throw 'Instale GitHub CLI (gh) e abra um novo PowerShell antes de executar este script.'
}

Invoke-NativeCommand -Program 'gh' -Arguments @('auth', 'status')
$userInfo = (& gh api user --jq '[.id, .login] | @tsv') -split "`t"
if ($LASTEXITCODE -ne 0 -or $userInfo.Count -lt 2) {
    throw 'Não foi possível obter a conta autenticada no GitHub. Execute gh auth login.'
}
$owner = $userInfo[1]
$repositoryFullName = if ($RepositoryName.Contains('/')) {
    $RepositoryName
}
else {
    "$owner/$RepositoryName"
}

$requiredFiles = @(
    'relatorio.py',
    'app.py',
    'README.md',
    'requirements.txt',
    '.gitignore',
    'projeto2.ipynb',
    'docs/prints/por_categoria.png',
    'docs/prints/por_mes.png',
    'docs/prints/por_regiao.png'
)
foreach ($file in $requiredFiles) {
    if (-not (Test-Path -LiteralPath $file)) {
        throw "Arquivo necessário não encontrado: $file"
    }
}

if (-not (Test-Path -LiteralPath '.git')) {
    Invoke-NativeCommand -Program 'git' -Arguments @('init', '--initial-branch=main')
}
Invoke-NativeCommand -Program 'git' -Arguments @('branch', '-M', 'main')

if (-not (git config --local user.name)) {
    Invoke-NativeCommand -Program 'git' -Arguments @('config', '--local', 'user.name', $owner)
}
if (-not (git config --local user.email)) {
    $noreply = "$($userInfo[0])+$owner@users.noreply.github.com"
    Invoke-NativeCommand -Program 'git' -Arguments @('config', '--local', 'user.email', $noreply)
}

Invoke-NativeCommand -Program 'git' -Arguments @('add', '--', 'relatorio.py')
Commit-StagedFiles -Message 'Add Python sales report generator'

Invoke-NativeCommand -Program 'git' -Arguments @('add', '--', 'app.py')
Commit-StagedFiles -Message 'Add interactive sales analysis dashboard'

Invoke-NativeCommand -Program 'git' -Arguments @('add', '--', 'README.md', 'requirements.txt', '.gitignore', 'publicar_github.ps1')
Commit-StagedFiles -Message 'Document setup and GitHub publishing'

Invoke-NativeCommand -Program 'git' -Arguments @('add', '--', 'projeto2.ipynb')
Commit-StagedFiles -Message 'Reuse report generator from notebook'

Invoke-NativeCommand -Program 'git' -Arguments @('add', '--', 'docs/prints')
Commit-StagedFiles -Message 'Add Excel chart previews'

& gh repo view $repositoryFullName --json name *> $null
$repositoryExists = $LASTEXITCODE -eq 0
if (-not $repositoryExists) {
    $visibilityFlag = "--$Visibility"
    Invoke-NativeCommand -Program 'gh' -Arguments @(
        'repo', 'create', $repositoryFullName, $visibilityFlag,
        '--description', 'Analisa vendas em Python com painel interativo e relatórios Excel.'
    )
}

$remoteUrl = "https://github.com/$repositoryFullName.git"
$remotes = @(git remote)
if ($LASTEXITCODE -ne 0) {
    throw 'Não foi possível listar os remotos Git configurados.'
}
if ($remotes -contains 'origin') {
    $existingUrl = (& git remote get-url origin).Trim()
    if ($LASTEXITCODE -ne 0 -or $existingUrl -ne $remoteUrl) {
        throw "O remoto origin já aponta para '$existingUrl'. Confira antes de publicar em '$remoteUrl'."
    }
}
else {
    Invoke-NativeCommand -Program 'git' -Arguments @('remote', 'add', 'origin', $remoteUrl)
}

Invoke-NativeCommand -Program 'git' -Arguments @('push', '-u', 'origin', 'main')
Write-Host "Publicado em https://github.com/$repositoryFullName"


