@echo off
setlocal EnableExtensions
rem =========================================================================
rem Z7_StdProposers - instalador ONLINE standalone do complemento do Word
rem (sem privilegios administrativos - tudo no perfil do usuario atual)
rem
rem Arquivo auto-suficiente: nao e preciso clonar nem extrair o repositorio.
rem Este script baixa do GitHub os arquivos necessarios (source/main/Mod_*.bas,
rem dist/word_ui.exportedUI e dist/assets/stamp.png), compila o complemento
rem Z7_StdProposers.dotm via automacao COM do Word e instala tudo no perfil do
rem usuario atual (pasta STARTUP do Word, barra de acesso rapido, imagem de
rem cabecalho), alem de limpar os modulos Z7 legados do Normal.dotm.
rem
rem Uso:
rem   Install-Z7StdProposers-Online.cmd                instala o complemento
rem   Install-Z7StdProposers-Online.cmd -CheckOnly     apenas verifica o ambiente
rem   Install-Z7StdProposers-Online.cmd -BuildOnly     apenas gera o .dotm
rem   Install-Z7StdProposers-Online.cmd -Uninstall     remove o complemento
rem
rem Opcoes adicionais: -CloseWord, -NoQat, -KeepNormalModules, -PurgeKey,
rem   -RestoreQat, -OutputPath <arquivo>, -Repo <owner/repo>, -Branch <nome>,
rem   -KeepDownload
rem
rem Em automacao, defina Z7_NOPAUSE=1 para nao aguardar tecla ao final.
rem =========================================================================

where powershell >nul 2>&1
if errorlevel 1 (
    echo [Z7] ERRO: Windows PowerShell nao encontrado. Instale o PowerShell 5.1 ou superior.
    exit /b 1
)

set "Z7_SELF=%~f0"
set "Z7_PS1=%TEMP%\Z7_StdProposers_online_%RANDOM%%RANDOM%.ps1"

powershell -NoProfile -ExecutionPolicy Bypass -Command "$c=[System.IO.File]::ReadAllText($env:Z7_SELF); $m='# __Z7_' + 'PAYLOAD_START__'; $i=$c.LastIndexOf($m); if($i -lt 0){ exit 1 }; [System.IO.File]::WriteAllText($env:Z7_PS1, $c.Substring($i + $m.Length))"
if errorlevel 1 (
    echo [Z7] ERRO: nao foi possivel extrair o instalador embutido deste arquivo.
    exit /b 1
)

powershell -NoProfile -ExecutionPolicy Bypass -File "%Z7_PS1%" %*
set "Z7_RC=%ERRORLEVEL%"

del /q "%Z7_PS1%" >nul 2>&1

if defined Z7_NOPAUSE exit /b %Z7_RC%
if not "%~1"=="" exit /b %Z7_RC%
echo.
echo [Z7] Instalador finalizado. Pressione qualquer tecla para fechar esta janela.
pause >nul
exit /b %Z7_RC%

# __Z7_PAYLOAD_START__
#requires -Version 5.1
<#
.SYNOPSIS
    Z7_StdProposers - instalador ONLINE standalone do complemento do Word.
    Instala o projeto como suplemento global do Word SEM privilegios
    administrativos, baixando os arquivos necessarios do GitHub.

.DESCRIPTION
    Complemento online de "scripts/Install-Z7StdProposers.ps1", pensado para
    maquinas que NAO possuem o repositorio: este script e auto-suficiente e
    baixa do GitHub (https://github.com/chrmsantos/Z7_StdProposers) os
    arquivos obrigatorios:

      - source/main/Mod_*.bas     (modulos VBA compilados no complemento)
      - dist/word_ui.exportedUI   (barra de acesso rapido)
      - dist/assets/stamp.png     (imagem de cabecalho)

    Em seguida compila Z7_StdProposers.dotm via automacao COM do Word e o
    instala na pasta STARTUP do usuario (%APPDATA%\Microsoft\Word\STARTUP).
    Tambem instala a barra de acesso rapido, copia a imagem de cabecalho para
    %LOCALAPPDATA%\Z7\Apps\Z7_StdProposers\assets e remove, com backup previo,
    os modulos Z7 legados do Normal.dotm.

    REQUISITO: "Confiar no acesso ao modelo de objeto do projeto VBA"
    (habilitado automaticamente por este script em HKCU, sem admin).
    REQUISITO: conexao com a internet durante a instalacao.

.PARAMETER Uninstall
    Remove o complemento Z7_StdProposers.dotm da pasta STARTUP do usuario.
    Use -PurgeKey para remover tambem a chave API protegida (DPAPI) e
    -RestoreQat para restaurar a barra de acesso rapido anterior.

.PARAMETER BuildOnly
    Apenas baixa os arquivos e compila o Z7_StdProposers.dotm (padrao: pasta
    atual ou o caminho de -OutputPath) sem instalar.

.PARAMETER CheckOnly
    Apenas verifica o ambiente (Word, PowerShell, acesso ao GitHub, pastas,
    AccessVBOM) e informa o que falta. Nao altera nada.

.PARAMETER CloseWord
    Com o Word aberto, encerra-o forcadamente sem pedir confirmacao
    interativa (para automacao). Sem esta opcao, o instalador exibe um aviso
    destacado para o usuario SALVAR todo o trabalho e pede confirmacao antes
    de fechar o Word (inclusive processos residuais em segundo plano).

.PARAMETER NoQat
    Nao instala a personalizacao da barra de acesso rapido.

.PARAMETER KeepNormalModules
    Nao remove os modulos Z7 (Mod_*) legados do Normal.dotm.

.PARAMETER PurgeKey
    Com -Uninstall: remove a chave API (blob DPAPI) do Registro do usuario.

.PARAMETER RestoreQat
    Com -Uninstall: restaura o backup mais recente de Word.officeUI.

.PARAMETER OutputPath
    Caminho de saida do .dotm com -BuildOnly.

.PARAMETER Repo
    Repositorio GitHub no formato owner/repo
    (padrao: chrmsantos/Z7_StdProposers).

.PARAMETER Branch
    Branch ou tag do repositorio (padrao: main).

.PARAMETER KeepDownload
    Mantem em %TEMP% os arquivos baixados do GitHub (diagnostico).

.EXAMPLE
    Install-Z7StdProposers-Online.cmd

.EXAMPLE
    Install-Z7StdProposers-Online.cmd -CheckOnly

.EXAMPLE
    Install-Z7StdProposers-Online.cmd -Uninstall
#>
[CmdletBinding()]
param(
    [switch]$Uninstall,
    [switch]$BuildOnly,
    [switch]$CheckOnly,
    [switch]$CloseWord,
    [switch]$NoQat,
    [switch]$KeepNormalModules,
    [switch]$PurgeKey,
    [switch]$RestoreQat,
    [string]$OutputPath,
    [string]$Repo = 'chrmsantos/Z7_StdProposers',
    [string]$Branch = 'main',
    [switch]$KeepDownload
)

Set-StrictMode -Version 1.0
$ErrorActionPreference = 'Stop'

# ---------------------------------------------------------------------------
# Caminhos e constantes
# ---------------------------------------------------------------------------
$Script:AddInFileName    = 'Z7_StdProposers.dotm'
$Script:ModuleNamePrefix = 'Mod_'
$Script:WdFormatDotm     = 15      # wdFormatXMLTemplateMacroEnabled
$Script:WdDoNotSave      = 0       # wdDoNotSaveChanges

$Script:RawBase = 'https://raw.githubusercontent.com/' + $Repo + '/' + $Branch + '/'

$Script:ModuleFiles = @(
    'Mod_01_Infrastructure.bas',
    'Mod_02_Engine.bas',
    'Mod_03_Pipeline.bas',
    'Mod_04_Main.bas',
    'Mod_05_Logging.bas',
    'Mod_06_WordMacro.bas',
    'Mod_07_Formatting.bas',
    'Mod_08_Ementa.bas',
    'Mod_09_SpecialParagraphs.bas',
    'Mod_10_Validation.bas',
    'Mod_11_RevisionText.bas',
    'Mod_12_AIStructure.bas',
    'Mod_13_EmentaCoherence.bas',
    'Mod_14_AIConfig.bas',
    'Mod_15_Installer.bas'
)

$Script:StartupDir = Join-Path $env:APPDATA 'Microsoft\Word\STARTUP'
$Script:DotmTarget = Join-Path $Script:StartupDir $Script:AddInFileName

$Script:RegOfficeRoot = 'HKCU:\Software\Microsoft\Office'
$Script:RegSettingsKey = 'HKCU:\Software\VB and VBA Program Settings\Z7_StdProposers'
$Script:QatTarget = Join-Path $env:LOCALAPPDATA 'Microsoft\Office\Word.officeUI'

# O VBA (Mod_02 GetHeaderImagePath) resolve:
#   Environ("USERPROFILE") & "\AppData\Local\Z7\Apps\Z7_StdProposers\assets\stamp.png"
$Script:StampAssetDir = $env:USERPROFILE + '\AppData\Local\Z7\Apps\Z7_StdProposers\assets'
$Script:StampAssetTarget = $Script:StampAssetDir + '\stamp.png'

$Script:OfficeVersions = @('16.0', '15.0', '14.0')

function Write-Step {
    param([string]$Message)
    Write-Host ('[Z7] ' + $Message) -ForegroundColor Cyan
}

function Write-Ok {
    param([string]$Message)
    Write-Host ('[Z7] OK: ' + $Message) -ForegroundColor Green
}

function Write-Warn {
    param([string]$Message)
    Write-Host ('[Z7] AVISO: ' + $Message) -ForegroundColor Yellow
}

function Write-Fail {
    param([string]$Message)
    Write-Host ('[Z7] ERRO: ' + $Message) -ForegroundColor Red
}

function Get-TimestampSuffix {
    return '.backup_' + (Get-Date -Format 'yyyyMMdd_HHmmss')
}

function Backup-File {
    param([string]$Path)
    if (-not (Test-Path -LiteralPath $Path)) { return $null }
    $backupPath = $Path + (Get-TimestampSuffix)
    Copy-Item -LiteralPath $Path -Destination $backupPath -Force
    Write-Ok ('backup criado: ' + $backupPath)
    return $backupPath
}

# Copia com repeticao: mesmo com o Word fechado, o Windows pode manter uma
# alca de escrita negada por um instante (busca/indexacao/antivirus).
function Copy-FileWithRetry {
    param(
        [Parameter(Mandatory = $true)][string]$Source,
        [Parameter(Mandatory = $true)][string]$Destination
    )

    $lastError = 'erro desconhecido'
    for ($attempt = 1; $attempt -le 5; $attempt++) {
        try {
            Copy-Item -LiteralPath $Source -Destination $Destination -Force
            return
        } catch {
            $lastError = $_.Exception.Message
            if ($attempt -lt 5) {
                Start-Sleep -Milliseconds 500
            }
        }
    }
    throw ('falha ao copiar ' + $Source + ' para ' + $Destination + ': ' + $lastError)
}

function Test-WordRunning {
    $proc = Get-Process -Name 'WINWORD' -ErrorAction SilentlyContinue
    return ($null -ne $proc)
}

# ---------------------------------------------------------------------------
# Fechamento do Word: a instalacao exige ausencia de processos WINWORD
# (inclusive residuais em segundo plano, que frequentemente sobram mesmo com
# o Word "fechado" e bloqueavam o instalador). Em vez de abortar, o usuario e
# instruido a SALVAR todo o trabalho e, apos confirmacao, o Word e encerrado
# forcadamente (Stop-Process -Force), eliminando tambem processos residuais.
# ---------------------------------------------------------------------------
function Stop-WordProcesses {
    $procs = @(Get-Process -Name 'WINWORD' -ErrorAction SilentlyContinue)
    if ($procs.Count -eq 0) { return $true }

    foreach ($proc in $procs) {
        try {
            Stop-Process -Id $proc.Id -Force -ErrorAction Stop
            Write-Ok ('processo WINWORD encerrado (PID ' + $proc.Id + ')')
        } catch {
            Write-Warn ('falha ao encerrar o processo WINWORD (PID ' + $proc.Id + '): ' + $_.Exception.Message)
        }
    }

    for ($i = 0; $i -lt 20; $i++) {
        $left = @(Get-Process -Name 'WINWORD' -ErrorAction SilentlyContinue)
        if ($left.Count -eq 0) { return $true }
        Start-Sleep -Milliseconds 500
    }

    $left = @(Get-Process -Name 'WINWORD' -ErrorAction SilentlyContinue)
    return ($left.Count -eq 0)
}

# Garante ausencia de WINWORD antes de gravar arquivos geridos pelo Word
# (Word.officeUI). Aguarda a saida natural e encerra apenas processos SEM
# janela (residuais em segundo plano); um Word com janela visivel e tratado
# como reaberto pelo usuario durante a instalacao e NUNCA e morto.
function Ensure-WordProcessesClosed {
    for ($i = 0; $i -lt 10; $i++) {
        $left = @(Get-Process -Name 'WINWORD' -ErrorAction SilentlyContinue)
        if ($left.Count -eq 0) { return $true }
        Start-Sleep -Milliseconds 500
    }

    $left = @(Get-Process -Name 'WINWORD' -ErrorAction SilentlyContinue)
    foreach ($proc in $left) {
        if ($proc.MainWindowHandle -ne 0) {
            continue
        }
        try {
            Stop-Process -Id $proc.Id -Force -ErrorAction Stop
            Write-Ok ('processo WINWORD residual encerrado (PID ' + $proc.Id + ')')
        } catch {
            Write-Warn ('falha ao encerrar o processo WINWORD residual (PID ' + $proc.Id + '): ' + $_.Exception.Message)
        }
    }

    Start-Sleep -Milliseconds 500
    $left = @(Get-Process -Name 'WINWORD' -ErrorAction SilentlyContinue)
    if ($left.Count -eq 0) { return $true }

    $visible = @($left | Where-Object { $_.MainWindowHandle -ne 0 })
    if ($visible.Count -gt 0) {
        Write-Warn 'o Word esta em execucao com janela visivel e nao sera fechado (risco de perda de dados).'
    }
    return $false
}

function Confirm-WordClose {
    if (-not (Test-WordRunning)) {
        return $true
    }

    $count = @(Get-Process -Name 'WINWORD' -ErrorAction SilentlyContinue).Count
    Write-Warn ('O Word esta aberto (' + $count + ' processo(s) WINWORD, inclusive possiveis residuais em segundo plano).')
    Write-Host ''
    Write-Host '[Z7] ===============================================================' -ForegroundColor Yellow
    Write-Host '[Z7]  SALVE TODO O SEU TRABALHO NO WORD ANTES DE PROSSEGUIR.' -ForegroundColor Yellow
    Write-Host '[Z7]  O instalador vai fechar o Word FORCADAMENTE em seguida.' -ForegroundColor Yellow
    Write-Host '[Z7]  Documentos nao salvos SERAO PERDIDOS.' -ForegroundColor Yellow
    Write-Host '[Z7] ===============================================================' -ForegroundColor Yellow
    Write-Host ''

    if (-not $CloseWord) {
        $answer = Read-Host 'Digite SIM para fechar o Word e continuar (ou N para cancelar)'
        $normalized = ''
        if ($null -ne $answer) { $normalized = $answer.Trim().ToUpper() }
        if ($normalized -notin @('S', 'SI', 'SIM', 'Y', 'YES')) {
            Write-Fail 'Instalacao cancelada pelo usuario. Nada foi alterado.'
            return $false
        }
    } else {
        Write-Step 'Confirmacao interativa ignorada (-CloseWord); fechando o Word forcadamente.'
    }

    if (Stop-WordProcesses) {
        Write-Ok 'Word fechado: todos os processos WINWORD foram encerrados.'
        return $true
    }

    Write-Fail 'Nao foi possivel encerrar todos os processos do Word. Feche o Word manualmente (inclusive no Gerenciador de Tarefas) e execute novamente.'
    return $false
}

# Obtem o Word via COM. Se ja ha uma sessao em execucao, reutiliza-a sem
# fecha-la (Owned=$false); caso contrario, cria uma propria e invisivel
# (Owned=$true). Somente o chamador dono (Owned=$true) pode fecha-la, via
# Close-WordApplication.
function Get-WordApplication {
    $existing = $null
    try {
        $existing = [Runtime.InteropServices.Marshal]::GetActiveObject('Word.Application')
    } catch {
        $existing = $null
    }

    if ($null -ne $existing) {
        Write-Step 'Reutilizando a sessao do Word ja aberta (nao sera fechada)'
        return @{ App = $existing; Owned = $false }
    }

    Write-Step 'Iniciando o Word (automacao COM)'
    $app = New-Object -ComObject Word.Application
    $app.Visible = $false
    $app.DisplayAlerts = 0
    return @{ App = $app; Owned = $true }
}

# Encerra a sessao do Word apenas se este script a criou (Owned=$true).
# Uma sessao reutilizada pertence ao usuario e nunca e fechada aqui.
function Close-WordApplication {
    param([hashtable]$WordInfo)
    if ($null -eq $WordInfo) { return }
    if (-not [bool]$WordInfo.Owned) { return }
    try { $WordInfo.App.NormalTemplate.Saved = $true } catch { }
    try { $WordInfo.App.Quit() } catch { }
}

function Test-WordInstalled {
    try {
        $t = [Type]::GetTypeFromProgID('Word.Application')
        return ($null -ne $t)
    } catch {
        return $false
    }
}

function Get-RegistryValue {
    param([string]$Path, [string]$Name)
    if (-not (Test-Path -LiteralPath $Path)) { return $null }
    $item = Get-ItemProperty -Path $Path -Name $Name -ErrorAction SilentlyContinue
    if ($null -eq $item) { return $null }
    return $item.$Name
}

# ---------------------------------------------------------------------------
# Rede: TLS 1.2 + download com repeticao (proxy do sistema, sem credenciais
# proprias). GitHub raw exige HTTPS.
# ---------------------------------------------------------------------------
function Initialize-NetworkSecurity {
    try {
        [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
    } catch {
        Write-Warn ('nao foi possivel forcar TLS 1.2: ' + $_.Exception.Message)
    }
}

function Invoke-Z7Download {
    param(
        [Parameter(Mandatory = $true)][string]$Url,
        [Parameter(Mandatory = $true)][string]$OutFile,
        [string]$Description = ''
    )

    if (-not $Description) { $Description = $Url }

    $lastError = 'erro desconhecido'
    for ($attempt = 1; $attempt -le 3; $attempt++) {
        $wc = $null
        try {
            $wc = New-Object System.Net.WebClient
            if ($null -ne $wc.Proxy) {
                $wc.Proxy.Credentials = [System.Net.CredentialCache]::DefaultCredentials
            }
            $wc.Headers.Add('User-Agent', 'Z7-StdProposers-Installer')
            $wc.DownloadFile($Url, $OutFile)
            if ((Test-Path -LiteralPath $OutFile) -and ((Get-Item -LiteralPath $OutFile).Length -gt 0)) {
                return
            }
            throw 'arquivo vazio apos o download'
        } catch {
            $lastError = $_.Exception.Message
            if ($null -ne $_.Exception.InnerException) {
                $lastError = $_.Exception.InnerException.Message
            }
            $webEx = $null
            if ($_.Exception -is [System.Net.WebException]) {
                $webEx = $_.Exception
            } elseif ($_.Exception.InnerException -is [System.Net.WebException]) {
                $webEx = $_.Exception.InnerException
            }
            $statusCode = 0
            if ($null -ne $webEx -and $null -ne $webEx.Response) {
                try { $statusCode = [int]$webEx.Response.StatusCode } catch { $statusCode = 0 }
            }
            if ($statusCode -eq 404) {
                throw ('arquivo nao encontrado no GitHub (' + $Description + '): ' + $Url)
            }
            if ($attempt -lt 3) {
                Start-Sleep -Seconds 2
            }
        } finally {
            if ($null -ne $wc) { $wc.Dispose() }
        }
    }
    throw ('falha ao baixar ' + $Description + ': ' + $lastError)
}

function Test-ValidBasFile {
    param([string]$Path)
    if (-not (Test-Path -LiteralPath $Path)) { return $false }
    if ((Get-Item -LiteralPath $Path).Length -eq 0) { return $false }
    $firstLine = Get-Content -LiteralPath $Path -TotalCount 1 -ErrorAction SilentlyContinue
    return ($firstLine -match '^Attribute VB_Name')
}

function Test-ValidQatFile {
    param([string]$Path)
    if (-not (Test-Path -LiteralPath $Path)) { return $false }
    $text = [System.IO.File]::ReadAllText($Path)
    return ($text -match 'customUI')
}

function Test-ValidPngFile {
    param([string]$Path)
    if (-not (Test-Path -LiteralPath $Path)) { return $false }
    $bytes = [System.IO.File]::ReadAllBytes($Path)
    if ($bytes.Length -lt 8) { return $false }
    return (($bytes[0] -eq 0x89) -and ($bytes[1] -eq 0x50) -and ($bytes[2] -eq 0x4E) -and ($bytes[3] -eq 0x47))
}

function New-DownloadStagingDir {
    $dir = Join-Path $env:TEMP ('z7dl_' + [Guid]::NewGuid().ToString('N').Substring(0, 8))
    New-Item -Path $dir -ItemType Directory -Force | Out-Null
    return $dir
}

# ---------------------------------------------------------------------------
# Download dos arquivos necessarios do GitHub para o layout do repositorio:
#   <dest>\source\main\Mod_*.bas
#   <dest>\dist\word_ui.exportedUI
#   <dest>\dist\assets\stamp.png
# Modulos sao obrigatorios; UI e imagem de cabecalho sao melhor esforco.
# ---------------------------------------------------------------------------
function Get-Z7Payload {
    param([Parameter(Mandatory = $true)][string]$Destination)

    Write-Step ('Baixando arquivos do GitHub (' + $Repo + ' @ ' + $Branch + ')')

    $sourceDir = Join-Path $Destination 'source\main'
    New-Item -Path $sourceDir -ItemType Directory -Force | Out-Null

    $missing = @()
    foreach ($name in $Script:ModuleFiles) {
        $out = Join-Path $sourceDir $name
        try {
            Invoke-Z7Download -Url ($Script:RawBase + 'source/main/' + $name) -OutFile $out -Description ('source/main/' + $name)
            if (-not (Test-ValidBasFile -Path $out)) {
                throw ('conteudo invalido em ' + $name + ' (esperado Attribute VB_Name)')
            }
            Write-Ok ('baixado: source/main/' + $name)
        } catch {
            $missing = $missing + $name
            Write-Warn $_.Exception.Message
        }
    }
    if ($missing.Count -gt 0) {
        throw ('arquivos obrigatorios nao encontrados no GitHub: ' + ($missing -join ', ') + '. Verifique a conexao e o repositorio/branch (-Repo/-Branch).')
    }

    $qatPath = $null
    $qatOut = Join-Path (Join-Path $Destination 'dist') 'word_ui.exportedUI'
    try {
        $qatDir = Split-Path -Parent $qatOut
        if (-not (Test-Path -LiteralPath $qatDir)) {
            New-Item -Path $qatDir -ItemType Directory -Force | Out-Null
        }
        Invoke-Z7Download -Url ($Script:RawBase + 'dist/word_ui.exportedUI') -OutFile $qatOut -Description 'dist/word_ui.exportedUI'
        if (-not (Test-ValidQatFile -Path $qatOut)) {
            throw 'dist/word_ui.exportedUI: conteudo invalido (esperado customUI)'
        }
        Write-Ok 'baixado: dist/word_ui.exportedUI'
        $qatPath = $qatOut
    } catch {
        Write-Warn $_.Exception.Message
    }

    $stampPath = $null
    foreach ($rel in @('dist/assets/stamp.png', 'assets/stamp.png')) {
        $outFile = Join-Path $Destination ($rel -replace '/', '\')
        try {
            $outDir = Split-Path -Parent $outFile
            if (-not (Test-Path -LiteralPath $outDir)) {
                New-Item -Path $outDir -ItemType Directory -Force | Out-Null
            }
            Invoke-Z7Download -Url ($Script:RawBase + $rel) -OutFile $outFile -Description $rel
            if (-not (Test-ValidPngFile -Path $outFile)) {
                throw ($rel + ': conteudo invalido (esperado PNG)')
            }
            Write-Ok ('baixado: ' + $rel)
            $stampPath = $outFile
            break
        } catch {
            Write-Warn $_.Exception.Message
        }
    }
    if ($null -eq $stampPath) {
        Write-Warn 'stamp.png nao disponivel; o carimbo de cabecalho nao sera instalado.'
    }

    return @{
        SourceDir = $sourceDir
        QatPath = $qatPath
        StampPath = $stampPath
    }
}

function Test-GitHubAccess {
    Initialize-NetworkSecurity
    $probeUrl = $Script:RawBase + 'VERSION'
    $wc = $null
    try {
        $wc = New-Object System.Net.WebClient
        if ($null -ne $wc.Proxy) {
            $wc.Proxy.Credentials = [System.Net.CredentialCache]::DefaultCredentials
        }
        $wc.Headers.Add('User-Agent', 'Z7-StdProposers-Installer')
        $text = $wc.DownloadString($probeUrl)
        $lines = @(($text.Trim()) -split "`r?`n")
        $ver = ''
        if ($lines.Count -gt 0) { $ver = $lines[0].Trim() }
        return @{ Ok = $true; Detail = ('GitHub acessivel; versao publicada no repositorio: ' + $ver) }
    } catch {
        return @{ Ok = $false; Detail = ('GitHub inacessivel: ' + $_.Exception.Message) }
    } finally {
        if ($null -ne $wc) { $wc.Dispose() }
    }
}

# ---------------------------------------------------------------------------
# AccessVBOM (HKCU, sem admin): permite VBComponents.Import via automacao.
# ---------------------------------------------------------------------------
function Enable-AccessVBOM {
    Write-Step 'Habilitando "Confiar no acesso ao modelo de objeto do projeto VBA" (HKCU)'

    foreach ($ver in $Script:OfficeVersions) {
        $verRoot = $Script:RegOfficeRoot + '\' + $ver
        # So cria chaves de versoes antigas se o Office correspondente ja
        # apareceu no perfil do usuario (evita poluir o HKCU).
        if (($ver -ne '16.0') -and -not (Test-Path -LiteralPath $verRoot)) {
            continue
        }
        $securityPath = $verRoot + '\Word\Security'
        New-Item -Path $securityPath -Force | Out-Null
        New-ItemProperty -Path $securityPath -Name 'AccessVBOM' -Value 1 -PropertyType DWord -Force | Out-Null
    }

    # Politica de grupo pode sobrescrever o HKCU do usuario: apenas avisa.
    foreach ($ver in $Script:OfficeVersions) {
        $policyPath = 'HKCU:\Software\Policies\Microsoft\Office\' + $ver + '\Word\Security'
        $policyValue = Get-RegistryValue -Path $policyPath -Name 'AccessVBOM'
        if ($policyValue -eq 0) {
            Write-Warn ('Politica de grupo define AccessVBOM=0 em ' + $policyPath + '; a automacao pode falhar.')
        }
    }
    Write-Ok 'AccessVBOM habilitado para os perfis do Word'
}

function Get-AccessVBOMState {
    foreach ($ver in $Script:OfficeVersions) {
        $securityPath = $Script:RegOfficeRoot + '\' + $ver + '\Word\Security'
        $value = Get-RegistryValue -Path $securityPath -Name 'AccessVBOM'
        if ($value -eq 1) { return ($ver + ': AccessVBOM=1') }
    }
    return 'AccessVBOM nao habilitado'
}

# ---------------------------------------------------------------------------
# Conversao dos .bas para CP1252 (mesmo criterio do Mod_15_Installer):
# le UTF-8 estrito; em falha, rele como Latin-1; grava CP1252 temporario.
# ---------------------------------------------------------------------------
function ConvertTo-Cp1252Temp {
    param([string]$SourcePath)

    $bytes = [System.IO.File]::ReadAllBytes($SourcePath)

    $text = $null
    try {
        $utf8Strict = New-Object System.Text.UTF8Encoding($false, $true)
        $text = $utf8Strict.GetString($bytes)
    } catch {
        $latin1 = [System.Text.Encoding]::GetEncoding(28591)
        $text = $latin1.GetString($bytes)
    }

    $tempPath = Join-Path $env:TEMP ('z7imp_' + [Guid]::NewGuid().ToString('N').Substring(0, 10) + '.bas')
    $cp1252 = [System.Text.Encoding]::GetEncoding(1252)
    [System.IO.File]::WriteAllText($tempPath, $text, $cp1252)
    return $tempPath
}

# ---------------------------------------------------------------------------
# Complemento (dotm) via automacao do Word (COM), sem executaveis externos.
# Recebe -WordInfo para reutilizar a sessao da instalacao (uma unica
# instancia por execucao); sem -WordInfo, cria e encerra a propria.
# ---------------------------------------------------------------------------
function New-Z7AddIn {
    param(
        [Parameter(Mandatory = $true)][string]$OutputDotm,
        [Parameter(Mandatory = $true)][string]$SourceDir,
        [hashtable]$WordInfo
    )

    $modules = @(Get-ChildItem -Path $SourceDir -Filter ($Script:ModuleNamePrefix + '*.bas') -File -ErrorAction SilentlyContinue | Sort-Object Name)
    if ($modules.Count -eq 0) {
        throw ('Nenhum ' + $Script:ModuleNamePrefix + '*.bas encontrado em ' + $SourceDir)
    }

    $outputDir = Split-Path -Parent $OutputDotm
    if (-not (Test-Path -LiteralPath $outputDir)) {
        New-Item -Path $outputDir -ItemType Directory -Force | Out-Null
    }
    if (Test-Path -LiteralPath $OutputDotm) {
        Remove-Item -LiteralPath $OutputDotm -Force
    }

    $ownedInfo = $null
    $word = $null
    $doc = $null
    $imported = 0

    try {
        if ($null -ne $WordInfo) {
            $word = $WordInfo.App
        } else {
            $ownedInfo = Get-WordApplication
            $word = $ownedInfo.App
        }

        Write-Step ('Compilando complemento: ' + $OutputDotm)
        $doc = $word.Documents.Add()
        $doc.SaveAs2($OutputDotm, $Script:WdFormatDotm)

        foreach ($bas in $modules) {
            $temp = $null
            try {
                $temp = ConvertTo-Cp1252Temp -SourcePath $bas.FullName
                $doc.VBProject.VBComponents.Import($temp) | Out-Null
                $imported = $imported + 1
                Write-Ok ('importado: ' + $bas.Name)
            } finally {
                if ($temp -and (Test-Path -LiteralPath $temp)) {
                    Remove-Item -LiteralPath $temp -Force -ErrorAction SilentlyContinue
                }
            }
        }

        $doc.Save()
        $doc.Close($Script:WdDoNotSave)
        $doc = $null

        Write-Ok ('complemento compilado com ' + $imported + ' modulo(s)')
        return $imported
    } catch {
        $message = $_.Exception.Message
        if ($message -match '(?i)VBProject|programmatic|modelo de objeto') {
            throw ('Sem acesso ao projeto VBA. Habilite "Confiar no acesso ao modelo de objeto do projeto VBA" e rode novamente. Detalhe: ' + $message)
        }
        throw
    } finally {
        if ($null -ne $doc) {
            try { $doc.Close($Script:WdDoNotSave) } catch { }
        }
        Close-WordApplication $ownedInfo
    }
}

# Localiza o projeto VBA do Normal.dotm. O FileName reportado pelo Word para
# esse projeto NAO confere com NormalTemplate.FullName (observado na pratica:
# caminho incompleto, sem extensao, a partir do diretorio corrente do processo
# - ex.: C:\WINDOWS\system32\Normal), entao o match nao pode depender dele.
# Estrategia: (1) NormalTemplate.VBProject; (2) colecao VBE por FileName
# completo, pela folha do caminho (sem extensao) ou pelo nome do projeto
# ("Normal"). Um documento temporario inicializa o VBE de sessoes
# recem-criadas, que devolvem colecoes vazias.
function Get-NormalVbProject {
    param([Parameter(Mandatory = $true)]$App)

    $initDoc = $null
    $needsInit = $true
    try {
        if ($App.VBE.VBProjects.Count -gt 0) { $needsInit = $false }
    } catch {
        $needsInit = $true
    }
    if ($needsInit) {
        try { $initDoc = $App.Documents.Add() } catch { $initDoc = $null }
    }

    try {
        $normalPath = $App.NormalTemplate.FullName
        $normalBase = [System.IO.Path]::GetFileNameWithoutExtension($normalPath)

        try {
            $proj = $App.NormalTemplate.VBProject
            if ($null -ne $proj -and $proj.Name -ieq 'Normal') {
                return $proj
            }
        } catch { }

        $count = 0
        try {
            $count = $App.VBE.VBProjects.Count
        } catch {
            return $null
        }

        for ($i = 1; $i -le $count; $i++) {
            $proj = $null
            try { $proj = $App.VBE.VBProjects.Item($i) } catch { continue }
            if ($null -eq $proj) { continue }

            $file = ''
            try { $file = ([string]$proj.FileName).Trim() } catch { $file = '' }
            if ($file -and ($file.TrimEnd('.') -ieq $normalPath.TrimEnd('.'))) { return $proj }

            $base = ''
            if ($file) {
                try { $base = [System.IO.Path]::GetFileNameWithoutExtension($file) } catch { $base = '' }
            }
            if ($base -and ($base -ieq $normalBase)) { return $proj }

            if ($proj.Name -ieq 'Normal') { return $proj }
        }

        return $null
    } finally {
        if ($null -ne $initDoc) {
            try { $initDoc.Close(0) } catch { }
        }
    }
}

# ---------------------------------------------------------------------------
# Limpeza da instalacao legada: modulos Mod_* dentro do Normal.dotm.
# Reutiliza a sessao do Word recebida (-WordInfo): nunca cria nem fecha
# sessoes. Falha de backup apenas avisa e a limpeza segue (mesmo criterio
# tolerante do Mod_15_Installer).
# ---------------------------------------------------------------------------
function Remove-NormalZ7Modules {
    param([Parameter(Mandatory = $true)][hashtable]$WordInfo)

    Write-Step 'Removendo modulos Z7 legados do Normal.dotm (com backup previo)'

    $app = $WordInfo.App
    $normalPath = $app.NormalTemplate.FullName

    try {
        Backup-File -Path $normalPath | Out-Null
    } catch {
        Write-Warn ('nao foi possivel criar o backup do Normal.dotm (' + $_.Exception.Message + '); seguindo sem backup')
    }

    $vbProj = $null
    try {
        $vbProj = Get-NormalVbProject -App $app
    } catch {
        $vbProj = $null
    }

    if ($null -eq $vbProj) {
        Write-Warn 'Projeto VBA do Normal.dotm nao localizado; pulando limpeza dos modulos legados (verifique AccessVBOM e a politica de seguranca do Word).'
        return 0
    }

    $removed = 0
    for ($i = $vbProj.VBComponents.Count; $i -ge 1; $i--) {
        $comp = $vbProj.VBComponents.Item($i)
        if ($comp.Name -like ($Script:ModuleNamePrefix + '*')) {
            $vbProj.VBComponents.Remove($comp)
            $removed = $removed + 1
        }
    }

    $app.NormalTemplate.Save()
    Write-Ok ('modulos legados removidos do Normal.dotm: ' + $removed)
    return $removed
}

function Install-QatCustomization {
    param([string]$QatSource)

    if ($NoQat) {
        Write-Step 'Instalacao da barra de acesso rapido ignorada (-NoQat)'
        return
    }
    if (-not $QatSource -or -not (Test-Path -LiteralPath $QatSource)) {
        Write-Warn 'arquivo de UI nao disponivel; barra de acesso rapido nao instalada.'
        return
    }

    Write-Step 'Instalando barra de acesso rapido (Word.officeUI)'
    $qatDir = Split-Path -Parent $Script:QatTarget
    if (-not (Test-Path -LiteralPath $qatDir)) {
        New-Item -Path $qatDir -ItemType Directory -Force | Out-Null
    }
    if (Test-Path -LiteralPath $Script:QatTarget) {
        Backup-File -Path $Script:QatTarget | Out-Null
    }

    # O Word mantem o Word.officeUI no formato interno, SEM o wrapper de
    # exportacao <mso:cmd .../> (verificado em arquivos reais do Word): grava
    # ja normalizado para o arquivo nao ser descartado. Round-trip em Latin-1
    # preserva os bytes originais (o conteudo pode conter acentos UTF-8).
    $latin = [System.Text.Encoding]::GetEncoding(28591)
    $text = $latin.GetString([System.IO.File]::ReadAllBytes($QatSource))
    $text = $text -replace '^<mso:cmd[^>]*/>\s*', ''
    [System.IO.File]::WriteAllBytes($Script:QatTarget, $latin.GetBytes($text))

    # Verificacao de leitura: detecta descarte imediato do arquivo gravado.
    $check = $latin.GetString([System.IO.File]::ReadAllBytes($Script:QatTarget))
    if ($check -ne $text) {
        Write-Warn 'o arquivo gravado difere do conteudo de origem; o Word pode estar regravando o Word.officeUI.'
    }
    Write-Ok 'barra de acesso rapido instalada (ativa na proxima abertura do Word)'
}

function Restore-QatCustomization {
    $qatDir = Split-Path -Parent $Script:QatTarget
    $backups = @(Get-ChildItem -Path $qatDir -Filter 'Word.officeUI.backup_*' -File -ErrorAction SilentlyContinue | Sort-Object Name -Descending)
    if ($backups.Count -eq 0) {
        Write-Warn 'nenhum backup de Word.officeUI encontrado para restaurar.'
        return
    }
    Copy-Item -LiteralPath $backups[0].FullName -Destination $Script:QatTarget -Force
    Write-Ok ('barra de acesso rapido restaurada a partir de ' + $backups[0].Name)
}

# ---------------------------------------------------------------------------
# Imagem de cabecalho (stamp.png) exigida pelo VBA em
# %USERPROFILE%\AppData\Local\Z7\Apps\Z7_StdProposers\assets\stamp.png
# ---------------------------------------------------------------------------
function Install-StampAsset {
    param([string]$StampSource)

    if (-not $StampSource -or -not (Test-Path -LiteralPath $StampSource)) {
        Write-Warn 'stamp.png nao disponivel; o carimbo de cabecalho nao sera instalado.'
        return
    }

    Write-Step 'Instalando imagem de cabecalho (stamp.png)'
    if (-not (Test-Path -LiteralPath $Script:StampAssetDir)) {
        New-Item -Path $Script:StampAssetDir -ItemType Directory -Force | Out-Null
    }
    if (Test-Path -LiteralPath $Script:StampAssetTarget) {
        Backup-File -Path $Script:StampAssetTarget | Out-Null
    }
    Copy-Item -LiteralPath $StampSource -Destination $Script:StampAssetTarget -Force
    Write-Ok ('imagem de cabecalho instalada em ' + $Script:StampAssetTarget)
}

# ---------------------------------------------------------------------------
# Verificacao de ambiente (somente leitura)
# ---------------------------------------------------------------------------
function Invoke-CheckOnly {
    Write-Host ''
    Write-Host '=== Z7_StdProposers - verificacao do ambiente (instalador online) ===' -ForegroundColor Cyan

    $psOk = ($PSVersionTable.PSVersion.Major -gt 5) -or
            (($PSVersionTable.PSVersion.Major -eq 5) -and ($PSVersionTable.PSVersion.Minor -ge 1))
    if ($psOk) {
        Write-Ok ('PowerShell ' + $PSVersionTable.PSVersion)
    } else {
        Write-Fail 'PowerShell 5.1 ou superior e necessario.'
    }

    if (Test-WordInstalled) {
        Write-Ok 'Microsoft Word instalado (COM disponivel)'
    } else {
        Write-Fail 'Microsoft Word nao encontrado. Instale o Word antes de prosseguir.'
    }

    Write-Step ('repositorio de origem: ' + $Repo + ' @ ' + $Branch)

    $gh = Test-GitHubAccess
    if ($gh.Ok) {
        Write-Ok $gh.Detail
    } else {
        Write-Fail $gh.Detail
    }

    Write-Step ($Script:ModuleFiles.Count.ToString() + ' modulo(s) serao baixados de source/main durante a instalacao')

    if (-not (Test-Path -LiteralPath $Script:StartupDir)) {
        Write-Warn ('pasta STARTUP ainda nao existe (sera criada na instalacao): ' + $Script:StartupDir)
    } else {
        Write-Ok ('pasta STARTUP do Word: ' + $Script:StartupDir)
    }

    if (Test-Path -LiteralPath $Script:DotmTarget) {
        Write-Ok ('complemento ja instalado: ' + $Script:DotmTarget)
    } else {
        Write-Step ('complemento ainda nao instalado (alvo: ' + $Script:DotmTarget + ')')
    }

    if (Test-Path -LiteralPath $Script:QatTarget) {
        Write-Ok ('barra de acesso rapido presente: ' + $Script:QatTarget)
    } else {
        Write-Step ('barra de acesso rapido ainda nao instalada (alvo: ' + $Script:QatTarget + ')')
    }

    if (Test-Path -LiteralPath $Script:StampAssetTarget) {
        Write-Ok ('imagem de cabecalho presente: ' + $Script:StampAssetTarget)
    } else {
        Write-Step ('imagem de cabecalho ainda nao instalada (alvo: ' + $Script:StampAssetTarget + ')')
    }

    Write-Step ('estado atual: ' + (Get-AccessVBOMState))

    if (Test-WordRunning) {
        Write-Warn 'O Word esta aberto. Na instalacao/remocao voce sera orientado a salvar todo o trabalho e o Word sera fechado forcadamente (inclusive processos em segundo plano).'
    }

    Write-Host ''
    if ($psOk -and (Test-WordInstalled) -and $gh.Ok) {
        Write-Ok 'Ambiente pronto para a instalacao.'
        return 0
    }
    return 1
}

# ---------------------------------------------------------------------------
# Instalacao
# ---------------------------------------------------------------------------
function Invoke-Install {
    Write-Host ''
    Write-Host '=== Z7_StdProposers - instalacao online do complemento do Word ===' -ForegroundColor Cyan

    if (-not (Confirm-WordClose)) {
        return 2
    }
    if (-not (Test-WordInstalled)) {
        Write-Fail 'Microsoft Word nao encontrado nesta maquina.'
        return 1
    }

    Initialize-NetworkSecurity
    Enable-AccessVBOM

    if (-not (Test-Path -LiteralPath $Script:StartupDir)) {
        New-Item -Path $Script:StartupDir -ItemType Directory -Force | Out-Null
        Write-Ok ('pasta STARTUP criada: ' + $Script:StartupDir)
    }

    $downloadDir = New-DownloadStagingDir
    $staging = Join-Path $env:TEMP ('z7addin_' + [Guid]::NewGuid().ToString('N').Substring(0, 8))
    New-Item -Path $staging -ItemType Directory -Force | Out-Null
    $stagedDotm = Join-Path $staging $Script:AddInFileName

    try {
        # Fase critica 1: download dos modulos. Falha aqui NAO altera nada.
        $payload = $null
        try {
            $payload = Get-Z7Payload -Destination $downloadDir
        } catch {
            Write-Fail ('os arquivos NAO foram baixados e nada foi instalado. Detalhe: ' + $_.Exception.Message)
            return 1
        }

        # Uma unica sessao do Word para build e limpeza; encerra apenas se for
        # propria (Owned). Uma sessao aberta pelo usuario durante a execucao e
        # reutilizada e nunca e fechada.
        $wordInfo = $null
        try {
            $wordInfo = Get-WordApplication

            # Fase critica 1: compilacao em staging. Falha aqui NAO altera nada.
            try {
                $imported = New-Z7AddIn -OutputDotm $stagedDotm -SourceDir $payload.SourceDir -WordInfo $wordInfo
            } catch {
                Write-Fail ('o complemento NAO foi compilado. Detalhe: ' + $_.Exception.Message)
                return 1
            }

            # Fase de melhor esforco: falha aqui NAO desfaz a compilacao e e
            # reportada como aviso, com o estado real.
            if ($KeepNormalModules) {
                Write-Step 'Limpeza do Normal.dotm ignorada (-KeepNormalModules)'
            } else {
                try {
                    Remove-NormalZ7Modules -WordInfo $wordInfo | Out-Null
                } catch {
                    Write-Warn ('falha na limpeza do Normal.dotm: ' + $_.Exception.Message + '. O complemento ja esta instalado; remova os modulos antigos manualmente (Alt+F11) se necessario.')
                }
            }
        } finally {
            Close-WordApplication $wordInfo
        }

        # Fase critica 2: publicacao em STARTUP. O alvo fica com escrita
        # negada enquanto qualquer sessao do Word o mantem carregado como
        # complemento global (inclusive a propria sessao de build); publica
        # apenas com o Word totalmente fechado. Falha aqui NAO deixa a
        # instalacao pela metade (nada publicado).
        if (-not (Ensure-WordProcessesClosed)) {
            Write-Fail ('o complemento NAO foi instalado: ' + $Script:DotmTarget + ' continua em uso (o Word esta aberto). Feche o Word e execute novamente.')
            return 1
        }

        try {
            if (Test-Path -LiteralPath $Script:DotmTarget) {
                try {
                    Backup-File -Path $Script:DotmTarget | Out-Null
                } catch {
                    Write-Warn ('backup do complemento anterior falhou: ' + $_.Exception.Message)
                }
            }
            Copy-FileWithRetry -Source $stagedDotm -Destination $Script:DotmTarget
            Write-Ok ('complemento instalado em ' + $Script:DotmTarget + ' (' + $imported + ' modulo(s))')
        } catch {
            Write-Fail ('o complemento NAO foi instalado. Detalhe: ' + $_.Exception.Message)
            return 1
        }

        # A barra de acesso rapido so pode ser gravada com o Word totalmente
        # fechado: o Word regrava o Word.officeUI na saida com o estado em
        # memoria e descartaria a personalizacao recem-instalada.
        if (Ensure-WordProcessesClosed) {
            try {
                Install-QatCustomization -QatSource $payload.QatPath
            } catch {
                Write-Warn ('falha ao instalar a barra de acesso rapido: ' + $_.Exception.Message + '. O complemento ja esta instalado.')
            }
        } else {
            Write-Warn 'barra de acesso rapido nao gravada (o Word ainda estava em execucao). O complemento ja esta instalado; reinstale com o Word fechado para aplicar a barra.'
        }

        try {
            Install-StampAsset -StampSource $payload.StampPath
        } catch {
            Write-Warn ('falha ao instalar a imagem de cabecalho: ' + $_.Exception.Message + '. O complemento ja esta instalado.')
        }
    } finally {
        if (Test-Path -LiteralPath $staging) {
            Remove-Item -LiteralPath $staging -Recurse -Force -ErrorAction SilentlyContinue
        }
        if ($KeepDownload) {
            Write-Step ('arquivos baixados preservados em: ' + $downloadDir)
        } elseif (Test-Path -LiteralPath $downloadDir) {
            Remove-Item -LiteralPath $downloadDir -Recurse -Force -ErrorAction SilentlyContinue
        }
    }

    Write-Host ''
    Write-Ok 'Instalacao concluida.'
    Write-Host ''
    Write-Host 'Proximos passos:' -ForegroundColor Cyan
    Write-Host '  1. Abra o Word (o complemento e carregado automaticamente).'
    Write-Host '  2. Execute a macro AI_ProtegerChave (Alt+F8) e cole a chave OpenRouter.'
    Write-Host '  3. Confira o complemento em Arquivo > Opcoes > Suplementos.'
    Write-Host ''
    return 0
}

# ---------------------------------------------------------------------------
# Build only (artefato de release)
# ---------------------------------------------------------------------------
function Invoke-BuildOnly {
    Write-Host ''
    Write-Host '=== Z7_StdProposers - build online do complemento (.dotm) ===' -ForegroundColor Cyan

    if (-not (Test-WordInstalled)) {
        Write-Fail 'Microsoft Word nao encontrado nesta maquina.'
        return 1
    }
    if (Test-WordRunning) {
        Write-Step 'Word aberto: a sessao existente sera reutilizada e mantida aberta.'
    }

    Initialize-NetworkSecurity
    Enable-AccessVBOM

    if (-not $OutputPath) {
        $OutputPath = Join-Path (Get-Location).Path $Script:AddInFileName
    }

    $downloadDir = New-DownloadStagingDir
    try {
        $payload = Get-Z7Payload -Destination $downloadDir
        $imported = New-Z7AddIn -OutputDotm $OutputPath -SourceDir $payload.SourceDir
        Write-Ok ('build concluido: ' + $OutputPath + ' (' + $imported + ' modulo(s))')
        return 0
    } finally {
        if ($KeepDownload) {
            Write-Step ('arquivos baixados preservados em: ' + $downloadDir)
        } elseif (Test-Path -LiteralPath $downloadDir) {
            Remove-Item -LiteralPath $downloadDir -Recurse -Force -ErrorAction SilentlyContinue
        }
    }
}

# ---------------------------------------------------------------------------
# Remocao do complemento
# ---------------------------------------------------------------------------
function Invoke-Uninstall {
    Write-Host ''
    Write-Host '=== Z7_StdProposers - remocao do complemento do Word ===' -ForegroundColor Cyan

    if (-not (Confirm-WordClose)) {
        return 2
    }

    # Arquivos geridos pelo Word/instalador so devem ser gravados ou removidos
    # com o Word totalmente fechado (residuais em segundo plano incluidos).
    Ensure-WordProcessesClosed | Out-Null

    if (Test-Path -LiteralPath $Script:DotmTarget) {
        Remove-Item -LiteralPath $Script:DotmTarget -Force
        Write-Ok ('complemento removido: ' + $Script:DotmTarget)
    } else {
        Write-Step ('complemento nao encontrado em ' + $Script:DotmTarget)
    }

    if (Test-Path -LiteralPath $Script:StampAssetTarget) {
        Remove-Item -LiteralPath $Script:StampAssetTarget -Force
        Write-Ok 'imagem de cabecalho (stamp.png) removida do perfil do usuario.'
    }

    if ($RestoreQat) {
        Restore-QatCustomization
    } else {
        Write-Step 'Barra de acesso rapido mantida (use -RestoreQat para restaurar a anterior).'
    }

    if ($PurgeKey) {
        if (Test-Path -LiteralPath $Script:RegSettingsKey) {
            Remove-Item -LiteralPath $Script:RegSettingsKey -Recurse -Force
            Write-Ok 'chave API (blob DPAPI) removida do Registro do usuario.'
        } else {
            Write-Step 'nenhuma chave API gravada no Registro.'
        }
    } else {
        Write-Step 'Chave API (DPAPI) preservada no Registro (use -PurgeKey para remover).'
    }

    Write-Host ''
    Write-Ok 'Remocao concluida.'
    return 0
}

# ---------------------------------------------------------------------------
# Entrada principal
# ---------------------------------------------------------------------------
try {
    if ($CheckOnly) {
        exit (Invoke-CheckOnly)
    }
    if ($Uninstall) {
        exit (Invoke-Uninstall)
    }
    if ($BuildOnly) {
        exit (Invoke-BuildOnly)
    }
    exit (Invoke-Install)
} catch {
    Write-Fail $_.Exception.Message
    exit 1
}