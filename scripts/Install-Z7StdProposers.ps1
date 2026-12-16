<#
.SYNOPSIS
    Z7_StdProposers - instalador do complemento (add-in) do Word.
    Instala o projeto como suplemento global do Word SEM privilegios
    administrativos: tudo acontece no perfil do usuario atual.

.DESCRIPTION
    Compila os Mod_*.bas de source\main em um template carregavel
    (Z7_StdProposers.dotm) e o instala na pasta STARTUP do Word do usuario
    (%APPDATA%\Microsoft\Word\STARTUP), o mecanismo oficial de complementos
    globais do Word. O Word carrega o complemento automaticamente em todas
    as sessoes e o mostra em Arquivo > Opcoes > Suplementos.

    Tambem remove, com backup previo, os modulos Z7 antigos que a versao
    legada (macro InstalarModulosZ7) deixava no Normal.dotm, evitando
    macros duplicadas. Essa limpeza e a instalacao da barra de acesso
    rapido sao fases de melhor esforco: uma falha nelas nao desfaz a
    instalacao do complemento.

    REQUISITO: "Confiar no acesso ao modelo de objeto do projeto VBA"
    (habilitado automaticamente por este script em HKCU, sem admin).

.PARAMETER Uninstall
    Remove o complemento Z7_StdProposers.dotm da pasta STARTUP do usuario.
    Use -PurgeKey para remover tambem a chave API protegida (DPAPI) e
    -RestoreQat para restaurar a barra de acesso rapido anterior.

.PARAMETER BuildOnly
    Apenas compila o Z7_StdProposers.dotm (padrao: dist\Z7_StdProposers.dotm
    ou o caminho de -OutputPath) sem instalar.

.PARAMETER CheckOnly
    Apenas verifica o ambiente (Word instalado, fontes, pastas, AccessVBOM)
    e informa o que falta. Nao altera nada.

.PARAMETER CloseWord
    Com o Word aberto, encerra-o forcadamente sem pedir confirmacao
    interativa (para automacao). Sem esta opcao, o instalador exibe um aviso
    destacado para o usuario SALVAR todo o trabalho e pede confirmacao antes
    de fechar o Word (inclusive processos residuais em segundo plano).

.PARAMETER NoQat
    Nao instala a personalizacao da barra de acesso rapido
    (dist/word_ui.exportedUI -> %LOCALAPPDATA%\Microsoft\Office\Word.officeUI).

.PARAMETER KeepNormalModules
    Nao remove os modulos Z7 (Mod_*) legados do Normal.dotm.

.PARAMETER PurgeKey
    Com -Uninstall: remove a chave API (blob DPAPI) do Registro do usuario.

.PARAMETER RestoreQat
    Com -Uninstall: restaura o backup mais recente de Word.officeUI.

.PARAMETER OutputPath
    Caminho de saida do .dotm com -BuildOnly.

.EXAMPLE
    powershell -ExecutionPolicy Bypass -File scripts\Install-Z7StdProposers.ps1

.EXAMPLE
    scripts\Install-Z7StdProposers.cmd -CheckOnly

.EXAMPLE
    powershell -ExecutionPolicy Bypass -File scripts\Install-Z7StdProposers.ps1 -Uninstall
#>
#requires -Version 5.1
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
    [string]$OutputPath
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

if ($PSScriptRoot) {
    $Script:RepoRoot = Split-Path -Parent $PSScriptRoot
} else {
    $Script:RepoRoot = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
}

$Script:SourceDir = Join-Path $Script:RepoRoot 'source\main'
$Script:DistDir   = Join-Path $Script:RepoRoot 'dist'
$Script:QatSource = Join-Path $Script:DistDir 'word_ui.exportedUI'

$Script:StartupDir = Join-Path $env:APPDATA 'Microsoft\Word\STARTUP'
$Script:DotmTarget = Join-Path $Script:StartupDir $Script:AddInFileName

$Script:RegOfficeRoot = 'HKCU:\Software\Microsoft\Office'
$Script:RegSettingsKey = 'HKCU:\Software\VB and VBA Program Settings\Z7_StdProposers'
$Script:QatTarget = Join-Path $env:LOCALAPPDATA 'Microsoft\Office\Word.officeUI'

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

function Get-SourceModules {
    $pattern = $Script:ModuleNamePrefix + '*.bas'
    $files = @(Get-ChildItem -Path $Script:SourceDir -Filter $pattern -File -ErrorAction SilentlyContinue | Sort-Object Name)
    return $files
}

function Get-RegistryValue {
    param([string]$Path, [string]$Name)
    if (-not (Test-Path -LiteralPath $Path)) { return $null }
    $item = Get-ItemProperty -Path $Path -Name $Name -ErrorAction SilentlyContinue
    if ($null -eq $item) { return $null }
    return $item.$Name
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
        [hashtable]$WordInfo
    )

    $modules = Get-SourceModules
    if ($modules.Count -eq 0) {
        throw ('Nenhum ' + $Script:ModuleNamePrefix + '*.bas encontrado em ' + $Script:SourceDir)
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
    if ($NoQat) {
        Write-Step 'Instalacao da barra de acesso rapido ignorada (-NoQat)'
        return
    }
    if (-not (Test-Path -LiteralPath $Script:QatSource)) {
        Write-Warn ('arquivo de UI nao encontrado: ' + $Script:QatSource)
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
    $text = $latin.GetString([System.IO.File]::ReadAllBytes($Script:QatSource))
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
# Verificacao de ambiente (somente leitura)
# ---------------------------------------------------------------------------
function Invoke-CheckOnly {
    Write-Host ''
    Write-Host '=== Z7_StdProposers - verificacao do ambiente ===' -ForegroundColor Cyan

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

    $modules = Get-SourceModules
    if ($modules.Count -gt 0) {
        Write-Ok ($modules.Count.ToString() + ' modulo(s) em ' + $Script:SourceDir)
    } else {
        Write-Fail ('nenhum ' + $Script:ModuleNamePrefix + '*.bas em ' + $Script:SourceDir)
    }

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

    Write-Step ('estado atual: ' + (Get-AccessVBOMState))

    if (Test-WordRunning) {
        Write-Warn 'O Word esta aberto. Na instalacao/remocao voce sera orientado a salvar todo o trabalho e o Word sera fechado forcadamente (inclusive processos em segundo plano).'
    }

    Write-Host ''
    if ($psOk -and (Test-WordInstalled) -and ($modules.Count -gt 0)) {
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
    Write-Host '=== Z7_StdProposers - instalacao do complemento do Word ===' -ForegroundColor Cyan

    if (-not (Confirm-WordClose)) {
        return 2
    }
    if (-not (Test-WordInstalled)) {
        Write-Fail 'Microsoft Word nao encontrado nesta maquina.'
        return 1
    }

    Enable-AccessVBOM

    if (-not (Test-Path -LiteralPath $Script:StartupDir)) {
        New-Item -Path $Script:StartupDir -ItemType Directory -Force | Out-Null
        Write-Ok ('pasta STARTUP criada: ' + $Script:StartupDir)
    }

    $staging = Join-Path $env:TEMP ('z7addin_' + [Guid]::NewGuid().ToString('N').Substring(0, 8))
    New-Item -Path $staging -ItemType Directory -Force | Out-Null
    $stagedDotm = Join-Path $staging $Script:AddInFileName

    # Uma unica sessao do Word para build e limpeza; encerra apenas se for
    # propria (Owned). Uma sessao aberta pelo usuario durante a execucao e
    # reutilizada e nunca fechada.
    $wordInfo = $null
    try {
        try {
            $wordInfo = Get-WordApplication

            # Fase critica 1: compilacao em staging. Falha aqui NAO altera nada.
            try {
                $imported = New-Z7AddIn -OutputDotm $stagedDotm -WordInfo $wordInfo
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
                Install-QatCustomization
            } catch {
                Write-Warn ('falha ao instalar a barra de acesso rapido: ' + $_.Exception.Message + '. O complemento ja esta instalado.')
            }
        } else {
            Write-Warn 'barra de acesso rapido nao gravada (o Word ainda estava em execucao). O complemento ja esta instalado; reinstale com o Word fechado para aplicar a barra.'
        }
    } finally {
        if (Test-Path -LiteralPath $staging) {
            Remove-Item -LiteralPath $staging -Recurse -Force -ErrorAction SilentlyContinue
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
    Write-Host '=== Z7_StdProposers - build do complemento (.dotm) ===' -ForegroundColor Cyan

    if (-not (Test-WordInstalled)) {
        Write-Fail 'Microsoft Word nao encontrado nesta maquina.'
        return 1
    }
    if (Test-WordRunning) {
        Write-Step 'Word aberto: a sessao existente sera reutilizada e mantida aberta.'
    }

    Enable-AccessVBOM

    if (-not $OutputPath) {
        $OutputPath = Join-Path $Script:DistDir $Script:AddInFileName
    }

    $imported = New-Z7AddIn -OutputDotm $OutputPath
    Write-Ok ('build concluido: ' + $OutputPath + ' (' + $imported + ' modulo(s))')
    return 0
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
