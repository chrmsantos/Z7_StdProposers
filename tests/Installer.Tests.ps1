#requires -Version 5.1
Import-Module Pester -ErrorAction Stop
. $PSScriptRoot\Helpers.ps1

Describe 'Z7_STDPROPOSERS - Instalador do complemento Word (sem admin)' {

    $root = Get-RepoRoot
    $installerPs1 = Join-Path $root 'scripts\Install-Z7StdProposers.ps1'
    $installerCmd = Join-Path $root 'scripts\Install-Z7StdProposers.cmd'

    $installerContent = ''
    if (Test-Path $installerPs1) {
        $installerContent = Get-Content $installerPs1 -Raw -Encoding UTF8
    }

    $cmdContent = ''
    if (Test-Path $installerCmd) {
        $cmdContent = Get-Content $installerCmd -Raw -Encoding UTF8
    }

    $installerOnlineCmd = Join-Path $root 'scripts\Install-Z7StdProposers-Online.cmd'

    $onlineContent = ''
    if (Test-Path $installerOnlineCmd) {
        $onlineContent = Get-Content $installerOnlineCmd -Raw -Encoding UTF8
    }

    Context 'Arquivos do instalador' {
        It 'Instalador PowerShell existe em scripts\' {
            Test-Path $installerPs1 | Should Be $true
        }

        It 'Wrapper CMD existe em scripts\' {
            Test-Path $installerCmd | Should Be $true
        }

        It 'Instalador declara exigencia de PowerShell 5.1' {
            $installerContent | Should Match '#requires -Version 5\.1'
        }
    }

    Context 'Sem privilegios administrativos' {
        It 'Nao usa elevacao de privilegios' {
            $installerContent | Should Not Match 'Verb\s+RunAs'
            $installerContent | Should Not Match 'Requires\s+-RunAsAdministrator'
            $installerContent | Should Not Match 'Start-Process'
            $installerContent | Should Not Match '\brunas\b'
        }

        It 'Nao escreve em HKEY_LOCAL_MACHINE' {
            $installerContent | Should Not Match 'HKLM'
            $installerContent | Should Not Match 'HKEY_LOCAL_MACHINE'
        }

        It 'Configura o Word apenas em HKCU (perfil do usuario)' {
            $installerContent | Should Match 'HKCU:'
            $installerContent | Should Match 'AccessVBOM'
        }

        It 'Instala na pasta STARTUP do Word do usuario (APPDATA)' {
            $installerContent | Should Match 'Word\\STARTUP'
            $installerContent | Should Match 'APPDATA'
        }

        It 'Insere dist/word_ui.exportedUI na barra de acesso rapido do Word (Word.officeUI)' {
            $installerContent | Should Match 'word_ui\.exportedUI'
            $installerContent | Should Match 'Word\.officeUI'
            $installerContent | Should Match 'Install-QatCustomization'
        }

        It 'Grava a QAT ja no formato interno do Word (sem o wrapper mso:cmd) e verifica a leitura' {
            $installerContent | Should Match 'mso:cmd'
            $installerContent | Should Match 'WriteAllBytes'
        }

        It 'Grava a QAT apenas com o Word totalmente fechado (apos Close-WordApplication)' {
            $installerContent | Should Match 'Ensure-WordProcessesClosed'
            $installerContent | Should Match '(?s)Close-WordApplication \$wordInfo.*Install-QatCustomization'
        }

        It 'Publica o .dotm em STARTUP apenas com o Word totalmente fechado (com retry)' {
            $installerContent | Should Match 'Copy-FileWithRetry'
            $installerContent | Should Match '(?s)Close-WordApplication \$wordInfo.*Copy-FileWithRetry'
        }
    }

    Context 'Build do complemento (.dotm) a partir do codigo-fonte' {
        It 'Gera template .dotm (complemento do Word)' {
            $installerContent | Should Match 'Z7_StdProposers\.dotm'
            $installerContent | Should Match 'SaveAs2'
        }

        It 'Importa os Mod_*.bas via VBComponents.Import' {
            $installerContent | Should Match 'VBComponents'
            $installerContent | Should Match '\.Import'
            $installerContent | Should Match 'Mod_\*\.bas'
        }

        It 'Converte os .bas para CP1252 antes do Import (UTF-8 estrito + fallback Latin-1)' {
            $installerContent | Should Match 'UTF8Encoding'
            $installerContent | Should Match 'GetEncoding\(28591\)'
            $installerContent | Should Match 'GetEncoding\(1252\)'
        }

        It 'BuildOnly permite compilar sem instalar (artefato de release)' {
            $installerContent | Should Match 'BuildOnly'
            $installerContent | Should Match 'OutputPath'
        }
    }

    Context 'Modos de operacao' {
        It 'Suporta instalacao padrao' {
            $installerContent | Should Match 'Invoke-Install'
        }

        It 'Suporta remocao do complemento (-Uninstall)' {
            $installerContent | Should Match 'Uninstall'
            $installerContent | Should Match 'Invoke-Uninstall'
        }

        It 'Suporta verificacao de ambiente (-CheckOnly)' {
            $installerContent | Should Match 'CheckOnly'
            $installerContent | Should Match 'Invoke-CheckOnly'
        }

        It 'Suporta remocao da chave API DPAPI (-PurgeKey)' {
            $installerContent | Should Match 'PurgeKey'
        }

        It 'Suporta ignorar a barra de acesso rapido (-NoQat)' {
            $installerContent | Should Match 'NoQat'
        }

        It 'Suporta restaurar a barra de acesso rapido (-RestoreQat)' {
            $installerContent | Should Match 'RestoreQat'
        }

        It 'Guarda contra Word aberto na instalacao/remocao' {
            $installerContent | Should Match 'O Word esta aberto'
        }

        It 'Instrui a salvar todo o trabalho e fecha o Word forcadamente (inclusive segundo plano)' {
            $installerContent | Should Match 'SALVE TODO O SEU TRABALHO'
            $installerContent | Should Match 'Stop-Process -Id .+ -Force'
            $installerContent | Should Match 'WINWORD'
        }

        It 'Fecha o Word apenas apos confirmacao do usuario (ou -CloseWord)' {
            $installerContent | Should Match 'Read-Host'
            $installerContent | Should Match 'CloseWord'
        }
    }

    Context 'Sessao do Word (propriedade da instancia COM)' {
        It 'Reutiliza a sessao do Word sem fecha-la (padrao Owned)' {
            $installerContent | Should Match 'Get-WordApplication'
            $installerContent | Should Match 'Close-WordApplication'
            $installerContent | Should Match 'Owned'
        }

        It 'Build e limpeza usam uma unica sessao do Word (-WordInfo)' {
            $installerContent | Should Match 'New-Z7AddIn -OutputDotm \$stagedDotm -WordInfo'
            $installerContent | Should Match 'Remove-NormalZ7Modules -WordInfo'
        }

        It 'Remove-NormalZ7Modules nao cria nem fecha sessoes proprias' {
            $match = [regex]::Match($installerContent, '(?sm)^function Remove-NormalZ7Modules.*?^}')
            $match.Success | Should Be $true
            $match.Value | Should Not Match 'New-Object -ComObject'
            $match.Value | Should Not Match '\.Quit\('
        }
    }

    Context 'Estado parcial em falha' {
        It 'Fases opcionais nao desfazem a instalacao (melhor esforco)' {
            $installerContent | Should Match 'o complemento ja esta instalado'
        }

        It 'Falha critica informa claramente que nada foi instalado' {
            $installerContent | Should Match 'o complemento NAO foi instalado'
        }

        It 'Backup do Normal.dotm tolera falha e segue a limpeza' {
            $match = [regex]::Match($installerContent, '(?sm)^function Remove-NormalZ7Modules.*?^}')
            $match.Success | Should Be $true
            $match.Value | Should Match 'seguindo sem backup'
        }
    }

    Context 'Limpeza da instalacao legada (Normal.dotm)' {
        It 'Remove os modulos Mod_* legados do Normal.dotm' {
            $installerContent | Should Match 'NormalTemplate'
            $installerContent | Should Match 'ModuleNamePrefix'
            $installerContent | Should Match 'VBComponents\.Remove'
        }

        It 'Cria backup antes de alterar arquivos existentes' {
            $installerContent | Should Match 'backup_'
        }

        It 'Permite manter os modulos legados (-KeepNormalModules)' {
            $installerContent | Should Match 'KeepNormalModules'
        }

        It 'Localiza o projeto do Normal.dotm sem depender apenas de FileName' {
            $installerContent | Should Match 'Get-NormalVbProject'
            $installerContent | Should Match 'NormalTemplate\.VBProject'
            $installerContent | Should Match 'GetFileNameWithoutExtension'
        }
    }

    Context 'Wrapper CMD' {
        It 'Chama o PowerShell com ExecutionPolicy Bypass' {
            $cmdContent | Should Match 'powershell'
            $cmdContent | Should Match 'ExecutionPolicy Bypass'
        }

        It 'Repassa os argumentos para o script PowerShell' {
            $cmdContent | Should Match '%\*'
            $cmdContent | Should Match '%~dp0'
        }
    }

    Context 'Instalador online standalone (download via GitHub)' {
        It 'Instalador online standalone existe em scripts\' {
            Test-Path $installerOnlineCmd | Should Be $true
        }

        It 'Exige PowerShell 5.1 no payload embutido' {
            $onlineContent | Should Match '#requires -Version 5\.1'
        }

        It 'Baixa os arquivos obrigatorios do GitHub (raw.githubusercontent.com)' {
            $onlineContent | Should Match 'raw\.githubusercontent\.com'
            $onlineContent | Should Match 'source/main/'
            $onlineContent | Should Match 'Mod_01_Infrastructure\.bas'
        }

        It 'Valida o conteudo baixado dos .bas (Attribute VB_Name)' {
            $onlineContent | Should Match 'Attribute VB_Name'
        }

        It 'Converte os .bas para CP1252 antes do Import (UTF-8 estrito + fallback Latin-1)' {
            $onlineContent | Should Match 'UTF8Encoding'
            $onlineContent | Should Match 'GetEncoding\(28591\)'
            $onlineContent | Should Match 'GetEncoding\(1252\)'
        }

        It 'Nao usa elevacao de privilegios' {
            $onlineContent | Should Not Match 'Verb\s+RunAs'
            $onlineContent | Should Not Match 'Requires\s+-RunAsAdministrator'
            $onlineContent | Should Not Match 'Start-Process'
            $onlineContent | Should Not Match '\brunas\b'
        }

        It 'Nao escreve em HKEY_LOCAL_MACHINE' {
            $onlineContent | Should Not Match 'HKLM'
            $onlineContent | Should Not Match 'HKEY_LOCAL_MACHINE'
        }

        It 'Configura o Word apenas em HKCU (perfil do usuario)' {
            $onlineContent | Should Match 'HKCU:'
            $onlineContent | Should Match 'AccessVBOM'
        }

        It 'Instala na pasta STARTUP do Word do usuario (APPDATA)' {
            $onlineContent | Should Match 'Word\\STARTUP'
            $onlineContent | Should Match 'APPDATA'
        }

        It 'Compila o .dotm via Word COM (SaveAs2 + VBComponents.Import)' {
            $onlineContent | Should Match 'Z7_StdProposers\.dotm'
            $onlineContent | Should Match 'SaveAs2'
            $onlineContent | Should Match 'VBComponents'
            $onlineContent | Should Match '\.Import'
        }

        It 'Instala a imagem de cabecalho (stamp.png) no perfil do usuario' {
            $onlineContent | Should Match 'stamp\.png'
            $onlineContent | Should Match 'Z7\\Apps\\Z7_StdProposers\\assets'
        }

        It 'Insere dist/word_ui.exportedUI na barra de acesso rapido do Word (Word.officeUI)' {
            $onlineContent | Should Match 'word_ui\.exportedUI'
            $onlineContent | Should Match 'Word\.officeUI'
            $onlineContent | Should Match 'Install-QatCustomization'
        }

        It 'Grava a QAT ja no formato interno do Word (sem o wrapper mso:cmd) e verifica a leitura' {
            $onlineContent | Should Match 'mso:cmd'
            $onlineContent | Should Match 'WriteAllBytes'
        }

        It 'Grava a QAT apenas com o Word totalmente fechado (apos Close-WordApplication)' {
            $onlineContent | Should Match 'Ensure-WordProcessesClosed'
            $onlineContent | Should Match '(?s)Close-WordApplication \$wordInfo.*Install-QatCustomization'
        }

        It 'Publica o .dotm em STARTUP apenas com o Word totalmente fechado (com retry)' {
            $onlineContent | Should Match 'Copy-FileWithRetry'
            $onlineContent | Should Match '(?s)Close-WordApplication \$wordInfo.*Copy-FileWithRetry'
        }

        It 'Suporta os modos de operacao do instalador local' {
            $onlineContent | Should Match 'Invoke-Install'
            $onlineContent | Should Match 'Invoke-Uninstall'
            $onlineContent | Should Match 'Invoke-CheckOnly'
            $onlineContent | Should Match 'BuildOnly'
            $onlineContent | Should Match 'OutputPath'
            $onlineContent | Should Match 'PurgeKey'
            $onlineContent | Should Match 'NoQat'
            $onlineContent | Should Match 'RestoreQat'
            $onlineContent | Should Match 'KeepNormalModules'
        }

        It 'Guarda contra Word aberto na instalacao/remocao' {
            $onlineContent | Should Match 'O Word esta aberto'
        }

        It 'Instrui a salvar todo o trabalho e fecha o Word forcadamente (inclusive segundo plano)' {
            $onlineContent | Should Match 'SALVE TODO O SEU TRABALHO'
            $onlineContent | Should Match 'Stop-Process -Id .+ -Force'
            $onlineContent | Should Match 'WINWORD'
        }

        It 'Fecha o Word apenas apos confirmacao do usuario (ou -CloseWord)' {
            $onlineContent | Should Match 'Read-Host'
            $onlineContent | Should Match 'CloseWord'
        }

        It 'Reutiliza a sessao do Word sem fecha-la (padrao Owned)' {
            $onlineContent | Should Match 'Get-WordApplication'
            $onlineContent | Should Match 'Close-WordApplication'
            $onlineContent | Should Match 'Owned'
        }

        It 'Fases opcionais nao desfazem a instalacao (melhor esforco)' {
            $onlineContent | Should Match 'o complemento ja esta instalado'
        }

        It 'Falha critica informa claramente que nada foi instalado' {
            $onlineContent | Should Match 'o complemento NAO foi instalado'
        }

        It 'Permite manter os modulos legados do Normal.dotm (-KeepNormalModules)' {
            $onlineContent | Should Match 'KeepNormalModules'
            $onlineContent | Should Match 'VBComponents\.Remove'
            $onlineContent | Should Match 'backup_'
        }

        It 'Localiza o projeto do Normal.dotm sem depender apenas de FileName' {
            $onlineContent | Should Match 'Get-NormalVbProject'
            $onlineContent | Should Match 'NormalTemplate\.VBProject'
            $onlineContent | Should Match 'GetFileNameWithoutExtension'
        }

        It 'Payload PowerShell embutido extrai e e sintaticamente valido' {
            $marker = '# __Z7_PAYLOAD_START__'
            $onlineContent | Should Not BeNullOrEmpty
            $idx = $onlineContent.LastIndexOf($marker)
            $idx | Should BeGreaterThan -1
            $payloadText = $onlineContent.Substring($idx + $marker.Length)
            $errors = $null
            $tokens = $null
            { [void] [System.Management.Automation.Language.Parser]::ParseInput($payloadText, [ref]$tokens, [ref]$errors) } | Should Not Throw
            (($errors -eq $null) -or ($errors.Count -eq 0)) | Should Be $true
        }

        It 'Wrapper CMD chama o PowerShell com ExecutionPolicy Bypass e repassa argumentos' {
            $onlineContent | Should Match 'powershell'
            $onlineContent | Should Match 'ExecutionPolicy Bypass'
            $onlineContent | Should Match '%\*'
        }
    }
}
