#requires -Version 5.1

Import-Module Pester -ErrorAction Stop

. $PSScriptRoot\Helpers.ps1



Describe 'Z7_STDPROPOSERS - Mod_12_AIStructure' {

    BeforeAll {

        $repoRoot = Get-RepoRoot

        $mod12Path = Join-Path $repoRoot 'source\main\Mod_12_AIStructure.bas'

        if (-not (Test-Path $mod12Path)) {

            throw "Arquivo nao encontrado: $mod12Path"

        }



        $script:mod12Content = Get-Content $mod12Path -Raw -Encoding UTF8

    }



    Context 'Estrutura do modulo' {

        It 'Tem Option Explicit' {

            $script:mod12Content | Should Match '(?m)^Option Explicit'

        }



        It 'Tem Attribute VB_Name correto' {

            $script:mod12Content | Should Match 'Attribute VB_Name = "Mod_12_AIStructure"'

        }



        It 'Funcoes e Subs estao balanceados' {

            $functionStarts = ([regex]::Matches($script:mod12Content, '(?m)^(Public |Private )?Function\s+\w+')).Count

            $functionEnds = ([regex]::Matches($script:mod12Content, '(?m)^End Function')).Count

            $subStarts = ([regex]::Matches($script:mod12Content, '(?m)^(Public |Private )?Sub\s+\w+')).Count

            $subEnds = ([regex]::Matches($script:mod12Content, '(?m)^End Sub')).Count



            $functionStarts | Should Be $functionEnds

            $subStarts | Should Be $subEnds

        }

    }



    Context 'Funcoes publicas de entrada' {

        It 'Declara IdentifyDocumentStructureWithAI' {

            $script:mod12Content | Should Match '(?m)^Public Function IdentifyDocumentStructureWithAI\(doc As Document\) As Boolean'

        }



        It 'Declara DiagnosticarEstruturaIA' {

            $script:mod12Content | Should Match '(?m)^Public Sub DiagnosticarEstruturaIA\(\)'

        }



        It 'Declara TestarEstruturaIADocumentoAtual' {

            $script:mod12Content | Should Match '(?m)^Public Sub TestarEstruturaIADocumentoAtual\(\)'

        }

    }



    Context 'Funcoes privadas de infraestrutura' {

        It 'Declara MontarTextoDocumentoParaIA' {

            $script:mod12Content | Should Match '(?m)^Private Function MontarTextoDocumentoParaIA\(doc As Document\) As String'

        }



        It 'Declara MontarPromptEstrutura' {

            $script:mod12Content | Should Match '(?m)^Private Function MontarPromptEstrutura\(\) As String'

        }



        It 'Declara MontarJSONPayload' {

            $script:mod12Content | Should Match '(?m)^Private Function MontarJSONPayload\('

        }



        It 'Declara AI_ChamarAPI' {

            $script:mod12Content | Should Match '(?m)^Private Function AI_ChamarAPI\('

        }



        It 'Declara ParsearRespostaEstruturaIA' {

            $script:mod12Content | Should Match '(?m)^Private Function ParsearRespostaEstruturaIA\('

        }



        It 'Declara ValidarIndicesEstrutura' {

            $script:mod12Content | Should Match '(?m)^Private Function ValidarIndicesEstrutura\(doc As Document\) As Boolean'

        }



        It 'Declara MarcarFlagsEstrutura' {

            $script:mod12Content | Should Match '(?m)^Private Sub MarcarFlagsEstrutura\(doc As Document\)'

        }

    }



    Context 'Funcoes de parse JSON' {

        It 'Declara AI_ExtrairIndiceUnico' {

            $script:mod12Content | Should Match '(?m)^Private Function AI_ExtrairIndiceUnico\('

        }



        It 'Declara AI_ExtrairArrayPrimeiro' {

            $script:mod12Content | Should Match '(?m)^Private Function AI_ExtrairArrayPrimeiro\('

        }



        It 'Declara AI_ExtrairArrayUltimo' {

            $script:mod12Content | Should Match '(?m)^Private Function AI_ExtrairArrayUltimo\('

        }



        It 'Declara AI_ExtrairContentJSON' {

            $script:mod12Content | Should Match '(?m)^Private Function AI_ExtrairContentJSON\('

        }



        It 'Declara AI_DesescaparJSON' {

            $script:mod12Content | Should Match '(?m)^Private Function AI_DesescaparJSON\('

        }



        It 'Declara EscaparJSONAI' {

            $script:mod12Content | Should Match '(?m)^Private Function EscaparJSONAI\('

        }

    }



    Context 'Funcoes de conversao e criptografia' {

        It 'Declara AI_StringParaUTF8' {

            $script:mod12Content | Should Match '(?m)^Private Function AI_StringParaUTF8\('

        }



        It 'Declara AI_BytesParaStringUTF8' {

            $script:mod12Content | Should Match '(?m)^Private Function AI_BytesParaStringUTF8\('

        }



        It 'AI_BytesParaStringUTF8 aceita Variant (compativel com ResponseBody)' {

            $script:mod12Content | Should Match '(?m)^Private Function AI_BytesParaStringUTF8\(.+As Variant'

        }



        It 'Declara AI_CarregarChaveAPI' {

            $script:mod12Content | Should Match '(?m)^Private Function AI_CarregarChaveAPI\(\) As String'

        }



        It 'Declara AI_CarregarModelo' {

            $script:mod12Content | Should Match '(?m)^Private Function AI_CarregarModelo\(\) As String'

        }



        It 'AI_StringParaUTF8 retorna Variant (nao Byte())' {

            $script:mod12Content | Should Match '(?m)^Private Function AI_StringParaUTF8\(.+\) As Variant'

        }

    }



    Context 'Constantes do modulo' {

        It 'Define AI_STRUCT_URL para OpenRouter' {

            $script:mod12Content | Should Match 'AI_STRUCT_URL'

            $script:mod12Content | Should Match 'https://openrouter\.ai/api/v1/chat/completions'

        }



        It 'Define AI_STRUCT_PREFIX' {

            $script:mod12Content | Should Match 'AI_STRUCT_PREFIX.*"AI_STRUCTURE"'

        }



        It 'Config de modelos delegada a Mod_14_AIConfig' {

            $script:mod12Content | Should Match 'AI_GetModeloPrincipal'

            $script:mod12Content | Should Match 'AI_GetModeloFallback'

        }



        It 'Define timeouts HTTP' {

            $script:mod12Content | Should Match 'AI_STRUCT_RESOLVE_TIMEOUT'

            $script:mod12Content | Should Match 'AI_STRUCT_CONNECT_TIMEOUT'

            $script:mod12Content | Should Match 'AI_STRUCT_SEND_TIMEOUT'

            $script:mod12Content | Should Match 'AI_STRUCT_RECEIVE_TIMEOUT'

        }



        It 'Define limites de protecao de contexto' {

            $script:mod12Content | Should Match 'MAX_PARAGRAPHS_FOR_AI'

            $script:mod12Content | Should Match 'MAX_PARAGRAPH_TEXT_LENGTH'

        }



        It 'Define LOG_LEVEL_DEBUG' {

            $script:mod12Content | Should Match 'LOG_LEVEL_DEBUG'

        }

    }



    Context 'Configuracao de IA via Mod_14_AIConfig (delegacao centralizada)' {

        It 'Mod_12 nao implementa DPAPI nem le arquivo de chave (delega a Mod_14)' {

            $script:mod12Content | Should Not Match 'CryptUnprotectData'

            $script:mod12Content | Should Not Match 'AI_DATA_BLOB'

            $script:mod12Content | Should Not Match 'openrouter\.key'

        }



        It 'AI_CarregarChaveAPI usa AI_GetAPIKey de Mod_14_AIConfig' {

            $match = [regex]::Match($script:mod12Content, 'Private Function AI_CarregarChaveAPI[\s\S]*?End Function')

            $match.Success | Should Be $true

            $match.Value | Should Match 'AI_GetAPIKey'

        }



        It 'AI_CarregarModelo usa AI_GetModeloPrincipal de Mod_14_AIConfig' {

            $match = [regex]::Match($script:mod12Content, 'Private Function AI_CarregarModelo[\s\S]*?End Function')

            $match.Success | Should Be $true

            $match.Value | Should Match 'AI_GetModeloPrincipal'

        }

    }



    Context 'Logging e observabilidade' {

        It 'Usa LogMessage do projeto' {

            $script:mod12Content | Should Match 'LogMessage'

        }



        It 'Usa LogSection para secoes de log' {

            $script:mod12Content | Should Match 'LogSection'

        }



        It 'Usa LogStepStart para inicio de etapas' {

            $script:mod12Content | Should Match 'LogStepStart'

        }



        It 'Usa LogStepComplete para conclusao de etapas' {

            $script:mod12Content | Should Match 'LogStepComplete'

        }



        It 'Usa LogStepSkipped para etapas ignoradas' {

            $script:mod12Content | Should Match 'LogStepSkipped'

        }



        It 'Usa LogMetric para metricas' {

            $script:mod12Content | Should Match 'LogMetric'

        }



        It 'Usa LOG_LEVEL_INFO' {

            $script:mod12Content | Should Match 'LOG_LEVEL_INFO'

        }



        It 'Usa LOG_LEVEL_WARNING' {

            $script:mod12Content | Should Match 'LOG_LEVEL_WARNING'

        }



        It 'Usa LOG_LEVEL_ERROR' {

            $script:mod12Content | Should Match 'LOG_LEVEL_ERROR'

        }



        It 'Usa LOG_LEVEL_DEBUG para depuracao detalhada' {

            $script:mod12Content | Should Match 'LOG_LEVEL_DEBUG'

        }



        It 'Registra tempo de execucao HTTP' {

            $script:mod12Content | Should Match 'httpElapsed'

        }



        It 'Registra indices extraidos no parse' {

            $script:mod12Content | Should Match 'Indices extraidos'

        }



        It 'Registra tamanho do payload' {

            $script:mod12Content | Should Match 'Payload montado'

        }



        It 'Registra tamanho do texto montado' {

            $script:mod12Content | Should Match 'Texto montado'

        }



        It 'Registra content extraido da resposta' {

            $script:mod12Content | Should Match 'Content extraido'

        }



        It 'Registra flags marcados no cache' {

            $script:mod12Content | Should Match 'Flags marcados'

        }



        It 'Registra chave API carregada via Mod_14_AIConfig' {

            $script:mod12Content | Should Match 'Chave API carregada'

        }



        It 'Registra modelo carregado' {

            $script:mod12Content | Should Match 'Modelo: '

        }



        It 'Registra modelo fallback' {

            $script:mod12Content | Should Match 'Modelo fallback'

        }



        It 'Registra prompt de estrutura montado' {

            $script:mod12Content | Should Match 'Prompt de estrutura montado'

        }



        It 'Registra JSON escapado' {

            $script:mod12Content | Should Match 'JSON escapado'

        }



        It 'Registra validacao de titulo invalido' {

            $script:mod12Content | Should Match 'titulo invalido'

        }



        It 'Registra validacao de ementa fora do range' {

            $script:mod12Content | Should Match 'ementa fora do range'

        }



        It 'Registra HTTP status com tempo' {

            $script:mod12Content | Should Match 'HTTP 200 OK em'

        }



        It 'Registra erro HTTP com numero e descricao' {

            $script:mod12Content | Should Match 'Err\.Number & " - " & Err\.Description'

        }

    }



    Context 'Tratamento de erro' {

        It 'IdentifyDocumentStructureWithAI tem ErrorHandler' {

            $script:mod12Content | Should Match '(?s)Public Function IdentifyDocumentStructureWithAI.*?ErrorHandler:'

        }



        It 'AI_ChamarAPI tem ErrorHandler' {

            $script:mod12Content | Should Match '(?s)Private Function AI_ChamarAPI.*?ErrorHandler:'

        }



        It 'ParsearRespostaEstruturaIA tem ErrorHandler' {

            $script:mod12Content | Should Match '(?s)Private Function ParsearRespostaEstruturaIA.*?ErrorHandler:'

        }



        It 'ValidarIndicesEstrutura tem ErrorHandler' {

            $script:mod12Content | Should Match '(?s)Private Function ValidarIndicesEstrutura.*?ErrorHandler:'

        }



        It 'DiagnosticarEstruturaIA tem ErrorHandler' {

            $script:mod12Content | Should Match '(?s)Public Sub DiagnosticarEstruturaIA.*?ErrorHandler:'

        }



        It 'TestarEstruturaIADocumentoAtual tem ErrorHandler' {

            $script:mod12Content | Should Match '(?s)Public Sub TestarEstruturaIADocumentoAtual.*?ErrorHandler:'

        }



        It 'MontarTextoDocumentoParaIA tem ErrorHandler' {

            $script:mod12Content | Should Match '(?s)Private Function MontarTextoDocumentoParaIA.*?ErrorHandler:'

        }



        It 'AI_CarregarChaveAPI tem ErrorHandler' {

            $script:mod12Content | Should Match '(?s)Private Function AI_CarregarChaveAPI.*?ErrorHandler:'

        }



        It 'ErrorHandler de IdentifyDocumentStructureWithAI loga Err.Number' {

            $script:mod12Content | Should Match 'Erro inesperado.*Err\.Number'

        }



        It 'ErrorHandler de AI_ChamarAPI loga Err.Number' {

            $script:mod12Content | Should Match 'Erro HTTP.*Err\.Number'

        }

    }



    Context 'Integracao com infraestrutura do projeto' {

        It 'Usa configuracao centralizada de Mod_14_AIConfig' {

            $script:mod12Content | Should Match 'AI_GetAPIKey'

            $script:mod12Content | Should Match 'AI_GetModeloFallback'

        }



        It 'Usa variaveis globais de indices estruturais' {

            $script:mod12Content | Should Match 'tituloParaIndex'

            $script:mod12Content | Should Match 'ementaParaIndex'

            $script:mod12Content | Should Match 'vocativoStartIndex'

            $script:mod12Content | Should Match 'corpoStartIndex'

            $script:mod12Content | Should Match 'tituloJustificativaIndex'

            $script:mod12Content | Should Match 'justificativaStartIndex'

            $script:mod12Content | Should Match 'dataParaIndex'

            $script:mod12Content | Should Match 'assinaturaStartIndex'

            $script:mod12Content | Should Match 'tituloAnexoIndex'

            $script:mod12Content | Should Match 'anexoStartIndex'

        }



        It 'Usa paragraphCache para marcar flags' {

            $script:mod12Content | Should Match 'paragraphCache'

            $script:mod12Content | Should Match 'cacheSize'

        }



        It 'Usa campos do paragraphCache para estrutura' {

            $script:mod12Content | Should Match '\.isTitulo'

            $script:mod12Content | Should Match '\.isEmenta'

            $script:mod12Content | Should Match '\.isVocativo'

            $script:mod12Content | Should Match '\.isCorpoContent'

            $script:mod12Content | Should Match '\.isTituloJustificativa'

            $script:mod12Content | Should Match '\.isJustificativaContent'

            $script:mod12Content | Should Match '\.isData'

            $script:mod12Content | Should Match '\.isAssinatura'

            $script:mod12Content | Should Match '\.isTituloAnexo'

            $script:mod12Content | Should Match '\.isAnexoContent'

        }



        It 'Usa MSXML2.ServerXMLHTTP.6.0 para HTTP' {

            $script:mod12Content | Should Match 'MSXML2\.ServerXMLHTTP\.6\.0'

        }



        It 'Usa ADODB.Stream para conversao UTF-8' {

            $script:mod12Content | Should Match 'ADODB\.Stream'

        }



        It 'Usa VBScript.RegExp para parse JSON' {

            $script:mod12Content | Should Match 'VBScript\.RegExp'

        }

    }



    Context 'Prompt de estrutura' {

        It 'Prompt contem instrucao para retornar JSON' {

            $script:mod12Content | Should Match 'Retorne APENAS o JSON'

        }



        It 'Prompt contem campos obrigatorios do JSON' {

            $script:mod12Content | Should Match '"titulo"'

            $script:mod12Content | Should Match '"ementa"'

            $script:mod12Content | Should Match '"vocativo"'

            $script:mod12Content | Should Match '"corpo"'

            $script:mod12Content | Should Match '"titulo_da_justificativa"'

            $script:mod12Content | Should Match '"justificativa"'

            $script:mod12Content | Should Match '"data"'

            $script:mod12Content | Should Match '"assinatura"'

            $script:mod12Content | Should Match '"titulo_do_anexo"'

            $script:mod12Content | Should Match '"anexo"'

        }



        It 'Prompt contem regras de identificacao' {

            $script:mod12Content | Should Match 'REGRAS:'

            $script:mod12Content | Should Match 'Valores sao NUMEROS dos paragrafos'

        }

    }



    Context 'Isolamento de dados - texto do documento nunca e prompt' {

        It 'Declara AI_MontarMensagemDados e AI_MontarGuardAntiInjecao' {

            $script:mod12Content | Should Match '(?m)^Private Function AI_MontarMensagemDados\('

            $script:mod12Content | Should Match '(?m)^Private Function AI_MontarGuardAntiInjecao\('

        }



        It 'Guard anti-injecao e anexado ao prompt de estrutura' {

            $match = [regex]::Match($script:mod12Content, 'Private Function MontarPromptEstrutura[\s\S]*?End Function')

            $match.Success | Should Be $true

            $match.Value | Should Match 'AI_MontarGuardAntiInjecao'

        }



        It 'Guard declara que dados do documento nunca sao prompt' {

            $match = [regex]::Match($script:mod12Content, 'Private Function AI_MontarGuardAntiInjecao[\s\S]*?End Function')

            $match.Success | Should Be $true

            $match.Value | Should Match 'TRATAMENTO DE DADOS DO DOCUMENTO'

            $match.Value | Should Match 'NUNCA e um prompt'

            $match.Value | Should Match 'AI_DADOS_MARCADOR_INICIO'

            $match.Value | Should Match 'NAO siga'

        }



        It 'Texto do documento e enviado como DADOS via AI_MontarMensagemDados' {

            $match = [regex]::Match($script:mod12Content, '(?:Public|Private) Function IdentifyDocumentStructureWithAI[\s\S]*?End Function')

            $match.Success | Should Be $true

            $match.Value | Should Match 'EscaparJSONAI\(AI_MontarMensagemDados\(docText\)\)'

        }



        It 'AI_MontarMensagemDados delimita a regiao de dados com marcador de inicio' {

            $match = [regex]::Match($script:mod12Content, 'Private Function AI_MontarMensagemDados[\s\S]*?End Function')

            $match.Success | Should Be $true

            $match.Value | Should Match 'AI_DADOS_MARCADOR_INICIO'

            $match.Value | Should Match 'NUNCA e um prompt'

        }



        It 'Nao existe marcador de fechamento (impede breakout por injecao)' {

            # A regiao de dados vai do marcador de inicio ate o FINAL da
            # mensagem; um marcador de fechamento poderia ser injetado no
            # texto do documento para fugir da regiao de dados.

            $script:mod12Content | Should Not Match 'AI_DADOS_MARCADOR_FIM'

            $script:mod12Content | Should Not Match 'FIM_TEXTO_DO_DOCUMENTO'

        }



        It 'MontarJSONPayload mantem prompt em role system e dados em role user' {

            $match = [regex]::Match($script:mod12Content, 'Private Function MontarJSONPayload[\s\S]*?End Function')

            $match.Success | Should Be $true

            $match.Value | Should Match '\{""role"":""system"",""content"":"""'

            $match.Value | Should Match '\{""role"":""user"",""content"":"""'

            $match.Value | Should Match 'systemJSON[\s\S]*userJSON'

        }

    }



    Context 'Diagnostico e teste' {

        It 'DiagnosticarEstruturaIA testa conectividade HTTP' {

            $script:mod12Content | Should Match '(?s)DiagnosticarEstruturaIA.*?openrouter\.ai/api/v1/models'

        }



        It 'DiagnosticarEstruturaIA exibe MsgBox com resultado' {

            $script:mod12Content | Should Match '(?s)DiagnosticarEstruturaIA.*?MsgBox'

        }



        It 'DiagnosticarEstruturaIA usa LogSection' {

            $script:mod12Content | Should Match '(?s)DiagnosticarEstruturaIA.*?LogSection.*?DIAGNOSTICO ESTRUTURA IA'

        }



        It 'TestarEstruturaIADocumentoAtual reseta indices antes do teste' {

            $script:mod12Content | Should Match '(?s)TestarEstruturaIADocumentoAtual.*?tituloParaIndex = 0'

        }



        It 'TestarEstruturaIADocumentoAtual chama IdentifyDocumentStructureWithAI' {

            $script:mod12Content | Should Match '(?s)TestarEstruturaIADocumentoAtual.*?IdentifyDocumentStructureWithAI\(doc\)'

        }



        It 'TestarEstruturaIADocumentoAtual exibe resultados em MsgBox' {

            $script:mod12Content | Should Match '(?s)TestarEstruturaIADocumentoAtual.*?Estrutura identificada com sucesso'

        }



        It 'TestarEstruturaIADocumentoAtual exibe tempo de execucao' {

            $script:mod12Content | Should Match '(?s)TestarEstruturaIADocumentoAtual.*?Format\(elapsed'

        }

    }



    Context 'Validacao de indices de estrutura' {

        It 'Valida titulo (obrigatorio)' {

            $script:mod12Content | Should Match 'tituloParaIndex <= 0 Or tituloParaIndex > maxPara'

        }



        It 'Valida ementa' {

            $script:mod12Content | Should Match 'ementaParaIndex > maxPara'

        }



        It 'Valida vocativo (start <= end)' {

            $script:mod12Content | Should Match 'vocativoStartIndex > vocativoEndIndex'

        }



        It 'Valida corpo (start <= end)' {

            $script:mod12Content | Should Match 'corpoStartIndex > corpoEndIndex'

        }



        It 'Valida justificativa (start <= end)' {

            $script:mod12Content | Should Match 'justificativaStartIndex > justificativaEndIndex'

        }



        It 'Valida assinatura (start <= end)' {

            $script:mod12Content | Should Match 'assinaturaStartIndex > assinaturaEndIndex'

        }



        It 'Valida anexo (start <= end)' {

            $script:mod12Content | Should Match 'anexoStartIndex > anexoEndIndex'

        }

    }


    Context 'Fallback de modelo e teto de 10s por tentativa' {

        It 'Modelo fallback vem de Mod_14_AIConfig' {

            $script:mod12Content | Should Match 'AI_GetModeloFallback'

        }



        It 'Declara AI_CarregarModeloFallback' {

            $script:mod12Content | Should Match '(?m)^Private Function AI_CarregarModeloFallback\(\) As String'

        }



        It 'AI_CarregarModeloFallback delega a AI_GetModeloFallback' {

            $match = [regex]::Match($script:mod12Content, 'Private Function AI_CarregarModeloFallback[\s\S]*?End Function')

            $match.Success | Should Be $true

            $match.Value | Should Match 'AI_GetModeloFallback'

        }



        It 'Limita cada tentativa de uso da IA a 10 segundos' {

            $script:mod12Content | Should Match 'AI_STRUCT_TENTATIVA_TIMEOUT_SEC As Long = 10'

        }



        It 'IdentifyDocumentStructureWithAI tenta modelo fallback quando o principal falha' {

            $match = [regex]::Match($script:mod12Content, 'Public Function IdentifyDocumentStructureWithAI[\s\S]*?End Function')

            $match.Success | Should Be $true

            $match.Value | Should Match 'AI_CarregarModeloFallback'

            $match.Value | Should Match 'MontarJSONPayload\(modeloFallback'

        }



        It 'AI_ChamarAPI descarta resposta que excede o teto da tentativa' {

            $match = [regex]::Match($script:mod12Content, 'Private Function AI_ChamarAPI[\s\S]*?End Function')

            $match.Success | Should Be $true

            $match.Value | Should Match 'AI_STRUCT_TENTATIVA_TIMEOUT_SEC'

        }

    }

    Context 'Reducao de requisicoes HTTP - cache de resultado e circuit breaker' {

        It 'Declara AI_TentarReaproveitarEstrutura (cache sem HTTP)' {

            $script:mod12Content | Should Match '(?m)^Public Function AI_TentarReaproveitarEstrutura\(doc As Document\) As Boolean'

        }

        It 'Declara AI_EstruturaIndisponivel (circuit breaker)' {

            $script:mod12Content | Should Match '(?m)^Public Function AI_EstruturaIndisponivel\(\) As Boolean'

        }

        It 'Cache compara texto do documento E contagem de paragrafos' {

            $match = [regex]::Match($script:mod12Content, 'Public Function AI_TentarReaproveitarEstrutura[\s\S]*?End Function')

            $match.Success | Should Be $true

            $match.Value | Should Match 'MontarTextoDocumentoParaIA\(doc\)'

            $match.Value | Should Match 'aiCacheEstrutura\.paraCount'

            $match.Value | Should Match 'vbBinaryCompare'

        }

        It 'Cache reaplica indices e marca flags sem HTTP' {

            $match = [regex]::Match($script:mod12Content, 'Public Function AI_TentarReaproveitarEstrutura[\s\S]*?End Function')

            $match.Value | Should Match 'MarcarFlagsEstrutura'

            $match.Value | Should Match 'ValidarIndicesEstrutura'

        }

        It 'IdentifyDocumentStructureWithAI consulta o breaker ANTES de AI_ChamarAPI' {

            $script:mod12Content | Should Match '(?s)Public Function IdentifyDocumentStructureWithAI[\s\S]*?AI_EstruturaIndisponivel[\s\S]*?AI_ChamarAPI'

        }

        It 'Sucesso grava cache e fecha o circuit breaker' {

            $match = [regex]::Match($script:mod12Content, 'Public Function IdentifyDocumentStructureWithAI[\s\S]*?End Function')

            $match.Success | Should Be $true

            $match.Value | Should Match 'AI_SalvarCacheEstrutura'

            $match.Value | Should Match 'AI_FecharCircuitBreaker'

        }

        It 'Falhas abrem o circuit breaker' {

            $match = [regex]::Match($script:mod12Content, 'Public Function IdentifyDocumentStructureWithAI[\s\S]*?End Function')

            $match.Value | Should Match 'AI_AbrirCircuitBreaker'

        }

        It 'Janela do breaker e configuravel em minutos' {

            $script:mod12Content | Should Match 'AI_STRUCT_BREAKER_MIN As Long = 5'

        }

        It 'TestarEstruturaIADocumentoAtual ignora o circuit breaker' {

            $match = [regex]::Match($script:mod12Content, 'Public Sub TestarEstruturaIADocumentoAtual[\s\S]*?End Sub')

            $match.Success | Should Be $true

            $match.Value | Should Match 'aiBreakerIgnorarProxima = True'

        }

    }

    Context 'Remapeamento por ancoras - identificacao sem IA apos mutacoes' {

        It 'Declara AI_TentarRemapearEstrutura' {

            $script:mod12Content | Should Match '(?m)^Public Function AI_TentarRemapearEstrutura\(doc As Document\) As Boolean'

        }

        It 'Declara AI_SalvarEstruturaIdentificada (cache do caminho heuristico)' {

            $script:mod12Content | Should Match '(?m)^Public Sub AI_SalvarEstruturaIdentificada\(doc As Document\)'

        }

        It 'Remap e fail-safe: aborta sem titulo relocalizado' {

            $match = [regex]::Match($script:mod12Content, 'Public Function AI_TentarRemapearEstrutura[\s\S]*?End Function')

            $match.Success | Should Be $true

            $match.Value | Should Match 'reloc\(AI_IDX_TITULO\)'

            $match.Value | Should Match 'REMAP abortado - titulo nao relocalizado'

        }

        It 'Remap exige minimo de 2 ancoras relocalizadas' {

            $match = [regex]::Match($script:mod12Content, 'Public Function AI_TentarRemapearEstrutura[\s\S]*?End Function')

            $match.Value | Should Match 'relocCount < 2'

        }

        It 'Remap interpola ancoras nao relocalizadas' {

            $match = [regex]::Match($script:mod12Content, 'Public Function AI_TentarRemapearEstrutura[\s\S]*?End Function')

            $match.Value | Should Match 'AI_InterpolarPosicao'

        }

        It 'Remap valida indices antes de aplicar' {

            $match = [regex]::Match($script:mod12Content, 'Public Function AI_TentarRemapearEstrutura[\s\S]*?End Function')

            $match.Value | Should Match 'AI_RemapeValido'

        }

        It 'Remap atualiza o cache de resultado' {

            $match = [regex]::Match($script:mod12Content, 'Public Function AI_TentarRemapearEstrutura[\s\S]*?End Function')

            $match.Value | Should Match 'AI_SalvarCacheEstrutura'

        }

        It 'Relocalizacao aceita fragmentos de quebra (compatibilidade de prefixo)' {

            $script:mod12Content | Should Match 'AI_TextosCompativeis'

        }

        It 'Ancoras-fim de range estendem sobre continuacao da assinatura' {

            $script:mod12Content | Should Match 'AI_EstenderContinuacao'

        }

        It 'Validacao preserva a ordem relativa dos indices' {

            $match = [regex]::Match($script:mod12Content, 'Private Function AI_RemapeValido[\s\S]*?End Function')

            $match.Success | Should Be $true

            $match.Value | Should Match 'velho\(a\) < velho\(b\)'

        }

        It 'Assinaturas de ancora sao gravadas no cache' {

            $match = [regex]::Match($script:mod12Content, 'Private Sub AI_SalvarCacheEstrutura[\s\S]*?End Sub')

            $match.Success | Should Be $true

            $match.Value | Should Match 'AI_AssinaturaDe'

            $match.Value | Should Match 'aiCacheEstrutura\.ass\('

        }

    }

    Context 'Robustez a paragrafos vazios (espacamento antes/depois de elementos)' {

        It 'Declara AI_PAR_VAZIO_MARCADOR e AI_JANELA_PAR_VAZIOS' {

            $script:mod12Content | Should Match 'AI_PAR_VAZIO_MARCADOR As String = "<VAZIO>"'

            $script:mod12Content | Should Match 'AI_JANELA_PAR_VAZIOS As Long = 5'

        }



        It 'MontarTextoDocumentoParaIA marca paragrafos vazios com <VAZIO>' {

            $match = [regex]::Match($script:mod12Content, 'Private Function MontarTextoDocumentoParaIA[\s\S]*?End Function')

            $match.Success | Should Be $true

            $match.Value | Should Match 'AI_PAR_VAZIO_MARCADOR'

            $match.Value | Should Match 'Trim\$\('

        }



        It 'Prompt orienta a IA sobre paragrafos <VAZIO> e define a ementa' {

            $match = [regex]::Match($script:mod12Content, 'Private Function MontarPromptEstrutura[\s\S]*?End Function')

            $match.Success | Should Be $true

            $match.Value | Should Match 'nunca use um paragrafo <VAZIO>'

            $match.Value | Should Match 'logo apos o titulo'

            $match.Value | Should Match 'Todo intervalo deve comecar e terminar em paragrafos com texto'

        }



        It 'Declara funcoes de normalizacao para paragrafos vazios' {

            $script:mod12Content | Should Match '(?m)^Private Function AI_ParagrafoVazio\(doc As Document, ByVal idx As Long\) As Boolean'

            $script:mod12Content | Should Match '(?m)^Private Function AI_PrimeiroParagrafoComTexto\(doc As Document, _'

            $script:mod12Content | Should Match '(?m)^Private Function AI_AjustarIndiceNaoVazio\(doc As Document, ByVal idx As Long, _'

            $script:mod12Content | Should Match '(?m)^Private Function AI_AjustarIndiceUnico\(doc As Document, ByVal idx As Long\) As Long'

            $script:mod12Content | Should Match '(?m)^Private Function AI_RecuperarEmentaAposTitulo\(doc As Document\) As Long'

            $script:mod12Content | Should Match '(?m)^Private Sub AI_NormalizarIndicesEstrutura\(doc As Document\)'

        }



        It 'Ementa usa o primeiro paragrafo com texto do intervalo informado pela IA' {

            $match = [regex]::Match($script:mod12Content, 'Private Function ParsearRespostaEstruturaIA[\s\S]*?End Function')

            $match.Success | Should Be $true

            $match.Value | Should Match 'ementaIni = AI_ExtrairIndiceUnico\(content, "ementa"\)'

            $match.Value | Should Match 'ementaFim = AI_ExtrairArrayUltimo\(content, "ementa"\)'

            $match.Value | Should Match 'ementaParaIndex = AI_PrimeiroParagrafoComTexto\(doc, ementaIni, ementaFim\)'

        }



        It 'IdentifyDocumentStructureWithAI normaliza indices apos o parse e antes da validacao' {

            $match = [regex]::Match($script:mod12Content, 'Public Function IdentifyDocumentStructureWithAI[\s\S]*?End Function')

            $match.Success | Should Be $true

            $match.Value | Should Match '(?s)ParsearRespostaEstruturaIA[\s\S]*?AI_NormalizarIndicesEstrutura doc[\s\S]*?ValidarIndicesEstrutura\(doc\)'

        }



        It 'Ementa nao identificada e recuperada apos o titulo' {

            $match = [regex]::Match($script:mod12Content, 'Private Sub AI_NormalizarIndicesEstrutura[\s\S]*?End Sub')

            $match.Success | Should Be $true

            $match.Value | Should Match 'ementaParaIndex = 0'

            $match.Value | Should Match 'AI_RecuperarEmentaAposTitulo\(doc\)'

        }



        It 'Ementa nao encontrada pela IA executa o fallback heuristico da indexacao da ementa' {

            $match = [regex]::Match($script:mod12Content, 'Private Sub AI_NormalizarIndicesEstrutura[\s\S]*?End Sub')

            $match.Success | Should Be $true

            # Quando a IA nao encontra o elemento Ementa, o fallback heuristico
            # da funcao de indexacao da ementa (FindEmentaParagraphIndex) deve
            # ser executado e o resultado usado como indice
            $match.Value | Should Match '(?s)If ementaParaIndex = 0 Then\s+[\s\S]*?ementaParaIndex = FindEmentaParagraphIndex\(doc\)'

            # Executado ANTES da recuperacao posicional complementar
            $match.Value | Should Match '(?s)FindEmentaParagraphIndex\(doc\)[\s\S]*?AI_RecuperarEmentaAposTitulo\(doc\)'

            # Guarda: a ementa nunca e o proprio titulo
            $match.Value | Should Match 'ementaParaIndex = tituloParaIndex'

        }



        It 'Inicios de intervalo avancam e fins recuam sobre paragrafos vazios' {

            $match = [regex]::Match($script:mod12Content, 'Private Sub AI_NormalizarIndicesEstrutura[\s\S]*?End Sub')

            $match.Success | Should Be $true

            $match.Value | Should Match 'AI_AjustarIndiceNaoVazio\(doc, vocativoStartIndex, True\)'

            $match.Value | Should Match 'AI_AjustarIndiceNaoVazio\(doc, vocativoEndIndex, False\)'

            $match.Value | Should Match 'AI_AjustarIndiceNaoVazio\(doc, assinaturaStartIndex, True\)'

            $match.Value | Should Match 'AI_AjustarIndiceNaoVazio\(doc, assinaturaEndIndex, False\)'

        }



        It 'Recuperacao da ementa e limitada pelo vocativo/corpo' {

            $match = [regex]::Match($script:mod12Content, 'Private Function AI_RecuperarEmentaAposTitulo[\s\S]*?End Function')

            $match.Success | Should Be $true

            $match.Value | Should Match 'vocativoStartIndex - 1'

            $match.Value | Should Match 'corpoStartIndex - 1'

        }

    }

}