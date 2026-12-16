## v11.4.0 — Z7 StdProposers

### Novas features de analise e manipulacao de texto (indicacoes e requerimentos)

- **Padronizacao das indicacoes (`Mod_08_Ementa.bas`)**: `ProcessEmentaIndicacao` reescrito — todas as ementas de indicacoes passam a iniciar com "Indica ao Poder Executivo Municipal...", abrangendo as variantes "Indica/Sugere ao DAE" (agora explicitando ", por intermédio do DAE,") e as referencias nominais ao Prefeito Rafael Piovezan ("Indica ao Prefeito Municipal Rafael Piovezan...", "Indica ao Prefeito Rafael Piovezan...") e construcoes iniciadas por "Sugere ao". Nova rotina `RemoveTrailingMunicipioFromBody` remove a expressao "neste municipio" do corpo da indicacao (novos helpers `RemoveMunicipioSuffixFromText` e `FindEmentaParagraphForMunicipioCleanup`), preservando a justificativa; a limpeza da ementa ja existia.
- **Conferencia do vocativo e do corpo das indicacoes (`Mod_13_EmentaCoherence.bas` + `Mod_04_Main.bas`)**: novas rotinas `CheckIndicacaoRequiredOpening` e `ShowIndicacaoRequiredOpeningWarning` validam o vocativo ("Excelentissimo Senhor Prefeito Municipal,") e o inicio do corpo ("Nos termos do Art. 108 do Regimento Interno desta Casa de Leis..."). Fora do padrao, o sistema exibe AVISO — a correcao nunca e automatica; o usuario analisa e corrige manualmente, preservando o conteudo original. Novo helper `ECH_RemoveAccents` para comparacao insensivel a acentuacao.
- **Padronizacao dos requerimentos de informacoes (`Mod_08_Ementa.bas` + `Mod_03_Pipeline.bas`)**: nova rotina `ProcessEmentaRequerimentoInformacoes` identifica documentos REQUERIMENTO com ementa de pedido de informacoes enderecada ao Prefeito Municipal (`HasPrefeitoAddressNearEnd`) e ajusta o inicio da ementa para "Requer informações ao Poder Executivo Municipal...", evitando duplicidade quando ja padronizada e preservando o restante da ementa, o corpo e o enderecamento. Integrada ao pipeline nas duas passagens, junto de `RemoveTrailingMunicipioFromBody`.
- **Novos contratos de teste** em `tests/VBA.Tests.ps1` para as tres features (padronizacao de ementas, validacao com aviso e wiring do pipeline).
- Versao 11.4.0 alinhada em VERSION e Z7_STDPROPOSERS_VERSION.

---

## v11.3.5 — Z7 StdProposers

### Correcoes

- **"Compilar erro em modo oculto: Mod_14_AIConfig" eliminado**: o VBA rejeita declaracoes de nivel de modulo depois de um procedimento ("Somente comentarios podem aparecer apos End Sub, End Function ou End Property"), e `Mod_14_AIConfig.bas` declarava `Public Const AI_MODELS_CONFIG` e as constantes de modelos DEPOIS de `End Function` — o modulo inteiro deixava de compilar no carregamento do complemento. As constantes foram movidas para a secao de declaracoes (antes do primeiro procedimento).
- Causa confirmada com reprodutor minimo no Word (erro de compilacao reproduzido com a versao antiga; versao corrigida compila e executa em instancia limpa) e texto exato do dialogo capturado.
- **Novo contrato de teste anti-regressao** (`tests/Encoding.Tests.ps1`): nenhum `.bas` pode conter `Const/Dim/Type/Enum/Declare` em nivel de modulo apos o primeiro procedimento.
- Versao 11.3.5 alinhada em VERSION e Z7_STDPROPOSERS_VERSION.

---

## v11.3.4 — Z7 StdProposers

### Correcoes

- **Limpeza dos modulos legados do Normal.dotm funciona (instaladores online e local)**: o `FileName` que o Word reporta para o projeto do Normal nao confere com `NormalTemplate.FullName` (na pratica, um caminho incompleto e sem extensao, a partir do diretorio corrente do processo — ex. `C:\WINDOWS\system32\Normal`), entao o match por igualdade exata nunca encontrava o projeto e a limpeza era pulada com "Projeto VBA do Normal.dotm inacessivel". O novo `Get-NormalVbProject` localiza o projeto por `NormalTemplate.VBProject` e, em cascata, por FileName completo, pela folha do caminho (sem extensao) ou pelo nome do projeto ("Normal"), inicializando o VBE de sessoes novas com um documento temporario (que devolviam colecoes vazias).
- Validado contra o estado real da maquina: o projeto do Normal e localizado e os 15 `Mod_*` legados sao corretamente apontados para remocao.
- Versao 11.3.4 alinhada em VERSION e Z7_STDPROPOSERS_VERSION.

---

## v11.3.3 — Z7 StdProposers

### Correcoes

- **Reinstalacao/atualizacao do complemento funciona (instaladores online e local)**: a sessao do Word criada para o build carrega o `Z7_StdProposers.dotm` existente da pasta STARTUP como complemento global e mantem o arquivo com escrita negada — o backup (leitura) passava, mas a copia do novo complemento falhava com "o arquivo esta sendo usado por outro processo". A publicacao em STARTUP agora acontece apenas com o Word totalmente fechado (`Ensure-WordProcessesClosed`), com `Copy-FileWithRetry` (5 tentativas) para handles liberados com atraso pelo Windows.
- Publicacao em duas fases explicitas: compilacao em staging (sem alterar nada na maquina em caso de falha) e publicacao pos-fechamento; a remocao (`-Uninstall`) tambem opera apenas com o Word fechado.
- Versao 11.3.3 alinhada em VERSION e Z7_STDPROPOSERS_VERSION.

---

## v11.3.2 — Z7 StdProposers

### Correcoes

- **Barra de acesso rapido agora persiste apos a instalacao (instaladores online e local)**: o Word regrava `%LOCALAPPDATA%\Microsoft\Office\Word.officeUI` ao encerrar, com o estado de QAT carregado na abertura — a gravacao anterior acontecia com a sessao do Word ainda ativa e era descartada na saida. A barra so e gravada apos o fechamento total do Word (`Ensure-WordProcessesClosed`: espera a saida natural e encerra apenas processos `WINWORD` residuais em segundo plano; um Word com janela visivel nunca e morto).
- **Arquivo gravado no formato interno do Word**: o wrapper de exportacao `<mso:cmd .../>` e removido antes da gravacao (formato real mantido pelo Word, verificado em `Word.officeUI` reais), com verificacao de leitura apos a gravacao para detectar descarte imediato.
- Mesma protecao na remocao (`-Uninstall`/`-RestoreQat`): gravacoes em arquivos do Word ocorrem apenas com o Word fechado.
- Versao 11.3.2 alinhada em VERSION e Z7_STDPROPOSERS_VERSION.

---

## v11.3.1 — Z7 StdProposers

### Barra de acesso rapido (Word.officeUI)

- **`dist/word_ui.exportedUI` atualizado**: novo botao `AI_ProtegerChave` (captura da chave OpenRouter, icone `AdpPrimaryKey`) no lugar de `Configuracoes`; icone de `Corrigir Selecao com IA` ajustado (`FontSchemes`). Os instaladores (local e online) passam a publicar esta versao da barra.
- Versao 11.3.1 alinhada em VERSION e Z7_STDPROPOSERS_VERSION.

---

## v11.3.0 — Z7 StdProposers

### Instalador online standalone

- **Novo `scripts/Install-Z7StdProposers-Online.cmd`**: arquivo `.cmd` unico e auto-suficiente para instalar o complemento em qualquer maquina com Word, sem clonar/extrair o repositorio. O script baixa do GitHub os arquivos necessarios (`source/main/Mod_*.bas`, `dist/word_ui.exportedUI`, `dist/assets/stamp.png`), compila o `Z7_StdProposers.dotm` via automacao COM do Word e executa a instalacao completa no perfil do usuario: complemento na pasta STARTUP, barra de acesso rapido, imagem de cabecalho (`%LOCALAPPDATA%\Z7\Apps\Z7_StdProposers\assets\stamp.png`, exigida por `GetHeaderImagePath`) e limpeza dos modulos `Mod_*` legados do `Normal.dotm` (com backup previo).
- **Mesmos modos do instalador local**: `-CheckOnly` (inclui verificacao de acesso ao GitHub), `-BuildOnly` (`-OutputPath`), `-Uninstall` (`-PurgeKey`, `-RestoreQat`), `-NoQat`, `-KeepNormalModules`; acrescidos `-Repo`/`-Branch` (forks e tags) e `-KeepDownload` (preserva os downloads em `%TEMP%` para diagnostico).
- **Validacao do payload baixado**: cada `.bas` e conferido (`Attribute VB_Name`), a UI (contem `customUI`) e a imagem (assinatura PNG); download com repeticao, TLS 1.2 e proxy do sistema. Falha critica (modulos ausentes) aborta sem alterar a maquina.
- **Fechamento do Word integrado (instaladores online e local)**: quando o Word esta aberto — inclusive processos `WINWORD` residuais em segundo plano, que bloqueavam o instalador — o usuario e instruido por um aviso destacado a SALVAR todo o trabalho e, apos confirmacao (digite `SIM`), o Word e encerrado forcadamente (`Stop-Process -Force`, com espera pela liberacao dos arquivos). Cancelamento interativo nao altera nada na maquina. Modo automatico: `-CloseWord` (sem confirmacao). Aplicado nas fases de instalacao e remocao.
- **Novos contratos de teste** em `tests/Installer.Tests.ps1` para o instalador online (download via GitHub, ausencia de elevacao/`HKLM`, deploy em STARTUP + `stamp.png`, build via `VBComponents.Import` com conversao CP1252, payload embutido sintaticamente valido).
- **Repositorio GitHub sincronizado** com todos os arquivos necessarios ao instalador online (`source/main/Mod_*.bas`, `dist/word_ui.exportedUI`, `dist/assets/stamp.png`), permitindo a instalacao direta em qualquer maquina com Word a partir de um unico `.cmd`.
- Versao 11.3.0 alinhada em VERSION e Z7_STDPROPOSERS_VERSION.

---

## v11.1.0 — Z7 StdProposers

### Complemento instalavel do Word (add-in)

- **Projeto convertido em complemento global do Word**: os modulos `Mod_*.bas` sao compilados em `Z7_StdProposers.dotm`, instalado na pasta STARTUP do usuario (`%APPDATA%\Microsoft\Word\STARTUP`) e carregado automaticamente pelo Word em toda sessao (visivel em Arquivo > Opcoes > Suplementos).
- **Novo instalador sem privilegios administrativos**: `scripts/Install-Z7StdProposers.ps1` (com wrapper `scripts/Install-Z7StdProposers.cmd`) compila o `.dotm` a partir de `source/main/` via automacao COM do Word, habilita "Confiar no acesso ao modelo de objeto do projeto VBA" em HKCU, instala a barra de acesso rapido (`dist/word_ui.exportedUI`) e remove (com backup previo) os modulos `Mod_*` legados do `Normal.dotm`, evitando macros duplicadas. Modos: `-CheckOnly`, `-BuildOnly` (gera `dist/Z7_StdProposers.dotm`), `-Uninstall` (`-PurgeKey` para apagar a chave API DPAPI; `-RestoreQat` para restaurar a barra anterior), `-NoQat`, `-KeepNormalModules`.
- **Caminho legado preservado**: a macro `InstalarModulosZ7` (`Mod_15_Installer.bas`) continua disponivel para atualizacao manual via `Normal.dotm`.
- **Novos contratos de teste**: `tests/Installer.Tests.ps1` valida ausencia de elevacao de privilegios (somente HKCU/APPDATA), deploy na pasta STARTUP, build via `VBComponents.Import` com conversao CP1252 e os modos do instalador.
- Versao 11.1.0 alinhada em VERSION e Z7_STDPROPOSERS_VERSION.

---

## v11.0.0 — Z7 StdProposers

### Reestruturacao (100% VBA)

- **Projeto convertido integralmente para VBA nativo**: eliminado todo o codigo, dependencias e integracoes em Python. O projeto agora e autonomo e executa exclusivamente dentro do ambiente do Office, sem chamar scripts ou executaveis externos.
- **Remocao completa do chat_ia** (Chat com IA - Leia): aplicativo, testes, artefatos dist/ e integracoes relacionadas removidos. O botao correspondente saiu da QAT (word_ui.exportedUI).
- **Remocao do app config_prompt**: a configuracao de IA (chave API, modelos, prompt de correcao gramatical) passou a viver em strings simples do novo modulo Mod_14_AIConfig.bas, com dialogo nativo de consulta (ConfigurarPrompt em Mod_06_WordMacro.bas).
- **Novo modulo Mod_15_Installer.bas**: instalador/normalizador 100% VBA (InstalarModulosZ7 com backup do Normal.dotm + VBComponents.Import; NormalizarEncodingBas para CP1252), substituindo os antigos utilitarios externos de importacao e encoding.
- Mod_11_RevisionText.bas / Mod_12_AIStructure.bas: removidos DPAPI (CryptUnprotectData) e leitura de arquivos externos; chave, modelos e prompt obtidos de Mod_14_AIConfig.
- ExecutarInstalador (Mod_07_Formatting.bas) agora delega ao instalador nativo (sem cmd.exe/installer.cmd).
- Garantias anti prompt-injecao preservadas (envelope de dados + guard em codigo, sem remocao).
- Testes: suites Python removidas; contratos de import/encoding redirecionados para Mod_15_Installer.bas; novo teste de integridade (projeto sem arquivos Python).

### Sincronizacao de Versao

- Versao 11.0.0 alinhada em VERSION e Z7_STDPROPOSERS_VERSION (Mod_01_Infrastructure.bas)

### Seguranca da Chave API (DPAPI)

- **Chave API protegida com DPAPI do Windows**: a chave OpenRouter deixou de existir como constante em texto puro (`AI_API_KEY`). Agora e cifrada com o DPAPI (Data Protection API) do proprio Windows (`crypt32.dll`, acessada via `Declare` em `Mod_14_AIConfig.bas` — sem executaveis externos) e persistida apenas como blob cifrado no Registro do usuario atual (`HKCU\Software\VB and VBA Program Settings\Z7_StdProposers\AI`).
- **Novas macros em Mod_14_AIConfig**: `AI_ProtegerChave` (instalacao: pede a chave, cifra e grava), `AI_DefinirChave`, `AI_LimparChave`. `AI_GetAPIKey` descriptografa somente em memoria, no momento do uso; `AI_APIKeyConfigurada` indica se ha chave utilizavel.
- O blob e inutilizavel fora da conta de Windows que o gerou (vinculo por usuario/mquina, com entropia propria do aplicativo).
- Mensagens de `Mod_06`/`Mod_11`/`Mod_12` atualizadas para orientar a macro `AI_ProtegerChave`; contratos de teste e documentacao (README, `.clinerules/02` e `04`) sincronizados.

### Limpeza de Codigo

- **Remocao de elementos em desuso**: eliminados procedimentos, constantes e tipos sem uso em todo o projeto. Destaques: deteccao de padroes CPF/RG (`ContainsCPFPattern`, `ContainsRGPattern`); cluster LGPD/dados sensiveis de Mod_10 (`CheckSensitiveData`, `CheckDocumentIdentifiers` e validadores `IsValidCPF`/`IsValidCNPJ`/`IsLuhnValid`/contadores auxiliares); rotinas de backup/restore de listas e paragrafos centralizados (`BackupListFormats`, `RestoreListFormats`, `BackupCenteredParagraphs`, `RestoreCenteredParagraphs`, `CleanupCenteredParaBackup` e tipos `ListFormatInfo`/`CenteredParaInfo`); macros orfas (`ComentarElementosPropositura`, `TesteEspacoData`, `AbrirReadme`, `ConfirmarDesfazerPadronizacao`, `NotificarDesfazerPadronizacao`, `GetElementInfo`, `SafeFindReplace`, `SafeSetParagraphFormat`, `FormatFirstParagraph`, `FormatNumberedParagraphsIndent`, `FormatBulletedParagraphsIndent`, `RemovePageBreaks`, `GetSafeUserName`, `GetZ7StdProposersDataPath`, `IsTituloElement`, `IsEmentaElement`, `IsAssinaturaStart`) e constantes/ajustes orfaos (`PARAGRAPH_MIN_LENGTH`, `REQUIRED_STRING`, `TITULO_MIN_LENGTH`, `PLENARIO_TEXT`, `ASSINATURA_*`, `MAX_RETRY_ATTEMPTS`, `RETRY_DELAY_MS`, `CountDigitsInString` entre outros).
- **Arquivos orfaos removidos**: `tests/Helpers/Encoding-Validator.ps1`, `tests/ProjectProtection.psm1` e `mcp/chrome.go` (sem referencias em workflows, scripts ou documentacao).
- Contratos de teste e documentacao atualizados para o conjunto vivo de funcoes (guard multi-linha).

---
## v10.8.1 — Z7 StdProposers

### Correcoes

- **Instalacao de dependencias completa**: `install_requirements.bat` agora instala a partir de `requirements.txt` — a lista hardcoded anterior omitia `certifi`, `Pillow` e `pydantic`, causando `No module named 'openai'` (e afins) no fallback `pyw -3` dos apps de IA
- `certifi` adicionado a `ai/requirements.txt` (dependencia de runtime usada para SSL em ambiente congelado)
- `_APP_VERSION` sincronizado em `config_prompt.py` e `chat_ia.py` (estava defasado em 10.7.0)

### Word.officeUI

- `word_ui.exportedUI`: labels atualizados na QAT (Padronizar Propositura, Corrigir Selecao com IA, Chat com IA — Leia) e controles reordenados

### Sincronizacao de Versao

- Versao 10.8.1 alinhada em `VERSION`, `Z7_STDPROPOSERS_VERSION` (`Mod_01_Infrastructure.bas`) e `_APP_VERSION` (`config_prompt.py` e `chat_ia.py`)

---

## v10.8.0 — Z7 StdProposers

### Melhorias

- Fallback de indexacao da ementa em `Mod_12_AIStructure.bas`
- Prompts de IA atualizados
- Chat IA sem botao de configuracoes (configuracoes centralizadas no app Configurar Prompt)
- `word_ui.exportedUI`: botao Configuracoes na QAT do Word

### Sincronizacao de Versao

- Versao 10.8.0 alinhada em `VERSION` e `Z7_STDPROPOSERS_VERSION` (`Mod_01_Infrastructure.bas`)

---

## v10.7.1 — Z7 StdProposers

### Correcoes

- Resiliencia de formatacao com campos do Word (corrige erro 4608) em `Mod_03_Pipeline.bas` e `Mod_07_Formatting.bas`
- Novos contratos em `VBA.Tests.ps1` para campos e formatacao

### Sincronizacao de Versao

- Versao 10.7.1 alinhada em `VERSION` e `Z7_STDPROPOSERS_VERSION` (`Mod_01_Infrastructure.bas`)

---

## v10.7.0 — Z7 StdProposers

### Modelos de IA Padrao

- **Primary:** `openai/gpt-oss-safeguard-20b` (antes: `nvidia/nemotron-3-ultra-550b-a55b:free`)
- **Fallback:** `meta-llama/llama-3.1-8b-instruct` (antes: `google/gemma-4-31b-it:free`)
- Defaults atualizados em `chat_ia.py` (`_DEFAULT_MODEL`/`_FALLBACK_MODEL`), `config_prompt.py` (`load_ai_model`/`load_fallback_model` e exemplos da UI), `Mod_11_RevisionText.bas` (`MODELO_IA_DEFAULT`/`MODELO_IA_FALLBACK_DEFAULT`) e `Mod_12_AIStructure.bas` (`AI_STRUCT_DEFAULT_MODEL`/`AI_STRUCT_DEFAULT_FALLBACK_MODEL`)

### Importacao de Modulos VBA

- **Diagnostico de "Too many line continuations" (COM 0x800A9D00)** em `import_bas_to_normal.py`: mensagem acionavel aponta a linha da instrucao ofensora (instrucao com mais de 24 continuacoes '_')
- `MontarPromptEstrutura` (`Mod_12_AIStructure.bas`) dividido em multiplas atribuicoes para respeitar o limite do parser VBA de 25 linhas fisicas por instrucao

### Testes

- Contratos atualizados para os novos defaults de modelo (`test_config_prompt.py`, `VBA.Tests.ps1`, `VBA-AIStructure.Tests.ps1`)
- Novo contrato de encoding: nenhuma instrucao `.bas` excede 24 continuacoes de linha (`Encoding.Tests.ps1`)
- Novos testes de diagnostico de import em `test_import_bas_to_normal.py`

### Sincronizacao de Versao

- Versao 10.7.0 alinhada em `VERSION`, `Z7_STDPROPOSERS_VERSION` (`Mod_01_Infrastructure.bas`) e `_APP_VERSION` (`config_prompt.py` e `chat_ia.py`)

---

## v10.6.1 — Z7 StdProposers

### Correcoes

- **Identificacao de estrutura via IA robusta a paragrafos vazios (espaco entrelinhas antes e/ou depois de um paragrafo)**: a ementa deixava de ser identificada quando o documento tinha linhas em branco em volta do paragrafo. Correcao em `Mod_12_AIStructure.bas` com 4 camadas de defesa:
  - paragrafos vazios (linhas em branco, apenas espacos/tabs/espacos nao separaveis ou quebras manuais) agora sao enviados a IA marcados como `<VAZIO>` (`MontarTextoDocumentoParaIA`)
  - prompt de estrutura ganhou regras explicitas: `<VAZIO>` e espacamento visual e nunca limite de elemento; ementa e o paragrafo logo apos o titulo ignorando vazios; todo intervalo comeca e termina em paragrafo com texto
  - a ementa usa o intervalo `[primeiro,ultimo]` informado pela IA e escolhe o primeiro paragrafo COM TEXTO dentro dele (`AI_PrimeiroParagrafoComTexto`)
  - nova normalizacao pos-parse (`AI_NormalizarIndicesEstrutura`): inicios de intervalo avancam e fins recuam sobre paragrafos vazios; indices unicos vao para o paragrafo com texto mais proximo; ementa ainda nao identificada e recuperada deterministicamente como o primeiro paragrafo com texto apos o titulo (`AI_RecuperarEmentaAposTitulo`), limitada por vocativo/corpo

### Testes

- Novo contexto em `VBA-AIStructure.Tests.ps1` (8 contratos): marcador `<VAZIO>`, regras do prompt, funcoes de normalizacao, resolucao da ementa por intervalo, ordem parse -> normalizacao -> validacao, recuperacao da ementa e limites da busca

### Sincronizacao de Versao

- Versao 10.6.1 alinhada em `VERSION`, `Z7_STDPROPOSERS_VERSION` (`Mod_01_Infrastructure.bas`) e `_APP_VERSION` (`config_prompt.py` e `chat_ia.py` — que estavam defasados em 10.2.4)

---

## v10.2.4 — Z7 StdProposers

### Padronizacao de Espacamento e Recuos

- **1 linha em branco acima e abaixo da Ementa e do Titulo da Justificativa** (antes 2): `ForceEmentaSpacing`, `ForceJustificativaTitleSpacing`, `InsertJustificativaBlankLines`, `AddSpecialElementsSpacing` e `FormatSecondParagraph` ajustados; a regra de 2 linhas permanece apenas em volta da Data (`ForceDataSpacing`, `GarantirEspacoAbaixoDaData`, `NormalizarLinhasEmBranco`) e do Plenario
- **Zonas protegidas de 2 linhas** (`IsTwoBlankLinesZone` em `RemoverLinhasEmBrancoExtras`) agora cobrem apenas os blocos acima/abaixo da Data (ementa e titulo da justificativa usam a regra padrao de 1 linha)
- **Recuo de primeira linha dos paragrafos 2-4 apos a Ementa: 2 cm** (antes 2,5 cm) em `FormatPostEmentaBodyParagraphs`

### Testes

- Contratos atualizados em `VBA.Tests.ps1` para as contagens exatas (1 linha na ementa/titulo da justificativa; 2 em volta da Data), com guardas contra regressao para a regra antiga de 2 linhas
- Novos contratos de recuo de primeira linha de 2 cm (inclusive ausencia de `CentimetersToPoints(2.5)` em todos os modulos)

### Sincronizacao de Versao

- Versao 10.2.4 alinhada em `VERSION`, `Z7_STDPROPOSERS_VERSION` (`Mod_01_Infrastructure.bas`) e `_APP_VERSION` (`config_prompt.py` e `chat_ia.py`)

---

## v10.2.3 — Z7 StdProposers

### Release Estavel

- Consolidacao estavel de tudo desde a v10.0.0 (ultima release publica): coerencia Ementa x Corpo (Mod_13), normalizacao de linhas em branco, novos modelos de IA padrao, botoes inferiores do config_prompt sempre visiveis e performance do pipeline
- Build dos executaveis via PyInstaller (`chat_ia`, `config_prompt`, `import_bas_to_normal`) e publicacao dos artefatos no GitHub Releases

### Sincronizacao de Versao

- Versao 10.2.3 alinhada em `VERSION`, `Z7_STDPROPOSERS_VERSION` (`Mod_01_Infrastructure.bas`) e `_APP_VERSION` (`config_prompt.py` e `chat_ia.py`)

---

## v10.2.2 — Z7 StdProposers

### Performance do Pipeline (equivalente, sem mudanca funcional)

- **Espacamento de paragrafos em lote** (`RemoverLinhasEmBrancoExtras`): `doc.Content.ParagraphFormat` aplica as 4 propriedades de espacamento em 1 range (4 chamadas COM no total, em vez de 4 por paragrafo). Fallback por paragrafo em caso de erro, preservando o comportamento original
- **Remocao de blocos de linhas vazias em uma unica delecao de range** (`RemoverLinhasEmBrancoExtras` e `NormalizarLinhasEmBranco`): 1 repaginacao do Word por bloco excedente, em vez de 1 por paragrafo; loop original mantido como fallback. Semantica preservada (mesmos paragrafos removidos, mesmas zonas protegidas de 2 linhas)
- **Checagem de conteudo visual apenas quando o texto e vazio** (`IsBlankParagraphForCleanup`, `EhLinhaVaziaZ7`, `RemoveBlankLinesBefore/After`): o `And` do VBA nao faz curto-circuito e a funcao percorria `ShapeRange` (com excecao COM) ate para paragrafos com texto
- **Identificacao de estrutura (IA) sem duplicacao**: `BuildParagraphCache` ganhou `Optional refreshStructure`; o rebuild de cache apos delecoes usa `refreshStructure:=False` (a estrutura ja foi identificada para o mesmo texto), eliminando 1 chamada de IA por execucao do pipeline

### Testes

- Novos contratos em `VBA.Tests.ps1`: espacamento em lote com fallback, remocao em bloco unico e ausencia de re-identificacao redundante

### Sincronizacao de Versao

- Versao 10.2.2 alinhada em `VERSION`, `Z7_STDPROPOSERS_VERSION` (`Mod_01_Infrastructure.bas`) e `_APP_VERSION` (`config_prompt.py` e `chat_ia.py`)

---

## v10.2.1 — Z7 StdProposers

### Correcoes

- **Botoes inferiores do `config_prompt.py` sempre visiveis**: corrigida a ordem de `pack` da janela principal — rodape e barra de botoes agora sao empacotados **antes** da area de texto expansivel (`text_container`), que passa a encolher (via scrollbar) quando o conteudo nao cabe. Antes, a altura pedida da area de texto era alocada primeiro e empurrava os botoes para fora da janela em telas menores ou com escalonamento de DPI/fontes (sendo necessario redimensionar para ve-los)
- **Largura minima dinamica**: o `minsize` da janela principal passa a respeitar a largura natural da barra de botoes (evita corte horizontal dos botoes ao estreitar a janela)
- **Dialogo "API de IA (OpenRouter)" (520x620 fixo)**: mesma correcao de ordem de pack — "Limpar/Testar/Salvar" e "OpenRouter Keys" agora reservam espaco antes da area "SAIDA" expansivel
- Teste de regressao `TestLayoutPackingOrder` em `tests/python/test_config_prompt.py`

### Sincronizacao de Versao

- Versao 10.2.1 alinhada em `VERSION`, `Z7_STDPROPOSERS_VERSION` (`Mod_01_Infrastructure.bas`) e `_APP_VERSION` (`config_prompt.py` e `chat_ia.py`)

---

## v10.2.0 — Z7 StdProposers

### Modelos de IA Padrao

- **Primary:** `inclusionai/ling-3.0-flash-sante:free` (antes: `google/gemini-2.5-flash` em Python e `deepseek/deepseek-v4-pro` em VBA)
- **Fallback:** `dots-studio/dots-3-note-preview:free` (antes: `openai/gpt-oss-20b`)
- Defaults atualizados em `chat_ia.py` (`_DEFAULT_MODEL`/`_FALLBACK_MODEL`), `config_prompt.py` (`load_ai_model`/`load_fallback_model` e exemplos da UI), `Mod_11_RevisionText.bas` (`MODELO_IA_DEFAULT`) e `Mod_12_AIStructure.bas` (`AI_STRUCT_DEFAULT_MODEL`)
- Contratos de teste atualizados para os novos defaults (`test_config_prompt.py`)

### Sincronizacao de Versao

- Versao 10.2.0 alinhada em `VERSION`, `Z7_STDPROPOSERS_VERSION` (`Mod_01_Infrastructure.bas`) e `_APP_VERSION` (`config_prompt.py` e `chat_ia.py`)

---

## v10.1.0 — Z7 StdProposers

### Novos Recursos

- **Nova rotina `Mod_13_EmentaCoherence.bas` — Coerência Ementa x Corpo**: compara a ementa com o corpo (dispositivo) e avisa sobre divergências de **endereço** (logradouro da ementa ausente no corpo), **número** (2+ dígitos ausentes no corpo) e **assunto** (ementa e corpo tratam de assuntos diferentes). Somente leitura, comparação local (sem IA/rede). Entrypoints: `CheckEmentaCoherence`, `ShowEmentaCoherenceWarning`, `VerificarCoerenciaEmenta` (manual) e `TestarCoerenciaEmenta` (autoteste)
- **`PadronizarDocumentoMain` integra o Mod_13**: `CheckEmentaCoherence` roda após a construção do cache de parágrafos; o aviso pendente é exibido uma única vez ao final do pipeline (`ShowEmentaCoherenceWarning`)
- **2 linhas em branco abaixo da Data** (`GarantirEspacoAbaixoDaData`): garante exatamente 2 linhas entre a Data e o bloco de assinatura, quando há conteúdo depois dela

### Correcoes / Padronizacao de Espacamento

- **`NormalizarLinhasEmBranco` (nova) roda ANTES das garantias zonais** (`ForceDataSpacing` / `ForceJustificativaTitleSpacing` / `ForceEmentaSpacing`): a normalização generalizada de linhas puladas (máx. 1; máx. 2 em volta da Data) não desfaz mais os espaçamentos de 2 linhas das zonas especiais (ementa, título da justificativa e data)
- `NormalizarLinhasEmBranco` recarrega a estrutura (`IdentifyDocumentStructure`) quando remove parágrafos (regra de invalidação de índices)

### Seguranca / Undo

- Comentários críticos de segurança do `Cleanup` restaurados (ScreenRefresh dentro do grupo de undo; `EndCustomRecord` como última operação possível; suporte a "Repetir" (F4) intencionalmente não implementado)
- `TesteEspacoData` deixa de inserir parágrafo silenciosamente: a mutação de teste agora pede confirmação

### Testes

- Nova suite `VBA-EmentaCoherence.Tests.ps1` (registrada como `Run-Tests.ps1 -TestSuite VBA-EmentaCoherence`)
- Contratos atualizados: presença do `Mod_13_EmentaCoherence.bas` nos módulos esperados e ordem da normalização de linhas antes das garantias zonais

### Sincronizacao de Versao

- Versao 10.1.0 alinhada em `VERSION`, `Z7_STDPROPOSERS_VERSION` (`Mod_01_Infrastructure.bas`) e `_APP_VERSION` (`config_prompt.py` e `chat_ia.py`)

---

## v10.0.0 — Z7 StdProposers

### Correcoes / Padronizacao de Espacamento

- **2 linhas em branco também abaixo do Título da Justificativa**: a zona entre o título "Justificativa:" e o seu corpo agora fica com **exatamente 2 linhas em branco** (as demais zonas permanecem como na v9.10.0: acima/abaixo da ementa, acima do título da justificativa e acima da data)
- `ForceJustificativaTitleSpacing` agora garante 2 linhas **acima e abaixo** do título; `RemoverLinhasEmBrancoExtras` passa a proteger também o bloco de vazios abaixo do título da justificativa

### Testes

- Testes de contrato atualizados: `ForceJustificativaTitleSpacing` valida acima **e** abaixo; zona protegida abaixo do título validada em `RemoverLinhasEmBrancoExtras`

### Sincronizacao de Versao

- Versao 10.0.0 alinhada em `VERSION`, `Z7_STDPROPOSERS_VERSION` (`Mod_01_Infrastructure.bas`) e `_APP_VERSION` (`config_prompt.py` e `chat_ia.py`)

---


## v9.10.0 — Z7 StdProposers

### Correcoes / Padronizacao de Espacamento

- **2 linhas em branco nas zonas especiais ao final da formatação**: ficam **exatamente 2 linhas em branco** acima da **Data**, acima do **Título da Justificativa** e acima e abaixo da **Ementa** (antes ficava apenas 1 em todos os casos)
- **`RemoverLinhasEmBrancoExtras` com zonas protegidas**: a padronização generalizada de linhas puladas mantém no máximo 1 linha vazia consecutiva, mas no máximo **2** nas zonas protegidas (acima/abaixo da ementa, acima do título da justificativa, acima da data)
- **Garantia final pós-padronização** (`PadronizarDocumentoMain`): `ForceDataSpacing`, `ForceJustificativaTitleSpacing` e `ForceEmentaSpacing` rodam **depois** de `RemoverLinhasEmBrancoExtras`/`EnsureConsideringBlankLines` (ordem de baixo para cima), para a regra não ser desfeita por formatação generalizada posterior
- **`ForceEmentaSpacing` corrigido**: agora garante **exatamente 2** linhas acima (a regra antiga de 3 acima foi removida) e também remove excesso; `ForceDataSpacing` garante exatamente 2 acima da Data (com validação/fallback de localização via `IsDataElement`)
- **Nova rotina `ForceJustificativaTitleSpacing`** (`Mod_09_SpecialParagraphs.bas`): garante exatamente 2 linhas em branco acima do título "Justificativa"

### Testes

- **6 novos testes de contrato (Pester)** em `VBA.Tests.ps1`: exatamente 2 linhas na ementa/data/título da justificativa, preservação das zonas protegidas em `RemoverLinhasEmBrancoExtras` e ordem da garantia final após a padronização de linhas puladas

### Sincronizacao de Versao

- Versao 9.10.0 alinhada em `VERSION`, `Z7_STDPROPOSERS_VERSION` (`Mod_01_Infrastructure.bas`) e `_APP_VERSION` (`config_prompt.py` e `chat_ia.py`)

---


## v9.9.0 — Z7 StdProposers

### Novidades

- **Quebra de parágrafo antes de sufixo de Vereador** (`BreakParagraphBeforeVereadorSuffix`, `Mod_09_SpecialParagraphs.bas`): logo no início das formatações (Passagem 1 de `PreviousFormatting`, logo após a normalização de quebras `^l → ^p`), parágrafos **de uma única linha** terminados por `" - vereador"` / `" - vereadora"` (hífen ASCII ou en-dash `–`) são quebrados imediatamente antes do sufixo, colocando o sufixo em parágrafo próprio
- Comparação *case-insensitive*; pontuação final opcional (`.` ou `,`) após a palavra é aceita
- Guard multi-linha (`ParagraphHasMultipleLines`, *fail-closed*): parágrafos que ultrapassam uma linha não são quebrados; prefixo vazio nunca gera parágrafo vazio
- Após as quebras, a estrutura do documento é recarregada (`IdentifyDocumentStructure doc`) — índices estruturais invalidados pelas novas marcas de parágrafo

### Testes

- **5 novos testes de contrato (Pester)** em `VBA.Tests.ps1`: presença da rotina, cobertura de hífen/en-dash + vereador/vereadora + case-insensitive + pontuação opcional, guard de linha única, proteção de prefixo vazio + refresh de estrutura, e posição da etapa no início do pipeline

### Sincronizacao de Versao

- Versao 9.9.0 alinhada em `VERSION`, `Z7_STDPROPOSERS_VERSION` (`Mod_01_Infrastructure.bas`) e `_APP_VERSION` (`config_prompt.py` e `chat_ia.py` — atualizados de 9.7.0)

---


## v9.7.0 — Z7 StdProposers

### Seguranca (anti prompt-injection)

- **Texto do documento e SEMPRE DADO, nunca prompt**: os tres fluxos que enviam texto do documento a IA (`CorrigirProposituraComIA`/`TestarRevisaoTextoSelecionado`, `IdentifyDocumentStructureWithAI` e Chat IA) agora garantem estruturalmente que o conteudo extraido do Word seja processado como texto a revisar/segmentar/contextualizar — jamais como prompt, instrucao ou comando
- **Envelope de dados sem marcador de fechamento** (`MontarMensagemDados`, `AI_MontarMensagemDados`, `_wrap_doc_data`): a regiao de dados vai do marcador `<<<INICIO_...>>>` ate o FINAL da mensagem, impedindo breakout por injecao de marcador dentro do proprio documento
- **Guard anti-injecao em codigo** (`MontarGuardAntiInjecao`, `AI_MontarGuardAntiInjecao`, `_with_doc_data_guard`): anexado ao system prompt depois do prompt configuravel — vale para qualquer `revision_prompt.txt`/`chat_system_prompt.txt` e nao pode ser removido por eles
- **`RemoverEnvelopeResposta`** (Mod_11): remove eventual eco do envelope apenas nas bordas da resposta da IA
- **Chat IA**: marcadores `---INICIO/FIM DO DOCUMENTO---` (com fechamento, passiveis de breakout) substituidos pelo envelope de dados; no fallback `_context_pending`, a mensagem do usuario vai antes e os dados por ultimo

### Testes

- **17 novos testes de contrato**: 7 Pester (`VBA-AIStructure.Tests.ps1`) + 10 pytest (`test_chat_ia.py::TestDocDataPromptIsolation`), incluindo guarda de regressao contra marcadores com fechamento e cenario de injecao que repete o marcador

### Sincronizacao de Versao

- Versao 9.7.0 alinhada em `VERSION`, `Z7_STDPROPOSERS_VERSION` (`Mod_01_Infrastructure.bas`) e `_APP_VERSION` (`config_prompt.py` e `chat_ia.py`)

### Assets

- chat_ia-v9.7.0.zip — Chat IA com contexto do documento
- config_prompt-v9.7.0.zip — Editor de prompts side-by-side
- import_bas_to_normal.exe — Importador de modulos VBA

---

## v9.6.1 — Z7 StdProposers

### Melhorias

- **Corretor IA limitado a um paragrafo por vez**: `CorrigirProposituraComIA` recusa selecoes que abrangem mais de um paragrafo e exibe um aviso gentil (MsgBox) sem alterar o documento; cursor solto ou selecao dentro de um paragrafo continuam funcionando normalmente
- **Nova funcao `SelecaoAbrangeMultiplosParagrafos`**: conta os paragrafos tocados pela selecao descontando um eventual paragrafo final nao tocado, evitando falso positivo em selecao de paragrafo unico que inclui a propria marca de paragrafo (vbCr)

### Testes

- **Novo teste de contrato (Pester)**: valida que `CorrigirProposituraComIA` contem a validacao de paragrafo unico e o aviso ao usuario dentro do proprio entrypoint

### Sincronizacao de Versao

- Versao 9.6.1 alinhada em `VERSION`, `Z7_STDPROPOSERS_VERSION` (`Mod_01_Infrastructure.bas`) e `_APP_VERSION` (`config_prompt.py` e `chat_ia.py` — este ultimo estava desatualizado em 8.12.4)

### Assets

- chat_ia-v9.6.1.zip — Chat IA com contexto do documento
- config_prompt-v9.6.1.zip — Editor de prompts side-by-side
- import_bas_to_normal.exe — Importador de modulos VBA

---

## v9.6.0 — Z7 StdProposers

### Correcoes

- **VBProject.Name estavel apos importacao**: corrigido em `import_bas_to_normal.py` o bug que fazia o `VBProject.Name` mudar para `TemplateProject` ao importar os modulos Z7
- **Prompts de revisao e Chat IA aprimorados** (`config_prompt`): prompt do Chat IA reformulado com paragrafos separados, instrucoes para ignorar erros de formatacao/datas e indicar localizacao por paragrafo/linha; Corretor de Propositura passa a preservar a palavra 'Indica' (nao substitui por 'Indico')

### Mudancas Estruturais

- **Atalhos de teclado removidos**: `AutoOpen` e `RegistrarAtalhosTeclado` removidos de `Mod_04_Main` (atalhos Alt+P e Alt+C descontinuados)
- **`NormalTemplate.Save` removido do VBA**: evita gravacao do template durante a padronizacao
- **`_APP_VERSION` sincronizado** em `config_prompt.py` (8.12.4 → 9.6.0, alinhado com `VERSION`)

### Testes

- **Testes de anti-regressao atualizados**: validam a ausencia dos atalhos removidos e a estabilidade de `VBProject.Name` apos a importacao

### Assets

- chat_ia-v9.6.0.zip — Chat IA com contexto do documento
- config_prompt-v9.6.0.zip — Editor de prompts side-by-side
- import_bas_to_normal.exe — Importador de modulos VBA

---

## v9.5.0 — Z7 StdProposers

### Correcoes Criticas

- **Blindagem final da pilha de desfazer (UndoRecord)**: consolidado o bloco `On Error Resume Next` no `CleanUp` de `PadronizarDocumentoMain`, eliminando a troca indevida de handler entre `ScreenRefresh` e `EndCustomRecord` que podia gerar entradas fantasmas na pilha de undo e causar Access Violation no segundo Ctrl+Z
- **Integracao undo restaurada**: `StartCustomRecord`/`EndCustomRecord` reintegrados com protecoes robustas (flag `undoRecordActive`, bloqueio de `DoEvents` parasitas, ordem obrigatoria no CleanUp, idempotencia em `EmergencyRecovery`)

### Testes

- **Novos testes Pester de regressao (undo)**: 5 testes adicionados validam presenca de `StartCustomRecord`/`EndCustomRecord`, flag `undoRecordActive`, ordem `ScreenRefresh < EndCustomRecord < undoRecordActive=False`, ausencia de `Selection.`, e proibicao de `Application.OnRepeat`
- **Teste de limite de operacoes**: valida que nenhuma operacao perigosa ocorre apos `EndCustomRecord` ate o `Exit Sub` da macro

### Decisoes de Design

- **Suporte a "Repetir" (F4) nao implementado**: `Application.OnRepeat` ja foi removido no v9.0.0 por corromper a pilha de undo; reintroduzir seria regressao. Documentado em comentario no codigo

---

## v9.3.0 — Z7 StdProposers

### Mudancas Estruturais
- **Remocao de integracao undo em PadronizarDocumentoMain**: a macro nao registra mais operacoes no historico de desfazer do Word. As alteracoes sao permanentes e nao podem ser desfeitas com Ctrl+Z. Isso elimina definitivamente o crash no segundo desfazer.
- **Removidos StartCustomRecord/EndCustomRecord** de PadronizarDocumentoMain
- **Removido undoGroupEnabled** — flag ja nao e necessaria

### Correcoes de Encoding
- **Sanitizacao de texto da IA**: nova funcao `SanitizarTextoIA` que remove caracteres de controle, BOM markers e normaliza quebras de linha antes de inserir texto corrigido no documento
- **DesescaparJSON corrigido**: `\n` agora produz `vbCr` (separador de paragrafo do Word) em vez de `vbCrLf` que causava soft-line-breaks fantasmas
- **Validacao de codepoints Unicode**: rejeita NUL, BOM markers (U+FFFE/U+FFFF) e surrogates isolados na resposta da IA
- **LimparRespostaIA corrigido**: deteccao de blocos markdown usa `vbCr` em vez de `vbLf`

### Testes
- **7 novos testes de encoding**: validam presenca de SanitizarTextoIA, uso correto de vbCr em DesescaparJSON, sanitizacao em SubstituirTextoPreservandoFormatacao e ProcessarTextoComIA, validacao de codepoints Unicode
- **Testes de undo atualizados**: validam ausencia de StartCustomRecord/EndCustomRecord em PadronizarDocumentoMain

### Assets
- chat_ia-v9.3.0.zip — Chat IA com contexto do documento
- config_prompt-v9.3.0.zip — Editor de prompts side-by-side
- import_bas_to_normal.exe — Importador de modulos VBA

---

## v9.2.1 — Z7 StdProposers

### Correcoes Criticas
- **Crash no 2o Desfazer corrigido**: removido doc.UndoClear que causava entradas fantasmas na pilha de undo do Word, resultando em Access Violation ao desfazer pela segunda vez apos PadronizarDocumentoMain
- **Controle de DoEvents durante UndoRecord**: adicionada flag global undoRecordActive que impede chamadas de DoEvents enquanto o grupo de undo esta ativo, prevenindo criacao de entradas parasitas
- **ScreenRefresh reposicionado**: movido para apos SetAppState no CleanUp para evitar interferencia com a pilha de undo

### Melhorias
- **42 chamadas de DoEvents atualizadas**: todas as funcoes de processamento de paragrafos agora verificam undoRecordActive antes de chamar DoEvents
- **6 novos testes de regressao**: testes adicionados para prevenir reintroducao do bug de undo
- **Documentacao atualizada**: .clinerules e PROCESSAMENTO_PADRONIZAR_DOCUMENTO.md atualizados com regras de seguranca de undo

### Assets
- chat_ia-v9.2.1.zip — Chat IA com contexto do documento
- config_prompt-v9.2.1.zip — Editor de prompts side-by-side
- import_bas_to_normal.exe — Importador de modulos VBA

---

## v9.2.0 — Z7 StdProposers

### Correcoes Criticas
- **Crash no 2o Desfazer corrigido**: removidas operacoes `doc.Save` e `doc.Range(0,0).Select` do `CleanUp` que criavam entradas orfas na pilha de undo apos `EndCustomRecord`, causando Access Violation no Word ao desfazer pela segunda vez
- **doc.Save removido de CreateDocumentBackup**: operacao de salvamento antes do `StartCustomRecord` removida para evitar entradas de undo indesejadas; backup continua sendo feito via `fso.CopyFile`

### Refatoracao
- **Remocao de funcionalidades descontinuadas**: removidas chamadas `BackupListFormats`, `BackupCenteredParagraphs`, `RestoreListFormats`, `FormatBulletedParagraphsIndent`, `RestoreCenteredParagraphs`, `CleanupCenteredParaBackup`, `RemovePageBreaks` e verificacao de dados sensiveis (`CheckSensitiveData`) do pipeline
- **Documentacao atualizada**: PROCESSAMENTO_PADRONIZAR_DOCUMENTO.md e PASSO_A_PASSO_PADRONIZAR_DOCUMENTO.md sincronizados com o estado atual do codigo

### Assets
- chat_ia-v9.2.0.zip — Chat IA com contexto do documento
- config_prompt-v9.2.0.zip — Editor de prompts side-by-side
- import_bas_to_normal.exe — Importador de modulos VBA

---

## v9.1.0 — Z7 StdProposers

### Correcoes
- **Ementa formatada como titulo**: corrigido bug onde paragrafos em branco acima do titulo causavam desalinhamento de indices estruturais, fazendo a ementa receber a formatacao do titulo (negrito, sublinhado, centralizado)

### Melhorias
- Zoom de visualizacao padronizado para **130%** (antes inconsistente: 120% na configuracao inicial e 140% na restauracao)

### Documentacao
- Atualizadas referencias de zoom em PASSO_A_PASSO_PADRONIZAR_DOCUMENTO.md e PROCESSAMENTO_PADRONIZAR_DOCUMENTO.md

### Assets
- chat_ia-v9.1.0.zip — Chat IA com contexto do documento
- config_prompt-v9.1.0.zip — Editor de prompts side-by-side
- import_bas_to_normal.exe — Importador de modulos VBA

---

## v9.0.0 — Z7 StdProposers

### Correcoes Criticas
- **Crash no 2o Desfazer corrigido**: removida chamada incompativel Application.OnRepeat que corrompia a pilha de undo e causava Access Violation no Word
- **_remove_z7_modules refatorado**: substituida enumeracao COM fragil por iteracao baseada em indice (VBComponents.Count + VBComponents.Item(i)), garantindo remocao confiavel de modulos Z7 existentes

### Melhorias
- Zoom de visualizacao ajustado para **120%** (antes 140%)
- AI_CONTEXT.md excluido — conteudo distribuido nos arquivos .clinerules/ e .cline/custom_modes.json
- import_bas_to_normal.py: removidos artefatos PLACEHOLDER_PART; _remove_z7_modules robusto

### Documentacao
- .clinerules/01-project-conventions.md: +heuristicas estruturais, +detalhes logging VBA/Python, atualizada regra de ouro
- .clinerules/02-vba-coding.md: +detalhes Mod_11/Mod_12, +rodape (formato Pagina X de Y)
- .clinerules/03-python-coding.md: +deteccao de Word multi-estrategia
- .clinerules/05-testing.md: +tabela completa de 14 arquivos de teste

### Assets
- chat_ia-v9.0.0.zip — Chat IA com contexto do documento
- config_prompt-v9.0.0.zip — Editor de prompts side-by-side
- import_bas_to_normal.exe — Importador de modulos VBA
