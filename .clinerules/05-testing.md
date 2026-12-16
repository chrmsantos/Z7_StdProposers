---
paths:
  - "tests/**"
  - "tests/*.ps1"
  - "**/*.Tests.ps1"
---

# Regras de Testes

## Estrutura de Testes

| Suite | Runner | Arquivos |
|-------|--------|---------|
| **All** | `Run-Tests.ps1 -TestSuite All` | Todos os `.Tests.ps1` |
| **VBA** | `Run-Tests.ps1 -TestSuite VBA` | `VBA.Tests.ps1` |
| **Encoding** | `Run-Tests.ps1 -TestSuite Encoding` | `Encoding.Tests.ps1` |
| **VBA-Logging** | `Run-Tests.ps1 -TestSuite VBA-Logging` | `VBA-Logging.Tests.ps1` |
| **VBA-AIStructure** | `Run-Tests.ps1 -TestSuite VBA-AIStructure` | `VBA-AIStructure.Tests.ps1` |
| **VBA-EmentaCoherence** | `Run-Tests.ps1 -TestSuite VBA-EmentaCoherence` | `VBA-EmentaCoherence.Tests.ps1` |

### Arquivos de Teste Individuais

| Arquivo | Cobertura |
|---------|-----------|
| `tests/All.Tests.ps1` | Integridade estrutural (arquitetura modular, ausencia de Python) |
| `tests/VBA.Tests.ps1` | Contratos de API VBA (Mod_01 a Mod_04) |
| `tests/VBA-IdentifierFunctions.Tests.ps1` | Seguranca de ranges identificadores em `Mod_04_Main.bas` |
| `tests/VBA-Logging.Tests.ps1` | Observabilidade (session/op IDs, snapshots, primitivas) |
| `tests/VBA-AIStructure.Tests.ps1` | Identificacao de estrutura via AI |
| `tests/VBA-EmentaCoherence.Tests.ps1` | Coerencia Ementa x Corpo (Mod_13) e integracao no pipeline |
| `tests/Encoding.Tests.ps1` | Encoding, line-endings (UTF-8 safe, CRLF, sem UTF-16), instalador nativo |

## Comando Padrao
```powershell
powershell -ExecutionPolicy Bypass -File tests/Run-Tests.ps1 -TestSuite All -NoProgress
```

## Regras Fundamentais

### 1. NUNCA enfraqueca um teste
Se um teste falha, o codigo esta errado - nao o teste. Testes de encoding, import e estrutura sao barreiras de seguranca contra regressoes conhecidas.

### 2. Testes de Encoding (criticos - NAO ALTERE)
- Contratos de `Mod_15_Installer.bas` (instalador nativo):
  - NAO use `AddFromString()` (deve ser 0 ocorrencias em linhas nao-comentadas)
  - Use `VBComponents.Import`
  - Converta para CP1252 (UTF-8 primeiro, Latin-1 depois) antes do `Import`
  - Use `VBComponents.Remove` antes de re-importar
  - Grava temp file CP1252
  - `.bas` comecam com `Attribute VB_Name` (linha 1) e `Option Explicit` (linha 2)

### 3. Progress Preference
Use `-NoProgress` para evitar travamentos no VS Code. O runner ja configura `$ProgressPreference = 'SilentlyContinue'`.

### 4. Cobertura Minima
- Todo novo modulo ou funcao publica DEVE ter teste correspondente.
- Mudancas em `Mod_02_Engine.bas`, `Mod_03_Pipeline.bas` ou `Mod_04_Main.bas` exigem validacao com `All`.
- Mudancas no instalador (`Mod_15_Installer.bas`) exigem `Encoding`.

### 5. Testes de Comportamento Undo/Redo
- As macros principais (`PadronizarDocumentoMain`, `CorrigirProposituraComIA`) devem ser testadas para garantir que:
  - Criem um grupo de desfazer unico com `StartCustomRecord` e `EndCustomRecord`
  - Nao desabilitem o botao "Desfazer" apos a execucao
  - Permitam desfazer todas as alteracoes como um unico comando
  - **NUNCA use `doc.UndoClear`** (nem antes nem apos o grupo) - causa entradas fantasmas e crash
  - NAO chame `DoEvents` entre `EndCustomRecord` e `SetAppState` no CleanUp

### 6. Antes de Commit
```powershell
# 1. Rodar todos os testes
powershell -ExecutionPolicy Bypass -File tests/Run-Tests.ps1 -TestSuite All -NoProgress

# 2. So faca commit se TUDO passar
```