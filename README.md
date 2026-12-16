# Z7_StdProposers

## Sistema de Padronização de Proposituras Legislativas

Z7_StdProposers is an advanced, robust VBA macro project designed exclusively for Microsoft Word. It automatically sanitizes, structures, and formats complex Brazilian legislative documents (Proposituras), turning raw, unformatted text into perfectly aligned, standardized legal documents.

The project is **100% native VBA**: it runs exclusively inside the Office environment, with no external scripts, executables, or Python code. The optional PowerShell installer (`scripts/`) only packages the VBA modules into the Word add-in; nothing external ever runs inside Word.

## ✨ Features

- **Automated Element Identification:** Uses an advanced heuristic engine to detect structural parts of a document such as *Título*, *Ementa*, *Justificativa*, *Data (Plenário)*, and *Assinaturas*.
- **Two-Pass Formatting Pipeline:**
  - **Pass 1:** Normalizes syntax, limits blank lines, clears arbitrary text boundaries, and purges bad encodings.
  - **Pass 2:** Applies pixel-perfect layout alignments, margins, and custom indentation rules seamlessly.
- **Visual Content Protection:** Explicitly caches and protects images, bullet points, numbered lists, and header layouts from getting destroyed during the document formatting process.
- **Intelligent Clause Parsing:** Finds and formats specific legal clauses heavily used in Brazilian legislation like *“Considerando”*, *“Ante o Exposto”*, and *“In Loco”*.
- **AI Grammar Correction & Structure Analysis:** OpenRouter-powered revision of the selected text (with model fallback) and AI-assisted document structure identification. Configuration (models, prompts) lives in plain VBA strings; the API key is protected with Windows DPAPI and persisted only as an encrypted blob in the user registry.
- **Failsafe Executions:** Includes heavily engineered error recovery, undo-group wraps (`UndoRecord`), and pre-execution backups to ensure MS Word never critically fails during processing.

## 🏗️ Architecture

The VBA codebase is organized into 15 modules in `source/main/`:

- `Mod_01_Infrastructure.bas`: Constants, global state, cross-cutting helpers, paths, backup/system integrations.
- `Mod_02_Engine.bas`: Structural detection heuristics, paragraph cache, image/list preservation routines.
- `Mod_03_Pipeline.bas`: Core formatting pipeline (double-pass), normalization, cleanup, and logging primitives.
- `Mod_04_Main.bas`: Public entrypoints/macros, orchestration, and structural range identification.
- `Mod_05_Logging.bas`: Centralized logging infrastructure, log rotation, and diagnostic output.
- `Mod_06_WordMacro.bas`: Native AI-configuration dialog (`ConfigurarPrompt`).
- `Mod_07_Formatting.bas`: Low-level paragraph formatting, font/style application, and layout helpers.
- `Mod_08_Ementa.bas`: Ementa (summary) section detection and specialized formatting.
- `Mod_09_SpecialParagraphs.bas`: Special legal paragraph types (clauses, signatures, dates) detection and formatting.
- `Mod_10_Validation.bas`: Document structure validation and integrity checks.
- `Mod_11_RevisionText.bas`: AI grammar revision of selected text (OpenRouter, with model fallback and anti-prompt-injection guards).
- `Mod_12_AIStructure.bas`: AI-powered document structure analysis and intelligent formatting suggestions.
- `Mod_13_EmentaCoherence.bas`: Ementa x body coherence check (address, number and subject divergence warnings; read-only, local comparison, no AI).
- `Mod_14_AIConfig.bas`: Single source of AI configuration — DPAPI-protected API key (encrypted blob in the user registry, managed by the `AI_ProtegerChave`/`AI_DefinirChave`/`AI_LimparChave` macros), models (primary|fallback) and revision prompt as plain strings.
- `Mod_15_Installer.bas`: Native module installer/updater (`InstalarModulosZ7`) and encoding normalizer (`NormalizarEncodingBas`) — legacy/manual install path (the recommended deployment is the Word add-in built and installed by `scripts/Install-Z7StdProposers.ps1`).

## 🚀 Installation & Usage

### Install as a Word add-in (recommended)

The project is distributed as an official Word global add-in (`Z7_StdProposers.dotm`) loaded from the per-user Word `STARTUP` folder. **No administrator rights are required** — everything stays inside the current user profile (HKCU / APPDATA).

1. If Microsoft Word is open, the installer shows a highlighted warning to **save all your work**, asks for confirmation and then force-closes Word (including background `WINWORD` processes that would otherwise block the install). Run with `-CloseWord` to skip the confirmation in automation.
2. Run `scripts\Install-Z7StdProposers.cmd` (or `powershell -ExecutionPolicy Bypass -File scripts\Install-Z7StdProposers.ps1`). The installer builds `Z7_StdProposers.dotm` from `source\main\*.bas` (Word COM automation), installs it into `%APPDATA%\Microsoft\Word\STARTUP` (auto-loaded in every Word session), removes legacy `Mod_*` modules left in `Normal.dotm` by old installs (with backup) and installs the Quick Access Toolbar buttons (`dist\word_ui.exportedUI`).
3. Open Word and run the macro `AI_ProtegerChave` (Alt+F8) and paste the OpenRouter API key. It is encrypted with Windows DPAPI and stored only as an encrypted blob in the current user's registry — never in source or in files.
4. The add-in appears under **File → Options → Add-ins**; run `PadronizarDocumentoMain` from any document.

Installer options: `-CheckOnly` (environment report), `-BuildOnly` (only produce `dist\Z7_StdProposers.dotm`), `-Uninstall` (remove the add-in; combined with `-PurgeKey` to also delete the stored API key and `-RestoreQat` to restore the previous toolbar), `-CloseWord` (force-close Word without interactive confirmation, for automation).

### Install on any machine (standalone, downloads from GitHub)

On a machine without this repository, download and run the single self-contained installer (no administrator rights required):

```
https://raw.githubusercontent.com/chrmsantos/Z7_StdProposers/main/scripts/Install-Z7StdProposers-Online.cmd
```

`Install-Z7StdProposers-Online.cmd` fetches the required files from GitHub (`source\main\*.bas`, `dist\word_ui.exportedUI`, `dist\assets\stamp.png`), builds `Z7_StdProposers.dotm` and performs the complete per-user install: STARTUP add-in, Quick Access Toolbar buttons, header stamp image (`%LOCALAPPDATA%\Z7\Apps\Z7_StdProposers\assets\stamp.png`) and legacy `Normal.dotm` cleanup. It accepts the same options as the local installer (including `-CloseWord`), plus `-Repo <owner/repo>`, `-Branch <nome>` (forks/tags) and `-KeepDownload` (keep the downloaded files in `%TEMP%` for troubleshooting).

### Manual Install (legacy)

1. Open the VBA Editor (`ALT` + `F11`).
2. Import `source/main/Mod_15_Installer.bas`, enable **"Trust access to the VBA project object model"** and run the macro `InstalarModulosZ7` pointing at `source/main/` — or import all `.bas` files from `source/main/` into your `Normal.dotm` or dedicated Document Template.
3. Go to `Debug -> Compile Project` to ensure your Word environment resolves the inter-module Public references.

### Main Macros

- `PadronizarDocumentoMain` — runs the standardized formatting pipeline.
- `CorrigirProposituraComIA` — AI grammar correction of the selected text (or current paragraph).
- `TestarRevisaoTextoSelecionado` — AI revision preview in a message box (non-destructive).
- `DiagnosticarOpenRouter` / `DiagnosticarEstruturaIA` — connectivity and diagnostics.
- `RestaurarBackup` — restores the most recent backup of the active document.
- `ConfigurarPrompt` — shows the current AI configuration and opens `Mod_14_AIConfig`.
- `AI_ProtegerChave` / `AI_DefinirChave` / `AI_LimparChave` — manage the OpenRouter API key (DPAPI-protected; stored as an encrypted blob in the user registry).
- `InstalarModulosZ7` — installs/updates the Z7 modules (see Mod_15).
- `NormalizarEncodingBas` — normalizes `Mod_*.bas` encoding to CP1252 and repairs corrupted accents.

## ✅ Automated Tests

Test suites are under `tests/` and can be executed via:

- `tests\Run-Tests.ps1 -TestSuite All -NoProgress`
- `tests\Run-Tests.ps1 -TestSuite VBA -NoProgress`
- `tests\Run-Tests.ps1 -TestSuite Encoding -NoProgress`
- `tests\Run-Tests.ps1 -TestSuite VBA-Logging -NoProgress`
- `tests\Run-Tests.ps1 -TestSuite Installer -NoProgress`

`tests\run-tests.cmd` is available as a convenience wrapper for Windows environments.

## 📜 License

This project is licensed under the **GNU GPLv3** License. See the `LICENSE` file for more details.