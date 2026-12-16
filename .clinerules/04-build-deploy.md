---
paths:
  - "dist/**"
  - "VERSION"
  - "source/main/**"
---

# Regras de Build e Deploy

## Fluxo Completo de Release (GitHub)

O projeto é 100% VBA: não há build de executáveis. "Build" consiste em
validar o código-fonte e publicá-lo; a instalação em uma máquina é feita
pelo instalador de complemento do Word (`scripts/Install-Z7StdProposers.ps1`,
sem privilégios administrativos). A macro `InstalarModulosZ7`
(`Mod_15_Installer.bas`) permanece como caminho legado/de atualização.

### Pré-requisitos
- PowerShell 5.1+ (suites Pester)
- Git configurado com acesso ao repositório remoto

### Passo a Passo — Validação

1. **Verificar versão**: Leia `VERSION` na raiz. Confirme que `Z7_STDPROPOSERS_VERSION` em `source/main/Mod_01_Infrastructure.bas` coincide.

2. **Verificar encoding dos .bas**: todos os `source/main/*.bas` devem ser ASCII/CP1252
   (Latin-1). Se necessário, normalize com a macro `NormalizarEncodingBas`
   (`Mod_15_Installer`) ou regrave manualmente em CP1252. A suite `Encoding`
   valida automaticamente.

3. **Executar testes**: `powershell -ExecutionPolicy Bypass -File tests/Run-Tests.ps1 -TestSuite All -NoProgress`. SÓ PROSSIGA se todos passarem.

4. **Verificar artefatos de UI**: confirme que `dist/word_ui.exportedUI` e
   `dist/assets/stamp.png` existem (ribbon e imagem de cabeçalho).

### Passo a Passo — Deploy (GitHub Release)

5. **Commit e push**: Commit todas as alterações com mensagem descritiva no padrão: `v<VERSION>: <resumo>`. Push para o branch atual.

6. **Criar tag**: `git tag -a v<VERSION> -m "Release v<VERSION>"` e `git push origin v<VERSION>`

7. **Criar release no GitHub**:
   Use `gh release create` se o GitHub CLI estiver disponível:
   ```powershell
   gh release create v<VERSION> `
     --title "v<VERSION>" `
     --notes "Release notes aqui"
   ```
   Se `gh` não estiver disponível, crie a release manualmente via interface web.

   **Anexos da release**: inclua `scripts/` (instalador), `source/main/`
   (código-fonte) e, opcionalmente, o complemento pronto `Z7_StdProposers.dotm`
   gerado por `scripts\Install-Z7StdProposers.ps1 -BuildOnly` (o `.dotm` fica
   fora do git por ser artefato de build). Quem baixa instala com o
   instalador online standalone `scripts/Install-Z7StdProposers-Online.cmd`
   (baixa os arquivos necessarios do GitHub) ou com o instalador local
   `scripts\Install-Z7StdProposers.cmd` sem privilégios administrativos.

### Instalação em uma Máquina (resumo)

1. Baixe o pacote da release e extraia-o (ou use o repositório).
2. Se o Word estiver aberto (inclusive processos residuais em segundo plano),
   siga o aviso do instalador: salve TODO o trabalho e confirme para que o
   Word seja fechado forcadamente (`-CloseWord` pula a confirmacao em automacao).
3. Execute `scripts\Install-Z7StdProposers.cmd` (ou o `.ps1` equivalente).
   **Sem privilégios administrativos**: o instalador compila
   `Z7_StdProposers.dotm` a partir de `source/main/`, instala em
   `%APPDATA%\Microsoft\Word\STARTUP` (complemento global, carregado
   automaticamente pelo Word), remove os módulos `Mod_*` legados do
   `Normal.dotm` (com backup) e instala a barra de acesso rápido
   (`dist/word_ui.exportedUI`).
4. Abra o Word e execute a macro `AI_ProtegerChave` (Alt+F8) e cole a chave OpenRouter. Ela é cifrada com o DPAPI do Windows e gravada apenas como blob cifrado no Registro do usuário atual (nunca em texto puro no código ou em arquivos).
5. Confira o complemento em **Arquivo > Opções > Suplementos**. Modos extras
   do instalador: `-CheckOnly` (verifica o ambiente), `-CloseWord` (fecha o
   Word sem confirmacao interativa), `-BuildOnly` (gera
   apenas o `.dotm` em `dist/`), `-Uninstall` (remove o complemento;
   `-PurgeKey` apaga também a chave API e `-RestoreQat` restaura a barra
   de acesso rápido anterior).

Caminho legado (sem o instalador PowerShell): no Word (Alt+F11), importe
`source/main/Mod_15_Installer.bas`, habilite "Confiar no acesso ao modelo
de objeto do projeto VBA" e execute `InstalarModulosZ7` apontando para
`source/main/`.

### Troubleshooting Comum

| Problema | Causa Provável | Solução |
|----------|---------------|---------|
| `Nao foi possivel acessar o projeto VBA` | Confiança no VBA desabilitada | Habilite "Confiar no acesso ao modelo de objeto do projeto VBA" |
| Instalador aborta com "O Word esta aberto" | Word em execução segura arquivos | Feche todas as janelas do Word e rode o instalador novamente |
| Complemento não aparece no Word | Word não reiniciado ou pasta STARTUP incorreta | Reinicie o Word; confira `%APPDATA%\Microsoft\Word\STARTUP\Z7_StdProposers.dotm` |
| `AddFromString` detectado em teste | Alguém usou `AddFromString` | Substitua por `VBComponents.Import` com arquivo temp CP1252 |
| `Attribute VB_Name` ausente | .bas regravado sem o atributo na linha 1 | Restaure o `Attribute VB_Name = "Mod_XX_..."` na linha 1 |
| Acentos corrompidos no editor VBA | .bas salvo como UTF-8 | Rode `NormalizarEncodingBas` (`Mod_15_Installer`) |
| Testes falham após mudança | Encoding ou regressão | Revise o diff; use `NormalizarEncodingBas` se for encoding |

### Regras de Versionamento

- **SEMPRE** incremente a versão em `VERSION` ANTES do build.
- **SEMPRE** atualize `Z7_STDPROPOSERS_VERSION` em `Mod_01_Infrastructure.bas` para coincidir.
- O build NUNCA deve ser feito sem que os testes `All` passem.