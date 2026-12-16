Attribute VB_Name = "Mod_15_Installer"
Option Explicit

' Mod_15_Installer.bas
' =============================================================================
' Z7_STDPROPOSERS - INSTALADOR/ATUALIZADOR DE MODULOS VBA (100% NATIVO)
' =============================================================================
' Licenca: GNU GPLv3 (https://www.gnu.org/licenses/gpl-3.0.html)
' Autor: Christian Martin dos Santos (chrmsantos@protonmail.com)
' =============================================================================
' Toda a automacao de instalacao/atualizacao dos modulos roda DENTRO do Word,
' via VBA puro. Nao ha chamadas a scripts, executaveis ou ferramentas externas.
'
' REQUISITO UNICO DE INSTALACAO:
'   Habilite "Confiar no acesso ao modelo de objeto do projeto VBA":
'   Arquivo > Opcoes > Central de Confiabilidade > Configuracoes da Central
'   de Confiabilidade > Configuracoes de Macros > marca a opcao acima.
'
' INSTALACAO RECOMENDADA (complemento do Word, sem admin):
'   scripts\Install-Z7StdProposers.cmd compila os Mod_*.bas em
'   Z7_StdProposers.dotm e o instala na pasta STARTUP do Word (o Word
'   carrega o complemento automaticamente). Este instalador nativo
'   permanece como caminho legado de atualizacao via Normal.dotm.
'
' BOOTSTRAP (primeira instalacao em uma maquina):
'   1. No editor VBA do Word (Alt+F11), importe SOMENTE este arquivo
'      (Arquivo > Importar Arquivo... > Mod_15_Installer.bas).
'   2. Execute o macro InstalarModulosZ7 e aponte para a pasta que contem
'      os demais arquivos .bas (por exemplo, source\main do pacote).
'   3. O instalador cria backup do Normal.dotm, remove os modulos Z7 antigos
'      e importa todos os Mod_*.bas da pasta escolhida.
'
' ENCODING: os arquivos .bas devem ser ASCII ou CP1252 (Latin-1). Este
' instalador converte cada arquivo para CP1252 em um temporario antes do
' VBComponents.Import (mesmo comportamento do antigo importador).
' =============================================================================

Private Const INST_PREFIXO_MODULO As String = "Mod_"
Private Const INST_NOME_SELF As String = "Mod_15_Installer"
Private Const INST_TITULO As String = "Z7_STDPROPOSERS - Instalador de Modulos"

' =============================================================================
' INSTALACAO PRINCIPAL
' =============================================================================
' Importa todos os Mod_*.bas de uma pasta escolhida pelo usuario para o
' Normal.dotm, com backup previo e remocao dos modulos Z7 antigos.
' =============================================================================
Public Sub InstalarModulosZ7()
    On Error GoTo ErrorHandler

    Dim resposta As VbMsgBoxResult
    Dim pasta As String
    Dim vbProj As Object
    Dim totalImportados As Long
    Dim totalRemovidos As Long
    Dim avisoAutoAtualizacao As String

    resposta = MsgBox( _
        "Este instalador vai:" & vbCrLf & vbCrLf & _
        " 1. Criar um backup do Normal.dotm;" & vbCrLf & _
        " 2. Remover os modulos Z7 (Mod_*) antigos do Normal.dotm;" & vbCrLf & _
        " 3. Importar todos os Mod_*.bas da pasta escolhida." & vbCrLf & vbCrLf & _
        "Deseja continuar?", _
        vbYesNo + vbQuestion, INST_TITULO)

    If resposta <> vbYes Then
        LogInstalador "Instalacao cancelada pelo usuario na confirmacao inicial"
        Exit Sub
    End If

    pasta = EscolherPastaModulos()
    If Len(pasta) = 0 Then
        LogInstalador "Instalacao cancelada: nenhuma pasta escolhida"
        MsgBox "Instalacao cancelada: nenhuma pasta foi escolhida.", _
            vbInformation, INST_TITULO
        Exit Sub
    End If

    Dim arquivos As Collection
    Set arquivos = ListarArquivosBas(pasta)
    If arquivos.Count = 0 Then
        MsgBox "Nenhum arquivo Mod_*.bas encontrado em:" & vbCrLf & pasta, _
            vbExclamation, INST_TITULO
        LogInstalador "Nenhum arquivo .bas encontrado em " & pasta
        Exit Sub
    End If

    If Not FazerBackupNormal() Then
        resposta = MsgBox( _
            "Nao foi possivel criar o backup do Normal.dotm." & vbCrLf & vbCrLf & _
            "Deseja continuar MESMO ASSIM (sem backup)?", _
            vbYesNo + vbExclamation, INST_TITULO)
        If resposta <> vbYes Then
            LogInstalador "Instalacao abortada: backup do Normal.dotm falhou"
            Exit Sub
        End If
    End If

    Set vbProj = ObterProjetoNormal()
    If vbProj Is Nothing Then
        MsgBox "Nao foi possivel acessar o projeto VBA do Normal.dotm." & vbCrLf & vbCrLf & _
               "Verifique se 'Confiar no acesso ao modelo de objeto do projeto VBA' " & _
               "esta habilitado nas opcoes do Word.", _
               vbCritical, INST_TITULO
        LogInstalador "Projeto VBA do Normal.dotm inacessivel"
        Exit Sub
    End If

    Application.StatusBar = RenderBarraInstalador(10, "Removendo modulos antigos")
    totalRemovidos = RemoverModulosZ7(vbProj, INST_NOME_SELF, avisoAutoAtualizacao)
    LogInstalador "Modulos Z7 antigos removidos: " & totalRemovidos

    Application.StatusBar = RenderBarraInstalador(50, "Importando modulos")
    totalImportados = ImportarModulos(vbProj, arquivos, avisoAutoAtualizacao)
    LogInstalador "Modulos importados: " & totalImportados & " de " & arquivos.Count

    ' Persiste as alteracoes do projeto no Normal.dotm.
    On Error Resume Next
    NormalTemplate.Save
    On Error GoTo ErrorHandler

    Application.StatusBar = "Instalacao concluida (z7)"

    Dim msgFinal As String
    msgFinal = "Instalacao concluida!" & vbCrLf & vbCrLf & _
               "Modulos importados: " & totalImportados & vbCrLf & _
               "Modulos antigos removidos: " & totalRemovidos
    If Len(avisoAutoAtualizacao) > 0 Then
        msgFinal = msgFinal & vbCrLf & vbCrLf & "ATENCAO:" & vbCrLf & avisoAutoAtualizacao
    End If
    msgFinal = msgFinal & vbCrLf & vbCrLf & _
               "Recomendado: reinicie o Word para recompilar o projeto."
    MsgBox msgFinal, vbInformation, INST_TITULO

    Exit Sub

ErrorHandler:
    Application.StatusBar = False
    MsgBox "Erro na instalacao: " & Err.Description, vbCritical, INST_TITULO
    LogInstalador "Erro na instalacao: " & Err.Description
End Sub

' =============================================================================
' SELECAO DA PASTA COM OS MODULOS
' =============================================================================
Private Function EscolherPastaModulos() As String
    On Error GoTo ErrorHandler

    Dim dlg As Object
    Set dlg = Application.FileDialog(4)  ' msoFileDialogFolderPicker
    dlg.Title = "Selecione a pasta que contem os arquivos Mod_*.bas"
    dlg.AllowMultiSelect = False

    If dlg.Show = -1 Then
        EscolherPastaModulos = dlg.SelectedItems(1)
    Else
        EscolherPastaModulos = ""
    End If
    Exit Function

ErrorHandler:
    EscolherPastaModulos = ""
End Function

' =============================================================================
' LISTA OS Mod_*.bas DA PASTA
' =============================================================================
Private Function ListarArquivosBas(ByVal pasta As String) As Collection
    Dim resultado As New Collection
    Dim fso As Object
    Dim pastaObj As Object
    Dim arquivoObj As Object
    Dim nome As String

    On Error GoTo Fim

    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(pasta) Then GoTo Fim

    Set pastaObj = fso.GetFolder(pasta)
    For Each arquivoObj In pastaObj.Files
        nome = fso.GetFileName(arquivoObj.Path)
        If LCase$(fso.GetExtensionName(nome)) = "bas" Then
            If Left$(nome, Len(INST_PREFIXO_MODULO)) = INST_PREFIXO_MODULO Then
                resultado.Add arquivoObj.Path, LCase$(nome)
            End If
        End If
    Next

Fim:
    Set ListarArquivosBas = resultado
End Function

' =============================================================================
' BACKUP DO Normal.dotm (FileCopy nativo do VBA)
' =============================================================================
Private Function FazerBackupNormal() As Boolean
    On Error GoTo ErrorHandler

    Dim origem As String
    Dim destino As String

    origem = NormalTemplate.FullName
    destino = origem & ".backup_" & Format$(Now, "yyyymmdd_hhnnss")

    ' O Word mantem o Normal.dotm aberto; o FileCopy le em modo compartilhado
    ' e grava a copia ao lado do original.
    FileCopy origem, destino
    LogInstalador "Backup criado: " & destino
    FazerBackupNormal = True
    Exit Function

ErrorHandler:
    LogInstalador "Falha ao criar backup do Normal.dotm: " & Err.Description
    FazerBackupNormal = False
End Function

' =============================================================================
' LOCALIZA O PROJETO VBA DO Normal.dotm
' =============================================================================
Private Function ObterProjetoNormal() As Object
    On Error GoTo ErrorHandler

    Dim i As Long
    Dim j As Long
    Dim vbProj As Object
    Dim comp As Object
    Dim alvo As String

    alvo = LCase$(NormalTemplate.FullName)

    For i = 1 To Application.VBE.VBProjects.Count
        Set vbProj = Application.VBE.VBProjects.Item(i)
        If LCase$(vbProj.FileName) = alvo Then
            Set ObterProjetoNormal = vbProj
            Exit Function
        End If
    Next

    ' Fallback: projeto que contem este proprio modulo.
    For i = 1 To Application.VBE.VBProjects.Count
        Set vbProj = Application.VBE.VBProjects.Item(i)
        For j = 1 To vbProj.VBComponents.Count
            Set comp = vbProj.VBComponents.Item(j)
            If comp.Name = INST_NOME_SELF Then
                Set ObterProjetoNormal = vbProj
                Exit Function
            End If
        Next
    Next

Fim:
    Exit Function
ErrorHandler:
    Set ObterProjetoNormal = Nothing
End Function

' =============================================================================
' REMOVE OS MODULOS Z7 (prefixo Mod_) DO PROJETO
' =============================================================================
' O modulo que esta executando (este) e preservado: nao e possivel remover
' um modulo cujo codigo esta na pilha de execucao. Nesse caso a
' auto-atualizacao e avisada ao usuario (ver avisoAutoAtualizacao).
' =============================================================================
Private Function RemoverModulosZ7( _
    ByVal vbProj As Object, _
    ByVal nomeExcluir As String, _
    ByRef avisoAutoAtualizacao As String) As Long

    On Error GoTo ErrorHandler

    Dim i As Long
    Dim comp As Object
    Dim nome As String
    Dim removidos As Long

    For i = vbProj.VBComponents.Count To 1 Step -1
        Set comp = vbProj.VBComponents.Item(i)
        nome = comp.Name
        If Left$(nome, Len(INST_PREFIXO_MODULO)) = INST_PREFIXO_MODULO Then
            If nome = nomeExcluir Then
                avisoAutoAtualizacao = _
                    "O proprio instalador (" & nomeExcluir & ") nao pode ser " & _
                    "removido durante a execucao. Se houver uma nova versao de " & _
                    "Mod_15_Installer.bas na pasta de origem, importe-a manualmente " & _
                    "pelo editor VBA (Alt+F11 > Arquivo > Importar Arquivo)."
            Else
                vbProj.VBComponents.Remove comp
                removidos = removidos + 1
                LogInstalador "  [REM] " & nome
            End If
        End If
    Next

    RemoverModulosZ7 = removidos
    Exit Function

ErrorHandler:
    LogInstalador "Erro ao remover modulos: " & Err.Description
    RemoverModulosZ7 = 0
End Function

' =============================================================================
' IMPORTA OS ARQUIVOS .bas PARA O PROJETO
' =============================================================================
' Cada arquivo e convertido para CP1252 em um temporario (utf-8 primeiro,
' fallback Latin-1) e so entao importado. VBComponents.Import processa
' corretamente o "Attribute VB_Name" da linha 1 (AddFromString NAO e usado:
' nao interpreta o atributo e gera modulos sem nome, causando erros de
' compilacao).
' =============================================================================
Private Function ImportarModulos( _
    ByVal vbProj As Object, _
    ByVal arquivos As Collection, _
    ByRef avisoAutoAtualizacao As String) As Long

    On Error GoTo ErrorHandler

    Dim caminho As Variant
    Dim fso As Object
    Dim nomeBase As String
    Dim tempCp1252 As String
    Dim importados As Long

    Set fso = CreateObject("Scripting.FileSystemObject")

    For Each caminho In arquivos
        nomeBase = fso.GetBaseName(CStr(caminho))

        If nomeBase = INST_NOME_SELF Then
            If Len(avisoAutoAtualizacao) = 0 Then
                avisoAutoAtualizacao = _
                    "O proprio instalador (" & INST_NOME_SELF & ") foi ignorado " & _
                    "na importacao. Se houver uma nova versao de " & _
                    "Mod_15_Installer.bas, importe-a manualmente pelo editor VBA."
            End If
            LogInstalador "  [SKIP] " & nomeBase & " (auto-atualizacao)"
        Else
            tempCp1252 = ConverterParaCP1252(CStr(caminho))
            vbProj.VBComponents.Import tempCp1252
            importados = importados + 1
            LogInstalador "  [OK] " & nomeBase & " - importado"
            On Error Resume Next
            fso.DeleteFile tempCp1252, True
            On Error GoTo ErrorHandler
        End If
    Next

    ImportarModulos = importados
    Exit Function

ErrorHandler:
    LogInstalador "Erro ao importar " & nomeBase & ": " & Err.Description
    ImportarModulos = importados
End Function

' =============================================================================
' CONVERTE UM .bas PARA CP1252 EM ARQUIVO TEMPORARIO
' =============================================================================
' Tenta ler como UTF-8; se houver caracteres de substituicao (U+FFFD), o
' arquivo original nao e UTF-8 valido e e relido como Latin-1. O resultado
' e gravado em CP1252, formato canonico dos .bas do projeto (o editor VBA
' do Word importa via ANSI).
' =============================================================================
Private Function ConverterParaCP1252(ByVal caminhoOrigem As String) As String
    On Error GoTo ErrorHandler

    Dim stm As Object
    Dim dados As String
    Dim destino As String

    ' Leitura UTF-8 primeiro (arquivo salvo como UTF-8).
    Set stm = CreateObject("ADODB.Stream")
    stm.Type = 2                ' adTypeText
    stm.Charset = "utf-8"
    stm.Open
    stm.LoadFromFile caminhoOrigem
    dados = stm.ReadText(-1)    ' adReadAll
    stm.Close

    ' Se a decodificacao UTF-8 produziu caracteres de substituicao, o
    ' arquivo original e CP1252: rele como Latin-1.
    If InStr(1, dados, ChrW$(&HFFFD)) > 0 Then
        Set stm = CreateObject("ADODB.Stream")
        stm.Type = 2
        stm.Charset = "iso-8859-1"
        stm.Open
        stm.LoadFromFile caminhoOrigem
        dados = stm.ReadText(-1)
        stm.Close
    End If

    ' Grava o temporario em CP1252 (Latin-1) para o Import do Word.
    destino = Environ$("TEMP") & "\z7imp_" & Format$(Now, "hhmmss") & _
              "_" & Int(Rnd * 10000) & ".bas"
    Set stm = CreateObject("ADODB.Stream")
    stm.Type = 2
    stm.Charset = "iso-8859-1"
    stm.Open
    stm.WriteText dados
    stm.SaveToFile destino, 2     ' adSaveCreateOverWrite
    stm.Close

    ConverterParaCP1252 = destino
    Exit Function

ErrorHandler:
    LogInstalador "Falha na conversao de " & caminhoOrigem & ": " & Err.Description
    ConverterParaCP1252 = caminhoOrigem   ' usa o arquivo original como fallback
End Function

' =============================================================================
' BARRA DE PROGRESSO SIMPLES PARA A STATUSBAR
' =============================================================================
Private Function RenderBarraInstalador(ByVal percentual As Long, ByVal msg As String) As String
    Dim cheios As Long
    cheios = Int(percentual / 5)
    If cheios > 20 Then cheios = 20
    RenderBarraInstalador = "[" & String(cheios, "#") & String(20 - cheios, "-") & _
        "] " & Format$(percentual, "0") & "% | " & msg & " (z7)"
End Function

' =============================================================================
' LOG MINIMO DE INSTALACAO (Janela Imediata - nao depende de Mod_05)
' =============================================================================
Private Sub LogInstalador(ByVal msg As String)
    On Error Resume Next
    Debug.Print Format$(Now, "yyyy-mm-dd hh:nn:ss") & " | INSTALL | " & msg
End Sub

' =============================================================================
' NORMALIZACAO DE ENCODING DOS .bas (100% VBA)
' =============================================================================
' Substitui o antigo utilitario de linha de comando de encoding: converte
' todos os Mod_*.bas de uma pasta para CP1252 (Latin-1) - formato canonico
' lido pelo editor VBA do Word - e repara a corrupcao classica de acentos
' (sequencias "??"/"?" deixadas por conversoes mal-sucedidas de encoding).
'
' Leitura: UTF-8 primeiro; se aparecerem caracteres de substituicao, o
' arquivo e relido como Latin-1. Gravacao: sempre CP1252.
' =============================================================================
Public Sub NormalizarEncodingBas()
    On Error GoTo ErrorHandler

    Dim resposta As VbMsgBoxResult
    Dim pasta As String
    Dim arquivos As Collection
    Dim caminho As Variant
    Dim fso As Object
    Dim nomeBase As String
    Dim total As Long

    resposta = MsgBox( _
        "Este utilitario normaliza os arquivos Mod_*.bas para CP1252 (Latin-1)" & vbCrLf & _
        "e repara acentuacoes corrompidas (sequencias de '?')." & vbCrLf & vbCrLf & _
        "Voce escolhera a pasta contendo os .bas (ex.: source\main)." & vbCrLf & vbCrLf & _
        "Continuar?", vbYesNo + vbQuestion, INST_TITULO)

    If resposta <> vbYes Then Exit Sub

    pasta = EscolherPastaModulos()
    If Len(pasta) = 0 Then Exit Sub

    Set arquivos = ListarArquivosBas(pasta)
    If arquivos.Count = 0 Then
        MsgBox "Nenhum arquivo Mod_*.bas encontrado em:" & vbCrLf & pasta, _
            vbExclamation, INST_TITULO
        Exit Sub
    End If

    Set fso = CreateObject("Scripting.FileSystemObject")

    For Each caminho In arquivos
        nomeBase = fso.GetBaseName(CStr(caminho))
        NormalizarEncodingArquivo CStr(caminho)
        total = total + 1
        LogInstalador "  [ENC] " & nomeBase & " - normalizado"
    Next

    MsgBox "Encoding normalizado em " & total & " arquivo(s)." & vbCrLf & vbCrLf & _
           "Pasta: " & pasta, vbInformation, INST_TITULO

    Exit Sub

ErrorHandler:
    MsgBox "Erro ao normalizar encoding: " & Err.Description, vbCritical, INST_TITULO
End Sub

' =============================================================================
' NORMALIZA UM ARQUIVO .bas PARA CP1252 (in-place)
' =============================================================================
Private Sub NormalizarEncodingArquivo(ByVal caminho As String)
    On Error GoTo ErrorHandler

    Dim dados As String

    dados = LerTextoInteligente(caminho)
    dados = Replace(dados, ChrW$(&HFFFD), "?")
    dados = RepararAcentosCorrompidos(dados)

    GravarTextoCP1252 caminho, dados
    Exit Sub

ErrorHandler:
    LogInstalador "Falha ao normalizar " & caminho & ": " & Err.Description
End Sub

' Le um arquivo de texto: UTF-8 primeiro; se a decodificacao produzir
' caracteres de substituicao, rele como Latin-1.
Private Function LerTextoInteligente(ByVal caminho As String) As String
    Dim stm As Object
    Dim dados As String

    Set stm = CreateObject("ADODB.Stream")
    stm.Type = 2                ' adTypeText
    stm.Charset = "utf-8"
    stm.Open
    stm.LoadFromFile caminho
    dados = stm.ReadText(-1)
    stm.Close

    If InStr(1, dados, ChrW$(&HFFFD)) > 0 Then
        Set stm = CreateObject("ADODB.Stream")
        stm.Type = 2
        stm.Charset = "iso-8859-1"
        stm.Open
        stm.LoadFromFile caminho
        dados = stm.ReadText(-1)
        stm.Close
    End If

    LerTextoInteligente = dados
End Function

' Grava o texto como CP1252 (Latin-1), formato canonico do projeto.
Private Sub GravarTextoCP1252(ByVal caminho As String, ByVal dados As String)
    Dim stm As Object

    Set stm = CreateObject("ADODB.Stream")
    stm.Type = 2
    stm.Charset = "iso-8859-1"
    stm.Open
    stm.WriteText dados
    stm.SaveToFile caminho, 2     ' adSaveCreateOverWrite
    stm.Close
End Sub

' =============================================================================
' REPARO DE ACENTOS CORROMPIDOS
' =============================================================================
' Recupera a acentuacao perdida em conversoes de encoding: substituicoes
' literais conhecidas ("a??o" -> "acao" com cedilha/til) e o padrao
' classico "letra?letra", onde o '?' representa o acento sumido.
' =============================================================================
Private Function RepararAcentosCorrompidos(ByVal t As String) As String
    On Error GoTo ErrorHandler

    Dim aAc As String, eAc As String, iAc As String
    Dim oAc As String, uAc As String, aTl As String
    Dim oTl As String, cCe As String, aUp As String

    aAc = ChrW$(&HE1)   ' a com acento agudo
    eAc = ChrW$(&HE9)   ' e com acento agudo
    iAc = ChrW$(&HED)   ' i com acento agudo
    oAc = ChrW$(&HF3)   ' o com acento agudo
    uAc = ChrW$(&HFA)   ' u com acento agudo
    aTl = ChrW$(&HE3)   ' a com til
    oTl = ChrW$(&HF5)   ' o com til
    cCe = ChrW$(&HE7)   ' c cedilha
    aUp = ChrW$(&HC1)   ' A com acento agudo

    ' Substituicoes de sequencias duplas de '?' (mais comuns)
    t = Replace(t, "a??o", "a" & cCe & aTl & "o")
    t = Replace(t, "A??O", ChrW$(&HC7) & ChrW$(&HC3) & "O")
    t = Replace(t, "a??es", "a" & cCe & oTl & "es")
    t = Replace(t, "A??ES", ChrW$(&HC7) & ChrW$(&HD5) & "ES")
    t = Replace(t, "??o", cCe & aTl & "o")
    t = Replace(t, "??O", ChrW$(&HC7) & ChrW$(&HC3) & "O")
    t = Replace(t, "??es", cCe & oTl & "es")
    t = Replace(t, "??ES", ChrW$(&HC7) & ChrW$(&HD5) & "ES")

    ' Substituicoes de palavras especificas com '?' simples
    t = Replace(t, "REVIS?O", "REVIS" & aTl & "O")
    t = Replace(t, "revis?o", "revis" & aTl & "o")
    t = Replace(t, "Revis?o", "Revis" & aTl & "o")
    t = Replace(t, "CONTE?DO", "CONTE" & uAc & "DO")
    t = Replace(t, "conte?do", "conte" & uAc & "do")
    t = Replace(t, "DIAGN?STICO", "DIAGN" & oAc & "STICO")
    t = Replace(t, "Diagn?stico", "Diagn" & oAc & "stico")
    t = Replace(t, "CONCLU?DA", "CONCLU" & iAc & "DA")
    t = Replace(t, "conclu?da", "conclu" & iAc & "da")
    t = Replace(t, "CONSTR?I", "CONSTR" & oAc & "I")
    t = Replace(t, "PAR?GRAFOS", "PAR" & aUp & "GRAFOS")
    t = Replace(t, "PAR?GRAFO", "PAR" & aUp & "GRAFO")
    t = Replace(t, "par?grafos", "par" & aAc & "grafos")
    t = Replace(t, "par?grafo", "par" & aAc & "grafo")

    ' Padrao geral "letra?letra": o '?' representa o acento perdido
    t = RepararInterrogacoes(t, aAc, eAc, iAc, oAc, uAc, aTl, oTl)

    RepararAcentosCorrompidos = t
    Exit Function

ErrorHandler:
    RepararAcentosCorrompidos = t
End Function

' Percorre o texto trocando cada '?' pela vogal acentuada provavel, com base
' na letra seguinte (mesma heuristica do antigo utilitario de encoding).
Private Function RepararInterrogacoes( _
    ByVal t As String, _
    ByVal aAc As String, ByVal eAc As String, ByVal iAc As String, _
    ByVal oAc As String, ByVal uAc As String, ByVal aTl As String, _
    ByVal oTl As String) As String

    Dim c() As String
    Dim i As Long
    Dim prox As String
    Dim seg As String

    c = Split(t, "?")
    If UBound(c) = 0 Then
        RepararInterrogacoes = t
        Exit Function
    End If

    Dim resultado As String
    resultado = c(0)

    For i = 1 To UBound(c)
        Dim trecho As String
        trecho = c(i)
        prox = ""
        seg = ""
        If Len(trecho) > 0 Then prox = LCase$(Left$(trecho, 1))
        If Len(trecho) > 1 Then seg = LCase$(Mid$(trecho, 2, 1))

        Dim acento As String
        If prox = "o" Or prox = "" Then
            ' "?o" no fim de palavra -> til (revisao); senao agudo
            If Len(trecho) = 1 Or Not (seg Like "[a-z]") Then
                acento = aTl
            Else
                acento = oAc
            End If
        ElseIf prox = "e" Then
            acento = eAc
        ElseIf prox = "v" Then
            acento = aAc
        ElseIf prox = "d" Or prox = "b" Or prox = "l" Or prox = "m" Then
            acento = uAc
        ElseIf prox = "n" Or prox = "g" Then
            acento = iAc
        ElseIf prox = "r" Or prox = "p" Then
            acento = oAc
        ElseIf prox = "t" Or prox = "s" Then
            acento = eAc
        ElseIf prox = "f" Then
            acento = aAc
        ElseIf prox = "c" Then
            acento = ChrW$(&HEA)   ' e circunflexo
        Else
            acento = eAc
        End If

        resultado = resultado & acento & trecho
    Next

    RepararInterrogacoes = resultado
End Function