Attribute VB_Name = "Mod_08_Ementa"
Option Explicit

' Mod_08_Ementa
' =============================================================================
' Z7_STDPROPOSERS - Sistema de Padronizacao de Proposituras Legislativas
' =============================================================================
' Licenca: GNU GPLv3 (https://www.gnu.org/licenses/gpl-3.0.html)
' Autor: Christian Martin dos Santos (chrmsantos@gmail.com)

Public Sub ForceEmentaSpacing(doc As Document)
    On Error GoTo ErrorHandler

    If doc Is Nothing Then Exit Sub

    ' Localiza a ementa (preferencia pelo indice estrutural, com fallback heuristico)
    Dim ementaIdx As Long
    ementaIdx = FindEmentaParagraphIndex(doc)
    If ementaIdx <= 0 Or ementaIdx > doc.Paragraphs.count Then Exit Sub

    ' Garante que a ementa existe e tem conteudo
    Dim ementaText As String
    ementaText = Trim(Replace(Replace(doc.Paragraphs(ementaIdx).Range.text, vbCr, ""), vbLf, ""))
    If Len(ementaText) = 0 Then Exit Sub

    Dim totalBefore As Long
    Dim idxShift As Long
    Dim newIdx As Long

    totalBefore = doc.Paragraphs.count

    ' =========================================================================
    ' 1. EXATAMENTE 1 PARAGRAFO EM BRANCO ABAIXO DA EMENTA
    ' (remocoes/insercoes abaixo nao deslocam o indice da ementa)
    ' =========================================================================
    RemoveBlankLinesAfter doc, ementaIdx
    InsertBlankLinesAfter doc, ementaIdx, 1

    ' =========================================================================
    ' 2. EXATAMENTE 1 PARAGRAFO EM BRANCO ACIMA DA EMENTA
    ' (remocoes/insercoes acima deslocam o indice da ementa)
    ' =========================================================================
    newIdx = RemoveBlankLinesBefore(doc, ementaIdx)
    InsertBlankLinesBefore doc, newIdx, 1
    ementaIdx = newIdx + 1

    ' Ajusta indices estruturais conforme o deslocamento liquido de paragrafos
    idxShift = doc.Paragraphs.count - totalBefore
    ementaParaIndex = ementaIdx
    If tituloJustificativaIndex > 0 Then tituloJustificativaIndex = tituloJustificativaIndex + idxShift
    If dataParaIndex > 0 Then dataParaIndex = dataParaIndex + idxShift

    LogMessage "ForceEmentaSpacing: 1 paragrafo em branco garantido acima e abaixo da Ementa", LOG_LEVEL_INFO

    Exit Sub

ErrorHandler:
    LogMessage "Erro ao inserir espacamento da Ementa: " & Err.Description, LOG_LEVEL_WARNING
End Sub

'================================================================================
' FORCE DATA SPACING - Garante exatamente 2 paragrafos em branco acima da Data
' Executada como ULTIMA etapa para nao ser desfeita por processamento posterior
' de padronizacao de linhas puladas.
'================================================================================

Public Sub ForceDataSpacing(doc As Document)
    On Error GoTo ErrorHandler

    If doc Is Nothing Then Exit Sub

    ' Localiza a Data (indice estrutural validado por texto; fallback por varredura)
    Dim dataIdx As Long
    dataIdx = dataParaIndex
    If dataIdx <= 0 Or dataIdx > doc.Paragraphs.count Then
        dataIdx = FindDataParagraphIndex(doc)
    ElseIf Not IsDataElement(doc.Paragraphs(dataIdx)) Then
        dataIdx = FindDataParagraphIndex(doc)
    End If
    If dataIdx <= 0 Or dataIdx > doc.Paragraphs.count Then Exit Sub

    ' Garante que a data existe e tem conteudo
    Dim dataText As String
    dataText = Trim(Replace(Replace(doc.Paragraphs(dataIdx).Range.text, vbCr, ""), vbLf, ""))
    If Len(dataText) = 0 Then Exit Sub

    Dim newIdx As Long

    ' =========================================================================
    ' EXATAMENTE 2 PARAGRAFOS EM BRANCO ACIMA DA DATA
    ' =========================================================================
    newIdx = RemoveBlankLinesBefore(doc, dataIdx)
    InsertBlankLinesBefore doc, newIdx, 2
    dataIdx = newIdx + 2
    dataParaIndex = dataIdx

    LogMessage "ForceDataSpacing: 2 paragrafos em branco garantidos acima da Data", LOG_LEVEL_INFO

    Exit Sub

ErrorHandler:
    LogMessage "Erro ao inserir espacamento da Data: " & Err.Description, LOG_LEVEL_WARNING
End Sub

' Localiza o paragrafo de Data por varredura (fallback quando o indice
' estrutural esta obsoleto). Procura nos ultimos 12 paragrafos, de baixo
' para cima, usando os mesmos criterios de IsDataElement.
Private Function FindDataParagraphIndex(doc As Document) As Long
    On Error GoTo ErrorHandler

    FindDataParagraphIndex = 0

    Dim i As Long
    Dim firstIdx As Long
    firstIdx = doc.Paragraphs.count - 12
    If firstIdx < 1 Then firstIdx = 1

    For i = doc.Paragraphs.count To firstIdx Step -1
        If i > doc.Paragraphs.count Then Exit For
        If IsDataElement(doc.Paragraphs(i)) Then
            FindDataParagraphIndex = i
            Exit Function
        End If
    Next i

    Exit Function

ErrorHandler:
    FindDataParagraphIndex = 0
End Function

'================================================================================
' EMENTA - Remove prefixos "EMENTA:" / "ASSUNTO:" quando forem a primeira palavra
'================================================================================

Public Sub RemoveEmentaLeadingLabelPrefix(doc As Document)
    On Error GoTo ErrorHandler

    Dim rng As Range
    Set rng = GetEmentaRange(doc)
    If rng Is Nothing Then Exit Sub

    Dim deleteLen As Long
    deleteLen = GetEmentaLeadingLabelDeleteLen(rng.text)
    If deleteLen <= 0 Then Exit Sub

    Dim delRng As Range
    Set delRng = rng.Duplicate
    delRng.Start = rng.Start
    delRng.End = rng.Start + deleteLen
    delRng.Delete

    documentDirty = True
    Exit Sub

ErrorHandler:
    LogMessage "Erro ao remover prefixo da ementa: " & Err.Description, LOG_LEVEL_WARNING
End Sub

'================================================================================
' EMENTA - Remove sufixo ", neste municipio" quando estiver no final
' Regras:
' - Case-insensitive
' - Remove variantes: ", neste municipio" e ",neste municipio" (inclui "Municipio")
' - Se ja existir ponto final no fim da ementa, mantem
' - Se nao existir, insere ponto final apos a exclusao
'================================================================================

Public Sub RemoveEmentaTrailingMunicipioSuffix(doc As Document)
    On Error GoTo ErrorHandler

    Dim rng As Range
    Set rng = GetEmentaRange(doc)
    If rng Is Nothing Then Exit Sub

    Dim contentRng As Range
    Set contentRng = rng.Duplicate

    ' Range da ementa sem marca de paragrafo e sem espacos finais (inclui NBSP)
    If contentRng.End > contentRng.Start Then
        If Right$(contentRng.text, 1) = vbCr Then
            contentRng.End = contentRng.End - 1
        End If
    End If
    Do While contentRng.End > contentRng.Start
        If Right$(contentRng.text, 1) = " " Or Right$(contentRng.text, 1) = vbTab Or Right$(contentRng.text, 1) = ChrW(160) Then
            contentRng.End = contentRng.End - 1
        Else
            Exit Do
        End If
    Loop

    Dim rawText As String
    rawText = contentRng.text
    If Len(rawText) = 0 Then Exit Sub

    ' Normaliza NBSP para comparacao (mantem mesmo comprimento)
    Dim normalizedText As String
    normalizedText = Replace(rawText, ChrW(160), " ")
    If Len(normalizedText) = 0 Then Exit Sub

    ' Construcao ASCII-safe de ",neste municipio" (com e sem acento)
    Dim municipio1 As String
    Dim municipio2 As String
    municipio1 = "mun" & ChrW(237) & "cipio" ' munic�pio (com acento)
    municipio2 = "municipio"               ' municipio (sem acento)
    
    Dim suffix1 As String, suffix2 As String
    Dim suffix3 As String, suffix4 As String
    suffix1 = ",neste " & municipio1
    suffix2 = ", neste " & municipio1
    suffix3 = ",neste " & municipio2
    suffix4 = ", neste " & municipio2

    Dim lowerText As String
    lowerText = LCase$(normalizedText)

    ' Regra do ponto final: se ja existir, mantem; senao, adiciona apos exclusao
    Dim hadFinalPeriod As Boolean
    hadFinalPeriod = (Right$(lowerText, 1) = ".")

    Dim lowerBase As String
    lowerBase = lowerText
    If hadFinalPeriod And Len(lowerBase) > 1 Then
        lowerBase = Left$(lowerBase, Len(lowerBase) - 1)
    End If

    Dim deleteSuffix As String
    deleteSuffix = ""

    If Len(lowerBase) >= Len(suffix1) Then
        If Right$(lowerBase, Len(suffix1)) = LCase$(suffix1) Then
            deleteSuffix = suffix1
        End If
    End If

    If deleteSuffix = "" And Len(lowerBase) >= Len(suffix2) Then
        If Right$(lowerBase, Len(suffix2)) = LCase$(suffix2) Then
            deleteSuffix = suffix2
        End If
    End If

    If deleteSuffix = "" And Len(lowerBase) >= Len(suffix3) Then
        If Right$(lowerBase, Len(suffix3)) = LCase$(suffix3) Then
            deleteSuffix = suffix3
        End If
    End If

    If deleteSuffix = "" And Len(lowerBase) >= Len(suffix4) Then
        If Right$(lowerBase, Len(suffix4)) = LCase$(suffix4) Then
            deleteSuffix = suffix4
        End If
    End If

    If deleteSuffix = "" Then Exit Sub

    ' Remove o sufixo no Range real (mantem demais pontuacoes/texto)
    Dim pos As Long
    pos = InStrRev(lowerBase, LCase$(deleteSuffix))
    If pos <= 0 Then Exit Sub
    If (pos + Len(deleteSuffix) - 1) <> Len(lowerBase) Then Exit Sub

    Dim delRng As Range
    Set delRng = contentRng.Duplicate
    delRng.Start = contentRng.Start + pos - 1
    delRng.End = delRng.Start + Len(deleteSuffix)
    delRng.Delete

    ' Recalcula ementa sem marca de paragrafo e sem espacos finais
    Set contentRng = rng.Duplicate
    If contentRng.End > contentRng.Start Then
        If Right$(contentRng.text, 1) = vbCr Then
            contentRng.End = contentRng.End - 1
        End If
    End If
    Do While contentRng.End > contentRng.Start
        If Right$(contentRng.text, 1) = " " Or Right$(contentRng.text, 1) = vbTab Or Right$(contentRng.text, 1) = ChrW(160) Then
            contentRng.End = contentRng.End - 1
        Else
            Exit Do
        End If
    Loop

    ' Aplica regra do ponto final
    If Not hadFinalPeriod Then
        If contentRng.End > contentRng.Start Then
            If Right$(contentRng.text, 1) <> "." Then
                contentRng.Collapse wdCollapseEnd
                contentRng.InsertAfter "."
            End If
        Else
            ' Ementa ficou vazia por algum motivo: nao insere ponto
        End If
    End If

    documentDirty = True
    Exit Sub

ErrorHandler:
    LogMessage "Erro ao remover sufixo da ementa: " & Err.Description, LOG_LEVEL_WARNING
End Sub

'================================================================================
' EMENTA - Remove aspas envolventes ("...", �...�, �...�, '...')
' Regras:
' - Remove aspas duplas ou simples do inicio e fim do paragrafo da ementa
' - Trata aspas ASCII (" ') e tipograficas (� � � �)
' - So remove se ambos os lados tiverem aspas correspondentes
'================================================================================

Public Sub RemoveEmentaQuotes(doc As Document)
    On Error GoTo ErrorHandler

    Dim rng As Range
    Set rng = GetEmentaRange(doc)
    If rng Is Nothing Then Exit Sub

    ' Range de conteudo: sem marca de paragrafo final
    Dim contentRng As Range
    Set contentRng = rng.Duplicate
    If contentRng.End > contentRng.Start Then
        If Right$(contentRng.text, 1) = vbCr Then
            contentRng.End = contentRng.End - 1
        End If
    End If
    If contentRng.End <= contentRng.Start Then Exit Sub

    Dim txt As String
    txt = contentRng.text
    If Len(txt) < 2 Then Exit Sub

    Dim firstCh    As String
    Dim lastCh     As String
    Dim prevLastCh As String
    firstCh    = Left$(txt, 1)
    lastCh     = Right$(txt, 1)
    prevLastCh = ""
    If Len(txt) >= 2 Then prevLastCh = Mid$(txt, Len(txt) - 1, 1)

    ' closeOffset: posicao da aspa de fechamento contada a partir do fim do contentRng
    '   1 = ultimo caractere e a aspa
    '   2 = penultimo e a aspa; ultimo e ponto final
    Dim isMatch     As Boolean
    Dim closeOffset As Long
    isMatch     = False
    closeOffset = 1

    If firstCh = Chr(34) And lastCh = Chr(34) Then isMatch = True          ' " ... "
    If firstCh = ChrW(8220) And lastCh = ChrW(8221) Then isMatch = True   ' � ... �
    If firstCh = Chr(39) And lastCh = Chr(39) Then isMatch = True          ' ' ... '
    If firstCh = ChrW(8216) And lastCh = ChrW(8217) Then isMatch = True   ' � ... �

    ' Caso 2: ponto final apos aspa de fechamento ("texto".)
    If Not isMatch And lastCh = "." And Len(txt) >= 3 Then
        If firstCh = Chr(34)    And prevLastCh = Chr(34)    Then isMatch = True: closeOffset = 2
        If firstCh = ChrW(8220) And prevLastCh = ChrW(8221) Then isMatch = True: closeOffset = 2
        If firstCh = Chr(39)    And prevLastCh = Chr(39)    Then isMatch = True: closeOffset = 2
        If firstCh = ChrW(8216) And prevLastCh = ChrW(8217) Then isMatch = True: closeOffset = 2
    End If

    If Not isMatch Then Exit Sub

    ' Remove aspa de fechamento primeiro (nao desloca o inicio do Range)
    Dim closeRng As Range
    Set closeRng = contentRng.Duplicate
    closeRng.Start = contentRng.End - closeOffset
    closeRng.End   = contentRng.End - closeOffset + 1
    closeRng.Delete

    ' Remove aspa de abertura
    Dim openRng As Range
    Set openRng = rng.Duplicate
    openRng.Start = rng.Start
    openRng.End   = rng.Start + 1
    openRng.Delete

    documentDirty = True
    Exit Sub

ErrorHandler:
    LogMessage "Erro ao remover aspas da ementa: " & Err.Description, LOG_LEVEL_WARNING
End Sub

'================================================================================
' EMENTA - Substitui "Indica ao DAE" ou "Sugere ao DAE" por "Indica ao Poder Executivo Municipal"
' em indica��es (documentos cujo t�tulo come�a com "INDICA��O").
'================================================================================

Public Sub ProcessEmentaIndicacao(doc As Document)
    On Error GoTo ErrorHandler

    If doc Is Nothing Then Exit Sub

    Dim titleRng As Range
    Set titleRng = GetTituloRange(doc)
    If titleRng Is Nothing Then Exit Sub

    Dim titleText As String
    titleText = UCase$(Trim$(Replace(titleRng.Text, vbCr, "")))
    If Left$(titleText, 6) <> "INDICA" Then Exit Sub

    Dim ementaRng As Range
    Set ementaRng = GetEmentaRange(doc)
    If ementaRng Is Nothing Then Set ementaRng = FindEmentaParagraphForMunicipioCleanup(doc)
    If ementaRng Is Nothing Then Exit Sub

    Dim originalText As String
    originalText = ementaRng.Text
    Dim hasCr As Boolean
    hasCr = (Right$(originalText, 1) = vbCr)
    If hasCr Then originalText = Left$(originalText, Len(originalText) - 1)

    Dim txt As String
    txt = Trim$(Replace(originalText, ChrW(160), " "))
    Dim lowerTxt As String
    lowerTxt = LCase$(txt)
    Dim prefix As String
    Dim replacement As String

    ' Literal acentuado em construcao ASCII-safe: "por intermedio do DAE".
    Dim daeMid As String
    daeMid = "por interm" & ChrW(233) & "dio do DAE"

    ' DAE: explicita que a medida sera executada por intermedio da autarquia.
    prefix = "indica ao dae"
    If Left$(lowerTxt, Len(prefix)) = prefix Then
        replacement = "Indica ao Poder Executivo Municipal, " & daeMid & "," & Mid$(txt, Len(prefix) + 1)
    ElseIf Left$(lowerTxt, Len("sugere ao dae")) = "sugere ao dae" Then
        prefix = "sugere ao dae"
        replacement = "Indica ao Poder Executivo Municipal, " & daeMid & "," & Mid$(txt, Len(prefix) + 1)
    Else
        ' Padroniza referencias nominais ao prefeito e construcoes iniciadas por Sugere.
        prefix = "indica ao prefeito municipal rafael piovezan"
        If Left$(lowerTxt, Len(prefix)) = prefix Then
            replacement = "Indica ao Poder Executivo Municipal" & Mid$(txt, Len(prefix) + 1)
        Else
            prefix = "indica ao prefeito rafael piovezan"
            If Left$(lowerTxt, Len(prefix)) = prefix Then
                replacement = "Indica ao Poder Executivo Municipal" & Mid$(txt, Len(prefix) + 1)
            ElseIf Left$(lowerTxt, Len("sugere ao ")) = "sugere ao " Then
                prefix = "sugere ao "
                replacement = "Indica ao Poder Executivo Municipal " & Mid$(txt, Len(prefix) + 1)
            Else
                prefix = ""
                replacement = txt
            End If
        End If
    End If

    If prefix <> "" Then
        If hasCr Then
            SafeReplaceText ementaRng, replacement & vbCr
        Else
            SafeReplaceText ementaRng, replacement
        End If
        documentDirty = True
        LogMessage "ProcessEmentaIndicacao: ementa padronizada para o Poder Executivo Municipal", LOG_LEVEL_INFO
    End If

    Exit Sub

ErrorHandler:
    LogMessage "Erro ao processar ementa da indicacao: " & Err.Description, LOG_LEVEL_WARNING
End Sub

' Localiza o paragrafo de ementa quando GetEmentaRange nao identificou:
' a primeira linha preenchida apos o titulo INDICA*.
Private Function FindEmentaParagraphForMunicipioCleanup(ByVal doc As Document) As Range
    On Error GoTo SafeExit

    Dim i As Long
    Dim txt As String
    Dim foundTitle As Boolean

    For i = 1 To doc.Paragraphs.Count
        txt = doc.Paragraphs(i).Range.Text
        txt = Replace(txt, vbCr, "")
        txt = Replace(txt, vbLf, "")
        txt = Trim$(txt)

        If Not foundTitle Then
            ' O prefixo INDICA e ASCII: evita falhas de comparacao por acentuacao.
            If UCase$(Left$(txt, 6)) = "INDICA" Then foundTitle = True
        ElseIf Len(txt) > 0 Then
            ' A primeira linha preenchida depois do titulo e a ementa.
            Set FindEmentaParagraphForMunicipioCleanup = doc.Paragraphs(i).Range
            Exit Function
        End If
    Next i

SafeExit:
    Set FindEmentaParagraphForMunicipioCleanup = Nothing
End Function

' Remove o sufixo "neste municipio" (com/sem acento e virgula) do fim do texto,
' preservando o restante e aplicando a regra do ponto final.
Private Function RemoveMunicipioSuffixFromText(ByVal sourceText As String, ByRef changed As Boolean) As String
    Dim txt As String
    Dim tokenAccented As String
    Dim tokenPlain As String
    Dim pos As Long
    Dim tokenLen As Long

    changed = False
    txt = Replace(sourceText, ChrW(160), " ")
    txt = Trim$(txt)

    ' Remove o ponto final temporariamente para localizar o sufixo no fim.
    If Len(txt) > 0 Then
        If Right$(txt, 1) = "." Then txt = RTrim$(Left$(txt, Len(txt) - 1))
    End If

    tokenAccented = "neste munic" & ChrW(237) & "pio"
    tokenPlain = "neste municipio"
    pos = InStrRev(LCase$(txt), tokenAccented, -1, vbTextCompare)
    tokenLen = Len(tokenAccented)
    If pos = 0 Then
        pos = InStrRev(LCase$(txt), tokenPlain, -1, vbTextCompare)
        tokenLen = Len(tokenPlain)
    End If

    If pos > 0 Then
        ' So remove quando o sufixo estiver efetivamente no final do texto.
        If Len(Trim$(Mid$(txt, pos + tokenLen))) = 0 Then
            txt = RTrim$(Left$(txt, pos - 1))
            If Len(txt) > 0 Then
                If Right$(txt, 1) = "," Then txt = RTrim$(Left$(txt, Len(txt) - 1))
            End If
            changed = True
        End If
    End If

    If changed And Len(txt) > 0 Then
        If Right$(txt, 1) <> "." Then txt = txt & "."
    End If
    RemoveMunicipioSuffixFromText = txt
End Function

' Remove o sufixo "neste municipio" do CORPO da indicacao, preservando a
' justificativa: o intervalo do corpo ja e delimitado pela estrutura
' identificada (GetCorpoRange exclui ementa, vocativo e justificativa).
Public Sub RemoveTrailingMunicipioFromBody(ByVal doc As Document)
    On Error GoTo ErrorHandler

    If doc Is Nothing Then Exit Sub

    Dim corpoRng As Range
    Set corpoRng = GetCorpoRange(doc)
    If corpoRng Is Nothing Then Exit Sub

    Dim paras As Paragraphs
    Set paras = corpoRng.Paragraphs

    Dim i As Long
    For i = paras.Count To 1 Step -1
        Dim paraText As String
        paraText = paras(i).Range.Text
        Dim hasCr As Boolean
        hasCr = (Right$(paraText, 1) = vbCr)
        If hasCr Then paraText = Left$(paraText, Len(paraText) - 1)

        Dim changed As Boolean
        Dim revisedText As String
        revisedText = RemoveMunicipioSuffixFromText(paraText, changed)

        If changed Then
            Dim paraRng As Range
            Set paraRng = paras(i).Range.Duplicate
            If paraRng.End > paraRng.Start Then
                If Right$(paraRng.Text, 1) = vbCr Then paraRng.End = paraRng.End - 1
            End If
            paraRng.Text = revisedText
            documentDirty = True
        End If
    Next i

    Exit Sub

ErrorHandler:
    LogMessage "Erro ao remover sufixo do corpo: " & Err.Description, LOG_LEVEL_WARNING
End Sub

' Padroniza a ementa de REQUERIMENTOS de informacoes dirigidos ao Prefeito
' Municipal: "Requer informacoes ao Poder Executivo Municipal...".
' Evita repetir a expressao quando ja padronizada e preserva o restante da
' ementa, o corpo e o enderecamento do documento.
Public Sub ProcessEmentaRequerimentoInformacoes(ByVal doc As Document)
    On Error GoTo ErrorHandler

    If doc Is Nothing Then Exit Sub

    Dim titleRng As Range
    Set titleRng = GetTituloRange(doc)
    If titleRng Is Nothing Then Exit Sub

    Dim titleText As String
    titleText = UCase$(Trim$(Replace(titleRng.Text, vbCr, "")))
    If Left$(titleText, 12) <> "REQUERIMENTO" Then Exit Sub

    ' Confirma que o destinatario formal ao Prefeito aparece no trecho final.
    If Not HasPrefeitoAddressNearEnd(doc) Then Exit Sub

    Dim ementaRng As Range
    Set ementaRng = GetEmentaRange(doc)
    If ementaRng Is Nothing Then Exit Sub

    Dim originalText As String
    originalText = ementaRng.Text
    Dim hasCr As Boolean
    hasCr = (Right$(originalText, 1) = vbCr)
    If hasCr Then originalText = Left$(originalText, Len(originalText) - 1)

    Dim txt As String
    txt = Trim$(Replace(originalText, ChrW(160), " "))
    Dim lowerTxt As String
    lowerTxt = LCase$(txt)

    ' Aplica somente a requerimentos cuja ementa trate de pedido de informacoes.
    If Left$(lowerTxt, 7) <> "requer " Then Exit Sub
    If InStr(1, lowerTxt, "inform", vbTextCompare) = 0 Then Exit Sub

    ' Literais acentuados em construcao ASCII-safe ("informacoes").
    Dim infoAcc As String
    infoAcc = "informa" & ChrW(231) & ChrW(245) & "es"

    Dim accToPoder As String
    Dim plainToPoder As String
    Dim accToPrefeito As String
    Dim plainToPrefeito As String
    Dim accOnly As String
    Dim plainOnly As String
    accToPoder = "requer " & infoAcc & " ao poder executivo municipal"
    plainToPoder = "requer informacoes ao poder executivo municipal"
    accToPrefeito = "requer " & infoAcc & " ao prefeito municipal"
    plainToPrefeito = "requer informacoes ao prefeito municipal"
    accOnly = "requer " & infoAcc
    plainOnly = "requer informacoes"

    ' Evita duplicidade e normaliza eventual destinatario nominal.
    If InStr(1, lowerTxt, accToPoder, vbTextCompare) = 1 _
       Or InStr(1, lowerTxt, plainToPoder, vbTextCompare) = 1 Then Exit Sub

    Dim remainder As String
    If Left$(lowerTxt, Len(accToPrefeito)) = accToPrefeito Then
        remainder = Mid$(txt, Len(accToPrefeito) + 1)
    ElseIf Left$(lowerTxt, Len(plainToPrefeito)) = plainToPrefeito Then
        remainder = Mid$(txt, Len(plainToPrefeito) + 1)
    ElseIf Left$(lowerTxt, Len(accOnly)) = accOnly Then
        remainder = Mid$(txt, Len(accOnly) + 1)
    ElseIf Left$(lowerTxt, Len(plainOnly)) = plainOnly Then
        remainder = Mid$(txt, Len(plainOnly) + 1)
    Else
        Exit Sub
    End If

    Dim replacement As String
    replacement = "Requer " & infoAcc & " ao Poder Executivo Municipal" & remainder

    If hasCr Then
        SafeReplaceText ementaRng, replacement & vbCr
    Else
        SafeReplaceText ementaRng, replacement
    End If

    documentDirty = True
    LogMessage "ProcessEmentaRequerimentoInformacoes: destinatario Poder Executivo Municipal explicitado na ementa", LOG_LEVEL_INFO
    Exit Sub

ErrorHandler:
    LogMessage "Erro ao padronizar ementa de requerimento de informacoes: " & Err.Description, LOG_LEVEL_WARNING
End Sub

' Confirma que o documento esta formalmente enderecado ao Prefeito Municipal
' no trecho final (voce de tratamento da indicacao/requerimento).
Private Function HasPrefeitoAddressNearEnd(ByVal doc As Document) As Boolean
    On Error GoTo SafeExit
    HasPrefeitoAddressNearEnd = False
    If doc Is Nothing Then Exit Function

    Dim firstCheck As Long
    Dim i As Long
    Dim txt As String
    firstCheck = doc.Paragraphs.Count - 12
    If firstCheck < 1 Then firstCheck = 1

    For i = doc.Paragraphs.Count To firstCheck Step -1
        txt = UCase$(Trim$(Replace(doc.Paragraphs(i).Range.Text, vbCr, "")))
        If InStr(1, txt, "PREFEITO MUNICIPAL", vbTextCompare) > 0 _
           Or InStr(1, txt, "PREFEITO RAFAEL", vbTextCompare) > 0 _
           Or InStr(1, txt, "PREFEITO", vbTextCompare) > 0 And InStr(1, txt, "EXCELENT", vbTextCompare) > 0 Then
            HasPrefeitoAddressNearEnd = True
            Exit Function
        End If
    Next i
SafeExit:
End Function


Public Function GetEmentaLeadingLabelDeleteLen(ByVal txt As String) As Long
    On Error GoTo ErrorHandler

    GetEmentaLeadingLabelDeleteLen = 0
    If Len(txt) = 0 Then Exit Function

    Dim i As Long
    i = 1

    ' Ignora espacos/tabs no inicio
    Dim ch As String
    Do While i <= Len(txt)
        ch = Mid$(txt, i, 1)
        If ch = " " Or ch = vbTab Then
            i = i + 1
        Else
            Exit Do
        End If
    Loop

    Dim wordLen As Long
    If i + 5 <= Len(txt) And LCase$(Mid$(txt, i, 6)) = "ementa" Then
        wordLen = 6
    ElseIf i + 6 <= Len(txt) And LCase$(Mid$(txt, i, 7)) = "assunto" Then
        wordLen = 7
    Else
        Exit Function
    End If

    Dim j As Long
    j = i + wordLen

    ' Ignora espacos/tabs entre a palavra e o ':'
    Do While j <= Len(txt)
        ch = Mid$(txt, j, 1)
        If ch = " " Or ch = vbTab Then
            j = j + 1
        Else
            Exit Do
        End If
    Loop

    ' Exige ':' para considerar prefixo
    If j > Len(txt) Then Exit Function
    If Mid$(txt, j, 1) <> ":" Then Exit Function
    j = j + 1

    ' Ignora espacos/tabs apos ':'
    Do While j <= Len(txt)
        ch = Mid$(txt, j, 1)
        If ch = " " Or ch = vbTab Then
            j = j + 1
        Else
            Exit Do
        End If
    Loop

    ' j aponta para o primeiro caractere a manter (ou para o CR final)
    GetEmentaLeadingLabelDeleteLen = j - 1
    Exit Function

ErrorHandler:
    GetEmentaLeadingLabelDeleteLen = 0
End Function

'================================================================================
' CONFIGURACAO DE PAGINA
'================================================================================
