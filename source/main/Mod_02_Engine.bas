Attribute VB_Name = "Mod_02_Engine"
Option Explicit

' Mod_02_Engine.bas
' =============================================================================
' Z7_STDPROPOSERS - Sistema de Padronizacao de Proposituras Legislativas
' =============================================================================
' Licenca: GNU GPLv3 (https://www.gnu.org/licenses/gpl-3.0.html)
' Autor: Christian Martin dos Santos (chrmsantos@gmail.com)
' =============================================================================
'================================================================================
' FUNCOES DE VALIDACAO E COMPATIBILIDADE
'================================================================================
Public Function ValidateDocument(doc As Document) As Boolean
    On Error GoTo ErrorHandler

    ValidateDocument = False

    If doc Is Nothing Then
        LogMessage "Documento e Nothing", LOG_LEVEL_ERROR
        Exit Function
    End If

    If doc.Paragraphs.count = 0 Then
        LogMessage "Documento nao tem paragrafos", LOG_LEVEL_WARNING
        Exit Function
    End If

    ValidateDocument = True
    Exit Function

ErrorHandler:
    LogMessage "Erro na validacao do documento: " & Err.Description, LOG_LEVEL_ERROR
    ValidateDocument = False
End Function

'================================================================================
' IDENTIFICACAO DE ELEMENTOS ESTRUTURAIS DA PROPOSITURA
'================================================================================

'--------------------------------------------------------------------------------
' IsVocativoElement - Identifica se o paragrafo e o vocativo
'--------------------------------------------------------------------------------
Public Function IsVocativoElement(para As Paragraph) As Boolean
    On Error GoTo ErrorHandler

    IsVocativoElement = False

    ' Validacao de seguranca
    If para Is Nothing Then Exit Function

    ' Verifica se contem texto
    Dim paraText As String
    paraText = Trim(para.Range.text)
    If Len(paraText) = 0 Then Exit Function

    ' Normaliza para comparacao (remove acentos, caixa baixa, quebras de linha)
    Dim normText As String
    normText = NormalizeForComparison(Trim$(Replace(Replace(paraText, vbCr, ""), vbLf, "")))
    
    ' Remove pontuacao comum no final do vocativo (como virgula ou dois pontos)
    Do While Len(normText) > 0 And InStr(".,;:", Right(normText, 1)) > 0
        normText = Left(normText, Len(normText) - 1)
    Loop
    normText = Trim$(normText)
    normText = Replace(normText, "-", " ")

    ' Limite de tamanho para evitar falsos positivos no corpo do texto (vocativos sao curtos)
    If Len(normText) > 100 Then Exit Function

    ' Vocativos nao devem conter numeros (ex: "Art. 1", "Lei 12.345")
    Dim i As Long
    For i = 1 To Len(normText)
        If Mid(normText, i, 1) Like "[0-9]" Then
            Exit Function
        End If
    Next i

    ' Lista de prefixos/palavras-chave comuns que indicam vocativo
    Dim isKeywordMatch As Boolean
    isKeywordMatch = False

    If Left(normText, 7) = "senhor " Or _
       Left(normText, 7) = "senhora" Or _
       Left(normText, 8) = "senhores" Or _
       Left(normText, 8) = "senhoras" Or _
       Left(normText, 3) = "sr " Or _
       Left(normText, 4) = "sra " Or _
       Left(normText, 4) = "srs " Or _
       Left(normText, 14) = "excelentissimo" Or _
       Left(normText, 14) = "excelentissima" Or _
       Left(normText, 5) = "exmo " Or _
       Left(normText, 5) = "exma " Or _
       Left(normText, 5) = "nobre" Or _
       Left(normText, 6) = "nobres" Or _
       Left(normText, 7) = "ilustre" Or _
       Left(normText, 8) = "ilustres" Or _
       normText = "vereador" Or _
       normText = "vereadora" Or _
       normText = "presidente" Or _
       normText = "prefeito" Or _
       normText = "secretario" Or _
       normText = "mesa diretora" Or _
       InStr(normText, "membros da mesa") > 0 Or _
       InStr(normText, "senhores membros") > 0 Then
        isKeywordMatch = True
    End If

    If isKeywordMatch Then
        ' Garante que nao comeca com termos tipicos de proposicao
        If Not (Left(normText, 8) = "requeiro" Or _
                Left(normText, 6) = "indico" Or _
                Left(normText, 8) = "solicito" Or _
                Left(normText, 12) = "considerando" Or _
                Left(normText, 3) = "art" Or _
                Left(normText, 7) = "decreto" Or _
                Left(normText, 9) = "resolucao") Then
            IsVocativoElement = True
        End If
    End If

    Exit Function

ErrorHandler:
    IsVocativoElement = False
End Function

'--------------------------------------------------------------------------------
' IsExactVocativoString - Verifica se o texto corresponde a um vocativo exato
'--------------------------------------------------------------------------------
Public Function IsExactVocativoString(text As String) As Boolean
    On Error GoTo ErrorHandler
    
    IsExactVocativoString = False
    
    Dim norm As String
    norm = NormalizeForComparison(Trim$(Replace(Replace(text, vbCr, ""), vbLf, "")))
    
    ' Remove pontuacao no final
    Do While Len(norm) > 0 And InStr(".,;:", Right(norm, 1)) > 0
        norm = Left(norm, Len(norm) - 1)
    Loop
    norm = Trim$(norm)
    
    If norm = "senhor presidente" Or _
       norm = "senhora vereadora" Or _
       norm = "senhoras vereadoras" Or _
       norm = "senhores vereadores" Or _
       norm = "senhores vereadores(as)" Or _
       norm = "excelentissimo senhor prefeito municipal" Then
        IsExactVocativoString = True
    End If
    
    Exit Function

ErrorHandler:
    IsExactVocativoString = False
End Function

'--------------------------------------------------------------------------------
' IsJustificativaTitleElement - Identifica o titulo "Justificativa"
'--------------------------------------------------------------------------------
Public Function IsJustificativaTitleElement(para As Paragraph) As Boolean
    On Error GoTo ErrorHandler

    IsJustificativaTitleElement = False

    ' Validacao de seguranca
    If para Is Nothing Then Exit Function

    ' Verifica se o texto contem "justificativa" ou "justificacao"
    Dim cleanText As String
    cleanText = GetCleanParagraphText(para)
    
    ' Evita correspondencia em paragrafos normais longos
    If Len(cleanText) > 40 Then Exit Function

    ' Normaliza para comparacao sem acentos
    Dim normText As String
    normText = NormalizeForComparison(cleanText)

    ' Aceita se contiver "justificativa" ou "justificacao"
    If InStr(normText, "justificativa") > 0 Or InStr(normText, "justificacao") > 0 Then
        IsJustificativaTitleElement = True
    End If
    
    Exit Function

ErrorHandler:
    IsJustificativaTitleElement = False
End Function

'--------------------------------------------------------------------------------
' IsDataElement - Identifica o paragrafo de data (Plenario)
'--------------------------------------------------------------------------------
' Criterios:
' - Contem "Plenario "Dr. Tancredo Neves", $DATAATUALEXTENSO$."
'--------------------------------------------------------------------------------
Public Function IsDataElement(para As Paragraph) As Boolean
    On Error GoTo ErrorHandler

    IsDataElement = False

    ' Validacao de seguranca
    If para Is Nothing Then Exit Function

    ' Normaliza para comparacao (remove acentos) para aceitar "Plenario" e "Plenario" com acento
    Dim paraTextCmp As String
    paraTextCmp = NormalizeForComparison(Trim$(Replace(Replace(para.Range.text, vbCr, ""), vbLf, "")))

    ' Limite de tamanho para evitar falsos positivos no corpo do texto
    If Len(paraTextCmp) = 0 Or Len(paraTextCmp) > 120 Then Exit Function

    ' 1. Placeholder de data
    If InStr(paraTextCmp, "$dataatualextenso$") > 0 Then
        IsDataElement = True
        Exit Function
    End If

    ' 2. Plenario Tancredo Neves (caso original)
    If InStr(paraTextCmp, "plenario") > 0 And InStr(paraTextCmp, "tancredo neves") > 0 Then
        IsDataElement = True
        Exit Function
    End If

    ' 3. Contem padrao de data com um mes valido em portugues
    Dim months As Variant
    months = Array("janeiro", "fevereiro", "marco", "abril", "maio", "junho", _
                   "julho", "agosto", "setembro", "outubro", "novembro", "dezembro")
    
    Dim hasMonthPattern As Boolean
    hasMonthPattern = False
    
    Dim m As Variant
    For Each m In months
        If InStr(paraTextCmp, "de " & m & " de") > 0 Then
            hasMonthPattern = True
            Exit For
        End If
    Next m

    If hasMonthPattern Then
        ' Se tiver o padrao do mes, verificamos se contem alguma pista de local ou se simplemente
        ' comeca com letra maiuscula/numero/placeholder e e um paragrafo curto.
        Dim hasKeyword As Boolean
        hasKeyword = (InStr(paraTextCmp, "plenario") > 0) Or _
                     (InStr(paraTextCmp, "sessoes") > 0) Or _
                     (InStr(paraTextCmp, "sessao") > 0) Or _
                     (InStr(paraTextCmp, "camara") > 0) Or _
                     (InStr(paraTextCmp, "sala") > 0) Or _
                     (InStr(paraTextCmp, "gabinete") > 0) Or _
                     (InStr(paraTextCmp, "prefeitura") > 0) Or _
                     (InStr(paraTextCmp, "dado e passado") > 0) Or _
                     (InStr(paraTextCmp, "palacio") > 0)
        
        If hasKeyword Then
            IsDataElement = True
            Exit Function
        Else
            ' Se nao tem keyword, mas e um paragrafo curto contendo a data, e que comeca com letra maiuscula, numero ou $
            Dim origText As String
            origText = Trim$(para.Range.text)
            If Len(origText) > 0 Then
                Dim firstChar As String
                firstChar = Left$(origText, 1)
                Dim firstCharUpper As String
                firstCharUpper = UCase$(firstChar)
                If (firstCharUpper Like "[A-Z0-9�-��]") Or (firstCharUpper = "$") Then
                    IsDataElement = True
                    Exit Function
                End If
            End If
        End If
    End If

    Exit Function

ErrorHandler:
    IsDataElement = False
End Function

'--------------------------------------------------------------------------------
' IsTituloAnexoElement - Identifica o titulo "Anexo" ou "Anexos"
'--------------------------------------------------------------------------------
' Criterios:
' - Paragrafo unicamente com palavra "Anexo" ou "Anexos"
' - Negrito, recuo 0, alinhado a esquerda
'--------------------------------------------------------------------------------
Public Function IsTituloAnexoElement(para As Paragraph) As Boolean
    On Error GoTo ErrorHandler

    IsTituloAnexoElement = False

    ' Validacao de seguranca
    If para Is Nothing Then Exit Function

    ' Verifica texto
    Dim cleanText As String
    cleanText = GetCleanParagraphText(para)
    If cleanText <> ANEXO_TEXT_SINGULAR And cleanText <> ANEXO_TEXT_PLURAL Then Exit Function

    ' Verifica formatacao
    With para.Format
        If .leftIndent <> 0 Then Exit Function
        If .alignment <> wdAlignParagraphLeft Then Exit Function
    End With

    ' Verifica negrito
    If para.Range.Font.Bold <> msoTrue Then Exit Function

    IsTituloAnexoElement = True
    Exit Function

ErrorHandler:
    IsTituloAnexoElement = False
End Function

'--------------------------------------------------------------------------------
' CountBlankLinesBefore - Conta linhas em branco antes de um paragrafo
'--------------------------------------------------------------------------------
Public Function CountBlankLinesBefore(doc As Document, paraIndex As Long) As Long
    On Error GoTo ErrorHandler

    CountBlankLinesBefore = 0

    If paraIndex <= 1 Then Exit Function
    If paraIndex > doc.Paragraphs.count Then Exit Function

    Dim i As Long
    Dim blankCount As Long
    blankCount = 0

    ' Volta ate encontrar paragrafo nao-vazio ou ate 5 linhas
    For i = paraIndex - 1 To 1 Step -1
        If i > doc.Paragraphs.count Then Exit For

        Dim paraText As String
        paraText = Trim(doc.Paragraphs(i).Range.text)

        If Len(paraText) = 0 Then
            blankCount = blankCount + 1
        Else
            Exit For
        End If

        ' Limita a 5 linhas para evitar loops longos
        If blankCount >= 5 Then Exit For
    Next i

    CountBlankLinesBefore = blankCount
    Exit Function

ErrorHandler:
    CountBlankLinesBefore = 0
End Function

'--------------------------------------------------------------------------------
' IdentifyDocumentStructure - Identifica todos os elementos estruturais
'--------------------------------------------------------------------------------
' Tenta identificacao via IA primeiro; em caso de falha ou timeout,
' usa heuristica como fallback.
' Cada tentativa de uso da IA (modelo principal e modelo fallback)
' respeita o teto de 10s (ver Mod_12_AIStructure).
'--------------------------------------------------------------------------------
Public Sub IdentifyDocumentStructure(doc As Document)
    On Error GoTo ErrorHandler

    ' Budget total do estagio de IA: 2 tentativas x 10s
    ' (modelo principal + modelo fallback)
    Const IA_TIMEOUT_SEC As Long = 20

    LogMessage "Identificando estrutura do documento...", LOG_LEVEL_INFO

    ' 0. Reaproveita o resultado da ultima identificacao via IA quando o
    ' texto do documento nao mudou (cache hit = zero requisicoes HTTP)
    If AI_TentarReaproveitarEstrutura(doc) Then
        lastIdentifiedParaCount = doc.Paragraphs.count
        Exit Sub
    End If

    ' 0b. Remapeamento por ancoras: reposiciona os indices da ultima
    ' identificacao sem IA quando houve mutacoes (zero requisicoes HTTP;
    ' fail-safe: nao confiavel -> cai na IA)
    If AI_TentarRemapearEstrutura(doc) Then
        lastIdentifiedParaCount = doc.Paragraphs.count
        Exit Sub
    End If

    ' Tenta identificacao via IA (Mod12AIStructure)
    Dim aiSuccess As Boolean
    Dim iaStartTime As Double
    iaStartTime = Timer
    aiSuccess = IdentifyDocumentStructureWithAI(doc)
    Dim iaElapsed As Double
    iaElapsed = Timer - iaStartTime

    If aiSuccess Then
        LogMessage "Estrutura identificada com sucesso via IA em " & _
            Format(iaElapsed, "0.00") & "s.", LOG_LEVEL_INFO
        lastIdentifiedParaCount = doc.Paragraphs.count
        Exit Sub
    End If

    ' Falha ou timeout da IA — fallback para heuristica
    If iaElapsed > IA_TIMEOUT_SEC Then
        LogMessage "Timeout: IA excedeu " & Format(iaElapsed, "0.00") & _
            "s (limite: " & IA_TIMEOUT_SEC & "s) - usando heuristica como fallback.", LOG_LEVEL_WARNING
    Else
        LogMessage "IA nao disponivel ou falhou (" & Format(iaElapsed, "0.00") & _
            "s) - usando heuristica como fallback.", LOG_LEVEL_WARNING
    End If

    IdentifyDocumentStructureHeuristics doc
    ' Caminho heuristico tambem atualiza o cache de resultado: o remapeamento
    ' posterior deve refletir a ULTIMA identificacao (e nao uma decisao
    ' anterior da IA ja substituida)
    AI_SalvarEstruturaIdentificada doc
    lastIdentifiedParaCount = doc.Paragraphs.count
    Exit Sub

ErrorHandler:
    LogMessage "Erro ao identificar estrutura do documento: " & Err.Description, LOG_LEVEL_ERROR
End Sub

'--------------------------------------------------------------------------------
' StructureIdentificationFresh - A estrutura atual esta valida para o documento?
'--------------------------------------------------------------------------------
' Retorna True quando a contagem de paragrafos e igual a da ultima identificacao
' bem-sucedida (IA ou heuristica) e todos os indices estruturais estao dentro do
' intervalo do documento. Nesse caso, uma nova identificacao seria um no-op
' posicional e pode ser pulada (ver PadronizarDocumentoMain, passagem 2).
'--------------------------------------------------------------------------------
Public Function StructureIdentificationFresh(doc As Document) As Boolean
    On Error GoTo ErrorHandler

    StructureIdentificationFresh = False

    If doc Is Nothing Then Exit Function
    If lastIdentifiedParaCount <= 0 Then Exit Function

    ' Estrutura precisa ter sido efetivamente identificada (titulo valido)
    If tituloParaIndex <= 0 Then Exit Function

    Dim maxPara As Long
    maxPara = doc.Paragraphs.count
    If maxPara <> lastIdentifiedParaCount Then Exit Function

    ' Todos os indices devem estar dentro do intervalo do documento
    If tituloParaIndex > maxPara Then Exit Function
    If ementaParaIndex > maxPara Then Exit Function
    If vocativoStartIndex > maxPara Or vocativoEndIndex > maxPara Then Exit Function
    If corpoStartIndex > maxPara Or corpoEndIndex > maxPara Then Exit Function
    If tituloJustificativaIndex > maxPara Then Exit Function
    If justificativaStartIndex > maxPara Or justificativaEndIndex > maxPara Then Exit Function
    If dataParaIndex > maxPara Then Exit Function
    If assinaturaStartIndex > maxPara Or assinaturaEndIndex > maxPara Then Exit Function
    If tituloAnexoIndex > maxPara Then Exit Function
    If anexoStartIndex > maxPara Or anexoEndIndex > maxPara Then Exit Function

    StructureIdentificationFresh = True
    Exit Function

ErrorHandler:
    StructureIdentificationFresh = False
End Function

'--------------------------------------------------------------------------------
' IdentifyDocumentStructureHeuristics - Identifica estrutura por heuristicas
'--------------------------------------------------------------------------------
' Implementacao original baseada em posicao, texto e formatacao dos paragrafos.
' Mantida como fallback defensivo em caso de falha da IA.
'--------------------------------------------------------------------------------
Private Sub IdentifyDocumentStructureHeuristics(doc As Document)
    On Error GoTo ErrorHandler

    LogMessage "Identificando estrutura do documento (heuristica)...", LOG_LEVEL_INFO

    ' Reseta todos os indices
    tituloParaIndex = 0
    ementaParaIndex = 0
    vocativoStartIndex = 0
    vocativoEndIndex = 0
    corpoStartIndex = 0
    corpoEndIndex = 0
    tituloJustificativaIndex = 0
    justificativaStartIndex = 0
    justificativaEndIndex = 0
    dataParaIndex = 0
    assinaturaStartIndex = 0
    assinaturaEndIndex = 0
    tituloAnexoIndex = 0
    anexoStartIndex = 0
    anexoEndIndex = 0

    Dim i As Long
    Dim tempJ As Long
    Dim para As Paragraph
    Dim foundTitulo As Boolean
    Dim foundJustificativa As Boolean
    Dim foundData As Boolean
    Dim customDataParaIndex As Long
    Dim startSearchIdx As Long
    Dim foundExactVocativo As Boolean
    Dim tempVocStart As Long
    Dim tempVocEnd As Long
    Dim isBlankPara As Boolean
    Dim foundCustomAssinatura As Boolean
    Dim p1 As Long
    Dim p2 As Long
    Dim p3 As Long
    Dim textCount As Long
    Dim isTextPara As Boolean
    Dim containsAnexo As Boolean
    Dim nextParaIdx As Long
    Dim anexoCleanText As String

    foundTitulo = False
    foundJustificativa = False
    foundData = False

    ' 1. Identifica Titulo, Ementa, Data e Assinatura por regras posicionais dos par�grafos com elementos vis�veis
    Dim visibleIndices() As Long
    Dim visibleCount As Long
    ReDim visibleIndices(1 To cacheSize)
    visibleCount = 0
    
    Dim idx As Long
    For idx = 1 To cacheSize
        If idx > doc.Paragraphs.count Then Exit For
        If Len(paragraphCache(idx).cleanText) > 0 Or paragraphCache(idx).hasImages Then
            visibleCount = visibleCount + 1
            visibleIndices(visibleCount) = idx
        End If
    Next idx

    ' Atribui �ndices baseados nas posi��es relativas dos par�grafos vis�veis (T�tulo e Ementa apenas, Assinatura e Data ser�o decididas com base nas novas regras abaixo)
    If visibleCount >= 1 Then
        tituloParaIndex = visibleIndices(1)
        foundTitulo = True
    End If
    If visibleCount >= 2 Then
        ementaParaIndex = visibleIndices(2)
    End If

    ' Regra especifica para Data (Plenario): o antepenultimo ou o anterior ao antepenultimo paragrafo e a data
    ' desde que haja paragrafo(s) em branco abaixo e acima deste.
    customDataParaIndex = 0
    
    If cacheSize >= 3 Then
        ' Verifica o antepenultimo paragrafo (cacheSize - 2)
        If (Len(paragraphCache(cacheSize - 2).cleanText) > 0) And (Not paragraphCache(cacheSize - 2).hasImages) Then
            ' Deve haver paragrafo(s) em branco acima (cacheSize - 3) e abaixo (cacheSize - 1)
            If (Len(paragraphCache(cacheSize - 3).cleanText) = 0) And (Len(paragraphCache(cacheSize - 1).cleanText) = 0) Then
                customDataParaIndex = cacheSize - 2
            End If
        End If
    End If
    
    If customDataParaIndex = 0 And cacheSize >= 4 Then
        ' Verifica o anterior ao antepenultimo paragrafo (cacheSize - 3)
        If (Len(paragraphCache(cacheSize - 3).cleanText) > 0) And (Not paragraphCache(cacheSize - 3).hasImages) Then
            ' Deve haver paragrafo(s) em branco acima (cacheSize - 4) e abaixo (cacheSize - 2)
            If (Len(paragraphCache(cacheSize - 4).cleanText) = 0) And (Len(paragraphCache(cacheSize - 2).cleanText) = 0) Then
                customDataParaIndex = cacheSize - 3
            End If
        End If
    End If

    If customDataParaIndex > 0 Then
        dataParaIndex = customDataParaIndex
        foundData = True
    ElseIf visibleCount >= 5 Then
        dataParaIndex = visibleIndices(visibleCount - 2)
        foundData = True
    End If

    ' Regra especifica para Assinatura:
    ' Os tr�s par�grafos textuais posteriores � data, desde que n�o contenham a palavra "anexo" ou "anexos" (case insensitive), s�o a Assinatura.
    foundCustomAssinatura = False
    p1 = 0
    p2 = 0
    p3 = 0
    
    If dataParaIndex > 0 Then
        textCount = 0
        
        For i = dataParaIndex + 1 To cacheSize
            If i > doc.Paragraphs.count Then Exit For
            
            isTextPara = (Len(paragraphCache(i).cleanText) > 0) And (Not paragraphCache(i).hasImages)
            
            If isTextPara Then
                textCount = textCount + 1
                If textCount = 1 Then
                    p1 = i
                ElseIf textCount = 2 Then
                    p2 = i
                ElseIf textCount = 3 Then
                    p3 = i
                    Exit For
                End If
            End If
        Next i
        
        If textCount = 3 Then
            ' Verifica se nenhum deles contem "anexo" ou "anexos"
            containsAnexo = (InStr(NormalizeForComparison(paragraphCache(p1).text), "anexo") > 0) Or _
                            (InStr(NormalizeForComparison(paragraphCache(p2).text), "anexo") > 0) Or _
                            (InStr(NormalizeForComparison(paragraphCache(p3).text), "anexo") > 0)
                            
            If Not containsAnexo Then
                assinaturaStartIndex = p1
                assinaturaEndIndex = p3
                foundCustomAssinatura = True
            End If
        End If
    End If
    
    ' Se nao encontrou pela regra especifica, usa o fallback posicional anterior
    If Not foundCustomAssinatura Then
        If visibleCount >= 3 Then
            assinaturaEndIndex = visibleIndices(visibleCount)
        End If
        If visibleCount >= 4 Then
            assinaturaStartIndex = visibleIndices(visibleCount - 1)
        End If
    End If

    ' Regra especifica para Anexos:
    ' O par�grafo posterior � assinatura que contenha apenas "anexo" ou "anexos" (case insensitive) � o Anexo.
    If assinaturaEndIndex > 0 Then
        nextParaIdx = 0
        
        For i = assinaturaEndIndex + 1 To cacheSize
            If i > doc.Paragraphs.count Then Exit For
            
            If (Len(paragraphCache(i).cleanText) > 0) And (Not paragraphCache(i).hasImages) Then
                nextParaIdx = i
                Exit For
            End If
        Next i
        
        If nextParaIdx > 0 Then
            anexoCleanText = NormalizeForComparison(Trim$(Replace(Replace(paragraphCache(nextParaIdx).text, vbCr, ""), vbLf, "")))
            
            Do While Len(anexoCleanText) > 0 And InStr(".,;:", Right(anexoCleanText, 1)) > 0
                anexoCleanText = Left(anexoCleanText, Len(anexoCleanText) - 1)
            Loop
            anexoCleanText = Trim$(anexoCleanText)
            
            If anexoCleanText = "anexo" Or anexoCleanText = "anexos" Then
                tituloAnexoIndex = nextParaIdx
                anexoStartIndex = nextParaIdx + 1
                anexoEndIndex = cacheSize
            End If
        End If
    End If

    If foundTitulo Then
        ' Encontra o Vocativo (incluindo multiplos vocativos sequenciais ou nao)
            If ementaParaIndex > 0 Then
                startSearchIdx = ementaParaIndex + 1
            Else
                startSearchIdx = tituloParaIndex + 1
            End If
            
            foundExactVocativo = False
            tempVocStart = 0
            tempVocEnd = 0
            
            For i = startSearchIdx To cacheSize
                If i > doc.Paragraphs.count Then Exit For
                Set para = doc.Paragraphs(i)
                
                isBlankPara = (Len(paragraphCache(i).cleanText) = 0) And (Not paragraphCache(i).hasImages)
                
                If Not isBlankPara Then
                    ' Se for outro elemento estrutural conhecido, encerra a busca de vocativos exatos
                    If IsJustificativaTitleElement(para) Or (dataParaIndex > 0 And i = dataParaIndex) Or IsTituloAnexoElement(para) Then
                        Exit For
                    End If
                    
                    ' Se for um vocativo exato da lista
                    If IsExactVocativoString(para.Range.text) Then
                        If tempVocStart = 0 Then
                            tempVocStart = i
                        End If
                        tempVocEnd = i
                        foundExactVocativo = True
                    Else
                        ' Se for qualquer outro paragrafo com texto (por exemplo, inicio da proposicao),
                        ' encerra a busca de vocativos exatos
                        Exit For
                    End If
                End If
            Next i
            
            If foundExactVocativo Then
                vocativoStartIndex = tempVocStart
                vocativoEndIndex = tempVocEnd
            Else
                ' Fallback para deteccao heuristica tradicional
                Dim vocStart As Long
                vocStart = 0
                
                For i = startSearchIdx To cacheSize
                    If i > doc.Paragraphs.count Then Exit For
                    Set para = doc.Paragraphs(i)
                    If Len(Trim(para.Range.text)) > 0 Then
                        vocStart = i
                        Exit For
                    End If
                Next i
                
                If vocStart > 0 Then
                    ' Apenas identifica como vocativo se realmente corresponder aos padroes
                    If IsVocativoElement(doc.Paragraphs(vocStart)) Then
                        vocativoStartIndex = vocStart
                        vocativoEndIndex = vocStart
                        
                        For i = vocStart To cacheSize
                            If i > doc.Paragraphs.count Then Exit For
                            Set para = doc.Paragraphs(i)
                            
                            If Len(Trim(para.Range.text)) = 0 Then
                                Exit For
                            End If
                            
                            ' Evita avancar sobre outros elementos estruturais conhecidos
                            If IsJustificativaTitleElement(para) Or (dataParaIndex > 0 And i = dataParaIndex) Or IsTituloAnexoElement(para) Then
                                Exit For
                            End If
                            
                            ' Para a leitura se a linha nao parecer com vocativo (ex: contem numeros ou termos de proposicao)
                            Dim nextNorm As String
                            nextNorm = NormalizeForComparison(Trim$(Replace(Replace(para.Range.text, vbCr, ""), vbLf, "")))
                            Do While Len(nextNorm) > 0 And InStr(".,;:", Right(nextNorm, 1)) > 0
                                nextNorm = Left(nextNorm, Len(nextNorm) - 1)
                            Loop
                            nextNorm = Trim$(nextNorm)
                            
                            If Len(nextNorm) > 80 Then Exit For
                            
                            ' Se contem digitos, nao e vocativo
                            Dim hasDigits As Boolean
                            hasDigits = False
                            For tempJ = 1 To Len(nextNorm)
                                If Mid(nextNorm, tempJ, 1) Like "[0-9]" Then
                                    hasDigits = True
                                    Exit For
                                End If
                            Next tempJ
                            If hasDigits Then Exit For
                            
                            ' Se parecer com corpo, para
                            If Left(nextNorm, 8) = "requeiro" Or _
                               Left(nextNorm, 6) = "indico" Or _
                               Left(nextNorm, 8) = "solicito" Or _
                               Left(nextNorm, 12) = "considerando" Or _
                               Left(nextNorm, 3) = "art" Or _
                               Left(nextNorm, 7) = "decreto" Or _
                               Left(nextNorm, 9) = "resolucao" Then
                                Exit For
                            End If
                            
                            vocativoEndIndex = i
                        Next i
                    End If
                End If
            End If
        
        ' Encontra o inicio do Corpo
        Dim startPropSearch As Long
        If vocativoEndIndex > 0 Then
            startPropSearch = vocativoEndIndex + 1
        ElseIf ementaParaIndex > 0 Then
            startPropSearch = ementaParaIndex + 1
        Else
            startPropSearch = tituloParaIndex + 1
        End If
        
        For i = startPropSearch To cacheSize
            If i > doc.Paragraphs.count Then Exit For
            Set para = doc.Paragraphs(i)
            If Len(Trim(para.Range.text)) > 0 Then
                If Not IsJustificativaTitleElement(para) And (dataParaIndex = 0 Or i <> dataParaIndex) And Not IsTituloAnexoElement(para) Then
                    corpoStartIndex = i
                    Exit For
                End If
            End If
        Next i
    End If

    ' Percorre todos os paragrafos para marcar no cache e encontrar outros elementos
    For i = 1 To cacheSize
        If i > doc.Paragraphs.count Then Exit For

        Set para = doc.Paragraphs(i)

        ' Atualiza cache com identificacao
        With paragraphCache(i)
            ' Reseta flags
            .isTitulo = False
            .isEmenta = False
            .isVocativo = False
            .isCorpoContent = False
            .isTituloJustificativa = False
            .isJustificativaContent = False
            .isData = False
            .isAssinatura = False
            .isTituloAnexo = False
            .isAnexoContent = False

            ' Marca flags que ja identificamos acima
            If i = tituloParaIndex Then
                .isTitulo = True
            ElseIf i = ementaParaIndex Then
                .isEmenta = True
            ElseIf i = dataParaIndex Then
                .isData = True
            ElseIf i = assinaturaStartIndex Or i = assinaturaEndIndex Then
                .isAssinatura = True
            ElseIf i >= vocativoStartIndex And i <= vocativoEndIndex And vocativoStartIndex > 0 Then
                .isVocativo = True
            ElseIf i = tituloAnexoIndex Then
                .isTituloAnexo = True
            
            ' Se nao for nenhum dos acima, e e um paragrafo novo/diferente, tenta identificar os demais elementos
            Else
                ' 3. Identifica TITULO DA JUSTIFICATIVA
                If Not foundJustificativa And IsJustificativaTitleElement(para) Then
                    .isTituloJustificativa = True
                    tituloJustificativaIndex = i
                    foundJustificativa = True
                    ' Corpo termina antes da Justificativa
                    If corpoStartIndex > 0 Then
                        corpoEndIndex = i - 1
                    End If
                    justificativaStartIndex = i + 1 ' Justificativa comeca logo apos o titulo
                    LogMessage "Titulo da Justificativa identificado no paragrafo " & i, LOG_LEVEL_INFO

                ' 4. Identifica DATA (Plenario) - j� foi identificada, mas em caso de loop definimos justificativaEndIndex se i = dataParaIndex
                ElseIf i = dataParaIndex Then
                    ' Justificativa termina antes da Data
                    If justificativaStartIndex > 0 Then
                        justificativaEndIndex = i - 1
                    End If

                ' 6. Identifica TITULO DO ANEXO
                ElseIf tituloAnexoIndex = 0 And IsTituloAnexoElement(para) Then
                    .isTituloAnexo = True
                    tituloAnexoIndex = i
                    anexoStartIndex = i + 1 ' Anexo comeca logo apos o titulo
                    LogMessage "Titulo do Anexo identificado no paragrafo " & i, LOG_LEVEL_INFO
                End If
            End If

            ' Marca conteudo do ANEXO
            If anexoStartIndex > 0 And i >= anexoStartIndex Then
                .isAnexoContent = True
                anexoEndIndex = i
            End If
        End With

        ' Atualiza progresso a cada 50 paragrafos
        If i Mod 50 = 0 Then
            If Not undoRecordActive Then
                DoEvents
            End If
        End If
    Next i

    ' Se nao encontrou fim da proposicao, define ate antes da justificativa ou data
    If corpoStartIndex > 0 And corpoEndIndex = 0 Then
        If tituloJustificativaIndex > 0 Then
            corpoEndIndex = tituloJustificativaIndex - 1
        ElseIf dataParaIndex > 0 Then
            corpoEndIndex = dataParaIndex - 1
        Else
            corpoEndIndex = cacheSize
        End If
    End If

    ' Se nao encontrou fim da justificativa, define ate antes da data
    If justificativaStartIndex > 0 And justificativaEndIndex = 0 Then
        If dataParaIndex > 0 Then
            justificativaEndIndex = dataParaIndex - 1
        Else
            justificativaEndIndex = cacheSize
        End If
    End If

    ' Marca conteudo de proposicao e justificativa pos-processo usando os limites corretos
    For i = 1 To cacheSize
        If i > doc.Paragraphs.count Then Exit For
        With paragraphCache(i)
            If corpoStartIndex > 0 And corpoEndIndex > 0 Then
                If i >= corpoStartIndex And i <= corpoEndIndex Then
                    If Not .isVocativo Then
                        .isCorpoContent = True
                    End If
                End If
            End If
            If justificativaStartIndex > 0 And justificativaEndIndex > 0 Then
                If i >= justificativaStartIndex And i <= justificativaEndIndex Then
                    .isJustificativaContent = True
                End If
            End If
        End With
    Next i

    ' Relatorio de identificacao
    LogMessage "=== ESTRUTURA DO DOCUMENTO IDENTIFICADA ===", LOG_LEVEL_INFO
    LogMessage "Titulo: paragrafo " & tituloParaIndex, LOG_LEVEL_INFO
    LogMessage "Ementa: paragrafo " & ementaParaIndex, LOG_LEVEL_INFO
    LogMessage "Vocativo: paragrafos " & vocativoStartIndex & " a " & vocativoEndIndex, LOG_LEVEL_INFO
    LogMessage "Corpo: paragrafos " & corpoStartIndex & " a " & corpoEndIndex, LOG_LEVEL_INFO
    LogMessage "Titulo Justificativa: paragrafo " & tituloJustificativaIndex, LOG_LEVEL_INFO
    LogMessage "Justificativa: paragrafos " & justificativaStartIndex & " a " & justificativaEndIndex, LOG_LEVEL_INFO
    LogMessage "Data: paragrafo " & dataParaIndex, LOG_LEVEL_INFO
    LogMessage "Assinatura: paragrafos " & assinaturaStartIndex & " a " & assinaturaEndIndex, LOG_LEVEL_INFO
    LogMessage "Titulo Anexo: paragrafo " & tituloAnexoIndex, LOG_LEVEL_INFO
    LogMessage "Anexo: paragrafos " & anexoStartIndex & " a " & anexoEndIndex, LOG_LEVEL_INFO
    LogMessage "==========================================", LOG_LEVEL_INFO
    Exit Sub

ErrorHandler:
    LogMessage "Erro ao identificar estrutura do documento: " & Err.Description, LOG_LEVEL_ERROR
End Sub

'================================================================================
' CONSTRUCAO DO CACHE DE PARAGRAFOS - Otimizacao principal
'================================================================================
Public Sub BuildParagraphCache(doc As Document, Optional ByVal refreshStructure As Boolean = True)
    On Error GoTo ErrorHandler

    Dim startTime As Double
    startTime = Timer

    LogMessage "Iniciando construcao do cache de paragrafos...", LOG_LEVEL_INFO

    cacheSize = doc.Paragraphs.count
    ReDim paragraphCache(1 To cacheSize)

    Dim i As Long
    Dim para As Paragraph
    Dim rawText As String

    For i = 1 To cacheSize
        ' DoEvents a cada 20 paragrafos para manter responsividade
        ' Evita DoEvents enquanto UndoRecord esta ativo para prevenir entradas fantasmas
        If Not undoRecordActive Then
            If i Mod 20 = 0 Then DoEvents
        End If

        Set para = doc.Paragraphs(i)

        ' Captura o texto bruto uma unica vez
        On Error Resume Next
        rawText = para.Range.text
        On Error GoTo ErrorHandler

        With paragraphCache(i)
            .index = i
            .text = rawText
            .cleanText = NormalizarTexto(rawText)
            .hasImages = HasVisualContent(para)
            .isSpecial = DetectSpecialParagraph(.cleanText, .specialType)
            .needsFormatting = (Len(.cleanText) > 0) And (Not .hasImages)
        End With

        ' Atualiza progresso a cada 100 paragrafos
        If i Mod 100 = 0 Then
            UpdateProgressDetail "Indexando: " & i & "/" & cacheSize
        End If
    Next i

    cacheEnabled = True

    Dim elapsed As Single
    elapsed = Timer - startTime

    LogMessage "Cache construido: " & cacheSize & " paragrafos em " & Format(elapsed, "0.00") & "s", LOG_LEVEL_INFO

    ' Identifica a estrutura do documento apos construir o cache.
    ' refreshStructure:=False quando a estrutura ja foi identificada para o
    ' mesmo texto (evita chamada de IA redundante por execucao do pipeline).
    If refreshStructure Then IdentifyDocumentStructure doc

    Exit Sub

ErrorHandler:
    LogMessage "Erro ao construir cache: " & Err.Description, LOG_LEVEL_ERROR
    cacheEnabled = False
End Sub

'================================================================================
' LIMPEZA DO CACHE
'================================================================================
Public Sub ClearParagraphCache()
    On Error Resume Next
    Erase paragraphCache
    cacheSize = 0
    cacheEnabled = False
    lastIdentifiedParaCount = 0

    ' Limpa tambem os indices de identificacao
    tituloParaIndex = 0
    ementaParaIndex = 0
    vocativoStartIndex = 0
    vocativoEndIndex = 0
    corpoStartIndex = 0
    corpoEndIndex = 0
    tituloJustificativaIndex = 0
    justificativaStartIndex = 0
    justificativaEndIndex = 0
    dataParaIndex = 0
    assinaturaStartIndex = 0
    assinaturaEndIndex = 0
    tituloAnexoIndex = 0
    anexoStartIndex = 0
    anexoEndIndex = 0
End Sub

'================================================================================
' LOCALIZA O PARAGRAFO DA EMENTA DE FORMA ROBUSTA
'================================================================================
Public Function FindEmentaParagraphIndex(doc As Document) As Long
    On Error Resume Next
    FindEmentaParagraphIndex = 0

    If doc Is Nothing Then Exit Function

    ' Preferencia: usa indice identificado pelo sistema de estrutura (quando disponivel)
    If ementaParaIndex > 0 And ementaParaIndex <= doc.Paragraphs.count Then
        FindEmentaParagraphIndex = ementaParaIndex
        Exit Function
    End If

    ' Fallback: heuristica no inicio do documento
    Dim i As Long
    Dim para As Paragraph
    Dim paraText As String

    For i = 1 To doc.Paragraphs.count
        If i > 35 Then Exit For

        Set para = doc.Paragraphs(i)
        paraText = Trim$(para.Range.text)
        If Len(paraText) <= 1 Then GoTo NextPara

        ' Ementa tipicamente tem recuo a esquerda maior que o minimo
        If para.Format.leftIndent > EMENTA_MIN_LEFT_INDENT Then
            FindEmentaParagraphIndex = i
            Exit Function
        End If

NextPara:
    Next i
End Function

'================================================================================
' VERIFICACAO DE VERSAO DO WORD
'================================================================================
Public Function CheckWordVersion() As Boolean
    On Error GoTo ErrorHandler

    Dim version As Double
    ' Uso de Val para garantir conversao correta independente do locale
    version = Val(Application.version)

    If version < MIN_SUPPORTED_VERSION Then
        CheckWordVersion = False
        LogMessage "Versao detectada: " & CStr(version) & " - Minima suportada: " & CStr(MIN_SUPPORTED_VERSION), LOG_LEVEL_ERROR
    Else
        CheckWordVersion = True
        LogMessage "Versao do Word compativel: " & CStr(version), LOG_LEVEL_INFO
    End If

    Exit Function

ErrorHandler:
    ' Se nao conseguir detectar a versao, assume incompatibilidade por seguranca
    CheckWordVersion = False
    LogMessage "Erro ao detectar versao do Word: " & Err.Description, LOG_LEVEL_ERROR
End Function

'================================================================================
' FORMATACAO DE FONTE OTIMIZADA COM CACHE
'================================================================================
Public Function ApplyStdFontOptimized(doc As Document) As Boolean
    On Error GoTo ErrorHandler

    If Not cacheEnabled Then
        ' Fallback para metodo tradicional se cache nao estiver disponivel
        ApplyStdFontOptimized = ApplyStdFont(doc)
        Exit Function
    End If

    Dim i As Long
    Dim para As Paragraph
    Dim cache As paragraphCache
    Dim formattedCount As Long
    Dim startTime As Double

    startTime = Timer
    formattedCount = 0

    LogMessage "Aplicando fonte padrao (modo otimizado com cache)...", LOG_LEVEL_INFO

    ' Valida cache antes de processar
    If cacheSize < 1 Then
        LogMessage "Cache vazio - usando metodo tradicional", LOG_LEVEL_INFO
        ApplyStdFontOptimized = ApplyStdFont(doc)
        Exit Function
    End If

    ' Valida limites do array
    On Error Resume Next
    Dim cacheUpperBound As Long
    cacheUpperBound = UBound(paragraphCache)
    If Err.Number <> 0 Or cacheUpperBound < 1 Then
        Err.Clear
        On Error GoTo ErrorHandler
        LogMessage "Array de cache invalido - usando metodo tradicional", LOG_LEVEL_WARNING
        ApplyStdFontOptimized = ApplyStdFont(doc)
        Exit Function
    End If
    On Error GoTo ErrorHandler

    ' Ajusta cacheSize se necessario
    If cacheSize > cacheUpperBound Then
        cacheSize = cacheUpperBound
    End If

    ' SINGLE PASS - Processa todos os paragrafos em uma passagem usando cache
    For i = 1 To cacheSize
        cache = paragraphCache(i)

        ' Pula paragrafos vazios ou com imagens
        If Not cache.needsFormatting Then
            GoTo NextParagraph
        End If

        ' Validacao do indice do paragrafo no documento
        If cache.index < 1 Or cache.index > doc.Paragraphs.count Then
            LogMessage "Erro: Indice de paragrafo invalido (" & cache.index & ")", LOG_LEVEL_WARNING
            GoTo NextParagraph
        End If

        Set para = doc.Paragraphs(cache.index)

        ' Aplica fonte padrao
        On Error Resume Next
        With para.Range.Font
            .Name = STANDARD_FONT
            .size = STANDARD_FONT_SIZE
            .Color = wdColorAutomatic

            ' Remove sublinhado exceto para titulo (primeiro paragrafo com texto)
            If i > 3 Then
                .Underline = wdUnderlineNone
            End If

            ' Remove negrito exceto para paragrafos especiais
            If Not cache.isSpecial Or cache.specialType = "vereador" Then
                .Bold = False
            End If
        End With

        If Err.Number = 0 Then
            formattedCount = formattedCount + 1
        Else
            LogMessage "Erro ao formatar paragrafo " & i & ": " & Err.Description, LOG_LEVEL_WARNING
            Err.Clear
        End If
        On Error GoTo ErrorHandler

NextParagraph:
        ' Atualiza progresso a cada 500 paragrafos
        If i Mod 500 = 0 Then
            If Not undoRecordActive Then
                DoEvents ' Permite cancelamento
            End If
        End If
    Next i

    Dim elapsed As Single
    elapsed = Timer - startTime

    ' Marca documento como modificado se houve formatacao
    If formattedCount > 0 Then documentDirty = True

    LogMessage "Fonte padrao aplicada: " & formattedCount & " paragrafos em " & Format(elapsed, "0.00") & "s", LOG_LEVEL_INFO
    ApplyStdFontOptimized = True
    Exit Function

ErrorHandler:
    LogMessage "Erro em ApplyStdFontOptimized: " & Err.Description, LOG_LEVEL_ERROR
    ApplyStdFontOptimized = False
End Function

'================================================================================
' VALIDACAO DO TIPO DE PROPOSITURA
'================================================================================
' Verifica se a primeira palavra do documento e um tipo valido de propositura
' Tipos validos: indicacao, requerimento, mocao (com tolerancia a erros de grafia)
'================================================================================
Public Function ValidateProposituraType(doc As Document) As Boolean
    On Error GoTo ErrorHandler

    ValidateProposituraType = True

    ' Obtem a primeira palavra do documento
    Dim firstWord As String
    firstWord = GetFirstWord(doc)

    If Len(firstWord) = 0 Then
        LogMessage "Documento vazio ou sem texto no inicio", LOG_LEVEL_WARNING
        Exit Function
    End If

    ' Converte para minusculas e remove acentos para comparacao
    Dim normalizedWord As String
    normalizedWord = NormalizeForComparison(firstWord)

    ' Verifica se corresponde a um tipo valido (com tolerancia a erros)
    If IsValidProposituraWord(normalizedWord) Then
        LogMessage "Tipo de propositura identificado: " & firstWord, LOG_LEVEL_INFO
        ValidateProposituraType = True
        Exit Function
    End If

    ' Nao e um tipo reconhecido - pergunta ao usuario
    Dim userResponse As VbMsgBoxResult
    Dim msgTipo As String
    msgTipo = "A primeira palavra do titulo e: """ & firstWord & """" & vbCrLf & vbCrLf & _
              "Nao parece ser uma propositura de Indicacao, Requerimento ou Mocao," & vbCrLf & _
              "ou ha algum erro de grafia na primeira palavra do titulo." & vbCrLf & vbCrLf & _
              "Deseja prosseguir com o processamento mesmo assim?"
    userResponse = MsgBox(msgTipo, vbYesNo + vbQuestion, "Z7_STDPROPOSERS - Tipo de Propositura")

    If userResponse = vbYes Then
        LogMessage "Usuario optou por prosseguir com tipo nao reconhecido: " & firstWord, LOG_LEVEL_WARNING
        ValidateProposituraType = True
    Else
        LogMessage "Usuario cancelou - tipo nao reconhecido: " & firstWord, LOG_LEVEL_INFO
        ValidateProposituraType = False
    End If

    Exit Function

ErrorHandler:
    LogMessage "Erro ao validar tipo de propositura: " & Err.Description, LOG_LEVEL_WARNING
    ValidateProposituraType = True ' Em caso de erro, permite prosseguir
End Function

'================================================================================
' VERIFICA SE A PALAVRA E UM TIPO VALIDO DE PROPOSITURA
'================================================================================
Public Function IsValidProposituraWord(normalizedWord As String) As Boolean
    IsValidProposituraWord = False

    ' Padroes validos (normalizados, sem acentos)
    ' indicacao, requerimento, mocao

    ' Verifica correspondencia exata primeiro
    If normalizedWord = "indicacao" Or _
       normalizedWord = "requerimento" Or _
       normalizedWord = "mocao" Then
        IsValidProposituraWord = True
        Exit Function
    End If

    ' Verifica com tolerancia a pequenos erros (distancia de Levenshtein <= 2)
    If LevenshteinDistance(normalizedWord, "indicacao") <= 2 Then
        IsValidProposituraWord = True
        Exit Function
    End If

    If LevenshteinDistance(normalizedWord, "requerimento") <= 2 Then
        IsValidProposituraWord = True
        Exit Function
    End If

    If LevenshteinDistance(normalizedWord, "mocao") <= 2 Then
        IsValidProposituraWord = True
        Exit Function
    End If
End Function

'================================================================================
' VALIDACAO DE ESTRUTURA DO DOCUMENTO
'================================================================================
Public Function ValidateDocumentStructure(doc As Document) As Boolean
    On Error Resume Next

    ' Verificacao basica e rapida
    If doc.Range.End > 0 And doc.Sections.count > 0 Then
        ValidateDocumentStructure = True
    Else
        LogMessage "Documento com estrutura inconsistente", LOG_LEVEL_WARNING
        ValidateDocumentStructure = False
    End If
End Function

'================================================================================
' IS PAGE NUMBER LINE - Verifica se texto termina com padrao de paginacao
'================================================================================
Public Function IsPageNumberLine(text As String) As Boolean
    On Error GoTo ErrorHandler

    IsPageNumberLine = False

    ' Verifica se esta vazio
    If Len(text) < 10 Then Exit Function

    ' Converte para minusculas para comparacao case-insensitive
    Dim lowerText As String
    lowerText = LCase(text)

    ' Verifica se contem o padrao base
    If InStr(lowerText, "$NUMERO$/$ANO$ � P") = 0 Then Exit Function

    ' Procura pelos padroes possiveis no final
    Dim patterns() As String
    ReDim patterns(0 To 1)
    patterns(0) = "$NUMERO$/$ANO$ � Pagina"
    patterns(1) = "$NUMERO$/$ANO$ � P�gina"

    Dim pattern As String
    Dim i As Long

    For i = 0 To UBound(patterns)
        pattern = patterns(i)

        ' Verifica se o padrao esta presente
        Dim patternPos As Long
        patternPos = InStr(lowerText, pattern)

        If patternPos > 0 Then
            ' Extrai o texto apos o padrao
            Dim afterPattern As String
            afterPattern = Trim(Mid(text, patternPos + Len(pattern)))

            ' Remove espacos
            afterPattern = Trim(afterPattern)

            ' Verifica se o que sobrou e apenas 1 ou 2 digitos
            If Len(afterPattern) >= 1 And Len(afterPattern) <= 2 Then
                If IsNumeric(afterPattern) Then
                    IsPageNumberLine = True
                    Exit Function
                End If
            End If
        End If
    Next i

    Exit Function

ErrorHandler:
    IsPageNumberLine = False
End Function


'================================================================================
' Funcao auxiliar: valida a linha de pagina de uma propositura
' Recebe o texto normalizado (sem acentos, caixa baixa), a keyword esperada
' e o offset do trecho intermediario.
'================================================================================
Private Function IsProposituraPageLineImpl(normalizedText As String, keyword As String, midStartOffset As Long) As Boolean
    On Error GoTo ErrorHandler
    IsProposituraPageLineImpl = False
    
    ' Procura pela presenca de "$numero$/$ano$"
    Dim naPos As Long
    naPos = InStr(normalizedText, "$numero$/$ano$")
    If naPos = 0 Then Exit Function
    
    ' Define o ponto apos "$numero$/$ano$" e procura por "pagina" (sem acento, pois texto esta normalizado)
    Dim afterMarker As String
    afterMarker = Mid(normalizedText, naPos + 14)  ' 14 = Len("$numero$/$ano$")
    
    Dim posPagina As Long
    posPagina = InStr(afterMarker, "pagina")
    If posPagina = 0 Then Exit Function
    
    ' Verifica se o caractere anterior a "pagina" e um separador valido
    Dim ndash As String
    ndash = ChrW(8211)  ' en dash "�" (U+2013)
    
    If posPagina > 1 Then
        Dim charBefore As String
        charBefore = Mid(afterMarker, posPagina - 1, 1)
        ' Aceita barra, espaco, hifen, travessao
        If charBefore <> "/" And charBefore <> " " And charBefore <> "-" And charBefore <> ndash Then
            ' Verifica se ha um espaco + travessao antes (ex: " � pagina" ou " - pagina")
            If posPagina > 3 Then
                Dim twoBefore As String
                twoBefore = Mid(afterMarker, posPagina - 2, 2)
                If twoBefore <> "- " And twoBefore <> ndash & " " Then
                    Exit Function
                End If
            Else
                Exit Function
            End If
        End If
    End If
    
    ' Calcula a posicao absoluta de "pagina" no texto normalizado
    Dim pagPos As Long
    pagPos = naPos + 14 + posPagina - 1
    
    ' Extrai o numero da pagina apos "pagina" (6 caracteres)
    Dim pageNumText As String
    pageNumText = Trim(Mid(normalizedText, pagPos + 6))
    
    ' Verifica se sobrou apenas 1 ou 2 digitos numericos
    If Len(pageNumText) < 1 Or Len(pageNumText) > 2 Then Exit Function
    If Not IsNumeric(pageNumText) Then Exit Function
    
    ' Verifica o trecho intermediario entre a keyword e "$numero$/$ano$"
    Dim midPart As String
    midPart = Trim(Mid(normalizedText, midStartOffset, naPos - midStartOffset))
    
    ' Variacoes aceitaveis do indicador de numero (removendo todos os espacos)
    Dim collapsedMid As String
    collapsedMid = Replace(midPart, " ", "")
    
    If collapsedMid = "" Or _
       collapsedMid = "n" Or _
       collapsedMid = "n." Or _
       collapsedMid = "no" Or _
       collapsedMid = "no." Or _
       collapsedMid = "n.o" Or _
       collapsedMid = "n" & ChrW(176) Or _
       collapsedMid = "n" & ChrW(186) Or _
       collapsedMid = "n." & ChrW(186) Or _
       collapsedMid = "n.o." Or _
       collapsedMid = "no.o" Then
        IsProposituraPageLineImpl = True
    End If
    
    Exit Function
ErrorHandler:
    IsProposituraPageLineImpl = False
End Function

'================================================================================
' IS REQUERIMENTO PAGE LINE - Verifica se texto e exclusivamente a linha de pagina
' de um requerimento no formato "REQUERIMENTO n� $NUMERO$/$ANO$ � P�gina X" etc.
'================================================================================
Public Function IsRequerimentoPageLine(text As String) As Boolean
    On Error GoTo ErrorHandler
    IsRequerimentoPageLine = False
    
    ' Normaliza: remove acentos, caixa baixa
    Dim normText As String
    normText = NormalizeForComparison(Trim(text))
    
    ' A string deve ter pelo menos o tamanho de "requerimento n $numero$/$ano$ pagina x"
    If Len(normText) < 30 Then Exit Function
    
    ' O paragrafo deve comecar com "requerimento"
    If Left(normText, 12) <> "requerimento" Then Exit Function
    
    IsRequerimentoPageLine = IsProposituraPageLineImpl(normText, "requerimento", 13)
    Exit Function
ErrorHandler:
    IsRequerimentoPageLine = False
End Function

'--------------------------------------------------------------------------------
' IS INDICACAO PAGE LINE - Verifica se texto e exclusivamente a linha de pagina
' de uma indicacao no formato "INDICA��O n� $NUMERO$/$ANO$ � P�gina X" etc.
'--------------------------------------------------------------------------------
Public Function IsIndicacaoPageLine(text As String) As Boolean
    On Error GoTo ErrorHandler
    IsIndicacaoPageLine = False
    
    ' Normaliza: remove acentos, caixa baixa
    Dim normText As String
    normText = NormalizeForComparison(Trim(text))
    
    ' A string deve ter pelo menos o tamanho de "indicacao n $numero$/$ano$ pagina x"
    If Len(normText) < 28 Then Exit Function
    
    ' O paragrafo deve comecar com "indicacao"
    If Left(normText, 9) <> "indicacao" Then Exit Function
    
    IsIndicacaoPageLine = IsProposituraPageLineImpl(normText, "indicacao", 10)
    Exit Function
ErrorHandler:
    IsIndicacaoPageLine = False
End Function

'--------------------------------------------------------------------------------
' IS MOCACAO PAGE LINE - Verifica se texto e exclusivamente a linha de pagina
' de uma mocao no formato "MO��O n� $NUMERO$/$ANO$ � P�gina X" etc.
'--------------------------------------------------------------------------------
Public Function IsMocaoPageLine(text As String) As Boolean
    On Error GoTo ErrorHandler
    IsMocaoPageLine = False
    
    ' Normaliza: remove acentos, caixa baixa
    Dim normText As String
    normText = NormalizeForComparison(Trim(text))
    
    ' A string deve ter pelo menos o tamanho de "mocao n $numero$/$ano$ pagina x"
    If Len(normText) < 26 Then Exit Function
    
    ' O paragrafo deve comecar com "mocao"
    If Left(normText, 5) <> "mocao" Then Exit Function
    
    IsMocaoPageLine = IsProposituraPageLineImpl(normText, "mocao", 6)
    Exit Function
ErrorHandler:
    IsMocaoPageLine = False
End Function


' Mod4Media.bas
'================================================================================
' GERENCIAMENTO DE CAMINHO DA IMAGEM DE CABECALHO
'================================================================================
Public Function GetHeaderImagePath() As String
    On Error GoTo ErrorHandler
    Dim headerImagePath As String

    ' Constroi caminho absoluto para a imagem desejada
    headerImagePath = Environ("USERPROFILE") & HEADER_IMAGE_RELATIVE_PATH

    ' Verifica se o arquivo existe
    If Dir(headerImagePath) = "" Then
        LogMessage "Imagem de cabecalho nao encontrada em: " & headerImagePath, LOG_LEVEL_WARNING
        GetHeaderImagePath = ""
        Exit Function
    End If

    GetHeaderImagePath = headerImagePath
    Exit Function

ErrorHandler:
    LogMessage "Erro ao localizar imagem de cabecalho: " & Err.Description, LOG_LEVEL_ERROR
    GetHeaderImagePath = ""
End Function

'================================================================================
' INSERCAO DE IMAGEM DE CABECALHO
'================================================================================
Public Function InsertHeaderstamp(doc As Document) As Boolean
    On Error GoTo ErrorHandler

    Dim sec As Section
    Dim header As HeaderFooter
    Dim imgFile As String
    Dim username As String
    Dim imgWidth As Single
    Dim imgHeight As Single
    Dim shp As shape
    Dim imgFound As Boolean
    Dim sectionsProcessed As Long

    ' Define o caminho da imagem do cabecalho
    imgFile = GetHeaderImagePath()

    If imgFile = "" Then
        UpdateProgressDetail "Verificando imagens"
        InsertHeaderstamp = False
        Exit Function
    End If

    ' Size using standard constants
    imgWidth = CentimetersToPoints(HEADER_IMAGE_MAX_WIDTH_CM)
    imgHeight = imgWidth * HEADER_IMAGE_HEIGHT_RATIO

    For Each sec In doc.Sections
        Set header = sec.Headers(wdHeaderFooterPrimary)
        If header.Exists Then
            header.LinkToPrevious = False
            header.Range.Delete

            ' Define fonte padrao para o cabecalho: Arial 12
            With header.Range.Font
                .Name = STANDARD_FONT  ' Arial
                .size = STANDARD_FONT_SIZE  ' 12
            End With

            Set shp = header.Shapes.AddPicture(fileName:=imgFile, LinkToFile:=False, SaveWithDocument:=msoTrue)

            If shp Is Nothing Then
                LogMessage "Failed to insert header image at section " & sectionsProcessed + 1, LOG_LEVEL_WARNING
            Else
                With shp
                    .LockAspectRatio = msoTrue
                    .Width = imgWidth
                    .Height = imgHeight
                    .RelativeHorizontalPosition = wdRelativeHorizontalPositionPage
                    .RelativeVerticalPosition = wdRelativeVerticalPositionPage
                    .Left = (doc.PageSetup.PageWidth - .Width) / 2
                    .Top = CentimetersToPoints(HEADER_IMAGE_TOP_MARGIN_CM)
                    .WrapFormat.Type = wdWrapTopBottom
                    .ZOrder msoSendToBack
                End With

                imgFound = True
                sectionsProcessed = sectionsProcessed + 1
            End If
        End If
    Next sec

    If imgFound Then
        ' Log detalhado removido para performance
        InsertHeaderstamp = True
    Else
    LogMessage "No header was inserted", LOG_LEVEL_WARNING
        InsertHeaderstamp = False
    End If

    Exit Function

ErrorHandler:
    LogMessage "Error inserting header: " & Err.Description, LOG_LEVEL_ERROR
    InsertHeaderstamp = False
End Function

'================================================================================
' IMAGE PROTECTION SYSTEM - SISTEMA DE PROTECAO DE IMAGENS
'================================================================================

'================================================================================
' BACKUP DE IMAGENS
'================================================================================
Public Function BackupAllImages(doc As Document) As Boolean
    On Error GoTo ErrorHandler

    UpdateProgressDetail "Protegendo imagens"

    imageCount = 0
    ReDim savedImages(0)

    Dim para As Paragraph
    Dim i As Long
    Dim j As Long
    Dim shape As InlineShape
    Dim tempImageInfo As ImageInfo

    ' Conta todas as imagens primeiro (com DoEvents para responsividade)
    Dim totalImages As Long
    For i = 1 To doc.Paragraphs.count
        If Not undoRecordActive Then
            If i Mod 30 = 0 Then DoEvents ' Responsividade
        End If
        Set para = doc.Paragraphs(i)
        totalImages = totalImages + para.Range.InlineShapes.count
    Next i

    ' Adiciona shapes flutuantes
    totalImages = totalImages + doc.Shapes.count

    ' Redimensiona array se necessario
    If totalImages > 0 Then
        ReDim savedImages(totalImages - 1)

        ' Backup de imagens inline - apenas propriedades criticas
        For i = 1 To doc.Paragraphs.count
            If Not undoRecordActive Then
                If i Mod 30 = 0 Then DoEvents ' Responsividade
            End If
            Set para = doc.Paragraphs(i)

            For j = 1 To para.Range.InlineShapes.count
                Set shape = para.Range.InlineShapes(j)

                ' Salva apenas propriedades essenciais para protecao
                With tempImageInfo
                    .paraIndex = i
                    .ImageIndex = j
                    .ImageType = "Inline"
                    .Position = shape.Range.Start
                    .Width = shape.Width
                    .Height = shape.Height
                    Set .AnchorRange = shape.Range.Duplicate
                    .ImageData = "InlineShape_Protected"
                End With

                savedImages(imageCount) = tempImageInfo
                imageCount = imageCount + 1

                ' Evita overflow
                If imageCount >= UBound(savedImages) + 1 Then Exit For
            Next j

            ' Evita overflow
            If imageCount >= UBound(savedImages) + 1 Then Exit For
        Next i

        ' Backup de shapes flutuantes - apenas propriedades criticas
        Dim floatingShape As shape
        For i = 1 To doc.Shapes.count
            Set floatingShape = doc.Shapes(i)

            If floatingShape.Type = msoPicture Then
                ' Redimensiona array se necessario
                If imageCount >= UBound(savedImages) + 1 Then
                    ReDim Preserve savedImages(imageCount)
                End If

                With tempImageInfo
                    .paraIndex = -1 ' Indica que e flutuante
                    .ImageIndex = i
                    .ImageType = "Floating"
                    .WrapType = floatingShape.WrapFormat.Type
                    .Width = floatingShape.Width
                    .Height = floatingShape.Height
                    .LeftPosition = floatingShape.Left
                    .TopPosition = floatingShape.Top
                    .ImageData = "FloatingShape_Protected"
                End With

                savedImages(imageCount) = tempImageInfo
                imageCount = imageCount + 1
            End If
        Next i
    End If

    LogMessage "Backup de propriedades de imagens concluido: " & imageCount & " imagens catalogadas"
    BackupAllImages = True
    Exit Function

ErrorHandler:
    LogMessage "Erro ao fazer backup de propriedades de imagens: " & Err.Description, LOG_LEVEL_WARNING
    BackupAllImages = False
End Function

'================================================================================
' RESTAURACAO DE IMAGENS
'================================================================================
Public Function RestoreAllImages(doc As Document) As Boolean
    On Error GoTo ErrorHandler

    If imageCount = 0 Then
        RestoreAllImages = True
        Exit Function
    End If

    UpdateProgressDetail "Verificando integridade das imagens"

    Dim i As Long
    Dim verifiedCount As Long
    Dim correctedCount As Long

    For i = 0 To imageCount - 1
        On Error Resume Next

        With savedImages(i)
            If .ImageType = "Inline" Then
                ' Verifica se a imagem inline ainda existe na posicao esperada
                If .paraIndex <= doc.Paragraphs.count Then
                    Dim para As Paragraph
                    Set para = doc.Paragraphs(.paraIndex)

                    ' Se ainda ha imagens inline no paragrafo, considera verificada
                    If para.Range.InlineShapes.count > 0 Then
                        verifiedCount = verifiedCount + 1
                    End If
                End If

            ElseIf .ImageType = "Floating" Then
                ' Verifica e corrige propriedades de shapes flutuantes se ainda existem
                If .ImageIndex <= doc.Shapes.count Then
                    Dim targetShape As shape
                    Set targetShape = doc.Shapes(.ImageIndex)

                    ' Verifica se as propriedades foram alteradas e corrige se necessario
                    Dim needsCorrection As Boolean
                    needsCorrection = False

                    If Abs(targetShape.Width - .Width) > 1 Then needsCorrection = True
                    If Abs(targetShape.Height - .Height) > 1 Then needsCorrection = True
                    If Abs(targetShape.Left - .LeftPosition) > 1 Then needsCorrection = True
                    If Abs(targetShape.Top - .TopPosition) > 1 Then needsCorrection = True

                    If needsCorrection Then
                        ' Restaura propriedades originais
                        With targetShape
                            .Width = savedImages(i).Width
                            .Height = savedImages(i).Height
                            .Left = savedImages(i).LeftPosition
                            .Top = savedImages(i).TopPosition
                            .WrapFormat.Type = savedImages(i).WrapType
                        End With
                        correctedCount = correctedCount + 1
                    End If

                    verifiedCount = verifiedCount + 1
                End If
            End If
        End With

        On Error GoTo ErrorHandler
    Next i

    If correctedCount > 0 Then
        LogMessage "Verificacao de imagens concluida: " & verifiedCount & " verificadas, " & correctedCount & " corrigidas"
    Else
        LogMessage "Verificacao de imagens concluida: " & verifiedCount & " imagens integras"
    End If

    RestoreAllImages = True
    Exit Function

ErrorHandler:
    LogMessage "Erro ao verificar imagens: " & Err.Description, LOG_LEVEL_WARNING
    RestoreAllImages = False
End Function

'================================================================================
' FORMAT IMAGE PARAGRAPHS INDENTS - Formata recuos de paragrafos com imagens
'================================================================================
Public Function FormatImageParagraphsIndents(doc As Document) As Boolean
    On Error GoTo ErrorHandler

    Dim para As Paragraph
    Dim formattedCount As Long
    formattedCount = 0

    ' Percorre todos os paragrafos
    Dim imgCounter As Long
    imgCounter = 0
    For Each para In doc.Paragraphs
        imgCounter = imgCounter + 1
        If Not undoRecordActive Then
            If imgCounter Mod 30 = 0 Then DoEvents ' Responsividade
        End If

        ' Verifica se o paragrafo contem imagens inline
        If para.Range.InlineShapes.count > 0 Then
            ' Zera o recuo a esquerda e centraliza
            ' REGRA MULTI-LINHA: nao centraliza nem zera recuo esquerdo/1a linha
            ' em paragrafo com mais de 1 linha
            If Not ParagraphHasMultipleLines(para) Then
                With para.Format
                    .leftIndent = 0
                    .firstLineIndent = 0
                    .alignment = wdAlignParagraphCenter
                End With
            End If
            formattedCount = formattedCount + 1
        End If
    Next para

    If formattedCount > 0 Then
        LogMessage "Recuos de paragrafos com imagens formatados: " & formattedCount & " paragrafos", LOG_LEVEL_INFO
    End If

    FormatImageParagraphsIndents = True
    Exit Function

ErrorHandler:
    LogMessage "Erro ao formatar recuos de imagens: " & Err.Description, LOG_LEVEL_WARNING
    FormatImageParagraphsIndents = False
End Function

'================================================================================
' CENTER IMAGE AFTER PLENARIO - Centraliza imagem entre 5a e 7a linha apos Plenario
'================================================================================
Public Function CenterImageAfterPlenario(doc As Document) As Boolean
    On Error GoTo ErrorHandler

    Dim para As Paragraph
    Dim i As Long
    Dim plenarioIndex As Long
    Dim paraText As String
    Dim paraTextCmp As String
    Dim lineCount As Long
    Dim centeredCount As Long

    plenarioIndex = 0
    centeredCount = 0

    ' Localiza o paragrafo "Plenario Dr. Tancredo Neves"
    For i = 1 To doc.Paragraphs.count
        Set para = doc.Paragraphs(i)
        paraText = Trim(para.Range.text)
        paraTextCmp = NormalizeForComparison(paraText)

        ' Procura por "Plenario" e "Tancredo Neves" com $DATAATUALEXTENSO$
          If InStr(paraTextCmp, "plenario") > 0 And _
              InStr(paraTextCmp, "tancredo neves") > 0 And _
           InStr(paraText, "$DATAATUALEXTENSO$") > 0 Then
            plenarioIndex = i
            Exit For
        End If
    Next i

    ' Se nao encontrou o paragrafo do Plenario, retorna
    If plenarioIndex = 0 Then
        LogMessage "Paragrafo do Plenario nao encontrado para centralizar imagem", LOG_LEVEL_INFO
        CenterImageAfterPlenario = True
        Exit Function
    End If

    ' Verifica as linhas 5, 6 e 7 apos o Plenario (contando em branco e textuais)
    lineCount = 0
    For i = plenarioIndex + 1 To doc.Paragraphs.count
        lineCount = lineCount + 1

        ' Verifica apenas entre a 5 e 7 linha
        If lineCount >= 5 And lineCount <= 7 Then
            Set para = doc.Paragraphs(i)

            ' Se o paragrafo contem imagem, centraliza
            If para.Range.InlineShapes.count > 0 Then
                ' REGRA MULTI-LINHA: nao centraliza paragrafo com mais de 1 linha
                If Not ParagraphHasMultipleLines(para) Then
                    para.alignment = wdAlignParagraphCenter
                    centeredCount = centeredCount + 1
                    LogMessage "Imagem centralizada na linha " & lineCount & " apos Plenario", LOG_LEVEL_INFO
                End If
            End If
        End If

        ' Para apos a 7 linha
        If lineCount > 7 Then
            Exit For
        End If
    Next i

    If centeredCount > 0 Then
        LogMessage "Imagens centralizadas apos Plenario: " & centeredCount, LOG_LEVEL_INFO
    End If

    CenterImageAfterPlenario = True
    Exit Function

ErrorHandler:
    LogMessage "Erro ao centralizar imagem apos Plenario: " & Err.Description, LOG_LEVEL_WARNING
    CenterImageAfterPlenario = False
End Function


'================================================================================
' LIMPEZA DE PROTECAO DE IMAGENS
'================================================================================
Public Sub CleanupImageProtection()
    On Error Resume Next

    ' Limpa arrays de imagens
    If imageCount > 0 Then
        Dim i As Long
        For i = 0 To imageCount - 1
            Set savedImages(i).AnchorRange = Nothing
        Next i
    End If

    imageCount = 0
    ReDim savedImages(0)


    LogMessage "Variaveis de protecao de imagens limpas"
End Sub

