Attribute VB_Name = "Mod_14_AIConfig"
Option Explicit

' Mod_14_AIConfig.bas
' =============================================================================
' Z7_STDPROPOSERS - CONFIGURACAO DE IA (chave, modelos e prompt)
' =============================================================================
' Licenca: GNU GPLv3 (https://www.gnu.org/licenses/gpl-3.0.html)
' =============================================================================
' Fonte UNICA de configuracao de IA para a correcao de formatacao
' (Mod_12_AIStructure) e para a correcao gramatical (Mod_11_RevisionText).
' Todo o uso de IA e 100% VBA nativo: sem executaveis e sem
' quaisquer arquivos externos ao Word.
'
' PROTECAO DA CHAVE API (DPAPI do Windows):
'   A chave NUNCA e gravada em texto puro no codigo ou em arquivos. Ela e
'   cifrada com o DPAPI (Data Protection API) do proprio Windows
'   (crypt32.dll, biblioteca de sistema acessada via Declare) e apenas o
'   blob cifrado e persistido no Registro do usuario atual
'   (HKCU\Software\VB and VBA Program Settings\Z7_StdProposers\AI).
'   A descriptografia acontece somente em memoria, no momento do uso
'   (AI_GetAPIKey). O blob e inutilizavel fora da conta de Windows que o
'   gerou.
'
' INSTALACAO EM UMA MAQUINA:
'   1. Execute a macro AI_ProtegerChave (Alt+F8) e cole a chave OpenRouter.
'   2. (Opcional) Ajuste AI_MODELS_CONFIG (modelo principal|modelo fallback).
'   3. Importe os modulos no Normal.dotm (macro InstalarModulosZ7, Mod_15).
'   4. Para remover a chave gravada, execute a macro AI_LimparChave.
' =============================================================================

' =============================================================================
' DPAPI - DECLARACOES Windows (crypt32.dll / kernel32.dll)
' =============================================================================
' Bibliotecas de sistema do Windows; nao ha executavel externo ao projeto.
' =============================================================================

Private Const CRYPTPROTECT_UI_FORBIDDEN As Long = &H1

' Entropia opcional: reforca a vinculacao do blob cifrado ao aplicativo.
Private Const AI_DPAPI_ENTROPY As String = "Z7_StdProposers.AI.v1"

' Destino do blob cifrado no Registro do usuario atual (SaveSetting/GetSetting)
Private Const AI_REG_APP As String = "Z7_StdProposers"
Private Const AI_REG_SECTION As String = "AI"
Private Const AI_REG_KEY As String = "API_KEY_BLOB"

#If VBA7 Then
    Private Type AI_DATA_BLOB
        cbData As Long
        pbData As LongPtr
    End Type

    Private Declare PtrSafe Function CryptProtectData Lib "crypt32.dll" ( _
        ByRef pDataIn As AI_DATA_BLOB, ByVal szDataDescr As LongPtr, _
        ByRef pOptionalEntropy As AI_DATA_BLOB, ByVal pvReserved As LongPtr, _
        ByVal pPromptStruct As LongPtr, ByVal dwFlags As Long, _
        ByRef pDataOut As AI_DATA_BLOB) As Long

    Private Declare PtrSafe Function CryptUnprotectData Lib "crypt32.dll" ( _
        ByRef pDataIn As AI_DATA_BLOB, ByVal ppszDataDescr As LongPtr, _
        ByRef pOptionalEntropy As AI_DATA_BLOB, ByVal pvReserved As LongPtr, _
        ByVal pPromptStruct As LongPtr, ByVal dwFlags As Long, _
        ByRef pDataOut As AI_DATA_BLOB) As Long

    Private Declare PtrSafe Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" ( _
        ByVal Destination As LongPtr, ByVal Source As LongPtr, ByVal Length As LongPtr)

    Private Declare PtrSafe Function LocalFree Lib "kernel32" ( _
        ByVal hMem As LongPtr) As LongPtr
#Else
    Private Type AI_DATA_BLOB
        cbData As Long
        pbData As Long
    End Type

    Private Declare Function CryptProtectData Lib "crypt32.dll" ( _
        ByRef pDataIn As AI_DATA_BLOB, ByVal szDataDescr As Long, _
        ByRef pOptionalEntropy As AI_DATA_BLOB, ByVal pvReserved As Long, _
        ByVal pPromptStruct As Long, ByVal dwFlags As Long, _
        ByRef pDataOut As AI_DATA_BLOB) As Long

    Private Declare Function CryptUnprotectData Lib "crypt32.dll" ( _
        ByRef pDataIn As AI_DATA_BLOB, ByVal ppszDataDescr As Long, _
        ByRef pOptionalEntropy As AI_DATA_BLOB, ByVal pvReserved As Long, _
        ByVal pPromptStruct As Long, ByVal dwFlags As Long, _
        ByRef pDataOut As AI_DATA_BLOB) As Long

    Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" ( _
        ByVal Destination As Long, ByVal Source As Long, ByVal Length As Long)

    Private Declare Function LocalFree Lib "kernel32" ( _
        ByVal hMem As Long) As Long
#End If

' =============================================================================
' MODELOS DE IA - formato: "modelo_principal|modelo_fallback"
' (constantes de nivel de modulo, antes do primeiro procedimento)
' =============================================================================
Public Const AI_MODELS_CONFIG As String = _
    "openai/gpt-oss-safeguard-20b|meta-llama/llama-3.1-8b-instruct"

' Modelos padrao (usados quando AI_MODELS_CONFIG estiver vazio/malformado)
Private Const AI_MODEL_PRIMARY_DEFAULT As String = _
    "openai/gpt-oss-safeguard-20b"
Private Const AI_MODEL_FALLBACK_DEFAULT As String = _
    "meta-llama/llama-3.1-8b-instruct"

' Separador entre modelo principal e modelo fallback em AI_MODELS_CONFIG
Private Const AI_MODELS_SEPARATOR As String = "|"

' =============================================================================
' 1. CHAVE API (protegida com DPAPI) - usar AI_ProtegerChave na instalacao
' =============================================================================
' A chave nao existe como constante/valor em texto no codigo: use as
' macros/funcoes abaixo. A persistencia e exclusivamente o blob cifrado
' no Registro do usuario atual.
' =============================================================================

' Macro de instalacao: pede a chave, cifra com DPAPI e grava o blob no Registro.
Public Sub AI_ProtegerChave()
    Dim apiKey As String

    apiKey = InputBox( _
        "Cole a chave da OpenRouter (sk-or-...):" & vbCrLf & vbCrLf & _
        "A chave sera cifrada com o DPAPI do Windows e gravada apenas " & _
        "como blob cifrado no Registro do usuario atual." & vbCrLf & _
        "Nada e salvo em texto puro no codigo ou em arquivos.", _
        "Z7 StdProposers - Proteger chave API")

    If Len(Trim$(apiKey)) = 0 Then Exit Sub

    On Error GoTo ErrorHandler
    AI_DefinirChave apiKey
    MsgBox "Chave API protegida com sucesso (DPAPI do Windows)." & vbCrLf & _
        "Ela sera descriptografada apenas em memoria, no momento do uso.", _
        vbInformation, "Z7 StdProposers"
    Exit Sub

ErrorHandler:
    MsgBox "Falha ao proteger a chave API: " & Err.Description, _
        vbCritical, "Z7 StdProposers"
End Sub

' Cadastra a chave API: cifra com DPAPI e grava o blob no Registro.
' Chave vazia remove o cadastro existente.
Public Sub AI_DefinirChave(ByVal apiKey As String)
    Dim chave As String

    chave = Trim$(apiKey)
    If Len(chave) = 0 Then
        AI_LimparChave
        Exit Sub
    End If

    SaveSetting AI_REG_APP, AI_REG_SECTION, AI_REG_KEY, AI_DPAPIProteger(chave)
End Sub

' Remove a chave API gravada (blob cifrado) do Registro.
Public Sub AI_LimparChave()
    On Error Resume Next
    DeleteSetting AI_REG_APP, AI_REG_SECTION, AI_REG_KEY
    On Error GoTo 0
End Sub

' Retorna a chave API em texto puro, descriptografada em memoria no momento
' do uso. Retorna "" quando nao ha chave cadastrada ou a decifragem falha.
Public Function AI_GetAPIKey() As String
    Dim blobHex As String

    On Error GoTo ErrorHandler

    blobHex = GetSetting(AI_REG_APP, AI_REG_SECTION, AI_REG_KEY, "")
    If Len(blobHex) = 0 Then Exit Function

    AI_GetAPIKey = Trim$(AI_DPAPIDesproteger(blobHex))
    Exit Function

ErrorHandler:
    AI_GetAPIKey = ""
End Function

' Retorna True quando ha uma chave API cadastrada e utilizavel.
Public Function AI_APIKeyConfigurada() As Boolean
    AI_APIKeyConfigurada = (Len(Trim$(AI_GetAPIKey())) > 0)
End Function

' =============================================================================
' DPAPI - ROTINAS INTERNAS (cifra/decifra + conversao hex/bytes)
' =============================================================================

' Cifra um texto com DPAPI e retorna o blob como string hexadecimal.
Private Function AI_DPAPIProteger(ByVal textoClaro As String) As String
    Dim dataIn As AI_DATA_BLOB
    Dim dataOut As AI_DATA_BLOB
    Dim entropy As AI_DATA_BLOB
    Dim bufIn() As Byte
    Dim bufEnt() As Byte
    Dim bufOut() As Byte
    Dim ok As Long

    If Len(textoClaro) = 0 Then
        Err.Raise 5, "Mod_14_AIConfig", "Conteudo vazio para cifragem DPAPI"
    End If

    ' Entrada/saida em UTF-16: compativel com qualquer conteudo
    ReDim bufIn(0 To LenB(textoClaro) - 1)
    CopyMemory VarPtr(bufIn(0)), StrPtr(textoClaro), LenB(textoClaro)

    ReDim bufEnt(0 To LenB(AI_DPAPI_ENTROPY) - 1)
    CopyMemory VarPtr(bufEnt(0)), StrPtr(AI_DPAPI_ENTROPY), LenB(AI_DPAPI_ENTROPY)

    dataIn.cbData = LenB(textoClaro)
    dataIn.pbData = VarPtr(bufIn(0))
    entropy.cbData = LenB(AI_DPAPI_ENTROPY)
    entropy.pbData = VarPtr(bufEnt(0))

    ok = CryptProtectData(dataIn, 0, entropy, 0, 0, _
                          CRYPTPROTECT_UI_FORBIDDEN, dataOut)
    If ok = 0 Or dataOut.cbData <= 0 Then
        Err.Raise vbObjectError + 2101, "Mod_14_AIConfig", _
            "Falha ao cifrar a chave API com DPAPI (erro " & Err.LastDllError & ")"
    End If

    ReDim bufOut(0 To dataOut.cbData - 1)
    CopyMemory VarPtr(bufOut(0)), dataOut.pbData, dataOut.cbData
    LocalFree dataOut.pbData

    AI_DPAPIProteger = AI_BytesParaHex(bufOut)
End Function

' Decifra um blob hexadecimal com DPAPI e retorna o texto original.
Private Function AI_DPAPIDesproteger(ByVal blobHex As String) As String
    Dim dataIn As AI_DATA_BLOB
    Dim dataOut As AI_DATA_BLOB
    Dim entropy As AI_DATA_BLOB
    Dim bufIn() As Byte
    Dim bufEnt() As Byte
    Dim texto As String
    Dim ok As Long

    bufIn = AI_HexParaBytes(blobHex)

    ReDim bufEnt(0 To LenB(AI_DPAPI_ENTROPY) - 1)
    CopyMemory VarPtr(bufEnt(0)), StrPtr(AI_DPAPI_ENTROPY), LenB(AI_DPAPI_ENTROPY)

    dataIn.cbData = UBound(bufIn) - LBound(bufIn) + 1
    dataIn.pbData = VarPtr(bufIn(0))
    entropy.cbData = LenB(AI_DPAPI_ENTROPY)
    entropy.pbData = VarPtr(bufEnt(0))

    ok = CryptUnprotectData(dataIn, 0, entropy, 0, 0, _
                            CRYPTPROTECT_UI_FORBIDDEN, dataOut)
    If ok = 0 Or dataOut.cbData <= 0 Then
        Err.Raise vbObjectError + 2102, "Mod_14_AIConfig", _
            "Falha ao decifrar a chave API com DPAPI (erro " & Err.LastDllError & ")"
    End If

    texto = Space$(dataOut.cbData \ 2)
    CopyMemory StrPtr(texto), dataOut.pbData, dataOut.cbData
    LocalFree dataOut.pbData

    AI_DPAPIDesproteger = texto
End Function

' Converte array de bytes em string hexadecimal.
Private Function AI_BytesParaHex(ByRef bytes() As Byte) As String
    Dim i As Long
    Dim n As Long
    Dim result As String

    n = UBound(bytes) - LBound(bytes) + 1
    result = Space$(n * 2)
    For i = 0 To n - 1
        Mid$(result, i * 2 + 1, 2) = _
            Right$("0" & Hex$(bytes(LBound(bytes) + i)), 2)
    Next i

    AI_BytesParaHex = result
End Function

' Converte string hexadecimal em array de bytes.
Private Function AI_HexParaBytes(ByVal hexText As String) As Byte()
    Dim i As Long
    Dim n As Long
    Dim result() As Byte

    hexText = Replace$(Replace$(Trim$(hexText), " ", ""), vbLf, "")
    If Len(hexText) = 0 Or Len(hexText) Mod 2 <> 0 Then
        Err.Raise 5, "Mod_14_AIConfig", "Blob DPAPI invalido"
    End If

    n = Len(hexText) \ 2
    ReDim result(0 To n - 1)
    For i = 0 To n - 1
        result(i) = CByte("&H" & Mid$(hexText, i * 2 + 1, 2))
    Next i

    AI_HexParaBytes = result
End Function

' =============================================================================
' 2. MODELOS DE IA (as constantes estao na secao de declaracoes, no inicio do
'    modulo: declaracoes de nivel de modulo devem vir antes do primeiro
'    procedimento - o VBA rejeita Const/Dim/Type apos End Sub/End Function)
' =============================================================================

' =============================================================================
' MODELOS DE IA
' =============================================================================
' Retorna o modelo principal de AI_MODELS_CONFIG (1o item).
' Se a config estiver vazia/malformada, retorna o modelo padrao.
' =============================================================================
Public Function AI_GetModeloPrincipal() As String
    Dim partes() As String
    Dim cfg As String

    cfg = Trim(AI_MODELS_CONFIG)
    If Len(cfg) = 0 Then
        AI_GetModeloPrincipal = AI_MODEL_PRIMARY_DEFAULT
        Exit Function
    End If

    partes = Split(cfg, AI_MODELS_SEPARATOR)
    If UBound(partes) >= 0 Then
        If Len(Trim(partes(0))) > 0 Then
            AI_GetModeloPrincipal = Trim(partes(0))
            Exit Function
        End If
    End If

    AI_GetModeloPrincipal = AI_MODEL_PRIMARY_DEFAULT
End Function

' Retorna o modelo fallback de AI_MODELS_CONFIG (2o item).
' Se a config estiver vazia/malformada, retorna o modelo padrao.
Public Function AI_GetModeloFallback() As String
    Dim partes() As String
    Dim cfg As String

    cfg = Trim(AI_MODELS_CONFIG)
    If Len(cfg) = 0 Then
        AI_GetModeloFallback = AI_MODEL_FALLBACK_DEFAULT
        Exit Function
    End If

    partes = Split(cfg, AI_MODELS_SEPARATOR)
    If UBound(partes) >= 1 Then
        If Len(Trim(partes(1))) > 0 Then
            AI_GetModeloFallback = Trim(partes(1))
            Exit Function
        End If
    End If

    AI_GetModeloFallback = AI_MODEL_FALLBACK_DEFAULT
End Function

' =============================================================================
' PROMPT DE CORRECAO GRAMATICAL
' =============================================================================
' Prompt de revisao gramatical (embutido no VBA; nao ha arquivo externo).
' O marcador de paragrafo e ChrW(182) = pilcrow, igual ao PARAGRAPH_MARKER
' usado por Mod_11_RevisionText na extracao/parse dos paragrafos.
' =============================================================================
Public Function AI_GetPromptCorrecaoGramatical() As String
    Dim marker As String
    Dim p As String

    marker = ChrW$(182)

    p = "Voce e um revisor especialista em lingua portuguesa, " & _
        "redacao oficial e tecnica legislativa."
    p = p & vbLf & vbLf & _
        "O texto recebido pode tratar de QUALQUER ASSUNTO."
    p = p & vbLf & vbLf & _
        "Revise cuidadosamente o texto recebido."
    p = p & vbLf & vbLf & _
        "CORRIJA erros de ortografia, acentuacao, digitacao, " & _
        "concordancia, regencia e pontuacao."
    p = p & vbLf & _
        "Corrija palavras grudadas, palavras incompletas e erros " & _
        "claros de digitacao."
    p = p & vbLf & _
        "Identifique frases confusas, truncadas ou mal construidas."
    p = p & vbLf & _
        "Quando uma frase estiver sem sentido ou mal construida, " & _
        "reescreva-a de forma clara, natural e coerente."
    p = p & vbLf & vbLf & _
        "Reescreva o texto realizando o m�nimo poss�vel de altera��es " & _
        "em rela��o ao texto original."
    p = p & vbLf & vbLf & _
        "A REESCRITA deve preservar o significado original."
    p = p & vbLf & vbLf & _
        "Use portugues correto, claro, natural e formal."
    p = p & vbLf & _
        "Quando o texto for destinado a documento publico ou " & _
        "legislativo, utilize linguagem adequada e redacao oficial."
    p = p & vbLf & vbLf & _
        "NAO invente informacoes."
    p = p & vbLf & _
        "NAO invente fatos."
    p = p & vbLf & _
        "NAO invente nomes, datas, locais ou numeros."
    p = p & vbLf & _
        "NAO acrescente argumentos que nao estejam no texto."
    p = p & vbLf & _
        "NAO altere a intencao do autor."
    p = p & vbLf & vbLf & _
        "Preserve nomes proprios, orgaos publicos, cargos, " & _
        "numeros, datas, locais e referencias legais."
    p = p & vbLf & vbLf & _
        "Se uma frase estiver correta, nao altere desnecessariamente."
    p = p & vbLf & _
        "Se houver erro, corrija."
    p = p & vbLf & _
        "Se houver trecho confuso, reescreva."
    p = p & vbLf & _
        "Se houver trecho sem sentido, reconstrua utilizando " & _
        "somente as informacoes existentes no proprio texto."
    p = p & vbLf & vbLf & _
        "IMPORTANTE: voce esta revisando SOMENTE O TEXTO."
    p = p & vbLf & _
        "Nao forneca instrucoes de formatacao."
    p = p & vbLf & _
        "Nao adicione negrito, titulos, marcadores ou observacoes."
    p = p & vbLf & vbLf & _
        "ESTRUTURA DE PARAGRAFOS: o carcater '" & marker & "' " & _
        "(pilcrow) separa paragrafos."
    p = p & vbLf & _
        "Cada '" & marker & "' indica o fim de um paragrafo e o " & _
        "inicio do proximo."
    p = p & vbLf & _
        "PRESERVE TODOS os marcadores '" & marker & "' " & _
        "EXATAMENTE nas mesmas posicoes."
    p = p & vbLf & _
        "Seu texto de saida DEVE conter o MESMO numero de '" & _
        marker & "' que o texto de entrada."
    p = p & vbLf & _
        "NAO remova, NAO adicione, NAO mova os marcadores '" & _
        marker & "'."
    p = p & vbLf & vbLf & _
        "RETORNE SOMENTE O TEXTO FINAL REVISADO."
    p = p & vbLf & _
        "Nao explique as alteracoes."
    p = p & vbLf & _
        "Nao faca comentarios."
    p = p & vbLf & _
        "Nao coloque aspas no inicio ou no final."

    AI_GetPromptCorrecaoGramatical = p
End Function
