Attribute VB_Name = "Mod_06_WordMacro"
Option Explicit

' Mod_06_WordMacro.bas
' =============================================================================
' Z7_STDPROPOSERS - CONFIGURACAO DE IA (DIALOGO NATIVO)
' =============================================================================
' Licenca: GNU GPLv3 (https://www.gnu.org/licenses/gpl-3.0.html)
' Autor: Christian Martin dos Santos (chrmsantos@protonmail.com)
' =============================================================================
' Dialogo 100% VBA para consulta da configuracao de IA. A configuracao
' (chave API, modelos e prompt de correcao gramatical) vive em strings
' simples do modulo Mod_14_AIConfig - editadas na instalacao ou no editor
' VBA. Nao ha aplicativos externos, scripts nem arquivos de configuracao.
'
' ENTRYPOINTS (compatibilidade com a ribbon):
'   - ConfigurarPrompt : mostra a configuracao atual e abre o editor
'     (o alias legado ConfigurarPromptGemini fica em Mod_04_Main)
' =============================================================================

' =============================================================================
' CONFIGURACAO DE IA - DIALOGO PRINCIPAL
' =============================================================================
' Mostra o estado atual da configuracao e oferece abertura do editor VBA
' focado no modulo Mod_14_AIConfig para alteracoes.
' =============================================================================
Public Sub ConfigurarPrompt()
    On Error GoTo ErrorHandler

    Dim msg As String
    Dim statusChave As String
    Dim resposta As VbMsgBoxResult

    If AI_APIKeyConfigurada() Then
        statusChave = "configurada (" & Len(AI_GetAPIKey()) & " caracteres)"
    Else
        statusChave = "NAO configurada"
    End If

    msg = "CONFIGURACAO DE IA" & vbCrLf & _
          "Modulo: Mod_14_AIConfig" & vbCrLf & vbCrLf & _
          "Chave API (protegida com DPAPI): " & statusChave & vbCrLf & _
          "Modelo principal: " & AI_GetModeloPrincipal() & vbCrLf & _
          "Modelo fallback:  " & AI_GetModeloFallback() & vbCrLf & vbCrLf & _
          "Os prompts tambem vivem em Mod_14_AIConfig:" & vbCrLf & _
          "  - AI_GetPromptCorrecaoGramatical (revisao gramatical)" & vbCrLf & vbCrLf & _
          "Para ALTERAR qualquer valor, edite as constantes e funcoes de" & vbCrLf & _
          "Mod_14_AIConfig no editor VBA (Alt+F11) e recompile o projeto" & vbCrLf & _
          "(menu Debug > Compile)."

    If Not AI_APIKeyConfigurada() Then
        msg = msg & vbCrLf & vbCrLf & _
              "ATENCAO: a chave API nao foi configurada. Execute a macro" & vbCrLf & _
              "AI_ProtegerChave para cadastrar a chave (protegida com DPAPI)."
    End If

    resposta = MsgBox(msg, vbInformation + vbOKCancel, "Z7 StdProposers - Configuracao de IA")

    If resposta = vbOK Then
        AbrirEditorModuloConfig
    End If

    Exit Sub

ErrorHandler:
    MsgBox "Erro ao exibir a configuracao: " & Err.Description, _
        vbCritical, "Z7 StdProposers"
End Sub

' =============================================================================
' ABRE O EDITOR VBA FOCADO EM Mod_14_AIConfig
' =============================================================================
' Requer "Confiar no acesso ao modelo de objeto do projeto VBA"; se a
' confianca nao estiver habilitada, apenas torna o editor visivel.
' =============================================================================
Private Sub AbrirEditorModuloConfig()
    On Error GoTo ErrorHandler

    Dim vbProj As Object
    Dim comp As Object
    Dim i As Long
    Dim j As Long

    Application.VBE.MainWindow.Visible = True

    For i = 1 To Application.VBE.VBProjects.Count
        Set vbProj = Application.VBE.VBProjects.Item(i)
        For j = 1 To vbProj.VBComponents.Count
            Set comp = vbProj.VBComponents.Item(j)
            If comp.Name = "Mod_14_AIConfig" Then
                comp.Activate
                LogMessage "Editor VBA aberto em Mod_14_AIConfig", LOG_LEVEL_INFO
                Exit Sub
            End If
        Next
    Next

    MsgBox "Nao foi possivel localizar Mod_14_AIConfig no projeto VBA." & vbCrLf & _
           "Abra o editor (Alt+F11) e localize o modulo manualmente.", _
           vbExclamation, "Z7 StdProposers"
    Exit Sub

ErrorHandler:
    MsgBox "Editor VBA aberto. Localize manualmente o modulo Mod_14_AIConfig." & vbCrLf & _
           "(Se necessario, habilite 'Confiar no acesso ao modelo de objeto do " & _
           "projeto VBA' nas opcoes do Word.)", _
           vbInformation, "Z7 StdProposers"
End Sub