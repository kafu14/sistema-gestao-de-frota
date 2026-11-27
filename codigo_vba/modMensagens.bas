Attribute VB_Name = "modMensagens"
Option Explicit
' ============================================================
' modMensagens - todas as caixas de mensagem do sistema passam
' por aqui (esta funcao substitui o MsgBox padrao do VBA).
' Uso normal: mostra a mensagem do Excel, como sempre.
' Modo de teste (so na verificacao automatica): guarda o texto
' e responde sozinho, sem parar a macro.
' ============================================================

Public ModoTeste As Boolean
Public RespostaTeste As Long
Public LogTeste As String

Public Function MsgBox(ByVal Prompt As Variant, Optional ByVal Buttons As Long = vbOKOnly, _
                       Optional ByVal Title As Variant) As VbMsgBoxResult
    If ModoTeste Then
        LogTeste = LogTeste & "[MSG] " & CStr(Prompt) & vbLf
        If (Buttons And 7) = vbOKOnly Then MsgBox = vbOK Else MsgBox = RespostaTeste
        Exit Function
    End If
    If IsMissing(Title) Then
        MsgBox = VBA.MsgBox(Prompt, Buttons)
    Else
        MsgBox = VBA.MsgBox(Prompt, Buttons, Title)
    End If
End Function

Public Sub IniciarTeste(ByVal resposta As Long)
    ModoTeste = True
    RespostaTeste = resposta
    LogTeste = ""
End Sub

Public Function EncerrarTeste() As String
    EncerrarTeste = LogTeste
    ModoTeste = False
    LogTeste = ""
End Function
