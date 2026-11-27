Attribute VB_Name = "modValidacoes"
Option Explicit
' ============================================================
' modValidacoes - leitura e validacao dos campos das telas
' Cada campo de tela tem um nome (ex.: km_data, ab_valor).
' ============================================================

Public Function CampoTela(ByVal nome As String) As Variant
    CampoTela = NR(nome).Cells(1, 1).Value
End Function

Public Function TextoTela(ByVal nome As String) As String
    Dim v As Variant
    v = CampoTela(nome)
    If IsError(v) Then TextoTela = "": Exit Function
    TextoTela = Trim$(CStr(v))
End Function

Public Function TemValor(ByVal nome As String) As Boolean
    TemValor = (TextoTela(nome) <> "")
End Function

Public Function EhData(ByVal v As Variant) As Boolean
    If IsError(v) Then Exit Function
    If VarType(v) = vbDate Then EhData = True: Exit Function
    If VarType(v) = vbString Then
        If Len(Trim$(v)) >= 8 Then EhData = IsDate(v)
    End If
End Function

Public Function NumeroTela(ByVal nome As String) As Double
    If TemValor(nome) Then NumeroTela = CDbl(CampoTela(nome)) Else NumeroTela = 0
End Function

Public Function NumeroOuNulo(ByVal nome As String) As Variant
    If TemValor(nome) Then NumeroOuNulo = CDbl(CampoTela(nome)) Else NumeroOuNulo = Null
End Function

Public Function TextoOuNulo(ByVal nome As String) As Variant
    If TemValor(nome) Then TextoOuNulo = TextoTela(nome) Else TextoOuNulo = Null
End Function

Public Sub ExigirTexto(ByVal nome As String, ByVal rotuloCampo As String, ByRef erros As String)
    If Not TemValor(nome) Then erros = erros & "- " & rotuloCampo & ": preenchimento obrigatório." & vbCrLf
End Sub

Public Sub ExigirData(ByVal nome As String, ByVal rotuloCampo As String, ByRef erros As String)
    Dim v As Variant
    v = CampoTela(nome)
    If Not EhData(v) Then
        erros = erros & "- " & rotuloCampo & ": informe uma data válida (dd/mm/aaaa)." & vbCrLf
    ElseIf CDate(v) > Date Then
        erros = erros & "- " & rotuloCampo & ": a data não pode ser futura." & vbCrLf
    End If
End Sub

Public Sub ExigirNumero(ByVal nome As String, ByVal rotuloCampo As String, ByRef erros As String, ByVal obrigatorio As Boolean)
    Dim v As Variant
    v = CampoTela(nome)
    If Not TemValor(nome) Then
        If obrigatorio Then erros = erros & "- " & rotuloCampo & ": preenchimento obrigatório." & vbCrLf
        Exit Sub
    End If
    If IsError(v) Then
        erros = erros & "- " & rotuloCampo & ": valor inválido." & vbCrLf
    ElseIf Not IsNumeric(v) Then
        erros = erros & "- " & rotuloCampo & ": digite apenas números (ex.: 1.234,56)." & vbCrLf
    ElseIf CDbl(v) < 0 Then
        erros = erros & "- " & rotuloCampo & ": não pode ser negativo." & vbCrLf
    End If
End Sub

Public Function MostrarErros(ByVal erros As String) As Boolean
    If erros <> "" Then
        MsgBox "Corrija os campos abaixo antes de gravar:" & vbCrLf & vbCrLf & erros, vbExclamation, titulo
        MostrarErros = True
    End If
End Function

Public Sub LimparTela(ByVal prefixo As String)
    Dim nm As Name, r As Range
    For Each nm In ThisWorkbook.Names
        If Left$(nm.Name, Len(prefixo) + 1) = prefixo & "_" Then
            On Error Resume Next
            Set r = Nothing
            Set r = nm.RefersToRange
            On Error GoTo 0
            If Not r Is Nothing Then
                If Not r.Cells(1, 1).HasFormula Then
                    r.Cells(1, 1).MergeArea.ClearContents
                    If Right$(nm.Name, 5) = "_data" Then r.Cells(1, 1).Value = Date
                End If
            End If
        End If
    Next
End Sub

Public Function ConfirmarGravacao(ByVal resumo As String) As Boolean
    ConfirmarGravacao = (MsgBox("Confirma a gravação?" & vbCrLf & vbCrLf & resumo, vbYesNo + vbQuestion, titulo) = vbYes)
End Function

Public Function Moeda(ByVal v As Double) As String
    Moeda = "R$ " & Format$(v, "#,##0.00")
End Function
