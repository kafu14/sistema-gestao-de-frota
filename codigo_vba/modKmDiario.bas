Attribute VB_Name = "modKmDiario"
Option Explicit
' ============================================================
' modKmDiario - tela KM RODADO POR DIA
' Para cada leitura do odometro: KM rodado ate a leitura seguinte
' mais proxima do mesmo veiculo, dias entre as duas e media por dia.
' As leituras vem de modQuilometragem.CarregarPontos.
' ============================================================

Public Const KD_INI As Long = 11
Private Const KD_COLS As Long = 10

Public Sub GerarKmDiario()
    Dim ws As Worksheet, filtro As String, dIni As Variant, dFim As Variant
    Dim nomes As Object, p As Long, ini As Long, fim As Long, linha As Long
    Dim nPlacas As Long, totGeral As Double, nTrechos As Long, nDesc As Long

    Set ws = Aba("KM_DIARIO")
    filtro = TextoTela("kd_placa")
    If UCase$(filtro) = "TODAS" Then filtro = ""
    dIni = Empty: dFim = Empty
    If TemValor("kd_ini") Then
        If Not EhData(CampoTela("kd_ini")) Then MsgBox "Data inicial inválida.", vbExclamation, titulo: Exit Sub
        dIni = CDate(CampoTela("kd_ini"))
    End If
    If TemValor("kd_fim") Then
        If Not EhData(CampoTela("kd_fim")) Then MsgBox "Data final inválida.", vbExclamation, titulo: Exit Sub
        dFim = CDate(CampoTela("kd_fim"))
    End If

    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    With ws.Range(ws.Cells(KD_INI, 1), ws.Cells(KD_INI + 6000, KD_COLS + 2))
        .Clear
        .Font.Name = "Arial"
        .Font.Size = 10
    End With
    CarregarPontos
    Set nomes = PlacasDoCadastro()
    linha = KD_INI

    ' percorre os pontos placa por placa
    p = 1
    Do While p <= PtN
        ini = p
        Do While p < PtN
            If PtPlaca(p + 1) <> PtPlaca(ini) Then Exit Do
            p = p + 1
        Loop
        fim = p
        If filtro = "" Or PtPlaca(ini) = Norm(filtro) Then
            linha = EscreverPlaca(ws, linha, nomes, ini, fim, dIni, dFim, totGeral, nTrechos, nPlacas)
        End If
        p = fim + 1
    Loop

    If nPlacas = 0 Then
        ws.Cells(KD_INI, 1).Value = "Nenhuma leitura encontrada para os filtros escolhidos."
        ws.Cells(KD_INI, 1).Font.Italic = True
        linha = KD_INI + 2
    End If
    nDesc = EscreverDescartadas(ws, linha, nomes, filtro, dIni, dFim)
    NR("kd_resumo").Cells(1, 1).Value = nPlacas & " veículo(s)   |   " & nTrechos & " trecho(s) entre leituras   |   KM rodado: " & _
        Format$(totGeral, "#,##0") & " km" & _
        IIf(nDesc > 0, "   |   " & nDesc & " leitura(s) incoerente(s) desconsiderada(s) - veja a lista no final", "")
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
End Sub

' lista as leituras que ficaram fora do calculo; devolve a quantidade
Private Function EscreverDescartadas(ByVal ws As Worksheet, ByVal linha As Long, ByVal nomes As Object, _
                                     ByVal filtro As String, ByVal dIni As Variant, ByVal dFim As Variant) As Long
    Dim i As Long, n As Long, ok As Boolean, lin0 As Long, placa As String
    lin0 = linha
    For i = 1 To PtDescartadas
        ok = (filtro = "" Or DsPlaca(i) = Norm(filtro))
        If ok And Not IsEmpty(dIni) Then ok = (DsData(i) >= CDate(dIni))
        If ok And Not IsEmpty(dFim) Then ok = (DsData(i) <= CDate(dFim))
        If ok Then
            If n = 0 Then
                With ws.Range(ws.Cells(linha, 1), ws.Cells(linha, KD_COLS))
                    .Interior.Color = RGB(192, 57, 43)
                    .Font.Color = RGB(255, 255, 255)
                    .Font.Bold = True
                End With
                ws.Cells(linha, 1).Value = "LEITURAS DESCONSIDERADAS - não combinam com as demais leituras do veículo " & _
                    "(provável erro de digitação). Confira e corrija em EDITAR / EXCLUIR REGISTRO."
                linha = linha + 1
                ws.Cells(linha, 1).Value = "Placa"
                ws.Cells(linha, 2).Value = "Data"
                ws.Cells(linha, 3).Value = "KM informado"
                ws.Cells(linha, 4).Value = "Lançamento"
                With ws.Range(ws.Cells(linha, 1), ws.Cells(linha, KD_COLS))
                    .Interior.Color = RGB(221, 230, 241)
                    .Font.Bold = True
                End With
                linha = linha + 1
            End If
            n = n + 1
            If nomes.Exists(DsPlaca(i)) Then placa = nomes(DsPlaca(i)) Else placa = DsTexto(i)
            ws.Cells(linha, 1).Value = placa
            ws.Cells(linha, 2).Value = DsData(i)
            ws.Cells(linha, 2).NumberFormat = "dd/mm/yyyy"
            ws.Cells(linha, 3).Value = DsKm(i)
            ws.Cells(linha, 3).NumberFormat = "#,##0"
            ws.Cells(linha, 4).Value = DsOrigem(i)
            linha = linha + 1
        End If
    Next
    If n > 0 Then ws.Range(ws.Cells(lin0 + 1, 1), ws.Cells(linha - 1, 4)).Borders.Color = RGB(200, 200, 200)
    EscreverDescartadas = n
End Function

' escreve o bloco de uma placa e devolve a proxima linha livre
Private Function EscreverPlaca(ByVal ws As Worksheet, ByVal linha As Long, ByVal nomes As Object, _
                               ByVal ini As Long, ByVal fim As Long, ByVal dIni As Variant, ByVal dFim As Variant, _
                               ByRef totGeral As Double, ByRef nTrechos As Long, ByRef nPlacas As Long) As Long
    Dim arr() As Variant, n As Long, p As Long, dias As Double, km As Double, placa As String
    Dim totKm As Double, totDias As Double, cab As Variant, j As Long, ok As Boolean, lin0 As Long

    ReDim arr(1 To fim - ini + 1, 1 To KD_COLS)
    If nomes.Exists(PtPlaca(ini)) Then placa = nomes(PtPlaca(ini)) Else placa = PtTexto(ini)
    For p = ini To fim
        ok = True
        If Not IsEmpty(dIni) Then ok = (PtData(p) >= CDate(dIni))
        If ok And Not IsEmpty(dFim) Then ok = (PtData(p) <= CDate(dFim))
        If ok Then
            n = n + 1
            arr(n, 1) = placa
            arr(n, 2) = PtData(p)
            arr(n, 3) = PtKm(p)
            arr(n, 9) = PtOrigem(p)
            If p < fim Then
                dias = PtData(p + 1) - PtData(p)
                km = PtKm(p + 1) - PtKm(p)
                arr(n, 4) = PtData(p + 1)
                arr(n, 5) = PtKm(p + 1)
                arr(n, 6) = dias
                arr(n, 7) = km
                arr(n, 8) = km / dias
                If km = 0 Then
                    arr(n, 10) = "Sem deslocamento"
                ElseIf dias > 1 Then
                    arr(n, 10) = "KM de " & dias & " dias (sem leitura nos dias intermediários)"
                End If
                totKm = totKm + km
                totDias = totDias + dias
                nTrechos = nTrechos + 1
            Else
                arr(n, 10) = "Última leitura (aguardando a próxima)"
            End If
        End If
    Next
    If n = 0 Then EscreverPlaca = linha: Exit Function
    nPlacas = nPlacas + 1
    totGeral = totGeral + totKm

    ' titulo da placa
    With ws.Range(ws.Cells(linha, 1), ws.Cells(linha, KD_COLS))
        .Interior.Color = RGB(31, 58, 95)
        .Font.Color = RGB(255, 255, 255)
        .Font.Bold = True
    End With
    ws.Cells(linha, 1).Value = placa & "  (" & n & " leitura" & IIf(n = 1, "", "s") & ")"
    linha = linha + 1
    ' cabecalho
    cab = Array("Placa", "Data da leitura", "KM na leitura", "Próxima leitura", "KM na próxima", "Dias", "KM rodado", "Média por dia", "Origem da leitura", "Observação")
    For j = 0 To KD_COLS - 1
        ws.Cells(linha, j + 1).Value = cab(j)
    Next
    With ws.Range(ws.Cells(linha, 1), ws.Cells(linha, KD_COLS))
        .Interior.Color = RGB(221, 230, 241)
        .Font.Bold = True
        .WrapText = True
    End With
    lin0 = linha
    linha = linha + 1
    ' dados (so as n primeiras linhas da matriz)
    ws.Range(ws.Cells(linha, 1), ws.Cells(linha + n - 1, KD_COLS)).Value = Recortar(arr, n)
    ws.Range(ws.Cells(linha, 2), ws.Cells(linha + n - 1, 2)).NumberFormat = "dd/mm/yyyy"
    ws.Range(ws.Cells(linha, 4), ws.Cells(linha + n - 1, 4)).NumberFormat = "dd/mm/yyyy"
    ws.Range(ws.Cells(linha, 3), ws.Cells(linha + n - 1, 3)).NumberFormat = "#,##0"
    ws.Range(ws.Cells(linha, 5), ws.Cells(linha + n - 1, 7)).NumberFormat = "#,##0"
    ws.Range(ws.Cells(linha, 8), ws.Cells(linha + n - 1, 8)).NumberFormat = "#,##0.0"
    ws.Range(ws.Cells(lin0, 1), ws.Cells(linha + n - 1, KD_COLS)).Borders.Color = RGB(200, 200, 200)
    linha = linha + n
    ' total da placa
    ws.Cells(linha, 5).Value = "Total:"
    ws.Cells(linha, 6).Value = totDias
    ws.Cells(linha, 7).Value = totKm
    If totDias > 0 Then ws.Cells(linha, 8).Value = totKm / totDias
    ws.Cells(linha, 6).NumberFormat = "#,##0"
    ws.Cells(linha, 7).NumberFormat = "#,##0"
    ws.Cells(linha, 8).NumberFormat = "#,##0.0"
    ws.Range(ws.Cells(linha, 5), ws.Cells(linha, 8)).Font.Bold = True
    EscreverPlaca = linha + 2
End Function

Private Function Recortar(ByRef arr() As Variant, ByVal n As Long) As Variant
    Dim r() As Variant, i As Long, j As Long
    ReDim r(1 To n, 1 To KD_COLS)
    For i = 1 To n
        For j = 1 To KD_COLS
            r(i, j) = arr(i, j)
        Next
    Next
    Recortar = r
End Function

' placa normalizada -> placa como esta no cadastro de veiculos
Private Function PlacasDoCadastro() As Object
    Dim d As Object, ws As Worksheet, i As Long, v As Variant
    Set d = CreateObject("Scripting.Dictionary")
    Set ws = Aba("DB_VEICULOS")
    For i = 2 To LINHAS_MAX
        v = ws.Cells(i, 2).Value
        If IsError(v) Then v = ""
        If Trim$(CStr(v)) = "" Then Exit For
        If Not d.Exists(Norm(v)) Then d.Add Norm(v), Trim$(CStr(v))
    Next
    Set PlacasDoCadastro = d
End Function

Public Sub LimparKmDiario()
    Dim ws As Worksheet
    Set ws = Aba("KM_DIARIO")
    NR("kd_placa").Cells(1, 1).Value = "Todas"
    NR("kd_ini").Cells(1, 1).MergeArea.ClearContents
    NR("kd_fim").Cells(1, 1).MergeArea.ClearContents
    With ws.Range(ws.Cells(KD_INI, 1), ws.Cells(KD_INI + 6000, KD_COLS + 2))
        .Clear
        .Font.Name = "Arial"
        .Font.Size = 10
    End With
    NR("kd_resumo").Cells(1, 1).Value = "Escolha a placa (ou Todas), o período se quiser, e clique em GERAR."
End Sub
