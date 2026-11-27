Attribute VB_Name = "modRelatorios"
Option Explicit
' ============================================================
' modRelatorios - consultas, historico por placa, graficos,
' exportacao (Excel/CSV) e impressao
' ============================================================

Private Const PLACA_INI As Long = 72
Private Const PLACA_LINHAS As Long = 61
Private Const RES_INI As Long = 13
Private Const HP_INI As Long = 10

' ---------- graficos por placa: ajusta a faixa ao numero de veiculos ----------
Public Sub AjustarGraficos()
    Dim ws As Worksheet, co As ChartObject, sr As Object, n As Long, re As Object, f As String
    Set ws = Aba("RELATORIOS")
    n = Application.WorksheetFunction.CountIf(Aba("DB_VEICULOS").Range("B2:B" & LINHAS_MAX), "?*") + 1
    If n > PLACA_LINHAS Then n = PLACA_LINHAS
    If n < 2 Then n = 2
    Set re = CreateObject("VBScript.RegExp")
    re.Global = True
    re.Pattern = "(\$[A-Z]+\$" & PLACA_INI & ":\$[A-Z]+\$)\d+"
    On Error Resume Next
    For Each co In ws.ChartObjects
        For Each sr In co.Chart.SeriesCollection
            f = sr.Formula
            If re.Test(f) Then sr.Formula = TrocarLinhaFinal(re, f, PLACA_INI + n - 1)
        Next
    Next
End Sub

Private Function TrocarLinhaFinal(ByVal re As Object, ByVal f As String, ByVal novaLinha As Long) As String
    Dim ms As Object, i As Long, m As Object
    Set ms = re.Execute(f)
    For i = ms.Count - 1 To 0 Step -1
        Set m = ms(i)
        f = Left$(f, m.FirstIndex) & m.SubMatches(0) & CStr(novaLinha) & Mid$(f, m.FirstIndex + m.Length + 1)
    Next
    TrocarLinhaFinal = f
End Function

Public Sub AtualizarRelatorios()
    Application.ScreenUpdating = False
    Application.Calculate
    CalcularKM
    AjustarGraficos
    Application.ScreenUpdating = True
End Sub

' ---------- filtro generico de uma aba DB_* ----------
' Devolve uma matriz (linha 0 = cabecalhos) so com as colunas de dados.
Private Function Filtrar(ByVal nomeAba As String, ByVal colData As String, ByVal placaNorm As String, _
                         ByVal dIni As Variant, ByVal dFim As Variant, ByVal texto As String, _
                         ByRef qtd As Long, ByRef cabec() As String) As Variant
    Dim ws As Worksheet, nc As Long, nLin As Long, i As Long, j As Long, k As Long
    Dim cData As Long, cPlaca As Long, dados As Variant, ok As Boolean, v As Variant, linha As String
    Dim saida() As Variant, sel() As Long

    Set ws = Aba(nomeAba)
    nc = 0
    Do While Trim$(CStr(ws.Cells(1, nc + 1).Value)) <> ""
        If Left$(CStr(ws.Cells(1, nc + 1).Value), 1) = "_" Then Exit Do
        nc = nc + 1
    Loop
    ReDim cabec(1 To nc)
    For j = 1 To nc
        cabec(j) = CStr(ws.Cells(1, j).Value)
        If cabec(j) = colData Then cData = j
        If cabec(j) = "veiculo" Then cPlaca = j
    Next
    nLin = 0
    For i = 2 To LINHAS_MAX
        If Application.WorksheetFunction.CountA(ws.Range(ws.Cells(i, 1), ws.Cells(i, nc))) = 0 Then Exit For
        nLin = nLin + 1
    Next
    qtd = 0
    If nLin = 0 Then Exit Function
    dados = ws.Range(ws.Cells(2, 1), ws.Cells(nLin + 1, nc)).Value
    ReDim sel(1 To nLin)
    texto = UCase$(Trim$(texto))
    For i = 1 To nLin
        ok = True
        If placaNorm <> "" And cPlaca > 0 Then ok = (Norm(dados(i, cPlaca)) = placaNorm)
        If ok And cData > 0 And (Not IsEmpty(dIni) Or Not IsEmpty(dFim)) Then
            v = dados(i, cData)
            If VarType(v) <> vbDate Then
                ok = False
            Else
                If Not IsEmpty(dIni) Then
                    If CDate(v) < CDate(dIni) Then ok = False
                End If
                If Not IsEmpty(dFim) Then
                    If CDate(v) > CDate(dFim) Then ok = False
                End If
            End If
        End If
        If ok And texto <> "" Then
            linha = ""
            For j = 1 To nc
                If Not IsError(dados(i, j)) Then linha = linha & "|" & UCase$(CStr(dados(i, j)))
            Next
            ok = (InStr(1, linha, texto, vbBinaryCompare) > 0)
        End If
        If ok Then qtd = qtd + 1: sel(qtd) = i
    Next
    If qtd = 0 Then Exit Function
    ReDim saida(1 To qtd, 1 To nc)
    For k = 1 To qtd
        For j = 1 To nc
            saida(k, j) = dados(sel(k), j)
        Next
    Next
    Filtrar = saida
End Function

Private Function OrigemPorTipo(ByVal tipo As String, ByRef nomeAba As String, ByRef colData As String) As Boolean
    OrigemPorTipo = True
    Select Case tipo
        Case "Quilometragem": nomeAba = "DB_KM": colData = "data"
        Case "Abastecimentos": nomeAba = "DB_ABAST": colData = "data"
        Case "Manutenções": nomeAba = "DB_MANUT": colData = "data_realizada"
        Case "Pneus": nomeAba = "DB_PNEU_LANC": colData = "data_da_acao"
        Case "Revisões": nomeAba = "DB_REVISOES": colData = "data"
        Case Else: OrigemPorTipo = False
    End Select
End Function

' Escreve um bloco (tituloBloco opcional + cabecalho + linhas) e devolve a proxima linha livre
Private Function EscreverBloco(ByVal ws As Worksheet, ByVal linha As Long, ByVal tituloBloco As String, _
                               ByRef cabec() As String, ByVal dados As Variant, ByVal qtd As Long, _
                               ByRef total As Double) As Long
    Dim j As Long, nc As Long, cValor As Long, i As Long
    nc = UBound(cabec)
    total = 0
    If tituloBloco <> "" Then
        With ws.Range(ws.Cells(linha, 1), ws.Cells(linha, nc))
            .Interior.Color = RGB(31, 58, 95)
            .Font.Color = RGB(255, 255, 255)
            .Font.Bold = True
        End With
        ws.Cells(linha, 1).Value = tituloBloco & "  (" & qtd & " registro" & IIf(qtd = 1, "", "s") & ")"
        linha = linha + 1
    End If
    For j = 1 To nc
        ws.Cells(linha, j).Value = Rotulo(cabec(j))
        If cabec(j) = "valor" Then cValor = j
    Next
    With ws.Range(ws.Cells(linha, 1), ws.Cells(linha, nc))
        .Interior.Color = RGB(221, 230, 241)
        .Font.Bold = True
        .WrapText = True
    End With
    linha = linha + 1
    If qtd > 0 Then
        ws.Range(ws.Cells(linha, 1), ws.Cells(linha + qtd - 1, nc)).Value = dados
        For j = 1 To nc
            If Left$(cabec(j), 4) = "data" Or Left$(cabec(j), 10) = "vencimento" Then
                ws.Range(ws.Cells(linha, j), ws.Cells(linha + qtd - 1, j)).NumberFormat = "dd/mm/yyyy"
            ElseIf cabec(j) = "valor" Or Left$(cabec(j), 6) = "valor_" Or cabec(j) = "preco_litro" Then
                ws.Range(ws.Cells(linha, j), ws.Cells(linha + qtd - 1, j)).NumberFormat = "#,##0.00"
            ElseIf Left$(cabec(j), 2) = "km" Then
                ws.Range(ws.Cells(linha, j), ws.Cells(linha + qtd - 1, j)).NumberFormat = "#,##0"
            End If
        Next
        If cValor > 0 Then
            For i = 1 To qtd
                If IsNumeric(dados(i, cValor)) And Not IsEmpty(dados(i, cValor)) Then total = total + CDbl(dados(i, cValor))
            Next
        End If
        ws.Range(ws.Cells(linha - 1, 1), ws.Cells(linha + qtd - 1, nc)).Borders.Color = RGB(200, 200, 200)
        linha = linha + qtd
    Else
        ws.Cells(linha, 1).Value = "Nenhum registro encontrado."
        ws.Cells(linha, 1).Font.Italic = True
        linha = linha + 1
    End If
    If cValor > 0 And qtd > 0 Then
        ws.Cells(linha, cValor - 1).Value = "Total:"
        ws.Cells(linha, cValor - 1).Font.Bold = True
        ws.Cells(linha, cValor).Value = total
        ws.Cells(linha, cValor).NumberFormat = "#,##0.00"
        ws.Cells(linha, cValor).Font.Bold = True
        linha = linha + 1
    End If
    EscreverBloco = linha + 1
End Function

Private Sub LimparArea(ByVal ws As Worksheet, ByVal linhaIni As Long)
    With ws.Range(ws.Cells(linhaIni, 1), ws.Cells(linhaIni + 6000, 40))
        .Clear
    End With
End Sub

' ---------------------------- CONSULTAR LANCAMENTOS ----------------------------
Public Sub PesquisarLancamentos()
    Dim ws As Worksheet, tipo As String, nomeAba As String, colData As String
    Dim placa As String, dIni As Variant, dFim As Variant, dados As Variant, qtd As Long, cabec() As String, total As Double

    Set ws = Aba("CONS_LANCAMENTOS")
    tipo = TextoTela("cl_tipo")
    If Not OrigemPorTipo(tipo, nomeAba, colData) Then
        MsgBox "Escolha o tipo de lançamento.", vbExclamation, titulo
        Exit Sub
    End If
    placa = TextoTela("cl_placa")
    If UCase$(placa) = "TODAS" Then placa = ""
    dIni = Empty: dFim = Empty
    If TemValor("cl_ini") Then
        If Not EhData(CampoTela("cl_ini")) Then MsgBox "Data inicial inválida.", vbExclamation, titulo: Exit Sub
        dIni = CDate(CampoTela("cl_ini"))
    End If
    If TemValor("cl_fim") Then
        If Not EhData(CampoTela("cl_fim")) Then MsgBox "Data final inválida.", vbExclamation, titulo: Exit Sub
        dFim = CDate(CampoTela("cl_fim"))
    End If

    Application.ScreenUpdating = False
    LimparArea ws, RES_INI
    dados = Filtrar(nomeAba, colData, Norm(placa), dIni, dFim, TextoTela("cl_texto"), qtd, cabec)
    EscreverBloco ws, RES_INI, "", cabec, dados, qtd, total
    NR("cl_resumo").Value = tipo & ": " & qtd & " registro(s)" & IIf(total > 0, "   |   Total: " & Moeda(total), "")
    Application.ScreenUpdating = True
End Sub

Public Sub LimparFiltrosLancamentos()
    NR("cl_placa").Cells(1, 1).Value = "Todas"
    NR("cl_ini").Cells(1, 1).MergeArea.ClearContents
    NR("cl_fim").Cells(1, 1).MergeArea.ClearContents
    NR("cl_texto").Cells(1, 1).MergeArea.ClearContents
    NR("cl_resumo").Value = "Clique em PESQUISAR para listar os lançamentos."
    LimparArea Aba("CONS_LANCAMENTOS"), RES_INI
End Sub

' ---------------------------- HISTORICO POR PLACA ----------------------------
Public Sub GerarHistorico()
    Dim ws As Worksheet, wsV As Worksheet, placa As String, pn As String, linha As Long, i As Long, j As Long
    Dim dados As Variant, qtd As Long, cabec() As String, total As Double
    Dim tManut As Double, tRev As Double, tComb As Double, achou As Long
    Dim tipos As Variant, t As Variant, nomeAba As String, colData As String

    Set ws = Aba("HISTORICO_PLACA")
    placa = TextoTela("hp_placa")
    If placa = "" Then MsgBox "Escolha a placa.", vbExclamation, titulo: Exit Sub
    pn = Norm(placa)

    Application.ScreenUpdating = False
    LimparArea ws, HP_INI
    linha = HP_INI

    ' dados do veiculo
    Set wsV = Aba("DB_VEICULOS")
    For i = 2 To LINHAS_MAX
        If Trim$(CStr(wsV.Cells(i, 2).Value)) = "" Then Exit For
        If Norm(wsV.Cells(i, 2).Value) = pn Then achou = i: Exit For
    Next
    With ws.Range(ws.Cells(linha, 1), ws.Cells(linha, 8))
        .Interior.Color = RGB(31, 58, 95)
        .Font.Color = RGB(255, 255, 255)
        .Font.Bold = True
    End With
    ws.Cells(linha, 1).Value = "DADOS DO VEÍCULO"
    linha = linha + 1
    If achou > 0 Then
        j = 1
        Do While Trim$(CStr(wsV.Cells(1, j).Value)) <> "" And Left$(CStr(wsV.Cells(1, j).Value), 1) <> "_"
            ws.Cells(linha + ((j - 1) Mod 6), 1 + 3 * ((j - 1) \ 6)).Value = Rotulo(CStr(wsV.Cells(1, j).Value))
            ws.Cells(linha + ((j - 1) Mod 6), 1 + 3 * ((j - 1) \ 6)).Font.Bold = True
            ws.Cells(linha + ((j - 1) Mod 6), 2 + 3 * ((j - 1) \ 6)).Value = wsV.Cells(achou, j).Value
            If VarType(wsV.Cells(achou, j).Value) = vbDate Then ws.Cells(linha + ((j - 1) Mod 6), 2 + 3 * ((j - 1) \ 6)).NumberFormat = "dd/mm/yyyy"
            j = j + 1
            If j > 18 Then Exit Do
        Loop
        linha = linha + 7
    Else
        ws.Cells(linha, 1).Value = "Placa não encontrada no cadastro de veículos."
        linha = linha + 2
    End If

    tipos = Array("Quilometragem", "Abastecimentos", "Manutenções", "Revisões", "Pneus")
    For Each t In tipos
        OrigemPorTipo CStr(t), nomeAba, colData
        dados = Filtrar(nomeAba, colData, pn, Empty, Empty, "", qtd, cabec)
        linha = EscreverBloco(ws, linha, UCase$(CStr(t)), cabec, dados, qtd, total)
        Select Case CStr(t)
            Case "Abastecimentos": tComb = total
            Case "Manutenções": tManut = total
            Case "Revisões": tRev = total
        End Select
    Next

    NR("hp_resumo").Value = "Manutenção: " & Moeda(tManut) & "   |   Revisões: " & Moeda(tRev) & _
                            "   |   Combustível: " & Moeda(tComb) & "   |   Total: " & Moeda(tManut + tRev + tComb)
    ws.Columns("A:R").ColumnWidth = 16
    Application.ScreenUpdating = True
End Sub

' ---------------------------- EXPORTACAO / IMPRESSAO ----------------------------
Private Function UltimaLinha(ByVal ws As Worksheet, ByVal linhaIni As Long) As Long
    Dim r As Long, ultima As Long
    ultima = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
    For r = ultima To linhaIni Step -1
        If Application.WorksheetFunction.CountIf(ws.Rows(r), "?*") + Application.WorksheetFunction.Count(ws.Rows(r)) > 0 Then
            UltimaLinha = r
            Exit Function
        End If
    Next
    UltimaLinha = linhaIni
End Function

Private Function UltimaColuna(ByVal ws As Worksheet, ByVal linhaIni As Long, ByVal linhaFim As Long) As Long
    Dim c As Long, r As Long, mx As Long
    For r = linhaIni To linhaFim
        c = ws.Cells(r, ws.Columns.Count).End(xlToLeft).Column
        If c > mx Then mx = c
    Next
    UltimaColuna = mx
End Function

Private Function AreaResultado(ByVal nomeAba As String) As Range
    Dim ws As Worksheet, ini As Long, fim As Long, cf As Long
    Set ws = Aba(nomeAba)
    Select Case nomeAba
        Case "CONS_LANCAMENTOS": ini = RES_INI
        Case "HISTORICO_PLACA": ini = HP_INI
        Case "KM_DIARIO": ini = KD_INI
        Case Else: ini = NR("ini_" & LCase$(nomeAba)).Row
    End Select
    fim = UltimaLinha(ws, ini)
    cf = UltimaColuna(ws, ini, fim)
    If cf < 1 Then cf = 1
    Set AreaResultado = ws.Range(ws.Cells(ini, 1), ws.Cells(fim, cf))
End Function

Private Sub ExportarCSV(ByVal nomeAba As String)
    Dim r As Range, f As Variant, i As Long, j As Long, linhaTxt As String, txt As String, cel As String
    Set r = AreaResultado(nomeAba)
    If r.Rows.Count < 2 Then MsgBox "Não há resultados para exportar. Faça a pesquisa primeiro.", vbExclamation, titulo: Exit Sub
    f = Application.GetSaveAsFilename(InitialFileName:=nomeAba & "_" & Format$(Now, "yyyy-mm-dd_hhnn") & ".csv", _
                                      FileFilter:="Arquivo CSV (*.csv), *.csv")
    If VarType(f) = vbBoolean Then Exit Sub
    For i = 1 To r.Rows.Count
        linhaTxt = ""
        For j = 1 To r.Columns.Count
            cel = r.Cells(i, j).Text
            If InStr(cel, ";") > 0 Or InStr(cel, """") > 0 Or InStr(cel, vbLf) > 0 Then cel = """" & Replace(cel, """", """""") & """"
            linhaTxt = linhaTxt & IIf(j > 1, ";", "") & cel
        Next
        txt = txt & linhaTxt & vbCrLf
    Next
    GravarArquivoUTF8 CStr(f), txt, True
    MsgBox "Arquivo CSV salvo em:" & vbCrLf & f, vbInformation, titulo
End Sub

Private Sub ExportarExcel(ByVal nomeAba As String)
    Dim r As Range, wb As Workbook, f As Variant
    Set r = AreaResultado(nomeAba)
    If r.Rows.Count < 2 Then MsgBox "Não há resultados para exportar.", vbExclamation, titulo: Exit Sub
    f = Application.GetSaveAsFilename(InitialFileName:=nomeAba & "_" & Format$(Now, "yyyy-mm-dd_hhnn") & ".xlsx", _
                                      FileFilter:="Pasta de trabalho do Excel (*.xlsx), *.xlsx")
    If VarType(f) = vbBoolean Then Exit Sub
    Set wb = Workbooks.Add(xlWBATWorksheet)
    r.Copy
    wb.Worksheets(1).Range("A1").PasteSpecial xlPasteValuesAndNumberFormats
    wb.Worksheets(1).Range("A1").PasteSpecial xlPasteFormats
    Application.CutCopyMode = False
    wb.Worksheets(1).Columns.AutoFit
    Application.DisplayAlerts = False
    wb.SaveAs CStr(f), 51
    Application.DisplayAlerts = True
    wb.Close False
    MsgBox "Relatório salvo em:" & vbCrLf & f, vbInformation, titulo
End Sub

Private Sub Imprimir(ByVal nomeAba As String, Optional ByVal todaAba As Boolean = False)
    Dim ws As Worksheet, r As Range
    Set ws = Aba(nomeAba)
    With ws.PageSetup
        If todaAba Then
            .PrintArea = ""
        Else
            Set r = AreaResultado(nomeAba)
            .PrintArea = r.Address
        End If
        .Orientation = xlLandscape
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
        .CenterFooter = "Sistema de Gestão de Frota - &D &T - Página &P de &N"
    End With
    ws.PrintPreview
End Sub

Public Sub Lanc_ExportarCSV(): ExportarCSV "CONS_LANCAMENTOS": End Sub
Public Sub Lanc_ExportarExcel(): ExportarExcel "CONS_LANCAMENTOS": End Sub
Public Sub Lanc_Imprimir(): Imprimir "CONS_LANCAMENTOS": End Sub
Public Sub Hist_ExportarCSV(): ExportarCSV "HISTORICO_PLACA": End Sub
Public Sub Hist_ExportarExcel(): ExportarExcel "HISTORICO_PLACA": End Sub
Public Sub Hist_Imprimir(): Imprimir "HISTORICO_PLACA": End Sub
Public Sub Veic_ExportarExcel(): ExportarExcel "CONS_VEICULOS": End Sub
Public Sub Veic_ExportarCSV(): ExportarCSV "CONS_VEICULOS": End Sub
Public Sub Veic_Imprimir(): Imprimir "CONS_VEICULOS": End Sub
Public Sub Mot_ExportarExcel(): ExportarExcel "CONS_MOTORISTAS": End Sub
Public Sub Mot_ExportarCSV(): ExportarCSV "CONS_MOTORISTAS": End Sub
Public Sub Mot_Imprimir(): Imprimir "CONS_MOTORISTAS": End Sub
Public Sub Rel_Imprimir(): Imprimir "RELATORIOS", True: End Sub
Public Sub KmDia_ExportarCSV(): ExportarCSV "KM_DIARIO": End Sub
Public Sub KmDia_ExportarExcel(): ExportarExcel "KM_DIARIO": End Sub
Public Sub KmDia_Imprimir(): Imprimir "KM_DIARIO": End Sub
Public Sub Plano_ExportarCSV(): ExportarCSV "PLANO_MANUTENCAO": End Sub
Public Sub Plano_ExportarExcel(): ExportarExcel "PLANO_MANUTENCAO": End Sub
Public Sub Plano_Imprimir(): Imprimir "PLANO_MANUTENCAO": End Sub
