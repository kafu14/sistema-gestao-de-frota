Attribute VB_Name = "modPlano"
Option Explicit
' ============================================================
' modPlano - PLANO DE MANUTENCAO por grupo de veiculo
'
' Dados no JSON:
' - veiculos[].grupo      : CAMINHAO, ONIBUS, CAMINHONETE... ("SEM PLANO" ou vazio = fora do plano)
' - plano_manutencao      : itens de cada grupo (intervalo em km, horas ou meses, palavras-chave)
' - plano_execucoes       : trocas registradas sem valor (ponto de partida da contagem)
' Ultima troca de cada item = lancamento mais recente do veiculo (revisao,
' manutencao realizada ou troca registrada no plano) cuja descricao tem uma
' das palavras-chave do item (no inicio de uma palavra, sem acento).
' KM da troca = KM informado no lancamento; sem KM, a leitura de odometro
' mais proxima da data (ate KM_DIAS_PERTO dias). KM atual = ultima leitura
' coerente de modQuilometragem.
' ============================================================

Public Const PM_INI As Long = 14
Private Const PM_COLS As Long = 12
Private Const PC_INI As Long = 9            ' primeira linha de dados da tela CONFIGURAR PLANO
Private Const PC_MAX As Long = 400          ' ultima linha lida da tela CONFIGURAR PLANO
Private Const PC_LINHAS_LIVRES As Long = 40 ' linhas amarelas vazias abaixo dos itens
Private Const KM_DIAS_PERTO As Long = 45
Private Const MARGEM_AVISO As Double = 0.1  ' PROXIMO quando falta ate 10% do intervalo
Private Const DIAS_AVISO As Long = 15      ' itens por tempo (meses): PROXIMO quando faltam ate 15 dias
Public Const AV_LIN As Long = 30           ' primeira linha dos avisos no PAINEL_PRINCIPAL
Private Const AV_QTD As Long = 10          ' veiculos em cada quadro de avisos
Private Const DOC_LIN As Long = AV_LIN + AV_QTD + 5   ' quadro de documentos/CNH, abaixo dos outros tres
Private Const DIAS_AVISO_DOC As Long = 30  ' documentos e CNH: PROXIMO quando faltam ate 30 dias

Public Const MOSTRAR_TODOS As String = "Todos os itens"
Public Const MOSTRAR_ALERTA As String = "Só vencidos e próximos"
Public Const MOSTRAR_SEMREG As String = "Só sem registro ou a conferir"
Public Const ITEM_TODOS As String = "(TODOS OS ITENS DO GRUPO)"

' ---------------------------- TELA PLANO DE MANUTENCAO ----------------------------
Public Sub GerarPlano()
    Dim root As Object
    Set root = AbrirBanco()
    If root Is Nothing Then Exit Sub
    MontarPlano root
End Sub

' monta a tela a partir dos dados ja lidos do arquivo
Private Sub MontarPlano(ByVal root As Object)
    Dim ws As Worksheet, fGrupo As String, fPlaca As String, modo As String, linhas As Collection, ln As Variant
    Dim arr() As Variant, sit() As String, unid() As String, banda() As Boolean, n As Long, j As Long
    Dim semGrupo As String, s As String, mostra As Boolean, corBanda As Boolean, ultPlaca As String
    Dim nVeic As Long, nVenc As Long, nProx As Long, nOk As Long, nSem As Long, nConf As Long

    Set ws = Aba("PLANO_MANUTENCAO")
    fGrupo = UCase$(TextoTela("pm_grupo")): If fGrupo = "TODOS" Then fGrupo = ""
    fPlaca = TextoTela("pm_placa"): If UCase$(fPlaca) = "TODAS" Then fPlaca = ""
    modo = TextoTela("pm_mostrar"): If modo = "" Then modo = MOSTRAR_TODOS

    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    Application.StatusBar = "Calculando o plano de manutenção..."
    AtualizarListasPlano root
    LimparResultado ws
    Set linhas = CalcularPlano(root, fGrupo, fPlaca, semGrupo)

    ReDim arr(1 To linhas.Count + 1, 1 To PM_COLS): ReDim sit(1 To linhas.Count + 1)
    ReDim unid(1 To linhas.Count + 1): ReDim banda(1 To linhas.Count + 1)
    For Each ln In linhas
        s = ln(10)
        Select Case modo
            Case MOSTRAR_ALERTA: mostra = (s = "VENCIDO" Or s = "PRÓXIMO")
            Case MOSTRAR_SEMREG: mostra = (s = "SEM REGISTRO" Or s = "SEM KM DA TROCA" Or s = "SEM LEITURA" Or s = "CONFERIR KM")
            Case Else: mostra = True
        End Select
        If mostra Then
            n = n + 1
            For j = 1 To PM_COLS
                arr(n, j) = ln(j - 1)
            Next
            If ln(0) <> ultPlaca Then corBanda = Not corBanda: nVeic = nVeic + 1: ultPlaca = ln(0)
            sit(n) = s
            unid(n) = ln(12)
            banda(n) = corBanda
            Select Case s
                Case "VENCIDO": nVenc = nVenc + 1
                Case "PRÓXIMO": nProx = nProx + 1
                Case "EM DIA": nOk = nOk + 1
                Case "CONFERIR KM": nConf = nConf + 1
                Case Else: nSem = nSem + 1
            End Select
        End If
    Next

    EscreverPlano ws, arr, sit, unid, banda, n
    NR("pm_resumo").Cells(1, 1).Value = nVeic & " veículo(s)   |   " & nVenc & " vencido(s)   |   " & nProx & " próximo(s)   |   " & _
        nOk & " em dia   |   " & nSem & " sem registro" & IIf(nConf > 0, "   |   " & nConf & " a conferir (KM)", "") & _
        IIf(semGrupo <> "", "   |   Sem grupo (defina em CONFIGURAR PLANO): " & semGrupo, "")
    Application.StatusBar = False
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
End Sub

' situacao de cada item do plano de cada veiculo (sem escrever na planilha).
' Cada linha: Array(0 placa, 1 grupo, 2 item, 3 intervalo, 4 ultima troca, 5 KM na troca, 6 KM atual,
'   7 proxima (KM ou data), 8 faltam (KM, horas ou dias), 9 previsao, 10 situacao, 11 observacao,
'   12 unidade, 13 fracao do intervalo que falta - usada para ordenar a urgencia)
Private Function CalcularPlano(ByVal root As Object, ByVal fGrupo As String, ByVal fPlaca As String, _
                               ByRef semGrupo As String) As Collection
    Dim res As Collection, itens As Object, execs As Object, faixas As Object, v As Variant, it As Variant
    Dim a() As Variant, placa As String, pn As String, g As String, u As String
    Dim temKm As Boolean, kmAt As Double, dtAt As Date, media As Double, fx As Variant
    Dim ex As Variant, kmEx As Double, dtLeit As Date, obs As String, intervalo As Double
    Dim prox As Double, falta As Double, s As String, kmBase As Double, dtBase As Date, dtProx As Date

    Set res = New Collection
    CarregarPontos
    Set faixas = FaixasDePontos()
    Set execs = ExecucoesPorPlaca(root)
    Set itens = ItensDoPlano(root, True)
    For Each v In VeiculosOrdenados(root, itens)
        placa = TextoCampo(v, "placa"): pn = Norm(placa)
        g = UCase$(TextoCampo(v, "grupo"))
        If fPlaca <> "" And pn <> Norm(fPlaca) Then GoTo proximoVeiculo
        If fGrupo <> "" And g <> fGrupo Then GoTo proximoVeiculo
        If g = "" Then semGrupo = semGrupo & IIf(semGrupo = "", "", ", ") & placa: GoTo proximoVeiculo
        If Not itens.Exists(g) Then GoTo proximoVeiculo

        ' KM atual e media diaria do veiculo
        temKm = faixas.Exists(pn)
        media = 0
        If temKm Then
            fx = faixas(pn)
            kmAt = PtKm(fx(1)): dtAt = PtData(fx(1))
            media = MediaDiaria(fx(0), fx(1))
        End If
        For Each it In itens(g)
            ReDim a(0 To 13)
            intervalo = it(1): u = it(2)
            obs = "": s = ""
            a(0) = placa: a(1) = g: a(2) = it(0): a(3) = intervalo: a(12) = u
            ex = Empty
            If execs.Exists(pn) Then ex = UltimaExecucao(execs(pn), it(4), it(3))
            If IsEmpty(ex) Then
                s = "SEM REGISTRO"
                obs = "Nenhuma troca encontrada. Registre a última troca feita (campos acima) para começar a contar."
            ElseIf u = "meses" Then
                ' item controlado por tempo: vence intervalo meses depois da ultima troca
                a(4) = ex(0)
                obs = ex(3)
                If ex(1) > 0 Then a(5) = ex(1)
                dtProx = DateAdd("m", intervalo, ex(0))
                falta = dtProx - Date
                a(7) = dtProx
                a(8) = falta
                a(13) = falta / (dtProx - ex(0))
                If falta < 0 Then
                    s = "VENCIDO"
                ElseIf falta <= DIAS_AVISO Then
                    s = "PRÓXIMO"
                Else
                    s = "EM DIA"
                End If
            Else
                a(4) = ex(0)
                kmEx = ex(1)
                obs = ex(3)
                If kmEx <= 0 And temKm Then
                    If KmNaData(fx(0), fx(1), ex(0), kmEx, dtLeit) Then
                        obs = obs & " - " & UnidadeTexto(u) & " estimado pela leitura de " & Format$(dtLeit, "dd/mm/yyyy")
                    Else
                        kmEx = 0
                    End If
                End If
                If kmEx > 0 Then a(5) = kmEx
                If kmEx <= 0 Then
                    s = "SEM KM DA TROCA"
                    obs = obs & " - sem " & UnidadeTexto(u) & " informado e sem leitura perto dessa data. Registre a troca com o " & UnidadeTexto(u) & "."
                ElseIf Not temKm Then
                    s = "SEM LEITURA"
                ElseIf KmIncoerente(kmEx, ex(0), kmAt, dtAt, u) Then
                    s = "CONFERIR KM"
                    obs = obs & " - o " & UnidadeTexto(u) & " atual (" & Format$(kmAt, "#,##0") & " em " & Format$(dtAt, "dd/mm/yyyy") & _
                          ") não combina com o da troca. Confira as leituras em KM RODADO POR DIA."
                Else
                    ' leitura mais recente anterior a troca: conta a partir da propria troca
                    kmBase = kmAt: dtBase = dtAt
                    If ex(0) > dtAt And kmEx > kmAt Then kmBase = kmEx: dtBase = ex(0)
                    prox = kmEx + intervalo
                    falta = prox - kmBase
                    a(7) = prox
                    a(8) = falta
                    a(13) = falta / intervalo
                    If falta < 0 Then
                        s = "VENCIDO"
                    ElseIf falta <= intervalo * MARGEM_AVISO Then
                        s = "PRÓXIMO"
                    Else
                        s = "EM DIA"
                    End If
                    If falta > 0 And media > 0 Then
                        If falta / media < 3650 Then a(9) = Int(dtBase + falta / media)
                    End If
                End If
            End If
            If temKm Then
                a(6) = kmAt
                If Date - dtAt > 15 And u <> "meses" Then obs = obs & IIf(obs = "", "", " - ") & "última leitura em " & Format$(dtAt, "dd/mm/yyyy")
            ElseIf s <> "SEM REGISTRO" And u <> "meses" Then
                s = "SEM LEITURA"
                obs = obs & " - sem leitura de " & UnidadeTexto(u) & ": lance em INSERIR KM ATUAL."
            End If
            a(10) = s
            a(11) = obs
            res.Add a
        Next
proximoVeiculo:
    Next
    Set CalcularPlano = res
End Function

' KM atual impossivel diante do KM da troca (KM diminuiu ou andou demais por dia)
Private Function KmIncoerente(ByVal kmEx As Double, ByVal dtEx As Date, ByVal kmAt As Double, ByVal dtAt As Date, ByVal u As String) As Boolean
    Const TOLERANCIA As Double = 500
    Dim maxDia As Double, dias As Double
    If u = "horas" Then maxDia = 24 Else maxDia = 1500
    dias = Abs(dtAt - dtEx): If dias < 1 Then dias = 1
    If dtAt <= dtEx And kmAt > kmEx + TOLERANCIA Then KmIncoerente = True: Exit Function
    If dtAt >= dtEx And kmAt < kmEx - TOLERANCIA Then KmIncoerente = True: Exit Function
    If Abs(kmAt - kmEx) > maxDia * dias + TOLERANCIA Then KmIncoerente = True
End Function

Private Sub EscreverPlano(ByVal ws As Worksheet, ByRef arr() As Variant, ByRef sit() As String, ByRef unid() As String, _
                          ByRef banda() As Boolean, ByVal n As Long)
    Dim cab As Variant, j As Long, i As Long, r() As Variant, lin As Long, fmt As String
    cab = Array("Placa", "Grupo", "Item", "A cada", "Última troca", "KM / horas na troca", "KM / horas atual", _
                "Próxima troca", "Faltam", "Previsão", "Situação", "Origem / observação")
    For j = 0 To PM_COLS - 1
        ws.Cells(PM_INI, j + 1).Value = cab(j)
    Next
    With ws.Range(ws.Cells(PM_INI, 1), ws.Cells(PM_INI, PM_COLS))
        .Interior.Color = RGB(31, 58, 95)
        .Font.Color = RGB(255, 255, 255)
        .Font.Bold = True
        .WrapText = True
        .VerticalAlignment = xlVAlignCenter
    End With
    If n = 0 Then
        ws.Cells(PM_INI + 1, 1).Value = "Nenhum item para os filtros escolhidos."
        ws.Cells(PM_INI + 1, 1).Font.Italic = True
        Exit Sub
    End If
    ReDim r(1 To n, 1 To PM_COLS)
    For i = 1 To n
        For j = 1 To PM_COLS
            r(i, j) = arr(i, j)
        Next
    Next
    ws.Range(ws.Cells(PM_INI + 1, 1), ws.Cells(PM_INI + n, PM_COLS)).Value = r
    ws.Range(ws.Cells(PM_INI + 1, 5), ws.Cells(PM_INI + n, 5)).NumberFormat = "dd/mm/yyyy"
    ws.Range(ws.Cells(PM_INI + 1, 10), ws.Cells(PM_INI + n, 10)).NumberFormat = "dd/mm/yyyy"
    For i = 1 To n
        lin = PM_INI + i
        If unid(i) = "meses" Then
            ws.Cells(lin, 4).NumberFormat = "0"" meses"""
            ws.Range(ws.Cells(lin, 6), ws.Cells(lin, 7)).NumberFormat = "#,##0"" km"""
            ws.Cells(lin, 8).NumberFormat = "dd/mm/yyyy"
            ws.Cells(lin, 9).NumberFormat = "#,##0"" dias"""
        Else
            If unid(i) = "horas" Then fmt = "#,##0"" h""" Else fmt = "#,##0"" km"""
            ws.Range(ws.Cells(lin, 6), ws.Cells(lin, 9)).NumberFormat = fmt
            ws.Cells(lin, 4).NumberFormat = fmt
        End If
        If banda(i) Then ws.Range(ws.Cells(lin, 1), ws.Cells(lin, PM_COLS)).Interior.Color = RGB(242, 246, 250)
        With ws.Cells(lin, 11)
            .Font.Bold = True
            .HorizontalAlignment = xlHAlignCenter
            Select Case sit(i)
                Case "VENCIDO": .Interior.Color = RGB(192, 57, 43): .Font.Color = RGB(255, 255, 255)
                Case "PRÓXIMO": .Interior.Color = RGB(255, 192, 0): .Font.Color = RGB(0, 0, 0)
                Case "EM DIA": .Interior.Color = RGB(198, 239, 206): .Font.Color = RGB(0, 97, 0)
                Case "CONFERIR KM": .Interior.Color = RGB(244, 204, 204): .Font.Color = RGB(150, 30, 30)
                Case Else: .Interior.Color = RGB(217, 217, 217): .Font.Color = RGB(64, 64, 64)
            End Select
        End With
    Next
    With ws.Range(ws.Cells(PM_INI, 1), ws.Cells(PM_INI + n, PM_COLS))
        .Borders.Color = RGB(200, 200, 200)
        .VerticalAlignment = xlVAlignCenter
    End With
    ws.Range(ws.Cells(PM_INI + 1, 12), ws.Cells(PM_INI + n, 12)).Font.Size = 9
End Sub

Private Sub LimparResultado(ByVal ws As Worksheet)
    With ws.Range(ws.Cells(PM_INI, 1), ws.Cells(PM_INI + 3000, PM_COLS + 2))
        .Clear
        .Font.Name = "Arial"
        .Font.Size = 10
    End With
End Sub

Public Sub LimparFiltrosPlano()
    NR("pm_grupo").Cells(1, 1).Value = "Todos"
    NR("pm_placa").Cells(1, 1).Value = "Todas"
    NR("pm_mostrar").Cells(1, 1).Value = MOSTRAR_TODOS
    GerarPlano
End Sub

Private Function UnidadeValida(ByVal u As String) As String
    u = LCase$(Trim$(u))
    If u <> "horas" And u <> "meses" Then u = "km"
    UnidadeValida = u
End Function

Private Function UnidadeTexto(ByVal u As String) As String
    If u = "horas" Then UnidadeTexto = "horímetro" Else UnidadeTexto = "KM"
End Function

' ---------------------------- REGISTRAR TROCA (sem valor) ----------------------------
Public Sub RegistrarTrocaPlano()
    Dim erros As String, root As Object, col As Collection, rec As Object
    Dim placa As String, nomeItem As String, g As String, dt As Date, km As Double
    Dim nomes As Collection, it As Variant, itens As Object, obs As Variant, resumo As String

    ExigirTexto "pm_rg_placa", "Placa", erros
    ExigirTexto "pm_rg_item", "Item", erros
    ExigirData "pm_rg_data", "Data da troca", erros
    ExigirNumero "pm_rg_km", "KM / horas na troca", erros, True
    If erros = "" Then
        If NumeroTela("pm_rg_km") <= 0 Then erros = "- KM / horas na troca: informe um valor maior que zero." & vbCrLf
    End If
    If MostrarErros(erros) Then Exit Sub
    placa = TextoTela("pm_rg_placa")
    nomeItem = TextoTela("pm_rg_item")
    dt = CDate(CampoTela("pm_rg_data"))
    km = NumeroTela("pm_rg_km")

    Set root = AbrirBanco()
    If root Is Nothing Then Exit Sub
    If Not PlacaCadastrada(root, placa) Then
        MsgBox "A placa " & placa & " não está cadastrada.", vbExclamation, titulo
        Exit Sub
    End If
    g = GrupoDaPlaca(root, placa)
    Set nomes = New Collection
    obs = TextoOuNulo("pm_rg_obs")
    If nomeItem = ITEM_TODOS Then
        ' ponto de partida: um registro para cada item ativo do grupo
        Set itens = ItensDoPlano(root, True)
        If Not itens.Exists(g) Then
            MsgBox "A placa " & placa & " não tem plano (grupo " & IIf(g = "", "vazio", g) & "). Defina o grupo em CONFIGURAR PLANO.", vbExclamation, titulo
            Exit Sub
        End If
        For Each it In itens(g)
            nomes.Add it(0)
        Next
        If IsNull(obs) Then obs = "Ponto de partida do plano"
        resumo = "Todos os " & nomes.Count & " itens do grupo " & g
    Else
        If Not ItemNoGrupo(root, g, nomeItem) Then
            If MsgBox("O item """ & nomeItem & """ não faz parte do plano do grupo " & IIf(g = "", "(sem grupo)", g) & _
                      " da placa " & placa & "." & vbCrLf & vbCrLf & "Gravar mesmo assim?", vbYesNo + vbQuestion, titulo) <> vbYes Then Exit Sub
        End If
        nomes.Add nomeItem
        resumo = nomeItem
    End If
    If Not ConfirmarGravacao("Placa: " & placa & vbCrLf & "Item: " & resumo & vbCrLf & _
                             "Data: " & Format$(dt, "dd/mm/yyyy") & vbCrLf & "KM / horas: " & Format$(km, "#,##0")) Then Exit Sub

    Set col = Lista(root, "plano_execucoes")
    For Each it In nomes
        Set rec = NovoRegistro()
        rec("id") = ProximoId(col, "id")
        rec("data") = DataISO(dt)
        rec("veiculo") = placa
        rec("item") = it
        rec("km") = km
        rec("observacao") = obs
        rec("registrado_em") = AgoraISO()
        col.Add rec
    Next
    If SalvarBanco(root) Then
        LimparTela "pm_rg"
        MontarPlano root
        AtualizarAvisosPainel root
        MsgBox "Troca registrada: " & placa & " - " & resumo & ".", vbInformation, titulo
    End If
End Sub

Private Function GrupoDaPlaca(ByVal root As Object, ByVal placa As String) As String
    Dim it As Variant
    For Each it In Lista(root, "veiculos")
        If IsObject(it) Then
            If Norm(Campo(it, "placa")) = Norm(placa) Then GrupoDaPlaca = UCase$(TextoCampo(it, "grupo")): Exit Function
        End If
    Next
End Function

Private Function ItemNoGrupo(ByVal root As Object, ByVal g As String, ByVal nomeItem As String) As Boolean
    Dim it As Variant
    For Each it In Lista(root, "plano_manutencao")
        If IsObject(it) Then
            If UCase$(TextoCampo(it, "grupo")) = g And TextoBusca(TextoCampo(it, "item")) = TextoBusca(nomeItem) Then
                ItemNoGrupo = True: Exit Function
            End If
        End If
    Next
End Function

' ---------------------------- LEITURA DOS DADOS ----------------------------
' grupo -> Collection de Array(nome, intervalo, unidade, palavras(), nome sem acento)
Private Function ItensDoPlano(ByVal root As Object, ByVal soAtivos As Boolean) As Object
    Dim d As Object, it As Variant, g As String, kws() As String, t As String, i As Long, intervalo As Double, u As String
    Set d = CreateObject("Scripting.Dictionary")
    For Each it In Lista(root, "plano_manutencao")
        If IsObject(it) Then
            g = UCase$(TextoCampo(it, "grupo"))
            intervalo = NumeroDe(Campo(it, "intervalo"))
            If soAtivos Then
                If UCase$(Left$(TextoCampo(it, "ativo"), 1)) = "N" Then g = ""
            End If
            If g <> "" And intervalo > 0 And TextoCampo(it, "item") <> "" Then
                t = TextoCampo(it, "palavras_chave")
                If t = "" Then t = TextoCampo(it, "item")
                kws = Split(t, ";")
                For i = 0 To UBound(kws)
                    kws(i) = Trim$(TextoBusca(kws(i)))
                Next
                u = UnidadeValida(TextoCampo(it, "unidade"))
                If Not d.Exists(g) Then d.Add g, New Collection
                d(g).Add Array(TextoCampo(it, "item"), intervalo, u, kws, TextoBusca(TextoCampo(it, "item")))
            End If
        End If
    Next
    Set ItensDoPlano = d
End Function

' veiculos ordenados pela ordem dos grupos no plano e depois pela placa
Private Function VeiculosOrdenados(ByVal root As Object, ByVal itens As Object) As Collection
    Dim c As Collection, it As Variant, n As Long, ch() As String, rs() As Object, i As Long, j As Long
    Dim ordem As Object, k As Variant, g As String, tmpS As String, tmpO As Object
    Set ordem = CreateObject("Scripting.Dictionary")
    For Each k In itens.Keys
        ordem.Add k, ordem.Count + 1
    Next
    ReDim ch(1 To Lista(root, "veiculos").Count + 1): ReDim rs(1 To Lista(root, "veiculos").Count + 1)
    For Each it In Lista(root, "veiculos")
        If IsObject(it) Then
            If TextoCampo(it, "placa") <> "" Then
                n = n + 1
                g = UCase$(TextoCampo(it, "grupo"))
                If ordem.Exists(g) Then ch(n) = Format$(ordem(g), "000") Else ch(n) = "999"
                ch(n) = ch(n) & "|" & Norm(Campo(it, "placa"))
                Set rs(n) = it
            End If
        End If
    Next
    For i = 2 To n
        tmpS = ch(i): Set tmpO = rs(i)
        j = i - 1
        Do While j >= 1
            If ch(j) <= tmpS Then Exit Do
            ch(j + 1) = ch(j): Set rs(j + 1) = rs(j)
            j = j - 1
        Loop
        ch(j + 1) = tmpS: Set rs(j + 1) = tmpO
    Next
    Set c = New Collection
    For i = 1 To n
        c.Add rs(i)
    Next
    Set VeiculosOrdenados = c
End Function

' placa normalizada -> Collection de Array(data, km, texto sem acento, origem, item registrado)
Private Function ExecucoesPorPlaca(ByVal root As Object) As Object
    Dim d As Object, it As Variant, dt As Date, t As String, st As String
    Set d = CreateObject("Scripting.Dictionary")
    For Each it In Lista(root, "revisoes")
        If IsObject(it) Then
            If IsoParaData(TextoCampo(it, "data"), dt) Then
                AddExec d, Campo(it, "veiculo"), dt, NumeroDe(Campo(it, "km_atual")), _
                        TextoBusca(TextoCampo(it, "descricao")), "Revisão nº " & TextoCampo(it, "id"), ""
            End If
        End If
    Next
    For Each it In Lista(root, "manutencoes")
        If IsObject(it) Then
            st = UCase$(TextoCampo(it, "status"))
            If Left$(st, 6) = "REALIZ" Or (st = "" And UCase$(TextoCampo(it, "foi_realizado")) = "SIM") Then
                t = TextoCampo(it, "data_realizada")
                If t = "" Then t = TextoCampo(it, "data_agendada")
                If IsoParaData(t, dt) Then
                    AddExec d, Campo(it, "veiculo"), dt, NumeroDe(Campo(it, "km_atual")), _
                            TextoBusca(TextoCampo(it, "servico_executado") & " " & TextoCampo(it, "observacoes")), _
                            "Manutenção nº " & TextoCampo(it, "cod"), ""
                End If
            End If
        End If
    Next
    For Each it In Lista(root, "plano_execucoes")
        If IsObject(it) Then
            If IsoParaData(TextoCampo(it, "data"), dt) Then
                t = "Troca registrada no plano"
                If TextoCampo(it, "observacao") <> "" Then t = t & " (" & TextoCampo(it, "observacao") & ")"
                AddExec d, Campo(it, "veiculo"), dt, NumeroDe(Campo(it, "km")), "", t, TextoBusca(TextoCampo(it, "item"))
            End If
        End If
    Next
    Set ExecucoesPorPlaca = d
End Function

Private Sub AddExec(ByVal d As Object, ByVal placa As Variant, ByVal dt As Date, ByVal km As Double, _
                    ByVal txt As String, ByVal origem As String, ByVal itemReg As String)
    Dim pn As String
    pn = Norm(placa)
    If pn = "" Then Exit Sub
    If Not d.Exists(pn) Then d.Add pn, New Collection
    d(pn).Add Array(dt, km, txt, origem, itemReg)
End Sub

' lancamento mais recente que corresponde ao item (Empty se nenhum)
Private Function UltimaExecucao(ByVal c As Collection, ByVal itemNorm As String, ByVal kws As Variant) As Variant
    Dim e As Variant, ok As Boolean, i As Long, melhor As Variant
    melhor = Empty
    For Each e In c
        If e(4) <> "" Then
            ok = (e(4) = itemNorm)
        Else
            ok = False
            For i = 0 To UBound(kws)
                If TemPalavra(e(2), kws(i)) Then ok = True: Exit For
            Next
        End If
        If ok Then
            If IsEmpty(melhor) Then
                melhor = e
            ElseIf e(0) > melhor(0) Or (e(0) = melhor(0) And e(1) > melhor(1)) Then
                melhor = e
            End If
        End If
    Next
    UltimaExecucao = melhor
End Function

' ---------------------------- KM ----------------------------
' placa normalizada -> Array(primeiro ponto, ultimo ponto) em modQuilometragem
Private Function FaixasDePontos() As Object
    Dim d As Object, p As Long, ini As Long
    Set d = CreateObject("Scripting.Dictionary")
    p = 1
    Do While p <= PtN
        ini = p
        Do While p < PtN
            If PtPlaca(p + 1) <> PtPlaca(ini) Then Exit Do
            p = p + 1
        Loop
        If Not d.Exists(PtPlaca(ini)) Then d.Add PtPlaca(ini), Array(ini, p)
        p = p + 1
    Loop
    Set FaixasDePontos = d
End Function

' KM por dia nos ultimos 90 dias de leituras (0 se nao da para calcular)
Private Function MediaDiaria(ByVal ini As Long, ByVal fim As Long) As Double
    Dim j As Long, dias As Double
    j = fim
    Do While j > ini
        If PtData(j - 1) < PtData(fim) - 90 Then Exit Do
        j = j - 1
    Loop
    dias = PtData(fim) - PtData(j)
    If dias >= 7 And PtKm(fim) > PtKm(j) Then MediaDiaria = (PtKm(fim) - PtKm(j)) / dias
End Function

' leitura mais proxima da data (ate KM_DIAS_PERTO dias antes ou depois)
Private Function KmNaData(ByVal ini As Long, ByVal fim As Long, ByVal dt As Date, ByRef km As Double, ByRef dtLeit As Date) As Boolean
    Dim p As Long, melhor As Long, dist As Double, dMelhor As Double
    dMelhor = KM_DIAS_PERTO + 1
    For p = ini To fim
        dist = Abs(PtData(p) - dt)
        If dist < dMelhor Then dMelhor = dist: melhor = p
    Next
    If melhor = 0 Then Exit Function
    km = PtKm(melhor)
    dtLeit = PtData(melhor)
    KmNaData = True
End Function

' ---------------------------- TEXTO ----------------------------
' maiusculas, sem acento, so letras/numeros separados por um espaco, com espaco nas pontas.
' Letra estragada no arquivo (caractere de substituicao) vira "?" e aceita qualquer letra na busca.
Public Function TextoBusca(ByVal t As String) As String
    Dim i As Long, c As String, r As String, p As Long
    Const DE As String = "ÁÀÂÃÄÉÈÊËÍÌÎÏÓÒÔÕÖÚÙÛÜÇÑ"
    Const PARA As String = "AAAAAEEEEIIIIOOOOOUUUUCN"
    t = UCase$(t)
    For i = 1 To Len(t)
        c = Mid$(t, i, 1)
        p = InStr(1, DE, c, vbBinaryCompare)
        If p > 0 Then c = Mid$(PARA, p, 1)
        If c = ChrW$(&HFFFD) Then c = "?"
        If Not ((c >= "A" And c <= "Z") Or (c >= "0" And c <= "9") Or c = "?") Then c = " "
        r = r & c
    Next
    TextoBusca = " " & Application.WorksheetFunction.Trim(r) & " "
End Function

' a palavra-chave aparece no inicio de alguma palavra do texto?
Private Function TemPalavra(ByVal txt As String, ByVal kw As String) As Boolean
    Dim pos As Long, i As Long, ok As Boolean, c As String
    If Len(kw) = 0 Then Exit Function
    If InStr(1, txt, " " & kw, vbBinaryCompare) > 0 Then TemPalavra = True: Exit Function
    If InStr(1, txt, "?", vbBinaryCompare) = 0 Then Exit Function
    For pos = 1 To Len(txt) - Len(kw)
        If Mid$(txt, pos, 1) = " " Then
            ok = True
            For i = 1 To Len(kw)
                c = Mid$(txt, pos + i, 1)
                If c <> Mid$(kw, i, 1) And c <> "?" Then ok = False: Exit For
            Next
            If ok Then TemPalavra = True: Exit Function
        End If
    Next
End Function

Private Function NumeroDe(ByVal v As Variant) As Double
    If IsNull(v) Or IsEmpty(v) Then Exit Function
    If VarType(v) = vbString Then
        If Not IsNumeric(v) Then Exit Function
    End If
    If IsNumeric(v) Then NumeroDe = CDbl(v)
End Function

' ---------------------------- LISTAS DAS CAIXAS DE SELECAO ----------------------------
' LISTAS!W grupos do plano, X itens, Y filtro de grupo (com "Todos")
Public Sub AtualizarListasPlano(ByVal root As Object)
    Dim wsL As Worksheet, grupos As Object, nomes As Object, it As Variant, g As String, t As String, k As Variant, i As Long
    Set grupos = CreateObject("Scripting.Dictionary")
    Set nomes = CreateObject("Scripting.Dictionary")
    For Each it In Lista(root, "plano_manutencao")
        If IsObject(it) Then
            g = UCase$(TextoCampo(it, "grupo"))
            If g <> "" And Not grupos.Exists(g) Then grupos.Add g, True
            t = TextoCampo(it, "item")
            If t <> "" And Not nomes.Exists(UCase$(t)) Then nomes.Add UCase$(t), t
        End If
    Next
    If Not grupos.Exists("SEM PLANO") Then grupos.Add "SEM PLANO", True
    Set wsL = Aba("LISTAS")
    wsL.Range("W:Y").ClearContents
    i = 0
    wsL.Cells(1, 25).Value = "Todos"
    For Each k In grupos.Keys
        i = i + 1
        wsL.Cells(i, 23).Value = k
        wsL.Cells(i + 1, 25).Value = k
    Next
    ' primeira opcao: todos os itens do grupo; depois os itens em ordem alfabetica
    wsL.Cells(1, 24).Value = ITEM_TODOS
    i = 1
    For Each k In nomes.Keys
        i = i + 1
        wsL.Cells(i, 24).Value = nomes(k)
    Next
    If i > 2 Then wsL.Range(wsL.Cells(2, 24), wsL.Cells(i, 24)).Sort Key1:=wsL.Cells(2, 24), Order1:=xlAscending, Header:=xlNo, MatchCase:=False
End Sub

' ---------------------------- TELA CONFIGURAR PLANO ----------------------------
Public Sub CarregarPlanoConfig()
    Dim ws As Worksheet, root As Object, v As Variant, it As Variant, n As Long, arrV() As Variant, arrI() As Variant, m As Long, ult As Long

    Set root = AbrirBanco()
    If root Is Nothing Then Exit Sub
    Set ws = Aba("PLANO_CONFIG")
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    AtualizarListasPlano root
    With ws.Range(ws.Cells(PC_INI, 1), ws.Cells(PC_MAX, 10))
        .ClearContents
        .Interior.Pattern = xlNone
        .Borders.LineStyle = xlNone
    End With

    ' veiculos
    ReDim arrV(1 To Lista(root, "veiculos").Count + 1, 1 To 3)
    For Each v In VeiculosOrdenados(root, ItensDoPlano(root, False))
        n = n + 1
        arrV(n, 1) = TextoCampo(v, "placa")
        arrV(n, 2) = TextoCampo(v, "tipo_de_veiculo") & IIf(TextoCampo(v, "modelo") <> "", " - " & TextoCampo(v, "modelo"), "")
        arrV(n, 3) = UCase$(TextoCampo(v, "grupo"))
    Next
    If n > 0 Then
        ws.Range(ws.Cells(PC_INI, 1), ws.Cells(PC_INI + n - 1, 3)).Value = arrV
        ws.Range(ws.Cells(PC_INI, 1), ws.Cells(PC_INI + n - 1, 3)).Borders.Color = RGB(200, 200, 200)
        With ws.Range(ws.Cells(PC_INI, 3), ws.Cells(PC_INI + n - 1, 3))
            .Interior.Color = RGB(255, 248, 220)
        End With
    End If

    ' itens do plano
    ReDim arrI(1 To Lista(root, "plano_manutencao").Count + 1, 1 To 6)
    For Each it In Lista(root, "plano_manutencao")
        If IsObject(it) Then
            m = m + 1
            arrI(m, 1) = UCase$(TextoCampo(it, "grupo"))
            arrI(m, 2) = TextoCampo(it, "item")
            arrI(m, 3) = NumeroDe(Campo(it, "intervalo"))
            arrI(m, 4) = UnidadeValida(TextoCampo(it, "unidade"))
            arrI(m, 5) = TextoCampo(it, "palavras_chave")
            arrI(m, 6) = IIf(UCase$(Left$(TextoCampo(it, "ativo"), 1)) = "N", "NÃO", "SIM")
        End If
    Next
    If m > 0 Then ws.Range(ws.Cells(PC_INI, 5), ws.Cells(PC_INI + m - 1, 10)).Value = arrI
    ult = PC_INI + m - 1 + PC_LINHAS_LIVRES
    If ult > PC_MAX Then ult = PC_MAX
    With ws.Range(ws.Cells(PC_INI, 5), ws.Cells(ult, 10))
        .Interior.Color = RGB(255, 248, 220)
        .Borders.Color = RGB(200, 200, 200)
    End With
    ws.Range(ws.Cells(PC_INI, 7), ws.Cells(ult, 7)).NumberFormat = "#,##0"
    ws.Range(ws.Cells(PC_INI, 9), ws.Cells(ult, 9)).Font.Size = 8
    NR("pc_info").Cells(1, 1).Value = n & " veículo(s) e " & m & " item(ns) no plano. Altere os campos amarelos e clique em SALVAR PLANO."
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
End Sub

Public Sub SalvarPlanoConfig()
    Dim ws As Worksheet, root As Object, r As Long, erros As String, placa As String, g As String
    Dim grupos As Object, novos As Collection, rec As Object, v As Variant, nomeItem As String, iv As Variant
    Dim u As String, at As String, nMud As Long, nItens As Long, semItens As String, k As Variant, gruposItens As Object

    Set ws = Aba("PLANO_CONFIG")
    Set grupos = CreateObject("Scripting.Dictionary")
    Set gruposItens = CreateObject("Scripting.Dictionary")
    Set novos = New Collection

    ' grupo de cada veiculo
    For r = PC_INI To PC_MAX
        placa = Trim$(CStr(ws.Cells(r, 1).Value))
        If placa = "" Then Exit For
        g = UCase$(Trim$(CStr(ws.Cells(r, 3).Value)))
        If Not grupos.Exists(Norm(placa)) Then grupos.Add Norm(placa), g
    Next
    ' itens
    For r = PC_INI To PC_MAX
        g = UCase$(Trim$(CStr(ws.Cells(r, 5).Value)))
        nomeItem = Trim$(CStr(ws.Cells(r, 6).Value))
        iv = ws.Cells(r, 7).Value
        If g <> "" Or nomeItem <> "" Or Trim$(CStr(iv)) <> "" Then
            If g = "" Then erros = erros & "- Linha " & r & ": falta o grupo." & vbCrLf
            If nomeItem = "" Then erros = erros & "- Linha " & r & ": falta o item." & vbCrLf
            If IsError(iv) Then
                erros = erros & "- Linha " & r & ": intervalo inválido." & vbCrLf
            ElseIf Not IsNumeric(iv) Or Trim$(CStr(iv)) = "" Then
                erros = erros & "- Linha " & r & ": informe de quantos em quantos km (ou horas) é feito." & vbCrLf
            ElseIf CDbl(iv) <= 0 Then
                erros = erros & "- Linha " & r & ": o intervalo deve ser maior que zero." & vbCrLf
            End If
            u = UnidadeValida(CStr(ws.Cells(r, 8).Value))
            at = UCase$(Left$(Trim$(CStr(ws.Cells(r, 10).Value)), 1))
            Set rec = NovoRegistro()
            rec("id") = novos.Count + 1
            rec("grupo") = g
            rec("item") = nomeItem
            If IsNumeric(iv) And Not IsError(iv) Then rec("intervalo") = CDbl(iv) Else rec("intervalo") = Null
            rec("unidade") = u
            rec("palavras_chave") = Trim$(CStr(ws.Cells(r, 9).Value))
            rec("ativo") = IIf(at = "N", "NÃO", "SIM")
            novos.Add rec
            If Not gruposItens.Exists(g) Then gruposItens.Add g, True
        End If
    Next
    If MostrarErros(erros) Then Exit Sub
    For Each k In grupos.Keys
        If grupos(k) <> "" And grupos(k) <> "SEM PLANO" And Not gruposItens.Exists(grupos(k)) Then
            If InStr(1, semItens, "[" & grupos(k) & "]") = 0 Then semItens = semItens & "[" & grupos(k) & "]"
        End If
    Next
    If semItens <> "" Then
        If MsgBox("Estes grupos estão em algum veículo, mas não têm itens no plano: " & Replace(Replace(semItens, "][", ", "), "[", "") & _
                  "." & vbCrLf & "Esses veículos não vão aparecer no plano." & vbCrLf & vbCrLf & "Salvar mesmo assim?", _
                  vbYesNo + vbQuestion, titulo) <> vbYes Then Exit Sub
    Else
        If MsgBox("Salvar o plano (" & novos.Count & " itens) e o grupo dos veículos?", vbYesNo + vbQuestion, titulo) <> vbYes Then Exit Sub
    End If

    Set root = AbrirBanco()
    If root Is Nothing Then Exit Sub
    For Each v In Lista(root, "veiculos")
        If IsObject(v) Then
            If grupos.Exists(Norm(Campo(v, "placa"))) Then
                g = grupos(Norm(Campo(v, "placa")))
                If UCase$(TextoCampo(v, "grupo")) <> g Or Not v.Exists("grupo") Then
                    v("grupo") = g
                    nMud = nMud + 1
                End If
            End If
        End If
    Next
    nItens = novos.Count
    If root.Exists("plano_manutencao") Then
        Set root("plano_manutencao") = novos
    Else
        root.Add "plano_manutencao", novos
    End If
    If SalvarBanco(root) Then
        AtualizarAvisosPainel root
        CarregarPlanoConfig
        MsgBox "Plano salvo: " & nItens & " item(ns). Grupo alterado em " & nMud & " veículo(s).", vbInformation, titulo
    End If
End Sub

' ---------------------------- AVISOS NO PAINEL PRINCIPAL ----------------------------
' Quadros abaixo dos botoes do painel, refeitos a cada carga dos dados (CarregarBanco):
' revisoes mais proximas (item mais urgente de cada veiculo, fora o alinhamento),
' pneus mais perto da troca, alinhamento/balanceamento e, embaixo, vencimento de
' documentos dos veiculos e CNH dos motoristas. Mostra os AV_QTD mais urgentes.
Public Sub AtualizarAvisosPainel(ByVal root As Object)
    Dim ws As Worksheet, linhas As Collection, ln As Variant, semGrupo As String, alinh As Boolean
    Dim rev As Object, ali As Object, nSemRev As Long, nSemAli As Long, pne As Object, nConfPn As Long
    Dim doc As Object, nSemDoc As Long, calc As XlCalculation

    calc = Application.Calculation
    Application.Calculation = xlCalculationManual
    Set ws = Aba("PAINEL_PRINCIPAL")
    Set linhas = CalcularPlano(root, "", "", semGrupo)
    Set rev = CreateObject("Scripting.Dictionary")
    Set ali = CreateObject("Scripting.Dictionary")
    For Each ln In linhas
        alinh = (ln(12) = "meses" Or InStr(1, TextoBusca(ln(2)), " ALINHAMENTO", vbBinaryCompare) > 0)
        If ln(10) = "VENCIDO" Or ln(10) = "PRÓXIMO" Or ln(10) = "EM DIA" Then
            If alinh Then GuardarMaisUrgente ali, ln Else GuardarMaisUrgente rev, ln
        ElseIf ln(10) = "SEM REGISTRO" Then
            If alinh Then nSemAli = nSemAli + 1 Else nSemRev = nSemRev + 1
        End If
    Next
    Set pne = PneusMaisUrgentes(root, nConfPn)
    Set doc = DocumentosMaisUrgentes(root, nSemDoc)

    With ws.Range(ws.Cells(AV_LIN, 2), ws.Cells(DOC_LIN + AV_QTD + 3, 15))
        .UnMerge
        .Clear
        .Font.Name = "Arial"
        .Font.Size = 9
    End With
    EscreverQuadro ws, 2, "REVISÕES MAIS PRÓXIMAS", Array("Placa", "Item", "Faltam"), OrdenarUrgencia(rev), _
        "Item mais urgente de cada veículo. Lista completa no botão 19." & IIf(nSemRev > 0, " " & nSemRev & " item(ns) sem registro.", "")
    EscreverQuadro ws, 7, "PNEUS PERTO DA TROCA", Array("Placa", "Pneu", "Faltam"), OrdenarUrgencia(pne), _
        "Pneus em uso lançados em INSERIR PNEUS (troca no KM previsto)." & IIf(nConfPn > 0, " " & nConfPn & " com KM a conferir.", "")
    EscreverQuadro ws, 12, "ALINHAMENTO E BALANCEAMENTO", Array("Placa", "Último / vence em", "Faltam"), OrdenarUrgencia(ali), _
        "A cada 2 meses (ajuste em CONFIGURAR PLANO)." & IIf(nSemAli > 0, " " & nSemAli & " veículo(s) sem registro.", "")
    EscreverQuadro ws, 2, "DOCUMENTOS E CNH", Array("Placa / motorista", "Documento", "Faltam"), OrdenarUrgencia(doc), _
        "Licenciamento dos veículos e CNH / toxicológico dos motoristas (avisa " & DIAS_AVISO_DOC & " dias antes)." & _
        IIf(nSemDoc > 0, " " & nSemDoc & " veículo(s) sem data de vencimento.", ""), DOC_LIN, "Nenhum vencimento cadastrado."
    Application.Calculation = calc
End Sub

' vencimento da documentacao dos veiculos e da CNH / exame toxicologico dos motoristas;
' cada vencimento e uma linha no formato das linhas do plano (unidade "dias")
Private Function DocumentosMaisUrgentes(ByVal root As Object, ByRef nSemData As Long) As Object
    Dim d As Object, it As Variant, dt As Date, desc As String
    Set d = CreateObject("Scripting.Dictionary")
    For Each it In Lista(root, "veiculos")
        If IsObject(it) Then
            If UCase$(TextoCampo(it, "status_cadastro")) <> "INATIVO" Then
                If IsoParaData(TextoCampo(it, "vencimento_de_documentacao"), dt) Then
                    desc = "Licenciamento"
                    If TextoCampo(it, "licenciamento_exercicio") <> "" Then desc = desc & " (últ. " & TextoCampo(it, "licenciamento_exercicio") & ")"
                    GuardarVencimento d, TextoCampo(it, "placa"), desc, dt
                ElseIf UCase$(TextoCampo(it, "grupo")) <> "SEM PLANO" And UCase$(TextoCampo(it, "grupo")) <> "MAQUINA" Then
                    nSemData = nSemData + 1
                End If
            End If
        End If
    Next
    For Each it In Lista(root, "motoristas")
        If IsObject(it) Then
            If IsoParaData(TextoCampo(it, "vencimento_cnh"), dt) Then GuardarVencimento d, TextoCampo(it, "nome"), "CNH", dt
            If IsoParaData(TextoCampo(it, "vencimento_toxicologico"), dt) Then GuardarVencimento d, TextoCampo(it, "nome"), "Exame toxicológico", dt
        End If
    Next
    Set DocumentosMaisUrgentes = d
End Function

Private Sub GuardarVencimento(ByVal d As Object, ByVal quem As String, ByVal desc As String, ByVal dt As Date)
    Dim a() As Variant, falta As Long
    falta = CLng(dt - Date)
    ReDim a(0 To 13)
    a(0) = quem: a(2) = desc: a(7) = dt: a(8) = falta: a(12) = "dias": a(13) = falta
    If falta < 0 Then
        a(10) = "VENCIDO"
    ElseIf falta <= DIAS_AVISO_DOC Then
        a(10) = "PRÓXIMO"
    Else
        a(10) = "EM DIA"
    End If
    d.Add quem & "|" & desc & "|" & d.Count, a
End Sub

' guarda, por placa, a linha com a menor fracao do intervalo que ainda falta
Private Sub GuardarMaisUrgente(ByVal d As Object, ByVal ln As Variant)
    Dim pn As String
    pn = Norm(ln(0))
    If d.Exists(pn) Then
        If ln(13) >= d(pn)(13) Then Exit Sub
        d.Remove pn
    End If
    d.Add pn, ln
End Sub

' linhas do dicionario em ordem de urgencia (menor fracao primeiro)
Private Function OrdenarUrgencia(ByVal d As Object) As Collection
    Dim c As Collection, k As Variant, arr() As Variant, n As Long, i As Long, j As Long, t As Variant
    Set c = New Collection
    If d.Count = 0 Then Set OrdenarUrgencia = c: Exit Function
    ReDim arr(1 To d.Count)
    For Each k In d.Keys
        n = n + 1
        arr(n) = d(k)
    Next
    For i = 2 To n
        t = arr(i)
        j = i - 1
        Do While j >= 1
            If arr(j)(13) <= t(13) Then Exit Do
            arr(j + 1) = arr(j)
            j = j - 1
        Loop
        arr(j + 1) = t
    Next
    For i = 1 To n
        c.Add arr(i)
    Next
    Set OrdenarUrgencia = c
End Function

' quadro de 4 colunas: placa | descricao (2 colunas) | faltam (colorido pela situacao)
Private Sub EscreverQuadro(ByVal ws As Worksheet, ByVal col As Long, ByVal titulo As String, ByVal cab As Variant, _
                           ByVal linhas As Collection, ByVal rodape As String, _
                           Optional ByVal lin0 As Long = AV_LIN, _
                           Optional ByVal vazio As String = "Nenhum veículo com troca registrada.")
    Dim r As Long, ln As Variant, n As Long, desc As String, falta As String
    With ws.Range(ws.Cells(lin0, col), ws.Cells(lin0, col + 3))
        .Merge
        .Value = titulo
        .Font.Bold = True: .Font.Size = 10
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(31, 58, 95)
        .HorizontalAlignment = xlHAlignCenter
    End With
    ws.Cells(lin0 + 1, col).Value = cab(0)
    ws.Range(ws.Cells(lin0 + 1, col + 1), ws.Cells(lin0 + 1, col + 2)).Merge
    ws.Cells(lin0 + 1, col + 1).Value = cab(1)
    ws.Cells(lin0 + 1, col + 3).Value = cab(2)
    With ws.Range(ws.Cells(lin0 + 1, col), ws.Cells(lin0 + 1, col + 3))
        .Font.Bold = True
        .Interior.Color = RGB(221, 230, 241)
    End With
    r = lin0 + 1
    For Each ln In linhas
        n = n + 1
        If n > AV_QTD Then Exit For
        r = r + 1
        If ln(12) = "dias" Then
            desc = ln(2) & "  " & Format$(ln(7), "dd/mm/yy")
            If ln(8) < 0 Then falta = "venceu há " & Format$(-ln(8), "#,##0") & " d" Else falta = Format$(ln(8), "#,##0") & " dias"
        ElseIf ln(12) = "meses" Then
            desc = Format$(ln(4), "dd/mm/yy") & "  /  " & Format$(ln(7), "dd/mm/yy")
            If ln(8) < 0 Then falta = "venceu há " & Format$(-ln(8), "#,##0") & " d" Else falta = Format$(ln(8), "#,##0") & " dias"
        Else
            desc = ln(2)
            If ln(8) < 0 Then
                falta = "passou " & Format$(-ln(8), "#,##0") & IIf(ln(12) = "horas", " h", " km")
            Else
                falta = Format$(ln(8), "#,##0") & IIf(ln(12) = "horas", " h", " km")
            End If
        End If
        ws.Cells(r, col).Value = ln(0)
        ws.Cells(r, col).ShrinkToFit = True
        ws.Range(ws.Cells(r, col + 1), ws.Cells(r, col + 2)).Merge
        ws.Cells(r, col + 1).Value = desc
        ws.Cells(r, col + 1).ShrinkToFit = True
        With ws.Cells(r, col + 3)
            .Value = falta
            .HorizontalAlignment = xlHAlignCenter
            .Font.Bold = True
            Select Case ln(10)
                Case "VENCIDO": .Interior.Color = RGB(192, 57, 43): .Font.Color = RGB(255, 255, 255)
                Case "PRÓXIMO": .Interior.Color = RGB(255, 192, 0)
                Case Else: .Interior.Color = RGB(198, 239, 206): .Font.Color = RGB(0, 97, 0)
            End Select
        End With
    Next
    If n = 0 Then
        r = r + 1
        ws.Range(ws.Cells(r, col), ws.Cells(r, col + 3)).Merge
        ws.Cells(r, col).Value = vazio
        ws.Cells(r, col).Font.Italic = True
    End If
    ws.Range(ws.Cells(lin0 + 1, col), ws.Cells(r, col + 3)).Borders.Color = RGB(200, 200, 200)
    With ws.Range(ws.Cells(lin0 + AV_QTD + 2, col), ws.Cells(lin0 + AV_QTD + 3, col + 3))
        .Merge
        .Value = rodape
        .WrapText = True
        .VerticalAlignment = xlVAlignTop
        .Font.Italic = True: .Font.Size = 8
        .Font.Color = RGB(102, 102, 102)
    End With
End Sub

' pneus em uso (lancamento "Alocar" sem data de termino e sem retirada depois);
' troca quando o veiculo atingir o KM previsto no lancamento. Um pneu por placa: o mais urgente.
Private Function PneusMaisUrgentes(ByVal root As Object, ByRef nConferir As Long) As Object
    Dim d As Object, ativos As Object, faixas As Object, it As Variant, k As Variant, ch As String
    Dim pn As String, alvo As Double, previsto As Double, kmIni As Double, kmAt As Double, falta As Double
    Dim a() As Variant, s As String, desc As String, itens As Object, g As String, u As String

    Set ativos = CreateObject("Scripting.Dictionary")
    For Each it In Lista(root, "controle_pneus")
        If IsObject(it) Then
            ch = Norm(Campo(it, "veiculo")) & "|" & UCase$(TextoCampo(it, "pneu"))
            If Left$(UCase$(TextoCampo(it, "acao_executada")), 6) = "ALOCAR" And TextoCampo(it, "data_termino_da_acao") = "" Then
                ativos.Add ch & "|" & ativos.Count, it
            Else
                ' retirada / troca: o pneu sai do veiculo
                For Each k In ativos.Keys
                    If Left$(k, Len(ch) + 1) = ch & "|" Then ativos.Remove k
                Next
            End If
        End If
    Next

    Set d = CreateObject("Scripting.Dictionary")
    CarregarPontos
    Set faixas = FaixasDePontos()
    Set itens = ItensDoPlano(root, True)
    For Each k In ativos.Keys
        Set it = ativos(k)
        pn = Norm(Campo(it, "veiculo"))
        kmIni = NumeroDe(Campo(it, "km_inicial_veiculo"))
        previsto = NumeroDe(Campo(it, "pneu_ira_rodar_qts_km"))
        alvo = NumeroDe(Campo(it, "trocar_o_pneu_quando_o_veiculo_atingir"))
        If alvo <= 0 And kmIni > 0 And previsto > 0 Then alvo = kmIni + previsto
        If previsto <= 0 And alvo > kmIni Then previsto = alvo - kmIni
        If faixas.Exists(pn) And alvo > 0 And previsto > 0 Then
            kmAt = PtKm(faixas(pn)(1))
            If kmAt < kmIni - 500 Then
                nConferir = nConferir + 1
            Else
                falta = alvo - kmAt
                If falta < 0 Then
                    s = "VENCIDO"
                ElseIf falta <= previsto * MARGEM_AVISO Then
                    s = "PRÓXIMO"
                Else
                    s = "EM DIA"
                End If
                desc = TextoCampo(it, "observacoes")
                If desc = "" Then desc = TextoCampo(it, "pneu")
                ReDim a(0 To 13)
                a(0) = TextoCampo(it, "veiculo"): a(2) = desc: a(7) = alvo: a(8) = falta
                ' maquinas: o "KM" do pneu e o horimetro
                u = "km": g = GrupoDaPlaca(root, TextoCampo(it, "veiculo"))
                If itens.Exists(g) Then u = itens(g)(1)(2)
                If u = "meses" Then u = "km"
                a(10) = s: a(12) = u: a(13) = falta / previsto
                GuardarMaisUrgente d, a
            End If
        End If
    Next
    Set PneusMaisUrgentes = d
End Function
