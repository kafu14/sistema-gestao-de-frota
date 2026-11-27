Attribute VB_Name = "modLancamentos"
Option Explicit
' ============================================================
' modLancamentos - KM atual, abastecimento, manutencao, pneus e revisao
' Cada gravacao: valida a tela -> le o JSON do disco -> acrescenta o
' registro -> grava com seguranca -> recarrega as abas -> limpa a tela.
' Registros antigos nunca sao alterados ou apagados.
' ============================================================

' ---------- utilitario: leituras de KM validas de uma placa ----------
Private Sub LeiturasVizinhas(ByVal root As Object, ByVal placa As String, ByVal dt As Date, _
                             ByRef temAnt As Boolean, ByRef kmAnt As Double, ByRef dtAnt As Date, _
                             ByRef temPos As Boolean, ByRef kmPos As Double, ByRef dtPos As Date, _
                             ByRef mesmoDia As String, ByRef mesmoKm As String, ByVal km As Double, _
                             ByVal incluirAbast As Boolean)
    Dim it As Variant, d As Date, k As Double
    For Each it In Lista(root, "km_atual")
        If IsObject(it) Then
            If Norm(Campo(it, "veiculo")) = Norm(placa) And IsNumeric(Campo(it, "km")) Then
                If Left$(UCase$(TextoCampo(it, "status_leitura")), 12) <> "INCONSISTENT" Then
                    If IsoParaData(TextoCampo(it, "data"), d) Then
                        k = CDbl(Campo(it, "km"))
                        AvaliarLeitura d, k, "", dt, km, temAnt, kmAnt, dtAnt, temPos, kmPos, dtPos, mesmoDia, mesmoKm
                    End If
                End If
            End If
        End If
    Next
    ' o KM informado nos abastecimentos tambem conta como leitura (so no lancamento de abastecimento)
    If Not incluirAbast Then Exit Sub
    For Each it In Lista(root, "abastecimentos")
        If IsObject(it) Then
            If Norm(Campo(it, "veiculo")) = Norm(placa) And IsNumeric(Campo(it, "km_atual")) Then
                If IsoParaData(TextoCampo(it, "data"), d) Then
                    k = CDbl(Campo(it, "km_atual"))
                    If k > 0 Then AvaliarLeitura d, k, "  (abastecimento)", dt, km, temAnt, kmAnt, dtAnt, temPos, kmPos, dtPos, mesmoDia, mesmoKm
                End If
            End If
        End If
    Next
End Sub

Private Sub AvaliarLeitura(ByVal d As Date, ByVal k As Double, ByVal origem As String, ByVal dt As Date, ByVal km As Double, _
                           ByRef temAnt As Boolean, ByRef kmAnt As Double, ByRef dtAnt As Date, _
                           ByRef temPos As Boolean, ByRef kmPos As Double, ByRef dtPos As Date, _
                           ByRef mesmoDia As String, ByRef mesmoKm As String)
    If d <= dt Then
        If (Not temAnt) Or d > dtAnt Or (d = dtAnt And k > kmAnt) Then
            temAnt = True: kmAnt = k: dtAnt = d
        End If
    Else
        If (Not temPos) Or k < kmPos Then
            temPos = True: kmPos = k: dtPos = d
        End If
    End If
    If d = dt Then mesmoDia = mesmoDia & "   " & Format$(d, "dd/mm/yyyy") & "  -  " & Format$(k, "#,##0") & " km" & origem & vbCrLf
    If k = km Then mesmoKm = mesmoKm & "   " & Format$(d, "dd/mm/yyyy") & "  -  " & Format$(k, "#,##0") & " km" & origem & vbCrLf
End Sub

' ---------------------------- INSERIR KM ATUAL ----------------------------
Public Sub SalvarKM()
    Dim erros As String, root As Object, col As Collection, rec As Object
    Dim placa As String, dt As Date, km As Double, status As String, msg As String
    Dim temAnt As Boolean, kmAnt As Double, dtAnt As Date
    Dim temPos As Boolean, kmPos As Double, dtPos As Date
    Dim mesmoDia As String, mesmoKm As String

    ExigirData "km_data", "Data", erros
    ExigirTexto "km_placa", "Placa", erros
    ExigirNumero "km_km", "KM atual do odômetro", erros, True
    If MostrarErros(erros) Then Exit Sub

    dt = CDate(CampoTela("km_data"))
    placa = TextoTela("km_placa")
    km = NumeroTela("km_km")

    Set root = AbrirBanco()
    If root Is Nothing Then Exit Sub
    If Not PlacaCadastrada(root, placa) Then
        MsgBox "A placa " & placa & " não está cadastrada. Cadastre o veículo primeiro.", vbExclamation, titulo
        Exit Sub
    End If

    LeiturasVizinhas root, placa, dt, temAnt, kmAnt, dtAnt, temPos, kmPos, dtPos, mesmoDia, mesmoKm, km, False

    status = "VALIDA"
    If temAnt And km < kmAnt Then
        msg = "A leitura informada (" & Format$(km, "#,##0") & " km) é MENOR que a leitura anterior do veículo:" & vbCrLf & _
              "   " & Format$(dtAnt, "dd/mm/yyyy") & "  -  " & Format$(kmAnt, "#,##0") & " km"
    ElseIf temPos And km > kmPos Then
        msg = "A leitura informada (" & Format$(km, "#,##0") & " km) é MAIOR que uma leitura de data posterior:" & vbCrLf & _
              "   " & Format$(dtPos, "dd/mm/yyyy") & "  -  " & Format$(kmPos, "#,##0") & " km"
    End If
    If msg <> "" Then
        If Not TemValor("km_just") Then
            MsgBox msg & vbCrLf & vbCrLf & "A leitura NÃO foi gravada." & vbCrLf & _
                   "Confira o odômetro. Se o valor estiver correto (ex.: troca de painel), explique no campo Justificativa e grave de novo.", _
                   vbExclamation, titulo
            Exit Sub
        End If
        If MsgBox(msg & vbCrLf & vbCrLf & "Gravar mesmo assim com a justificativa informada?" & vbCrLf & _
                  "(a leitura ficará marcada como INCONSISTENTE e não entrará no cálculo do KM rodado)", _
                  vbYesNo + vbExclamation, titulo) <> vbYes Then Exit Sub
        status = "INCONSISTENTE - JUSTIFICADA"
    End If
    If mesmoDia <> "" Then
        If MsgBox("Já existe leitura desta placa nesta data:" & vbCrLf & mesmoDia & vbCrLf & "Gravar outra leitura?", _
                  vbYesNo + vbQuestion, titulo) <> vbYes Then Exit Sub
    ElseIf mesmoKm <> "" Then
        If MsgBox("Já existe leitura desta placa com a mesma quilometragem:" & vbCrLf & mesmoKm & vbCrLf & "Gravar mesmo assim?", _
                  vbYesNo + vbQuestion, titulo) <> vbYes Then Exit Sub
    End If

    Set col = Lista(root, "km_atual")
    Set rec = NovoRegistro()
    rec("id") = ProximoId(col, "id")
    rec("data") = DataISO(dt)
    rec("veiculo") = placa
    rec("km") = km
    rec("status_leitura") = status
    rec("justificativa") = TextoOuNulo("km_just")
    rec("registrado_em") = AgoraISO()
    col.Add rec

    If SalvarBanco(root) Then
        CarregarBanco True
        LimparTela "km"
        MsgBox "Leitura de KM gravada com sucesso.", vbInformation, titulo
    End If
End Sub

Public Sub LimparKM()
    LimparTela "km"
End Sub

' ---------------------------- INSERIR ABASTECIMENTO ----------------------------
Public Sub SalvarAbastecimento()
    Dim erros As String, root As Object, col As Collection, rec As Object, it As Variant
    Dim placa As String, dt As Date, km As Double, valor As Double, comb As String, preco As Variant, litrosEst As Variant
    Dim temAnt As Boolean, kmAnt As Double, dtAnt As Date
    Dim temPos As Boolean, kmPos As Double, dtPos As Date
    Dim mesmoDia As String, mesmoKm As String, dup As String

    ExigirData "ab_data", "Data", erros
    ExigirTexto "ab_placa", "Placa", erros
    ExigirTexto "ab_motorista", "Motorista", erros
    ExigirNumero "ab_km", "KM atual", erros, True
    ExigirNumero "ab_valor", "Valor abastecido", erros, True
    ExigirTexto "ab_comb", "Tipo de combustível", erros
    ExigirTexto "ab_forn", "Fornecedor (posto)", erros
    ExigirNumero "ab_litros", "Litros", erros, False
    If MostrarErros(erros) Then Exit Sub

    dt = CDate(CampoTela("ab_data"))
    placa = TextoTela("ab_placa")
    km = NumeroTela("ab_km")
    valor = NumeroTela("ab_valor")
    comb = TextoTela("ab_comb")
    If valor <= 0 Then MsgBox "O valor abastecido deve ser maior que zero.", vbExclamation, titulo: Exit Sub

    Set root = AbrirBanco()
    If root Is Nothing Then Exit Sub
    If Not PlacaCadastrada(root, placa) Then
        MsgBox "A placa " & placa & " não está cadastrada.", vbExclamation, titulo
        Exit Sub
    End If

    ' mesmo veiculo, mesma data e mesmo valor: provavel lancamento em dobro
    dup = ""
    For Each it In Lista(root, "abastecimentos")
        If IsObject(it) Then
            If Norm(Campo(it, "veiculo")) = Norm(placa) And TextoCampo(it, "data") = DataISO(dt) And IsNumeric(Campo(it, "valor")) Then
                If Abs(CDbl(Campo(it, "valor")) - valor) < 0.005 Then
                    dup = dup & "   Código " & TextoCampo(it, "cod") & "  -  " & Moeda(valor) & "  -  KM " & TextoCampo(it, "km_atual") & _
                          "  -  " & TextoCampo(it, "motorista") & vbCrLf
                End If
            End If
        End If
    Next
    If dup <> "" Then
        If MsgBox("Já existe abastecimento desta placa nesta data com o mesmo valor:" & vbCrLf & vbCrLf & dup & vbCrLf & _
                  "Pode ser um lançamento em dobro. Gravar mesmo assim?", vbYesNo + vbExclamation + vbDefaultButton2, titulo) <> vbYes Then Exit Sub
    End If

    LeiturasVizinhas root, placa, dt, temAnt, kmAnt, dtAnt, temPos, kmPos, dtPos, mesmoDia, mesmoKm, km, True
    If temAnt And km < kmAnt Then
        If MsgBox("O KM informado (" & Format$(km, "#,##0") & ") é menor que a última leitura registrada (" & _
                  Format$(kmAnt, "#,##0") & " km em " & Format$(dtAnt, "dd/mm/yyyy") & ")." & vbCrLf & vbCrLf & _
                  "Gravar o abastecimento mesmo assim?", vbYesNo + vbExclamation, titulo) <> vbYes Then Exit Sub
    End If

    ' preco vigente do combustivel (guardado no registro para preservar o historico)
    preco = Null
    For Each it In Lista(root, "combustiveis")
        If IsObject(it) Then
            If UCase$(TextoCampo(it, "combustivel")) = UCase$(comb) Then
                If IsNumeric(Campo(it, "preco_litro")) Then
                    If CDbl(Campo(it, "preco_litro")) > 0 Then preco = CDbl(Campo(it, "preco_litro"))
                End If
            End If
        End If
    Next
    litrosEst = Null
    If Not IsNull(preco) Then litrosEst = Round(valor / preco, 2)

    If Not ConfirmarGravacao("Placa: " & placa & vbCrLf & "Data: " & Format$(dt, "dd/mm/yyyy") & vbCrLf & _
                             "Valor: " & Moeda(valor) & vbCrLf & "Combustível: " & comb) Then Exit Sub

    Set col = Lista(root, "abastecimentos")
    Set rec = NovoRegistro()
    rec("cod") = ProximoId(col, "cod")
    rec("data") = DataISO(dt)
    rec("veiculo") = placa
    rec("motorista") = TextoTela("ab_motorista")
    rec("motorista_id") = IdMotorista(root, TextoTela("ab_motorista"))
    rec("km_atual") = km
    rec("tipo_de_combustivel") = comb
    rec("posto") = TextoTela("ab_forn")
    rec("quantidade") = NumeroOuNulo("ab_litros")
    rec("quantidade_estimada") = litrosEst
    rec("preco_litro") = preco
    rec("valor") = valor
    rec("observacoes") = TextoOuNulo("ab_obs")
    rec("registrado_em") = AgoraISO()
    col.Add rec

    If SalvarBanco(root) Then
        CarregarBanco True
        LimparTela "ab"
        MsgBox "Abastecimento gravado com sucesso.", vbInformation, titulo
    End If
End Sub

Public Sub LimparAbastecimento()
    LimparTela "ab"
End Sub

' ---------------------------- INSERIR MANUTENCAO ----------------------------
Public Sub SalvarManutencao()
    Dim erros As String, root As Object, col As Collection, rec As Object
    Dim placa As String, dt As Date, pecas As Double, mo As Double, total As Double

    ExigirData "mn_data", "Data", erros
    ExigirTexto "mn_placa", "Placa", erros
    ExigirTexto "mn_forn", "Fornecedor", erros
    ExigirNumero "mn_km", "KM atual", erros, False
    ExigirNumero "mn_pecas", "Valor das peças", erros, False
    ExigirNumero "mn_mo", "Valor da mão de obra", erros, False
    ExigirTexto "mn_tipo", "Tipo de manutenção", erros
    ExigirTexto "mn_cat", "Categoria", erros
    ExigirTexto "mn_desc", "Descrição das peças e serviços", erros
    If MostrarErros(erros) Then Exit Sub

    dt = CDate(CampoTela("mn_data"))
    placa = TextoTela("mn_placa")
    pecas = NumeroTela("mn_pecas")
    mo = NumeroTela("mn_mo")
    total = pecas + mo
    If total <= 0 Then MsgBox "Informe o valor das peças e/ou da mão de obra.", vbExclamation, titulo: Exit Sub

    Set root = AbrirBanco()
    If root Is Nothing Then Exit Sub
    If Not PlacaCadastrada(root, placa) Then
        MsgBox "A placa " & placa & " não está cadastrada.", vbExclamation, titulo
        Exit Sub
    End If
    If Not ConfirmarGravacao("Placa: " & placa & vbCrLf & "Data: " & Format$(dt, "dd/mm/yyyy") & vbCrLf & _
                             "Tipo: " & TextoTela("mn_tipo") & " / " & TextoTela("mn_cat") & vbCrLf & _
                             "Peças: " & Moeda(pecas) & vbCrLf & "Mão de obra: " & Moeda(mo) & vbCrLf & "TOTAL: " & Moeda(total)) Then Exit Sub

    Set col = Lista(root, "manutencoes")
    Set rec = NovoRegistro()
    rec("cod") = ProximoId(col, "cod")
    rec("controle_por_data_ou_km") = "DATA"
    rec("data_agendada") = DataISO(dt)
    rec("km_para_o_servico") = Null
    rec("veiculo") = placa
    rec("km_atual") = NumeroOuNulo("mn_km")
    rec("tipo") = TextoTela("mn_tipo")
    rec("controle") = TextoTela("mn_cat")
    rec("servico_executado") = TextoTela("mn_desc")
    rec("valor") = total
    rec("fornecedor") = TextoTela("mn_forn")
    rec("foi_realizado") = "SIM"
    rec("data_realizada") = DataISO(dt)
    rec("status") = "Realizado"
    rec("nota_fiscal") = TextoOuNulo("mn_nf")
    rec("observacoes") = Null
    rec("motorista") = TextoOuNulo("mn_motorista")
    rec("motorista_id") = IdMotorista(root, TextoTela("mn_motorista"))
    rec("cidade") = TextoOuNulo("mn_cidade")
    rec("valor_pecas") = pecas
    rec("valor_mao_obra") = mo
    rec("registrado_em") = AgoraISO()
    col.Add rec

    If SalvarBanco(root) Then
        CarregarBanco True
        LimparTela "mn"
        MsgBox "Manutenção gravada com sucesso. Total: " & Moeda(total), vbInformation, titulo
    End If
End Sub

Public Sub LimparManutencao()
    LimparTela "mn"
End Sub

' ---------------------------- INSERIR PNEUS ----------------------------
Public Sub SalvarPneuLancamento()
    Dim erros As String, root As Object, col As Collection, rec As Object, it As Variant, pneu As Object
    Dim placa As String, dt As Date, sel As String, codPneu As Long, acao As String

    ExigirData "pn_data", "Data", erros
    ExigirTexto "pn_placa", "Placa", erros
    ExigirTexto "pn_pneu", "Pneu", erros
    ExigirTexto "pn_acao", "Ação", erros
    ExigirNumero "pn_km", "KM atual", erros, False
    If MostrarErros(erros) Then Exit Sub

    dt = CDate(CampoTela("pn_data"))
    placa = TextoTela("pn_placa")
    sel = TextoTela("pn_pneu")
    acao = TextoTela("pn_acao")
    If InStr(sel, " - ") = 0 Then MsgBox "Escolha o pneu na lista.", vbExclamation, titulo: Exit Sub
    codPneu = CLng(Val(Left$(sel, InStr(sel, " - ") - 1)))

    Set root = AbrirBanco()
    If root Is Nothing Then Exit Sub
    If Not PlacaCadastrada(root, placa) Then
        MsgBox "A placa " & placa & " não está cadastrada.", vbExclamation, titulo
        Exit Sub
    End If
    For Each it In Lista(root, "pneus")
        If IsObject(it) Then
            If IsNumeric(Campo(it, "cod")) Then
                If CLng(Campo(it, "cod")) = codPneu Then Set pneu = it
            End If
        End If
    Next
    If pneu Is Nothing Then MsgBox "Pneu código " & codPneu & " não encontrado no cadastro.", vbExclamation, titulo: Exit Sub
    If Not ConfirmarGravacao("Placa: " & placa & vbCrLf & "Pneu: " & sel & vbCrLf & "Ação: " & acao) Then Exit Sub

    Set col = Lista(root, "controle_pneus")
    Set rec = NovoRegistro()
    rec("cod") = ProximoId(col, "cod")
    rec("data_da_acao") = DataISO(dt)
    rec("pneu") = TextoCampo(pneu, "identificacao_do_pneu")
    rec("pneu_cod") = codPneu
    rec("acao_executada") = acao
    rec("veiculo") = placa
    rec("km_inicial_veiculo") = NumeroOuNulo("pn_km")
    rec("observacoes") = TextoOuNulo("pn_obs")
    rec("motorista") = TextoOuNulo("pn_motorista")
    rec("motorista_id") = IdMotorista(root, TextoTela("pn_motorista"))
    rec("cidade") = TextoOuNulo("pn_cidade")
    rec("fornecedor") = TextoOuNulo("pn_forn")
    rec("registrado_em") = AgoraISO()
    col.Add rec

    ' situacao atual do pneu no cadastro
    pneu("ultima_acao") = acao
    pneu("status") = IIf(UCase$(Left$(acao, 7)) = "RETIRAD", "Retirado", "Em uso")
    pneu("ultima_placa") = placa
    pneu("ultima_data") = DataISO(dt)

    If SalvarBanco(root) Then
        CarregarBanco True
        LimparTela "pn"
        MsgBox "Lançamento de pneu gravado com sucesso.", vbInformation, titulo
    End If
End Sub

Public Sub LimparPneuLancamento()
    LimparTela "pn"
End Sub

' ---------------------------- INSERIR REVISAO ----------------------------
Public Sub SalvarRevisao()
    Dim erros As String, root As Object, col As Collection, rec As Object
    Dim placa As String, dt As Date, pecas As Double, mo As Double, total As Double

    ExigirData "rv_data", "Data", erros
    ExigirTexto "rv_placa", "Placa", erros
    ExigirTexto "rv_forn", "Fornecedor", erros
    ExigirNumero "rv_km", "KM atual", erros, True
    ExigirNumero "rv_pecas", "Valor das peças", erros, False
    ExigirNumero "rv_mo", "Valor da mão de obra", erros, False
    ExigirTexto "rv_desc", "Descrição das peças e serviços", erros
    If MostrarErros(erros) Then Exit Sub

    dt = CDate(CampoTela("rv_data"))
    placa = TextoTela("rv_placa")
    pecas = NumeroTela("rv_pecas")
    mo = NumeroTela("rv_mo")
    total = pecas + mo
    If total <= 0 Then MsgBox "Informe o valor das peças e/ou da mão de obra.", vbExclamation, titulo: Exit Sub

    Set root = AbrirBanco()
    If root Is Nothing Then Exit Sub
    If Not PlacaCadastrada(root, placa) Then
        MsgBox "A placa " & placa & " não está cadastrada.", vbExclamation, titulo
        Exit Sub
    End If
    If Not ConfirmarGravacao("Placa: " & placa & vbCrLf & "Data: " & Format$(dt, "dd/mm/yyyy") & vbCrLf & _
                             "KM: " & Format$(NumeroTela("rv_km"), "#,##0") & vbCrLf & "TOTAL: " & Moeda(total)) Then Exit Sub

    Set col = Lista(root, "revisoes")
    Set rec = NovoRegistro()
    rec("id") = ProximoId(col, "id")
    rec("data") = DataISO(dt)
    rec("veiculo") = placa
    rec("motorista") = TextoOuNulo("rv_motorista")
    rec("motorista_id") = IdMotorista(root, TextoTela("rv_motorista"))
    rec("cidade") = TextoOuNulo("rv_cidade")
    rec("fornecedor") = TextoTela("rv_forn")
    rec("km_atual") = NumeroTela("rv_km")
    rec("valor_pecas") = pecas
    rec("valor_mao_obra") = mo
    rec("valor") = total
    rec("descricao") = TextoTela("rv_desc")
    rec("registrado_em") = AgoraISO()
    col.Add rec

    If SalvarBanco(root) Then
        CarregarBanco True
        LimparTela "rv"
        MsgBox "Revisão gravada com sucesso. Total: " & Moeda(total), vbInformation, titulo
    End If
End Sub

Public Sub LimparRevisao()
    LimparTela "rv"
End Sub
