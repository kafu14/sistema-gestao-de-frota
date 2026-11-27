Attribute VB_Name = "modEdicao"
Option Explicit
' ============================================================
' modEdicao - editar e excluir registros (tela EDITAR_REGISTRO)
' Fluxo: escolhe o tipo -> LISTAR -> escolhe o registro -> CARREGAR
' -> altera os campos amarelos -> SALVAR ALTERACOES ou EXCLUIR.
' Toda alteracao fica na lista "auditoria" do JSON (campo, antes,
' depois); o registro excluido vai para a lista "excluidos"
' (lixeira), com data e hora, e pode ser recuperado.
' ============================================================

Public Const TIPOS_EDICAO As String = "Abastecimentos,Leituras de KM,Manutenções,Revisões,Lançamentos de pneus,Veículos,Motoristas,Pneus (cadastro),Fornecedores,Postos,Combustíveis,Viagens,Trocas do plano"

Private Const ED_ABA As String = "EDITAR_REGISTRO"
Private Const ED_INI As Long = 12
Private Const ED_MAX As Long = 80
Private Const COL_LISTA As Long = 21          ' LISTAS!U - opcoes do campo Registro

Private Function InfoTipo(ByVal tipo As String, ByRef nomeLista As String, ByRef chave As String) As Boolean
    InfoTipo = True
    Select Case tipo
        Case "Abastecimentos": nomeLista = "abastecimentos": chave = "cod"
        Case "Leituras de KM": nomeLista = "km_atual": chave = "id"
        Case "Manutenções": nomeLista = "manutencoes": chave = "cod"
        Case "Revisões": nomeLista = "revisoes": chave = "id"
        Case "Lançamentos de pneus": nomeLista = "controle_pneus": chave = "cod"
        Case "Veículos": nomeLista = "veiculos": chave = "id"
        Case "Motoristas": nomeLista = "motoristas": chave = "id"
        Case "Pneus (cadastro)": nomeLista = "pneus": chave = "cod"
        Case "Fornecedores": nomeLista = "fornecedores": chave = "id"
        Case "Postos": nomeLista = "postos": chave = "id"
        Case "Combustíveis": nomeLista = "combustiveis": chave = "id"
        Case "Viagens": nomeLista = "viagens": chave = "codigo_viagem"
        Case "Trocas do plano": nomeLista = "plano_execucoes": chave = "id"
        Case Else: InfoTipo = False
    End Select
End Function

' Cadastros cujo nome aparece copiado nos lancamentos: ao trocar o nome
' (ou excluir o cadastro) o sistema confere/atualiza esses lancamentos.
Private Function RegraLigacao(ByVal nomeLista As String, ByRef campoCad As String, ByRef campoRef As String, ByRef listas As Variant) As Boolean
    RegraLigacao = True
    Select Case nomeLista
        Case "veiculos"
            campoCad = "placa": campoRef = "veiculo"
            listas = Array("km_atual", "abastecimentos", "manutencoes", "revisoes", "controle_pneus", "viagens", "plano_execucoes")
        Case "motoristas"
            campoCad = "nome": campoRef = "motorista"
            listas = Array("abastecimentos", "manutencoes", "revisoes", "controle_pneus", "viagens")
        Case "postos"
            campoCad = "nome_do_posto": campoRef = "posto"
            listas = Array("abastecimentos")
        Case "fornecedores"
            campoCad = "nome_do_fornecedor": campoRef = "fornecedor"
            listas = Array("manutencoes", "revisoes", "controle_pneus", "pneus")
        Case "combustiveis"
            campoCad = "combustivel": campoRef = "tipo_de_combustivel"
            listas = Array("abastecimentos")
        Case Else
            RegraLigacao = False
    End Select
End Function

' ---------------------------- LISTAR ----------------------------
Public Sub ListarRegistros()
    Dim tipo As String, nomeLista As String, chave As String, root As Object, it As Variant
    Dim filtro As String, campoPlaca As String, col As Collection, arr() As Variant, n As Long, i As Long, wsL As Worksheet

    tipo = TextoTela("ed_tipo")
    If Not InfoTipo(tipo, nomeLista, chave) Then MsgBox "Escolha o tipo de registro.", vbExclamation, titulo: Exit Sub
    filtro = TextoTela("ed_placa")
    If UCase$(filtro) = "TODAS" Then filtro = ""
    campoPlaca = IIf(nomeLista = "veiculos", "placa", "veiculo")

    Set root = AbrirBanco()
    If root Is Nothing Then Exit Sub
    Set col = Lista(root, nomeLista)

    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    LimparFormulario
    NR("ed_cod").Cells(1, 1).Value = ""
    If col.Count > 0 Then ReDim arr(1 To col.Count, 1 To 1)
    ' do mais recente para o mais antigo
    For i = col.Count To 1 Step -1
        If IsObject(col(i)) Then
            Set it = col(i)
            If filtro = "" Or Norm(Campo(it, campoPlaca)) = Norm(filtro) Then
                n = n + 1
                arr(n, 1) = RotuloRegistro(nomeLista, chave, it)
            End If
        End If
    Next

    ' as opcoes do campo Registro vem do nome lst_edicao (LISTAS!U)
    Set wsL = Aba("LISTAS")
    wsL.Columns(COL_LISTA).ClearContents
    If n > 0 Then wsL.Range(wsL.Cells(1, COL_LISTA), wsL.Cells(n, COL_LISTA)).Value = arr
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    If n = 0 Then
        NR("ed_info").Cells(1, 1).Value = "Nenhum registro de " & tipo & IIf(filtro <> "", " para a placa " & filtro, "") & "."
    Else
        NR("ed_info").Cells(1, 1).Value = n & " registro(s) de " & tipo & IIf(filtro <> "", " da placa " & filtro, "") & _
            ". Escolha um no campo Registro (ou digite o código) e clique em CARREGAR."
        On Error Resume Next
        NR("ed_cod").Cells(1, 1).Select
        On Error GoTo 0
    End If
End Sub

' ---------------------------- CARREGAR ----------------------------
Public Sub CarregarRegistro()
    Dim tipo As String, nomeLista As String, chave As String, cod As Variant, root As Object, rec As Object, idx As Long
    tipo = TextoTela("ed_tipo")
    If Not InfoTipo(tipo, nomeLista, chave) Then MsgBox "Escolha o tipo de registro.", vbExclamation, titulo: Exit Sub
    cod = CodigoEscolhido()
    If IsNull(cod) Then
        MsgBox "Escolha o registro no campo Registro (clique antes em LISTAR REGISTROS) ou digite o código.", vbExclamation, titulo
        Exit Sub
    End If
    Set root = AbrirBanco()
    If root Is Nothing Then Exit Sub
    Set rec = AcharRegistro(Lista(root, nomeLista), chave, cod, idx)
    If rec Is Nothing Then
        MsgBox "Não encontrei " & tipo & " com o código " & cod & ".", vbExclamation, titulo
        Exit Sub
    End If
    MostrarRegistro tipo, nomeLista, chave, rec
End Sub

Private Function CodigoEscolhido() As Variant
    Dim t As String
    CodigoEscolhido = Null
    t = TextoTela("ed_cod")
    If InStr(t, "|") > 0 Then t = Left$(t, InStr(t, "|") - 1)
    t = Trim$(t)
    If t <> "" And IsNumeric(t) Then CodigoEscolhido = CDbl(t)
End Function

Private Function AcharRegistro(ByVal col As Collection, ByVal chave As String, ByVal cod As Variant, ByRef idx As Long) As Object
    Dim i As Long, v As Variant
    idx = 0
    For i = 1 To col.Count
        If IsObject(col(i)) Then
            v = Campo(col(i), chave)
            If IsNumeric(v) And Not IsNull(v) Then
                If CDbl(v) = CDbl(cod) Then
                    Set AcharRegistro = col(i)
                    idx = i
                    Exit Function
                End If
            End If
        End If
    Next
End Function

Private Sub MostrarRegistro(ByVal tipo As String, ByVal nomeLista As String, ByVal chave As String, ByVal rec As Object)
    Dim ws As Worksheet, k As Variant, linha As Long, c As Range
    Set ws = Aba(ED_ABA)
    ' o Excel so aceita criar as listas de sugestao com a aba ativa
    If Not ActiveSheet Is ws Then ws.Activate
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    LimparFormulario
    linha = ED_INI
    For Each k In CamposDoRegistro(nomeLista, chave, rec)
        ws.Cells(linha, 1).Value = k
        ws.Cells(linha, 2).Value = rotuloCampo(CStr(k))
        ws.Cells(linha, 2).Font.Bold = True
        Set c = ws.Cells(linha, 3)
        If EhCampoData(CStr(k)) Then c.NumberFormat = "dd/mm/yyyy" Else c.NumberFormat = "General"
        c.Value = ValorCelula(rec, CStr(k))
        c.HorizontalAlignment = xlHAlignLeft
        If CampoBloqueado(CStr(k), chave) Then
            c.Interior.Color = RGB(242, 242, 242)
            c.Font.Color = RGB(110, 110, 110)
            ws.Cells(linha, 4).Value = "não editável"
            ws.Cells(linha, 4).Font.Italic = True
            ws.Cells(linha, 4).Font.Color = RGB(110, 110, 110)
        Else
            c.Interior.Color = RGB(255, 248, 220)
            SugerirLista c, nomeLista, CStr(k)
        End If
        ws.Range(ws.Cells(linha, 2), ws.Cells(linha, 3)).Borders.Color = RGB(200, 200, 200)
        linha = linha + 1
        If linha >= ED_INI + ED_MAX Then Exit For
    Next
    NR("ed_lista").Value = nomeLista
    NR("ed_chave").Value = chave
    NR("ed_codigo").Value = Campo(rec, chave)
    NR("ed_info").Cells(1, 1).Value = "Carregado: " & tipo & " código " & TextoCampo(rec, chave) & _
        ". Altere os campos amarelos e clique em SALVAR ALTERAÇÕES, ou clique em EXCLUIR REGISTRO."
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    On Error Resume Next
    ws.Cells(ED_INI + 1, 3).Select
End Sub

Private Function CamposDoRegistro(ByVal nomeLista As String, ByVal chave As String, ByVal rec As Object) As Collection
    Dim c As Collection, vistos As Object, sch As Range, r As Long, cols() As String, j As Long, k As Variant
    Set c = New Collection
    Set vistos = CreateObject("Scripting.Dictionary")
    AddCampo c, vistos, chave
    ' primeiro os campos na ordem das consultas, depois os demais do registro
    Set sch = NR("cfg_schema")
    For r = 1 To sch.Rows.Count
        If CStr(sch.Cells(r, 1).Value) = nomeLista Then
            cols = Split(CStr(sch.Cells(r, 3).Value), ",")
            For j = 0 To UBound(cols)
                AddCampo c, vistos, Trim$(cols(j))
            Next
        End If
    Next
    For Each k In rec.Keys
        If Not IsObject(rec.Item(k)) Then AddCampo c, vistos, CStr(k)
    Next
    Set CamposDoRegistro = c
End Function

Private Sub AddCampo(ByVal c As Collection, ByVal vistos As Object, ByVal k As String)
    If k = "" Then Exit Sub
    If vistos.Exists(k) Then Exit Sub
    vistos.Add k, True
    c.Add k
End Sub

Private Function CampoBloqueado(ByVal k As String, ByVal chave As String) As Boolean
    CampoBloqueado = (k = chave Or k = "registrado_em" Or k = "alterado_em" Or k = "motorista_id")
End Function

Private Function rotuloCampo(ByVal k As String) As String
    Dim r As String
    r = Rotulo(k)
    If r = k Then r = UCase$(Left$(k, 1)) & Mid$(Replace(k, "_", " "), 2)
    rotuloCampo = r
End Function

' lista de sugestoes nos campos que vem de um cadastro (aceita outro valor)
Private Sub SugerirLista(ByVal c As Range, ByVal nomeLista As String, ByVal k As String)
    Dim f As String
    Select Case k
        Case "veiculo": f = "=lst_placas"
        Case "motorista": f = "=lst_motoristas"
        Case "posto": f = "=lst_postos"
        Case "tipo_de_combustivel": f = "=lst_combustiveis"
        Case "fornecedor": f = "=lst_fornecedores"
        Case "tipo_de_veiculo": f = "=lst_tipos_veiculo"
        Case "acao_executada": f = "=lst_acoes_pneu"
        Case "tipo": If nomeLista = "manutencoes" Then f = "=lst_tipos_manut"
        Case "controle": If nomeLista = "manutencoes" Then f = "=lst_categorias"
    End Select
    If f = "" Then Exit Sub
    On Error Resume Next
    With c.Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertInformation, Formula1:=f
        .ShowError = False
    End With
End Sub

Private Sub LimparFormulario()
    Dim ws As Worksheet
    Set ws = Aba(ED_ABA)
    With ws.Range(ws.Cells(ED_INI, 1), ws.Cells(ED_INI + ED_MAX, 4))
        .Validation.Delete
        .Clear
        .Font.Name = "Arial"
        .Font.Size = 10
    End With
    NR("ed_lista").Value = ""
    NR("ed_chave").Value = ""
    NR("ed_codigo").Value = ""
End Sub

Public Sub LimparEdicao()
    LimparFormulario
    NR("ed_cod").Cells(1, 1).Value = ""
    NR("ed_info").Cells(1, 1).Value = "Escolha o tipo de registro e clique em LISTAR REGISTROS."
End Sub

' ---------------------------- SALVAR ALTERACOES ----------------------------
Public Sub SalvarEdicao()
    Dim ws As Worksheet, tipo As String, nomeLista As String, chave As String, cod As Variant
    Dim root As Object, rec As Object, idx As Long, mud As Object, it As Variant
    Dim linha As Long, k As String, antes As Variant, novo As Variant, erro As String, erros As String
    Dim campoCad As String, campoRef As String, listas As Variant, nRef As Long, atualizarRef As Boolean
    Dim resumo As String, nLin As Long, obs As String, outro As Variant

    If Not RegistroCarregado(tipo, nomeLista, chave, cod) Then Exit Sub
    Set root = AbrirBanco()
    If root Is Nothing Then Exit Sub
    Set rec = AcharRegistro(Lista(root, nomeLista), chave, cod, idx)
    If rec Is Nothing Then
        MsgBox "Este registro não existe mais no arquivo de dados. Clique em LISTAR REGISTROS de novo.", vbExclamation, titulo
        Exit Sub
    End If

    ' le a tela e compara com o arquivo
    Set ws = Aba(ED_ABA)
    Set mud = CreateObject("Scripting.Dictionary")
    linha = ED_INI
    Do While Trim$(CStr(ws.Cells(linha, 1).Value)) <> ""
        k = CStr(ws.Cells(linha, 1).Value)
        If Not CampoBloqueado(k, chave) Then
            antes = Campo(rec, k)
            erro = ""
            novo = LerCelula(k, ws.Cells(linha, 3).Value, antes, erro)
            If erro <> "" Then
                erros = erros & "- " & rotuloCampo(k) & ": " & erro & vbCrLf
            ElseIf Not Igual(antes, novo) Then
                mud.Add k, Array(antes, novo)
            End If
        End If
        linha = linha + 1
    Loop
    If MostrarErros(erros) Then Exit Sub
    If mud.Count = 0 Then MsgBox "Nenhum campo foi alterado.", vbInformation, titulo: Exit Sub

    ' conferencias
    If mud.Exists("veiculo") Then
        If Not IsNull(NovoDe(mud, "veiculo")) Then
            If Not PlacaCadastrada(root, CStr(NovoDe(mud, "veiculo"))) Then
                If MsgBox("A placa " & NovoDe(mud, "veiculo") & " não está cadastrada em Veículos." & vbCrLf & vbCrLf & _
                          "Gravar mesmo assim?", vbYesNo + vbExclamation + vbDefaultButton2, titulo) <> vbYes Then Exit Sub
            End If
        End If
    End If
    If RegraLigacao(nomeLista, campoCad, campoRef, listas) Then
        If mud.Exists(campoCad) Then
            If IsNull(NovoDe(mud, campoCad)) Then
                MsgBox rotuloCampo(campoCad) & " não pode ficar vazio.", vbExclamation, titulo
                Exit Sub
            End If
            For Each outro In Lista(root, nomeLista)
                If IsObject(outro) Then
                    If Not outro Is rec Then
                        If Norm(Campo(outro, campoCad)) = Norm(NovoDe(mud, campoCad)) Then
                            MsgBox rotuloCampo(campoCad) & " " & NovoDe(mud, campoCad) & " já existe em outro cadastro (código " & _
                                   TextoCampo(outro, chave) & ").", vbExclamation, titulo
                            Exit Sub
                        End If
                    End If
                End If
            Next
        End If
    End If

    Recalcular root, nomeLista, rec, mud

    ' confirmacao
    For Each it In mud.Keys
        nLin = nLin + 1
        If nLin <= 20 Then
            resumo = resumo & rotuloCampo(CStr(it)) & ":  " & Mostrar(AntesDe(mud, CStr(it))) & "   ->   " & Mostrar(NovoDe(mud, CStr(it))) & vbCrLf
        End If
    Next
    If nLin > 20 Then resumo = resumo & "(e mais " & (nLin - 20) & " campo(s))" & vbCrLf
    If MsgBox("Confirma as alterações em " & tipo & " código " & cod & "?" & vbCrLf & vbCrLf & resumo, _
              vbYesNo + vbQuestion, titulo) <> vbYes Then Exit Sub

    ' nome/placa trocado: oferece atualizar os lancamentos ligados
    If RegraLigacao(nomeLista, campoCad, campoRef, listas) Then
        If mud.Exists(campoCad) Then
            nRef = ContarLigados(root, campoRef, listas, AntesDe(mud, campoCad))
            If nRef > 0 Then
                atualizarRef = (MsgBox("Existem " & nRef & " lançamento(s) com " & LCase$(rotuloCampo(campoCad)) & " " & _
                                Mostrar(AntesDe(mud, campoCad)) & "." & vbCrLf & vbCrLf & _
                                "Atualizar também esses lançamentos para " & Mostrar(NovoDe(mud, campoCad)) & "?", _
                                vbYesNo + vbQuestion, titulo) = vbYes)
            End If
        End If
    End If

    ' grava
    For Each it In mud.Keys
        rec(CStr(it)) = NovoDe(mud, CStr(it))
    Next
    rec("alterado_em") = AgoraISO()
    If atualizarRef Then
        nRef = AtualizarLigados(root, campoRef, listas, AntesDe(mud, campoCad), NovoDe(mud, campoCad))
        obs = rotuloCampo(campoCad) & " atualizado(a) também em " & nRef & " lançamento(s)."
    End If
    RegistrarAuditoria root, "EDITAR", nomeLista, cod, mud, obs

    If SalvarBanco(root) Then
        CarregarBanco True
        MostrarRegistro tipo, nomeLista, chave, rec
        MsgBox "Alterações gravadas." & IIf(obs <> "", vbCrLf & obs, ""), vbInformation, titulo
    End If
End Sub

Private Function RegistroCarregado(ByRef tipo As String, ByRef nomeLista As String, ByRef chave As String, ByRef cod As Variant) As Boolean
    Dim v As Variant, escolhido As Variant
    nomeLista = Trim$(CStr(NR("ed_lista").Value))
    chave = Trim$(CStr(NR("ed_chave").Value))
    v = NR("ed_codigo").Value
    If nomeLista = "" Or chave = "" Or IsEmpty(v) Or IsError(v) Then
        MsgBox "Primeiro carregue um registro (botões LISTAR REGISTROS e CARREGAR).", vbExclamation, titulo
        Exit Function
    End If
    If Not IsNumeric(v) Then
        MsgBox "Primeiro carregue um registro (botões LISTAR REGISTROS e CARREGAR).", vbExclamation, titulo
        Exit Function
    End If
    cod = CDbl(v)
    tipo = TextoTela("ed_tipo")
    escolhido = CodigoEscolhido()
    If Not IsNull(escolhido) Then
        If escolhido <> cod Then
            MsgBox "O registro escolhido no campo Registro é diferente do que está na tela." & vbCrLf & _
                   "Clique em CARREGAR antes de salvar ou excluir.", vbExclamation, titulo
            Exit Function
        End If
    End If
    RegistroCarregado = True
End Function

' converte o valor da celula para o tipo do campo no arquivo
Private Function LerCelula(ByVal k As String, ByVal cel As Variant, ByVal original As Variant, ByRef erro As String) As Variant
    Dim t As String
    LerCelula = Null
    If IsError(cel) Then erro = "valor inválido": Exit Function
    If IsEmpty(cel) Then Exit Function
    If VarType(cel) = vbString Then
        t = Trim$(cel)
        If t = "" Then Exit Function
    End If

    If VarType(original) = vbBoolean Then
        Select Case UCase$(Trim$(CStr(cel)))
            Case "SIM", "VERDADEIRO", "TRUE": LerCelula = True
            Case "NÃO", "NAO", "FALSO", "FALSE": LerCelula = False
            Case Else: erro = "use SIM ou NÃO"
        End Select
        Exit Function
    End If

    If EhCampoData(k) Then
        If VarType(cel) = vbDate Then
            LerCelula = DataISO(cel)
        ElseIf EhData(cel) Then
            LerCelula = DataISO(CDate(cel))
        Else
            erro = "informe uma data válida (dd/mm/aaaa)"
        End If
        Exit Function
    End If

    If EhCampoNumero(k, original) Then
        If VarType(cel) = vbString Then
            If Not IsNumeric(t) Then erro = "digite apenas números": Exit Function
            LerCelula = CDbl(t)
        ElseIf VarType(cel) = vbDate Or Not IsNumeric(cel) Then
            erro = "digite apenas números"
        Else
            LerCelula = CDbl(cel)
        End If
        Exit Function
    End If

    If VarType(cel) = vbDate Then
        LerCelula = Format$(cel, "dd/mm/yyyy")
    ElseIf VarType(cel) = vbString Then
        LerCelula = t
    Else
        LerCelula = CStr(cel)
    End If
End Function

Private Function EhCampoNumero(ByVal k As String, ByVal original As Variant) As Boolean
    Select Case VarType(original)
        Case vbInteger, vbLong, vbSingle, vbDouble, vbCurrency, vbDecimal, vbByte
            EhCampoNumero = True
            Exit Function
        Case vbString
            Exit Function           ' texto continua texto (placa, nota fiscal...)
    End Select
    ' campo ainda vazio: decide pelo nome
    EhCampoNumero = (Left$(k, 2) = "km" Or Left$(k, 5) = "valor" Or Left$(k, 10) = "quantidade" Or _
                     k = "preco_litro" Or k = "ano" Or k = "pneu_cod" Or k = "primeiro_km" Or k = "ultimo_km" Or _
                     Right$(k, 3) = "_id")
End Function

Private Function vazio(ByVal v As Variant) As Boolean
    If IsNull(v) Or IsEmpty(v) Then
        vazio = True
    ElseIf VarType(v) = vbString Then
        vazio = (Len(Trim$(v)) = 0)
    End If
End Function

Private Function Igual(ByVal a As Variant, ByVal b As Variant) As Boolean
    If vazio(a) Or vazio(b) Then Igual = (vazio(a) And vazio(b)): Exit Function
    If VarType(a) <> vbString And VarType(b) <> vbString And IsNumeric(a) And IsNumeric(b) Then
        Igual = (Abs(CDbl(a) - CDbl(b)) < 0.0000001)
    Else
        Igual = (Trim$(CStr(a)) = Trim$(CStr(b)))
    End If
End Function

Private Function AntesDe(ByVal mud As Object, ByVal k As String) As Variant
    Dim a As Variant
    a = mud.Item(k)
    AntesDe = a(0)
End Function

Private Function NovoDe(ByVal mud As Object, ByVal k As String) As Variant
    Dim a As Variant
    a = mud.Item(k)
    NovoDe = a(1)
End Function

Private Function Mostrar(ByVal v As Variant) As String
    Dim d As Date
    If vazio(v) Then Mostrar = "(vazio)": Exit Function
    If VarType(v) = vbString Then
        If IsoParaData(CStr(v), d) Then Mostrar = Format$(d, "dd/mm/yyyy") Else Mostrar = CStr(v)
    ElseIf VarType(v) = vbBoolean Then
        Mostrar = IIf(v, "SIM", "NÃO")
    ElseIf IsNumeric(v) Then
        Mostrar = IIf(CDbl(v) = Fix(CDbl(v)), Format$(v, "#,##0"), Format$(v, "#,##0.00"))
    Else
        Mostrar = CStr(v)
    End If
End Function

' campos calculados que acompanham a alteracao
Private Sub Recalcular(ByVal root As Object, ByVal nomeLista As String, ByVal rec As Object, ByVal mud As Object)
    Dim p As Variant, m As Variant, v As Variant, pr As Variant, est As Variant
    Select Case nomeLista
        Case "manutencoes", "revisoes"
            If (mud.Exists("valor_pecas") Or mud.Exists("valor_mao_obra")) And Not mud.Exists("valor") Then
                p = Efetivo(rec, mud, "valor_pecas"): m = Efetivo(rec, mud, "valor_mao_obra")
                v = 0#
                If IsNumeric(p) And Not IsNull(p) Then v = v + CDbl(p)
                If IsNumeric(m) And Not IsNull(m) Then v = v + CDbl(m)
                If Not Igual(Campo(rec, "valor"), v) Then mud.Add "valor", Array(Campo(rec, "valor"), v)
            End If
        Case "abastecimentos"
            If (mud.Exists("valor") Or mud.Exists("preco_litro")) And Not mud.Exists("quantidade_estimada") Then
                v = Efetivo(rec, mud, "valor"): pr = Efetivo(rec, mud, "preco_litro")
                If IsNumeric(v) And Not IsNull(v) And IsNumeric(pr) And Not IsNull(pr) Then
                    If CDbl(pr) > 0 Then
                        est = Round(CDbl(v) / CDbl(pr), 2)
                        If Not Igual(Campo(rec, "quantidade_estimada"), est) Then mud.Add "quantidade_estimada", Array(Campo(rec, "quantidade_estimada"), est)
                    End If
                End If
            End If
    End Select
    ' motorista trocado: atualiza o codigo do motorista
    If mud.Exists("motorista") And rec.Exists("motorista_id") Then
        v = Null
        If Not IsNull(NovoDe(mud, "motorista")) Then v = IdMotorista(root, CStr(NovoDe(mud, "motorista")))
        If Not Igual(Campo(rec, "motorista_id"), v) Then mud.Add "motorista_id", Array(Campo(rec, "motorista_id"), v)
    End If
End Sub

Private Function Efetivo(ByVal rec As Object, ByVal mud As Object, ByVal k As String) As Variant
    If mud.Exists(k) Then Efetivo = NovoDe(mud, k) Else Efetivo = Campo(rec, k)
End Function

Private Function ContarLigados(ByVal root As Object, ByVal campoRef As String, ByVal listas As Variant, ByVal valor As Variant) As Long
    Dim l As Variant, it As Variant, n As Long
    If vazio(valor) Then Exit Function
    For Each l In listas
        If root.Exists(CStr(l)) Then
            For Each it In Lista(root, CStr(l))
                If IsObject(it) Then
                    If Norm(Campo(it, campoRef)) = Norm(valor) Then n = n + 1
                End If
            Next
        End If
    Next
    ContarLigados = n
End Function

Private Function AtualizarLigados(ByVal root As Object, ByVal campoRef As String, ByVal listas As Variant, _
                                  ByVal antigo As Variant, ByVal novo As Variant) As Long
    Dim l As Variant, it As Variant, n As Long
    If vazio(antigo) Then Exit Function
    For Each l In listas
        If root.Exists(CStr(l)) Then
            For Each it In Lista(root, CStr(l))
                If IsObject(it) Then
                    If Norm(Campo(it, campoRef)) = Norm(antigo) Then
                        it.Item(campoRef) = novo
                        n = n + 1
                    End If
                End If
            Next
        End If
    Next
    AtualizarLigados = n
End Function

' ---------------------------- EXCLUIR ----------------------------
Public Sub ExcluirRegistro()
    Dim tipo As String, nomeLista As String, chave As String, cod As Variant, root As Object, rec As Object, idx As Long
    Dim campoCad As String, campoRef As String, listas As Variant, nRef As Long, aviso As String, desc As String, lix As Object

    If Not RegistroCarregado(tipo, nomeLista, chave, cod) Then Exit Sub
    Set root = AbrirBanco()
    If root Is Nothing Then Exit Sub
    Set rec = AcharRegistro(Lista(root, nomeLista), chave, cod, idx)
    If rec Is Nothing Then
        MsgBox "Este registro não existe mais no arquivo de dados. Clique em LISTAR REGISTROS de novo.", vbExclamation, titulo
        Exit Sub
    End If
    desc = RotuloRegistro(nomeLista, chave, rec)
    If RegraLigacao(nomeLista, campoCad, campoRef, listas) Then
        nRef = ContarLigados(root, campoRef, listas, Campo(rec, campoCad))
        If nRef > 0 Then aviso = vbCrLf & "ATENÇÃO: existem " & nRef & " lançamento(s) ligados a este cadastro. " & _
                                 "Eles continuam no sistema, mas ficarão sem cadastro." & vbCrLf
    End If
    If MsgBox("Excluir este registro de " & tipo & "?" & vbCrLf & vbCrLf & desc & vbCrLf & aviso & vbCrLf & _
              "Ele sai das consultas e relatórios, mas fica guardado na lixeira do arquivo de dados (lista ""excluidos"").", _
              vbYesNo + vbExclamation + vbDefaultButton2, titulo) <> vbYes Then Exit Sub

    Set lix = NovoRegistro()
    lix("excluido_em") = AgoraISO()
    lix("lista") = nomeLista
    lix.Add "registro", rec
    Lista(root, "excluidos").Add lix
    Lista(root, nomeLista).Remove idx
    RegistrarAuditoria root, "EXCLUIR", nomeLista, cod, Nothing, desc

    If SalvarBanco(root) Then
        CarregarBanco True
        ListarRegistros
        NR("ed_info").Cells(1, 1).Value = "Registro excluído: " & desc
        MsgBox "Registro excluído (guardado na lixeira do arquivo de dados).", vbInformation, titulo
    End If
End Sub

' ---------------------------- auditoria ----------------------------
Private Sub RegistrarAuditoria(ByVal root As Object, ByVal acao As String, ByVal nomeLista As String, ByVal cod As Variant, _
                               ByVal mud As Object, ByVal obs As String)
    Dim a As Object, alts As Collection, it As Variant, d As Object
    Set a = NovoRegistro()
    a("data_hora") = AgoraISO()
    a("acao") = acao
    a("lista") = nomeLista
    a("codigo") = cod
    If Not mud Is Nothing Then
        Set alts = New Collection
        For Each it In mud.Keys
            Set d = NovoRegistro()
            d("campo") = CStr(it)
            d("antes") = AntesDe(mud, CStr(it))
            d("depois") = NovoDe(mud, CStr(it))
            alts.Add d
        Next
        a.Add "alteracoes", alts
    End If
    If obs <> "" Then a("observacao") = obs
    Lista(root, "auditoria").Add a
End Sub

' ---------------------------- descricao de um registro ----------------------------
Private Function RotuloRegistro(ByVal nomeLista As String, ByVal chave As String, ByVal rec As Object) As String
    Dim t As String
    Select Case nomeLista
        Case "abastecimentos": t = Junta(fmt(rec, "data"), fmt(rec, "veiculo"), fmt(rec, "valor"), fmt(rec, "motorista"))
        Case "km_atual": t = Junta(fmt(rec, "data"), fmt(rec, "veiculo"), fmt(rec, "km"), fmt(rec, "status_leitura"))
        Case "manutencoes": t = Junta(PrimeiroDe(fmt(rec, "data_realizada"), fmt(rec, "data_agendada")), fmt(rec, "veiculo"), _
                                      Left$(fmt(rec, "servico_executado"), 40), fmt(rec, "valor"))
        Case "revisoes": t = Junta(fmt(rec, "data"), fmt(rec, "veiculo"), Left$(fmt(rec, "descricao"), 40), fmt(rec, "valor"))
        Case "controle_pneus": t = Junta(fmt(rec, "data_da_acao"), fmt(rec, "veiculo"), fmt(rec, "pneu"), fmt(rec, "acao_executada"))
        Case "veiculos": t = Junta(fmt(rec, "placa"), fmt(rec, "modelo"), fmt(rec, "tipo_de_veiculo"))
        Case "motoristas": t = Junta(fmt(rec, "nome"), fmt(rec, "endereco"))
        Case "pneus": t = Junta(fmt(rec, "identificacao_do_pneu"), fmt(rec, "status"))
        Case "fornecedores": t = Junta(fmt(rec, "nome_do_fornecedor"), fmt(rec, "endereco"))
        Case "postos": t = Junta(fmt(rec, "nome_do_posto"), fmt(rec, "endereco"))
        Case "combustiveis": t = Junta(fmt(rec, "combustivel"), fmt(rec, "preco_litro"))
        Case "viagens": t = Junta(fmt(rec, "data_saida"), fmt(rec, "veiculo"), fmt(rec, "motorista"))
        Case "plano_execucoes": t = Junta(fmt(rec, "data"), fmt(rec, "veiculo"), fmt(rec, "item"), fmt(rec, "km"))
    End Select
    RotuloRegistro = TextoCampo(rec, chave) & " | " & t
End Function

Private Function fmt(ByVal rec As Object, ByVal k As String) As String
    Dim v As Variant
    v = Campo(rec, k)
    If vazio(v) Then Exit Function
    If k = "valor" And IsNumeric(v) And VarType(v) <> vbString Then
        fmt = Moeda(CDbl(v))
    ElseIf k = "km" And IsNumeric(v) And VarType(v) <> vbString Then
        fmt = Format$(CDbl(v), "#,##0") & " km"
    Else
        fmt = Mostrar(v)
    End If
End Function

Private Function PrimeiroDe(ByVal a As String, ByVal b As String) As String
    If a <> "" Then PrimeiroDe = a Else PrimeiroDe = b
End Function

Private Function Junta(ParamArray partes() As Variant) As String
    Dim i As Long, t As String
    For i = LBound(partes) To UBound(partes)
        If Trim$(CStr(partes(i))) <> "" Then t = t & IIf(t = "", "", " | ") & Trim$(CStr(partes(i)))
    Next
    Junta = t
End Function
