Attribute VB_Name = "modCadastros"
Option Explicit
' ============================================================
' modCadastros - veiculos, motoristas, combustiveis, fornecedores e pneus
' ============================================================

' ---------------------------- CADASTRAR VEICULO ----------------------------
Public Sub SalvarVeiculo()
    Dim erros As String, root As Object, col As Collection, rec As Object, it As Variant
    Dim placa As String, tipo As String, achou As Boolean

    ExigirTexto "cv_placa", "Placa", erros
    ExigirTexto "cv_modelo", "Modelo", erros
    ExigirTexto "cv_tipo", "Tipo", erros
    ExigirNumero "cv_ano", "Ano", erros, True
    If erros = "" Then
        If NumeroTela("cv_ano") < 1950 Or NumeroTela("cv_ano") > Year(Date) + 1 Then erros = erros & "- Ano: informe um ano entre 1950 e " & (Year(Date) + 1) & "." & vbCrLf
    End If
    If MostrarErros(erros) Then Exit Sub

    placa = UCase$(TextoTela("cv_placa"))
    tipo = UCase$(TextoTela("cv_tipo"))
    Set root = AbrirBanco()
    If root Is Nothing Then Exit Sub
    If PlacaCadastrada(root, placa) Then
        MsgBox "A placa " & placa & " já está cadastrada (a comparação ignora espaços e hífens).", vbExclamation, titulo
        Exit Sub
    End If
    If Not ConfirmarGravacao("Placa: " & placa & vbCrLf & "Modelo: " & UCase$(TextoTela("cv_modelo")) & vbCrLf & "Tipo: " & tipo) Then Exit Sub

    Set col = Lista(root, "veiculos")
    Set rec = NovoRegistro()
    rec("id") = ProximoId(col, "id")
    rec("tipo_de_veiculo") = tipo
    rec("placa") = placa
    rec("modelo") = UCase$(TextoTela("cv_modelo"))
    rec("cor") = Null
    rec("ano") = CLng(NumeroTela("cv_ano"))
    rec("peso_maximo") = Null
    rec("ipva") = Null
    rec("seguro") = Null
    rec("licenciamento") = Null
    rec("seguro_obrigatorio") = Null
    rec("vencimento_de_documentacao") = Null
    rec("status") = Null
    rec("km_inicial") = Null
    rec("cidade") = IIf(TemValor("cv_cidade"), UCase$(TextoTela("cv_cidade")), Null)
    rec("status_cadastro") = "ATIVO"
    rec("registrado_em") = AgoraISO()
    col.Add rec

    ' acrescenta o tipo a lista de tipos, se ainda nao existir
    For Each it In Lista(root, "tipos_veiculo")
        If IsObject(it) Then
            If UCase$(TextoCampo(it, "tipo_de_veiculo")) = tipo Then achou = True
        End If
    Next
    If Not achou Then
        Set rec = NovoRegistro()
        rec("id") = ProximoId(Lista(root, "tipos_veiculo"), "id")
        rec("tipo_de_veiculo") = tipo
        Lista(root, "tipos_veiculo").Add rec
    End If

    If SalvarBanco(root) Then
        CarregarBanco True
        LimparTela "cv"
        MsgBox "Veículo " & placa & " cadastrado com sucesso.", vbInformation, titulo
    End If
End Sub

Public Sub LimparVeiculo()
    LimparTela "cv"
End Sub

' ---------------------------- CADASTRAR MOTORISTA ----------------------------
Public Sub SalvarMotorista()
    Dim erros As String, root As Object, col As Collection, rec As Object, it As Variant
    Dim nome As String

    ExigirTexto "cm_nome", "Nome", erros
    ExigirTexto "cm_cidade", "Cidade", erros
    If MostrarErros(erros) Then Exit Sub
    nome = UCase$(TextoTela("cm_nome"))

    Set root = AbrirBanco()
    If root Is Nothing Then Exit Sub
    For Each it In Lista(root, "motoristas")
        If IsObject(it) Then
            If UCase$(TextoCampo(it, "nome")) = nome Then
                If MsgBox("Já existe um motorista chamado " & nome & " (código " & TextoCampo(it, "id") & ")." & vbCrLf & _
                          "Cadastrar outro motorista com o mesmo nome?", vbYesNo + vbQuestion, titulo) <> vbYes Then Exit Sub
                Exit For
            End If
        End If
    Next
    If Not ConfirmarGravacao("Nome: " & nome & vbCrLf & "Cidade: " & UCase$(TextoTela("cm_cidade"))) Then Exit Sub

    Set col = Lista(root, "motoristas")
    Set rec = NovoRegistro()
    rec("id") = ProximoId(col, "id")
    rec("nome") = nome
    rec("endereco") = UCase$(TextoTela("cm_cidade"))
    rec("telefone") = Null
    rec("identidade") = Null
    rec("cpf") = Null
    rec("cnh_categoria") = Null
    rec("vencimento_cnh") = Null
    rec("status") = Null
    rec("vencimento_toxicologico") = Null
    rec("status_cadastro") = "ATIVO"
    rec("registrado_em") = AgoraISO()
    col.Add rec

    If SalvarBanco(root) Then
        CarregarBanco True
        LimparTela "cm"
        MsgBox "Motorista cadastrado com sucesso.", vbInformation, titulo
    End If
End Sub

Public Sub LimparMotorista()
    LimparTela "cm"
End Sub

' ---------------------------- CADASTRAR TIPO DE COMBUSTIVEL ----------------------------
Public Sub SalvarCombustivel()
    Dim erros As String, root As Object, col As Collection, rec As Object, it As Variant, hist As Object
    Dim tipo As String, preco As Double, existente As Object

    ExigirTexto "cc_tipo", "Tipo de combustível", erros
    ExigirNumero "cc_preco", "Valor por litro", erros, True
    If erros = "" Then
        If NumeroTela("cc_preco") <= 0 Then erros = "- Valor por litro: deve ser maior que zero." & vbCrLf
    End If
    If MostrarErros(erros) Then Exit Sub
    tipo = UCase$(TextoTela("cc_tipo"))
    preco = Round(NumeroTela("cc_preco"), 3)

    Set root = AbrirBanco()
    If root Is Nothing Then Exit Sub
    Set col = Lista(root, "combustiveis")
    For Each it In col
        If IsObject(it) Then
            If UCase$(TextoCampo(it, "combustivel")) = tipo Then Set existente = it
        End If
    Next

    If existente Is Nothing Then
        If Not ConfirmarGravacao("Novo combustível: " & tipo & vbCrLf & "Valor por litro: " & Moeda(preco)) Then Exit Sub
        Set rec = NovoRegistro()
        rec("id") = ProximoId(col, "id")
        rec("combustivel") = tipo
        rec("unidade_consumo") = "LITRO"
        col.Add rec
    Else
        If MsgBox(tipo & " já está cadastrado." & vbCrLf & vbCrLf & _
                  "Preço atual: " & IIf(IsNumeric(Campo(existente, "preco_litro")), Moeda(CDbl(Nz0(Campo(existente, "preco_litro")))), "não informado") & vbCrLf & _
                  "Novo preço: " & Moeda(preco) & vbCrLf & vbCrLf & _
                  "Atualizar o preço vigente? (os abastecimentos já lançados mantêm o preço da época)", vbYesNo + vbQuestion, titulo) <> vbYes Then Exit Sub
        Set rec = existente
    End If
    If Not rec.Exists("historico_precos") Then rec.Add "historico_precos", New Collection
    ' historico vazio mas ja havia preco: guarda o preco antigo antes do novo
    If rec("historico_precos").Count = 0 And IsNumeric(Campo(rec, "preco_litro")) And Not IsNull(Campo(rec, "preco_litro")) Then
        Set hist = NovoRegistro()
        hist("data") = Campo(rec, "preco_vigencia")
        hist("preco_litro") = CDbl(Campo(rec, "preco_litro"))
        rec("historico_precos").Add hist
    End If
    rec("preco_litro") = preco
    rec("preco_vigencia") = DataISO(Date)
    Set hist = NovoRegistro()
    hist("data") = DataISO(Date)
    hist("preco_litro") = preco
    rec("historico_precos").Add hist

    If SalvarBanco(root) Then
        CarregarBanco True
        LimparTela "cc"
        MsgBox "Combustível gravado: " & tipo & " - " & Moeda(preco) & " por litro.", vbInformation, titulo
    End If
End Sub

Private Function Nz0(ByVal v As Variant) As Variant
    If IsNull(v) Or IsEmpty(v) Then Nz0 = 0 Else Nz0 = v
End Function

Public Sub LimparCombustivel()
    LimparTela "cc"
End Sub

' ---------------------------- CADASTRAR FORNECEDOR ----------------------------
Public Sub SalvarFornecedor()
    Dim erros As String, root As Object, col As Collection, rec As Object, it As Variant
    Dim nome As String, tipo As String, chaveNome As String, lst As String

    ExigirTexto "cf_nome", "Nome", erros
    ExigirTexto "cf_tipo", "Tipo", erros
    ExigirTexto "cf_cidade", "Cidade", erros
    If MostrarErros(erros) Then Exit Sub
    nome = UCase$(TextoTela("cf_nome"))
    tipo = UCase$(TextoTela("cf_tipo"))
    If tipo = "POSTO" Then
        lst = "postos": chaveNome = "nome_do_posto"
    Else
        lst = "fornecedores": chaveNome = "nome_do_fornecedor"
    End If

    Set root = AbrirBanco()
    If root Is Nothing Then Exit Sub
    Set col = Lista(root, lst)
    For Each it In col
        If IsObject(it) Then
            If Norm(TextoCampo(it, chaveNome)) = Norm(nome) Then
                MsgBox nome & " já está cadastrado (código " & TextoCampo(it, "id") & ").", vbExclamation, titulo
                Exit Sub
            End If
        End If
    Next
    If Not ConfirmarGravacao("Nome: " & nome & vbCrLf & "Tipo: " & tipo & vbCrLf & "Cidade: " & UCase$(TextoTela("cf_cidade"))) Then Exit Sub

    Set rec = NovoRegistro()
    rec("id") = ProximoId(col, "id")
    rec(chaveNome) = nome
    rec("endereco") = UCase$(TextoTela("cf_cidade"))
    If tipo = "POSTO" Then
        rec("observacoes") = Null
    Else
        rec("observacoes") = tipo
        rec("contato") = Null
    End If
    rec("registrado_em") = AgoraISO()
    col.Add rec

    If SalvarBanco(root) Then
        CarregarBanco True
        LimparTela "cf"
        MsgBox IIf(tipo = "POSTO", "Posto", "Fornecedor") & " cadastrado com sucesso.", vbInformation, titulo
    End If
End Sub

Public Sub LimparFornecedor()
    LimparTela "cf"
End Sub

' ---------------------------- CADASTRAR PNEU ----------------------------
Public Sub SalvarPneuCadastro()
    Dim erros As String, root As Object, col As Collection, rec As Object, it As Variant
    Dim desc As String

    ExigirTexto "cp_desc", "Descrição técnica", erros
    ExigirTexto "cp_forn", "Fornecedor", erros
    If MostrarErros(erros) Then Exit Sub
    desc = UCase$(TextoTela("cp_desc"))

    Set root = AbrirBanco()
    If root Is Nothing Then Exit Sub
    Set col = Lista(root, "pneus")
    If Not ConfirmarGravacao("Pneu: " & desc & vbCrLf & "Fornecedor: " & TextoTela("cp_forn")) Then Exit Sub

    Set rec = NovoRegistro()
    rec("cod") = ProximoId(col, "cod")
    rec("identificacao_do_pneu") = desc
    rec("aro") = Null
    rec("valor_de_compra") = Null
    rec("status") = "Estoque"
    rec("ultima_acao") = Null
    rec("primeiro_km") = Null
    rec("ultimo_km") = Null
    rec("km_rodado") = Null
    rec("fornecedor") = TextoTela("cp_forn")
    rec("registrado_em") = AgoraISO()
    col.Add rec

    If SalvarBanco(root) Then
        CarregarBanco True
        LimparTela "cp"
        MsgBox "Pneu cadastrado com o código " & rec("cod") & ".", vbInformation, titulo
    End If
End Sub

Public Sub LimparPneuCadastro()
    LimparTela "cp"
End Sub
