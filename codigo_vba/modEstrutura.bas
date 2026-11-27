Attribute VB_Name = "modEstrutura"
Option Explicit
' ============================================================
' modEstrutura - cria as telas e configuracoes novas quando ainda
' nao existem: KM rodado por dia, edicao de registros e pasta
' extra de backup. Roda na abertura do arquivo; se tudo ja
' existe, nao faz nada. Plano de manutencao: telas
' PLANO_MANUTENCAO e PLANO_CONFIG (23/10/2026).
' ============================================================

Private Const LINHA_AJUDA_DOC As String = "•  Embaixo, DOCUMENTOS E CNH: vencimento do licenciamento de cada veículo (CADASTRAR VEÍCULO) e da CNH / exame toxicológico dos motoristas (CADASTRAR MOTORISTA). Amarelo a partir de 30 dias antes."

Public Sub InstalarMelhorias()
    GarantirEstrutura
    MontarInterface
End Sub

Public Sub GarantirEstrutura()
    GarantirBackupExtra
    GarantirAbaKmDiario
    GarantirAbaEdicao
    GarantirListaEdicao
    AtualizarComoUsar
    GarantirListasPlano
    GarantirAbaPlano
    GarantirAbaPlanoConfig
    GarantirTipoEdicaoPlano
    AtualizarAjudaPlano
    AtualizarAjudaPainel
    ' o botao 19 ocupa o lugar do antigo botao de backup, que tinha fundo laranja nas celulas
    Aba("PAINEL_PRINCIPAL").Range("L25:O26").Interior.Pattern = xlNone
End Sub

Private Function NomeExiste(ByVal nome As String) As Boolean
    Dim nm As Name
    On Error Resume Next
    Set nm = ThisWorkbook.Names(nome)
    NomeExiste = Not nm Is Nothing
End Function

Private Function AbaExiste(ByVal nome As String) As Boolean
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(nome)
    AbaExiste = Not ws Is Nothing
End Function

Private Sub DefinirNome(ByVal nome As String, ByVal r As Range)
    If NomeExiste(nome) Then ThisWorkbook.Names(nome).Delete
    ThisWorkbook.Names.Add Name:=nome, RefersTo:="='" & r.Worksheet.Name & "'!" & r.Address
End Sub

' ---------- formatacao padrao das telas ----------
Private Sub TituloTela(ByVal ws As Worksheet, ByVal faixa As String, ByVal texto As String)
    With ws.Range(faixa)
        .Merge
        .Value = texto
        .Font.Name = "Arial": .Font.Size = 18: .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(31, 58, 95)
        .VerticalAlignment = xlVAlignCenter
        .IndentLevel = 1
    End With
    ws.Rows(ws.Range(faixa).Row).RowHeight = 36
End Sub

Private Sub DescricaoTela(ByVal ws As Worksheet, ByVal faixa As String, ByVal texto As String, ByVal altura As Single)
    With ws.Range(faixa)
        .Merge
        .Value = texto
        .Font.Name = "Arial": .Font.Size = 10: .Font.Italic = True
        .Font.Color = RGB(102, 102, 102)
        .WrapText = True
        .VerticalAlignment = xlVAlignTop
    End With
    ws.Rows(ws.Range(faixa).Row).RowHeight = altura
End Sub

Private Sub RotuloTela(ByVal ws As Worksheet, ByVal ender As String, ByVal texto As String)
    With ws.Range(ender)
        .Value = texto
        .Font.Name = "Arial": .Font.Size = 10: .Font.Bold = True
        .Font.Color = RGB(31, 58, 95)
        .VerticalAlignment = xlVAlignCenter
    End With
End Sub

Private Sub CampoEntrada(ByVal ws As Worksheet, ByVal ender As String, ByVal nome As String)
    With ws.Range(ender)
        .Font.Name = "Arial": .Font.Size = 11
        .Interior.Color = RGB(255, 248, 220)
        .Borders.Color = RGB(200, 200, 200)
        .VerticalAlignment = xlVAlignCenter
    End With
    DefinirNome nome, ws.Range(ender)
End Sub

Private Sub SemGrade(ByVal ws As Worksheet)
    On Error Resume Next
    ws.Activate
    ActiveWindow.DisplayGridlines = False
    On Error GoTo 0
End Sub

' ---------- CONFIGURACOES: pasta extra de backup ----------
Private Sub GarantirBackupExtra()
    Dim ws As Worksheet
    If NomeExiste("cfg_backup2") Then Exit Sub
    Set ws = Aba("CONFIG")
    With ws.Range("B14")
        .Value = "Pasta extra de backup:"
        .Font.Name = "Arial": .Font.Size = 11: .Font.Bold = True
        .Font.Color = RGB(31, 58, 95)
    End With
    With ws.Range("C14:H14")
        .Merge
        .Value = "C:\Backup_Frota"
        .Font.Name = "Arial": .Font.Size = 9
        .Interior.Color = RGB(255, 248, 220)
        .Borders.Color = RGB(200, 200, 200)
    End With
    With ws.Range("C15:H15")
        .Merge
        .Value = "Cada backup (automático e manual) também é copiado para esta pasta, fora do servidor. Deixe vazio para desligar."
        .Font.Name = "Arial": .Font.Size = 8: .Font.Italic = True
        .Font.Color = RGB(102, 102, 102)
    End With
    DefinirNome "cfg_backup2", ws.Range("C14")
End Sub

' ---------- tela KM RODADO POR DIA ----------
Private Sub GarantirAbaKmDiario()
    Dim ws As Worksheet, larg As Variant, i As Long
    If AbaExiste("KM_DIARIO") Then Exit Sub
    Set ws = ThisWorkbook.Worksheets.Add(After:=Aba("HISTORICO_PLACA"))
    ws.Name = "KM_DIARIO"
    ws.Cells.Font.Name = "Arial"
    ws.Cells.Font.Size = 10
    larg = Array(18, 22, 14, 16, 14, 10, 13, 14, 20, 46)
    For i = 0 To UBound(larg)
        ws.Columns(i + 1).ColumnWidth = larg(i)
    Next
    TituloTela ws, "A2:J2", "KM RODADO POR DIA"
    DescricaoTela ws, "A3:J3", "KM rodado entre cada leitura do odômetro e a leitura seguinte mais próxima do mesmo veículo. " & _
        "Usa as leituras de INSERIR KM ATUAL e o KM informado nos abastecimentos. Quando há mais de um dia entre as leituras, " & _
        "o KM é do período inteiro e a coluna Média por dia divide pelos dias. Leituras menores que uma leitura anterior são desconsideradas.", 42
    RotuloTela ws, "B5", "Placa"
    CampoEntrada ws, "C5:D5", "kd_placa"
    ws.Range("C5:D5").Merge
    ws.Range("C5").Value = "Todas"
    With ws.Range("C5").Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:="=lst_placas_todas"
    End With
    RotuloTela ws, "B6", "Data inicial (opcional)"
    CampoEntrada ws, "C6:D6", "kd_ini"
    ws.Range("C6:D6").Merge
    RotuloTela ws, "B7", "Data final (opcional)"
    CampoEntrada ws, "C7:D7", "kd_fim"
    ws.Range("C7:D7").Merge
    ws.Range("C6:C7").NumberFormat = "dd/mm/yyyy"
    With ws.Range("A9:J9")
        .Merge
        .Value = "Escolha a placa (ou Todas), o período se quiser, e clique em GERAR."
        .Font.Bold = True: .Font.Color = RGB(31, 58, 95)
    End With
    DefinirNome "kd_resumo", ws.Range("A9")
    ws.Tab.Color = RGB(91, 75, 138)
    SemGrade ws
End Sub

' ---------- tela EDITAR / EXCLUIR REGISTRO ----------
Private Sub GarantirAbaEdicao()
    Dim ws As Worksheet, tipos() As String, i As Long
    If AbaExiste("EDITAR_REGISTRO") Then Exit Sub
    Set ws = ThisWorkbook.Worksheets.Add(After:=Aba("KM_DIARIO"))
    ws.Name = "EDITAR_REGISTRO"
    ws.Cells.Font.Name = "Arial"
    ws.Cells.Font.Size = 10
    ws.Columns("A").ColumnWidth = 2
    ws.Columns("B").ColumnWidth = 30
    ws.Columns("C").ColumnWidth = 62
    ws.Columns("D").ColumnWidth = 14
    ws.Columns("E:G").ColumnWidth = 22
    TituloTela ws, "B2:G2", "EDITAR / EXCLUIR REGISTRO"
    DescricaoTela ws, "B3:G3", "1) Escolha o tipo de registro e clique em LISTAR REGISTROS.  2) Escolha o registro no campo Registro e clique em CARREGAR.  " & _
        "3) Altere os campos amarelos e clique em SALVAR ALTERAÇÕES, ou clique em EXCLUIR REGISTRO. " & _
        "Toda alteração fica registrada, e o registro excluído fica guardado na lixeira do arquivo de dados.", 42
    RotuloTela ws, "B5", "Tipo de registro *"
    CampoEntrada ws, "C5", "ed_tipo"
    ' tipos de registro na aba LISTAS (coluna V)
    tipos = Split(TIPOS_EDICAO, ",")
    For i = 0 To UBound(tipos)
        Aba("LISTAS").Cells(i + 1, 22).Value = tipos(i)
    Next
    With ws.Range("C5").Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:="=LISTAS!$V$1:$V$" & (UBound(tipos) + 1)
    End With
    ws.Range("C5").Value = "Abastecimentos"
    RotuloTela ws, "B6", "Filtrar por placa (opcional)"
    CampoEntrada ws, "C6", "ed_placa"
    With ws.Range("C6").Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:="=lst_placas_todas"
    End With
    ws.Range("C6").Value = "Todas"
    RotuloTela ws, "B7", "Registro *"
    CampoEntrada ws, "C7", "ed_cod"
    With ws.Range("B9:G9")
        .Merge
        .Font.Bold = True: .Font.Color = RGB(31, 58, 95)
        .Value = "Escolha o tipo de registro e clique em LISTAR REGISTROS."
    End With
    DefinirNome "ed_info", ws.Range("B9")
    ' controle interno do registro carregado (coluna J oculta)
    DefinirNome "ed_lista", ws.Range("J1")
    DefinirNome "ed_chave", ws.Range("J2")
    DefinirNome "ed_codigo", ws.Range("J3")
    ws.Columns("J").Hidden = True
    ' cabecalho do formulario
    ws.Range("B11").Value = "CAMPO"
    ws.Range("C11").Value = "VALOR  (altere os campos amarelos)"
    With ws.Range("B11:D11")
        .Font.Bold = True
        .Interior.Color = RGB(221, 230, 241)
    End With
    ws.Tab.Color = RGB(23, 128, 128)
    SemGrade ws
End Sub

' lista do campo Registro: nome dinamico sobre LISTAS!U, preenchida por ListarRegistros
Private Sub GarantirListaEdicao()
    If NomeExiste("lst_edicao") Then Exit Sub
    ThisWorkbook.Names.Add Name:="lst_edicao", RefersTo:="=OFFSET(LISTAS!$U$1,0,0,MAX(1,COUNTA(LISTAS!$U:$U)),1)"
    With NR("ed_cod").Cells(1, 1).Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertInformation, Formula1:="=lst_edicao"
        .ShowError = False
    End With
End Sub

' ---------- guia COMO USAR ----------
Private Sub AtualizarComoUsar()
    Dim ws As Worksheet, linhas As Variant, i As Long
    Set ws = Aba("COMO_USAR")
    If Trim$(CStr(ws.Range("B33").Value)) <> "" Then Exit Sub
    If Left$(CStr(ws.Range("B29").Value), 30) = "•  Alguns lançamentos antigos " Then
        ws.Range("B29").Value = "•  As datas inválidas dos lançamentos antigos foram corrigidas em 22/10/2026. " & _
            "Placas não cadastradas podem ser corrigidas em EDITAR / EXCLUIR REGISTRO."
    End If
    ws.Range("B27").Copy ws.Range("B33")
    ws.Range("B33").Value = "6. EDITAR, EXCLUIR E KM POR DIA"
    linhas = Array( _
        "•  EDITAR / EXCLUIR REGISTRO (botão 18 do painel): escolha o tipo, clique em LISTAR REGISTROS, escolha o registro, clique em CARREGAR, altere e clique em SALVAR ALTERAÇÕES (ou EXCLUIR REGISTRO).", _
        "•  Ao trocar a placa de um veículo ou o nome de um motorista, posto ou fornecedor, o sistema oferece atualizar também os lançamentos ligados a ele.", _
        "•  Toda alteração e exclusão fica registrada no arquivo de dados (listas auditoria e excluidos). Um registro excluído não se perde: ele fica na lixeira do arquivo.", _
        "•  KM RODADO POR DIA (botão 17): KM entre cada leitura e a leitura seguinte mais próxima, com a média por dia. O KM dos abastecimentos também conta; leituras que não combinam com as demais aparecem no final da tela para correção.", _
        "•  Abastecimento repetido (mesma placa, data e valor) pede confirmação antes de gravar.", _
        "•  Backups: além da pasta backups, cada cópia também vai para a pasta extra indicada em CONFIGURAÇÕES (padrão C:\Backup_Frota).")
    For i = 0 To UBound(linhas)
        ws.Range("B28").Copy ws.Range("B" & (34 + i))
        ws.Range("B" & (34 + i)).Value = linhas(i)
        ws.Rows(34 + i).RowHeight = 25.5
    Next
End Sub

' ---------- PLANO DE MANUTENCAO: listas das caixas de selecao ----------
' LISTAS!W grupos, X itens, Y filtro de grupo (preenchidas por modPlano.AtualizarListasPlano),
' Z opcoes do campo Mostrar, AA unidades, AB SIM/NAO
Private Sub GarantirListasPlano()
    Dim wsL As Worksheet, root As Object
    Set wsL = Aba("LISTAS")
    If Trim$(CStr(wsL.Range("Z1").Value)) = "" Then
        wsL.Range("Z1").Value = MOSTRAR_TODOS
        wsL.Range("Z2").Value = MOSTRAR_ALERTA
        wsL.Range("Z3").Value = MOSTRAR_SEMREG
        wsL.Range("AA1").Value = "km"
        wsL.Range("AA2").Value = "horas"
        wsL.Range("AB1").Value = "SIM"
        wsL.Range("AB2").Value = "NÃO"
    End If
    If Not NomeExiste("lst_pm_grupos") Then ThisWorkbook.Names.Add Name:="lst_pm_grupos", RefersTo:="=OFFSET(LISTAS!$W$1,0,0,MAX(1,COUNTA(LISTAS!$W:$W)),1)"
    If Not NomeExiste("lst_pm_itens") Then ThisWorkbook.Names.Add Name:="lst_pm_itens", RefersTo:="=OFFSET(LISTAS!$X$1,0,0,MAX(1,COUNTA(LISTAS!$X:$X)),1)"
    If Not NomeExiste("lst_pm_filtro") Then ThisWorkbook.Names.Add Name:="lst_pm_filtro", RefersTo:="=OFFSET(LISTAS!$Y$1,0,0,MAX(1,COUNTA(LISTAS!$Y:$Y)),1)"
    If Not NomeExiste("lst_pm_mostrar") Then ThisWorkbook.Names.Add Name:="lst_pm_mostrar", RefersTo:="=LISTAS!$Z$1:$Z$3"
    If Trim$(CStr(wsL.Range("AA3").Value)) = "" Then wsL.Range("AA3").Value = "meses"
    ThisWorkbook.Names.Add Name:="lst_pm_unidades", RefersTo:="=LISTAS!$AA$1:$AA$3"
    If Not NomeExiste("lst_pm_simnao") Then ThisWorkbook.Names.Add Name:="lst_pm_simnao", RefersTo:="=LISTAS!$AB$1:$AB$2"
    If Trim$(CStr(wsL.Range("W1").Value)) = "" Then
        Set root = AbrirBanco(False)
        If Not root Is Nothing Then AtualizarListasPlano root
    End If
End Sub

Private Sub ListaNaCelula(ByVal r As Range, ByVal f As String, ByVal soDaLista As Boolean)
    With r.Validation
        .Delete
        If soDaLista Then
            .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:=f
        Else
            .Add Type:=xlValidateList, AlertStyle:=xlValidAlertInformation, Formula1:=f
            .ShowError = False
        End If
    End With
End Sub

' ---------- tela PLANO DE MANUTENCAO ----------
Private Sub GarantirAbaPlano()
    Dim ws As Worksheet, larg As Variant, i As Long
    If AbaExiste("PLANO_MANUTENCAO") Then Exit Sub
    Set ws = ThisWorkbook.Worksheets.Add(After:=Aba("EDITAR_REGISTRO"))
    ws.Name = "PLANO_MANUTENCAO"
    ws.Cells.Font.Name = "Arial"
    ws.Cells.Font.Size = 10
    larg = Array(15, 13, 36, 11, 12, 13, 13, 13, 11, 12, 17, 60)
    For i = 0 To UBound(larg)
        ws.Columns(i + 1).ColumnWidth = larg(i)
    Next
    TituloTela ws, "A2:L2", "PLANO DE MANUTENÇÃO POR KM"
    DescricaoTela ws, "A3:L3", "Para cada veículo, os itens do plano do seu grupo (caminhão, ônibus, caminhonete...): quando foi a última troca, " & _
        "com quantos KM (ou horas, nas máquinas), quando vence a próxima e quanto falta. A última troca vem das revisões e manutenções lançadas " & _
        "e das trocas registradas aqui. PRÓXIMO = falta até 10% do intervalo. Os grupos e os itens são definidos em CONFIGURAR PLANO.", 42
    RotuloTela ws, "A5", "Grupo"
    CampoEntrada ws, "B5:C5", "pm_grupo"
    ws.Range("B5:C5").Merge
    ws.Range("B5").Value = "Todos"
    ListaNaCelula ws.Range("B5"), "=lst_pm_filtro", True
    RotuloTela ws, "A6", "Placa"
    CampoEntrada ws, "B6:C6", "pm_placa"
    ws.Range("B6:C6").Merge
    ws.Range("B6").Value = "Todas"
    ListaNaCelula ws.Range("B6"), "=lst_placas_todas", True
    RotuloTela ws, "A7", "Mostrar"
    CampoEntrada ws, "B7:C7", "pm_mostrar"
    ws.Range("B7:C7").Merge
    ws.Range("B7").Value = MOSTRAR_TODOS
    ListaNaCelula ws.Range("B7"), "=lst_pm_mostrar", True

    ' registrar uma troca ja feita, sem valor
    With ws.Range("A9:K9")
        .Interior.Color = RGB(221, 230, 241)
        .Font.Bold = True
        .Font.Color = RGB(31, 58, 95)
    End With
    ws.Range("A9").Value = "REGISTRAR UMA TROCA JÁ FEITA (só para o plano começar a contar - o custo continua sendo lançado em INSERIR REVISÃO ou INSERIR MANUTENÇÃO)"
    RotuloTela ws, "A10", "Placa *"
    RotuloTela ws, "B10", "Item *"
    RotuloTela ws, "D10", "Data da troca *"
    RotuloTela ws, "F10", "KM / horas *"
    RotuloTela ws, "G10", "Observação"
    CampoEntrada ws, "A11", "pm_rg_placa"
    ListaNaCelula ws.Range("A11"), "=lst_placas", True
    CampoEntrada ws, "B11:C11", "pm_rg_item"
    ws.Range("B11:C11").Merge
    ListaNaCelula ws.Range("B11"), "=lst_pm_itens", True
    CampoEntrada ws, "D11:E11", "pm_rg_data"
    ws.Range("D11:E11").Merge
    ws.Range("D11").NumberFormat = "dd/mm/yyyy"
    ws.Range("D11").Value = Date
    CampoEntrada ws, "F11", "pm_rg_km"
    ws.Range("F11").NumberFormat = "#,##0"
    CampoEntrada ws, "G11:J11", "pm_rg_obs"
    ws.Range("G11:J11").Merge
    ws.Rows(11).RowHeight = 20

    With ws.Range("A12:L12")
        .Merge
        .Value = "Clique em GERAR."
        .Font.Bold = True: .Font.Color = RGB(31, 58, 95)
    End With
    DefinirNome "pm_resumo", ws.Range("A12")
    DefinirNome "ini_plano_manutencao", ws.Range("A" & PM_INI)
    ws.Rows(PM_INI).RowHeight = 27
    ws.Tab.Color = RGB(192, 57, 43)
    SemGrade ws
End Sub

' ---------- tela CONFIGURAR PLANO ----------
Private Sub GarantirAbaPlanoConfig()
    Dim ws As Worksheet, larg As Variant, i As Long, cab As Variant
    If AbaExiste("PLANO_CONFIG") Then Exit Sub
    Set ws = ThisWorkbook.Worksheets.Add(After:=Aba("PLANO_MANUTENCAO"))
    ws.Name = "PLANO_CONFIG"
    ws.Cells.Font.Name = "Arial"
    ws.Cells.Font.Size = 10
    larg = Array(18, 34, 16, 3, 16, 40, 11, 9, 70, 8)
    For i = 0 To UBound(larg)
        ws.Columns(i + 1).ColumnWidth = larg(i)
    Next
    TituloTela ws, "A2:J2", "CONFIGURAR PLANO DE MANUTENÇÃO"
    DescricaoTela ws, "A3:J3", "À esquerda, o grupo de cada veículo (SEM PLANO = fica fora do plano). À direita, os itens de cada grupo: de quantos em quantos KM " & _
        "(ou horas) é feito e as palavras usadas para achar a última troca nas revisões e manutenções (separadas por ponto e vírgula; basta o começo da palavra, " & _
        "sem acento). Para incluir um item, preencha uma linha amarela vazia; para tirar, apague a linha ou mude Ativo para NÃO. Clique em SALVAR PLANO no final.", 54
    With ws.Range("E5:J5")
        .Merge
        .Font.Italic = True: .Font.Color = RGB(102, 102, 102)
    End With
    DefinirNome "pc_info", ws.Range("E5")
    With ws.Range("A7:C7")
        .Merge
        .Value = "GRUPO DE CADA VEÍCULO"
    End With
    With ws.Range("E7:J7")
        .Merge
        .Value = "ITENS DO PLANO POR GRUPO"
    End With
    With ws.Range("A7:J7")
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
    End With
    ws.Range("A7:C7").Interior.Color = RGB(31, 58, 95)
    ws.Range("E7:J7").Interior.Color = RGB(31, 58, 95)
    cab = Array("Placa", "Tipo / modelo", "Grupo", "", "Grupo", "Item", "A cada", "Unidade", "Palavras para achar a última troca no histórico", "Ativo")
    For i = 0 To UBound(cab)
        ws.Cells(8, i + 1).Value = cab(i)
    Next
    With ws.Range("A8:C8,E8:J8")
        .Font.Bold = True
        .Interior.Color = RGB(221, 230, 241)
    End With
    ListaNaCelula ws.Range("C9:C400"), "=lst_pm_grupos", True
    ListaNaCelula ws.Range("E9:E400"), "=lst_pm_grupos", False
    ListaNaCelula ws.Range("H9:H400"), "=lst_pm_unidades", True
    ListaNaCelula ws.Range("J9:J400"), "=lst_pm_simnao", True
    ws.Tab.Color = RGB(192, 57, 43)
    SemGrade ws
End Sub

' ---------- EDITAR REGISTRO: tipo "Trocas do plano" ----------
Private Sub GarantirTipoEdicaoPlano()
    Dim tipos() As String, i As Long, ws As Worksheet
    tipos = Split(TIPOS_EDICAO, ",")
    If CStr(Aba("LISTAS").Cells(UBound(tipos) + 1, 22).Value) = tipos(UBound(tipos)) Then Exit Sub
    For i = 0 To UBound(tipos)
        Aba("LISTAS").Cells(i + 1, 22).Value = tipos(i)
    Next
    Set ws = Aba("EDITAR_REGISTRO")
    ws.Activate
    ListaNaCelula NR("ed_tipo").Cells(1, 1), "=LISTAS!$V$1:$V$" & (UBound(tipos) + 1), True
End Sub

' ---------- guia COMO USAR: plano de manutencao ----------
Private Sub AtualizarAjudaPlano()
    Dim ws As Worksheet, linhas As Variant, i As Long
    Set ws = Aba("COMO_USAR")
    If Trim$(CStr(ws.Range("B41").Value)) <> "" Then Exit Sub
    ws.Range("B33").Copy ws.Range("B41")
    ws.Range("B41").Value = "7. PLANO DE MANUTENÇÃO POR KM"
    linhas = Array( _
        "•  PLANO DE MANUTENÇÃO (botão 19 do painel): mostra, para cada veículo, os itens do plano do seu grupo, a última troca, a próxima e quanto falta. VENCIDO = já passou do KM; PRÓXIMO = falta até 10% do intervalo.", _
        "•  A última troca é achada sozinha nas revisões e manutenções lançadas, pelas palavras do item (ex.: OLEO DO MOTOR). Sem KM no lançamento, vale a leitura de KM mais próxima da data.", _
        "•  Para começar a contar um item sem histórico, use REGISTRAR UMA TROCA JÁ FEITA na própria tela (placa, item, data e KM); escolha (TODOS OS ITENS DO GRUPO) para marcar o ponto de partida de todos os itens de uma vez. O custo continua sendo lançado em INSERIR REVISÃO ou INSERIR MANUTENÇÃO.", _
        "•  Ao lançar uma revisão, informe o KM e descreva o que foi trocado (ex.: troca de óleo do motor e filtro de ar): assim o plano reconhece a troca.", _
        "•  CONFIGURAR PLANO: escolha o grupo de cada veículo (veículo novo aparece sem grupo) e ajuste os itens e intervalos de cada grupo. Máquinas contam por horas (horímetro).", _
        "•  Troca registrada errada: corrija ou exclua em EDITAR / EXCLUIR REGISTRO, tipo Trocas do plano.")
    For i = 0 To UBound(linhas)
        ws.Range("B34").Copy ws.Range("B" & (42 + i))
        ws.Range("B" & (42 + i)).Value = linhas(i)
        ws.Rows(42 + i).RowHeight = 25.5
    Next
End Sub

' ---------- guia COMO USAR: avisos no painel ----------
Private Sub AtualizarAjudaPainel()
    Dim ws As Worksheet, linhas As Variant, i As Long
    Set ws = Aba("COMO_USAR")
    If Trim$(CStr(ws.Range("B49").Value)) <> "" Then
        ' versao anterior da ajuda (sem o quadro de documentos): acrescenta so a ultima linha
        If Trim$(CStr(ws.Range("B54").Value)) = "" Then
            ws.Range("B34").Copy ws.Range("B54")
            ws.Range("B54").Value = LINHA_AJUDA_DOC
            ws.Rows(54).RowHeight = 25.5
        End If
        Exit Sub
    End If
    ws.Range("B33").Copy ws.Range("B49")
    ws.Range("B49").Value = "8. AVISOS NO PAINEL"
    linhas = Array( _
        "•  Abaixo dos botões do painel aparecem os 10 veículos mais urgentes em três quadros: revisões, pneus e alinhamento/balanceamento. Vermelho = vencido; amarelo = próximo; verde = em dia.", _
        "•  Revisões: o item do plano mais perto de vencer em cada veículo. Pneus: os pneus em uso lançados em INSERIR PNEUS, pelo KM previsto para a troca.", _
        "•  Alinhamento e balanceamento é controlado por tempo (a cada 2 meses). Em CONFIGURAR PLANO, a unidade meses vale para qualquer item que deva ser feito por tempo.", _
        "•  Os quadros são atualizados sempre que os dados são carregados (ao abrir o arquivo, em ATUALIZAR DADOS e depois de cada lançamento).", _
        LINHA_AJUDA_DOC)
    For i = 0 To UBound(linhas)
        ws.Range("B34").Copy ws.Range("B" & (50 + i))
        ws.Range("B" & (50 + i)).Value = linhas(i)
        ws.Rows(50 + i).RowHeight = 25.5
    Next
End Sub
