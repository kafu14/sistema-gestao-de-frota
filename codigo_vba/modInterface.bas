Attribute VB_Name = "modInterface"
Option Explicit
' ============================================================
' modInterface - abertura do arquivo, botoes e navegacao
' Os botoes sao recriados toda vez que o arquivo abre.
' ============================================================

Public Sub Auto_Open()
    Dim problemas As String
    On Error Resume Next
    Application.ScreenUpdating = False
    GarantirEstrutura
    If Err.Number <> 0 Then problemas = problemas & "- telas novas: " & Err.Description & vbCrLf: Err.Clear
    MontarInterface
    If Err.Number <> 0 Then problemas = problemas & "- botões: " & Err.Description & vbCrLf: Err.Clear
    NR("aviso_macros").EntireRow.Hidden = True
    PreencherDatas
    Application.ScreenUpdating = True
    On Error GoTo 0
    If problemas <> "" Then
        MsgBox "Alguns itens da tela não puderam ser preparados:" & vbCrLf & vbCrLf & problemas & vbCrLf & _
               "Os dados não foram afetados. Se o problema continuar, feche e abra o arquivo de novo.", vbExclamation, titulo
    End If
    CarregarBanco True
    Aba("PAINEL_PRINCIPAL").Activate
    Aba("PAINEL_PRINCIPAL").Range("A1").Select
End Sub

Public Sub MontarInterface()
    Botao "PAINEL_PRINCIPAL", "btn_pnl_atualizar", "G6:H7", "ATUALIZAR DADOS", "AtualizarDados", RGB(31, 111, 178), 9
    Botao "PAINEL_PRINCIPAL", "btn_pnl_01", "B15:E16", "1. INSERIR KM ATUAL", "Ir_INSERIR_KM", RGB(31, 111, 178), 10
    Botao "PAINEL_PRINCIPAL", "btn_pnl_02", "B17:E18", "2. INSERIR ABASTECIMENTO", "Ir_INSERIR_ABASTECIMENTO", RGB(31, 111, 178), 10
    Botao "PAINEL_PRINCIPAL", "btn_pnl_03", "B19:E20", "3. INSERIR MANUTENÇÃO", "Ir_INSERIR_MANUTENCAO", RGB(31, 111, 178), 10
    Botao "PAINEL_PRINCIPAL", "btn_pnl_04", "B21:E22", "4. INSERIR PNEUS", "Ir_INSERIR_PNEUS", RGB(31, 111, 178), 10
    Botao "PAINEL_PRINCIPAL", "btn_pnl_05", "B23:E24", "5. INSERIR REVISÃO", "Ir_INSERIR_REVISAO", RGB(31, 111, 178), 10
    Botao "PAINEL_PRINCIPAL", "btn_pnl_06", "G15:J16", "6. CADASTRAR VEÍCULO", "Ir_CAD_VEICULO", RGB(46, 139, 87), 10
    Botao "PAINEL_PRINCIPAL", "btn_pnl_07", "G17:J18", "7. CADASTRAR MOTORISTA", "Ir_CAD_MOTORISTA", RGB(46, 139, 87), 10
    Botao "PAINEL_PRINCIPAL", "btn_pnl_08", "G19:J20", "8. CADASTRAR TIPO DE COMBUSTÍVEL", "Ir_CAD_COMBUSTIVEL", RGB(46, 139, 87), 10
    Botao "PAINEL_PRINCIPAL", "btn_pnl_09", "G21:J22", "9. CADASTRAR FORNECEDOR", "Ir_CAD_FORNECEDOR", RGB(46, 139, 87), 10
    Botao "PAINEL_PRINCIPAL", "btn_pnl_10", "G23:J24", "10. CADASTRAR PNEU", "Ir_CAD_PNEU", RGB(46, 139, 87), 10
    Botao "PAINEL_PRINCIPAL", "btn_pnl_11", "L15:O16", "11. CONSULTAR VEÍCULOS", "Ir_CONS_VEICULOS", RGB(91, 75, 138), 10
    Botao "PAINEL_PRINCIPAL", "btn_pnl_12", "L17:O18", "12. CONSULTAR MOTORISTAS", "Ir_CONS_MOTORISTAS", RGB(91, 75, 138), 10
    Botao "PAINEL_PRINCIPAL", "btn_pnl_13", "L19:O20", "13. CONSULTAR LANÇAMENTOS", "Ir_CONS_LANCAMENTOS", RGB(91, 75, 138), 10
    Botao "PAINEL_PRINCIPAL", "btn_pnl_14", "L21:O22", "14. CONSULTAR HISTÓRICO POR PLACA", "Ir_HISTORICO_PLACA", RGB(91, 75, 138), 10
    Botao "PAINEL_PRINCIPAL", "btn_pnl_15", "L23:O24", "15. GERAR RELATÓRIOS", "Ir_RELATORIOS", RGB(91, 75, 138), 10
    Botao "PAINEL_PRINCIPAL", "btn_pnl_16", "L28:O28", "16. FAZER BACKUP DOS DADOS", "FazerBackup", RGB(217, 130, 43), 8
    Botao "PAINEL_PRINCIPAL", "btn_pnl_19", "L25:O26", "19. PLANO DE MANUTENÇÃO", "Ir_PLANO_MANUTENCAO", RGB(192, 57, 43), 10
    Botao "PAINEL_PRINCIPAL", "btn_pnl_17", "B25:E26", "17. KM RODADO POR DIA", "Ir_KM_DIARIO", RGB(91, 75, 138), 10
    Botao "PAINEL_PRINCIPAL", "btn_pnl_18", "G25:J26", "18. EDITAR / EXCLUIR REGISTRO", "Ir_EDITAR_REGISTRO", RGB(23, 128, 128), 10
    Botao "PAINEL_PRINCIPAL", "btn_pnl_config", "B28:E28", "CONFIGURAÇÕES (pasta do JSON, backup)", "Ir_CONFIG", RGB(108, 122, 137), 8
    Botao "PAINEL_PRINCIPAL", "btn_pnl_ajuda", "G28:J28", "COMO USAR", "Ir_COMO_USAR", RGB(108, 122, 137), 8
    Botao "INSERIR_KM", "btn_km_topo_voltar", "H1:H1", "« PAINEL", "Ir_PAINEL_PRINCIPAL", RGB(31, 58, 95), 8
    Botao "INSERIR_KM", "btn_km_salvar", "D13:E14", "SALVAR", "SalvarKM", RGB(46, 139, 87), 11
    Botao "INSERIR_KM", "btn_km_limpar", "F13:F14", "LIMPAR", "LimparKM", RGB(128, 128, 128), 10
    Botao "INSERIR_KM", "btn_km_voltar", "G13:H14", "VOLTAR AO PAINEL", "Ir_PAINEL_PRINCIPAL", RGB(31, 58, 95), 10
    Botao "INSERIR_ABASTECIMENTO", "btn_ab_topo_voltar", "H1:H1", "« PAINEL", "Ir_PAINEL_PRINCIPAL", RGB(31, 58, 95), 8
    Botao "INSERIR_ABASTECIMENTO", "btn_ab_salvar", "D19:E20", "SALVAR", "SalvarAbastecimento", RGB(46, 139, 87), 11
    Botao "INSERIR_ABASTECIMENTO", "btn_ab_limpar", "F19:F20", "LIMPAR", "LimparAbastecimento", RGB(128, 128, 128), 10
    Botao "INSERIR_ABASTECIMENTO", "btn_ab_voltar", "G19:H20", "VOLTAR AO PAINEL", "Ir_PAINEL_PRINCIPAL", RGB(31, 58, 95), 10
    Botao "INSERIR_MANUTENCAO", "btn_mn_topo_voltar", "H1:H1", "« PAINEL", "Ir_PAINEL_PRINCIPAL", RGB(31, 58, 95), 8
    Botao "INSERIR_MANUTENCAO", "btn_mn_salvar", "D20:E21", "SALVAR", "SalvarManutencao", RGB(46, 139, 87), 11
    Botao "INSERIR_MANUTENCAO", "btn_mn_limpar", "F20:F21", "LIMPAR", "LimparManutencao", RGB(128, 128, 128), 10
    Botao "INSERIR_MANUTENCAO", "btn_mn_voltar", "G20:H21", "VOLTAR AO PAINEL", "Ir_PAINEL_PRINCIPAL", RGB(31, 58, 95), 10
    Botao "INSERIR_PNEUS", "btn_pn_topo_voltar", "H1:H1", "« PAINEL", "Ir_PAINEL_PRINCIPAL", RGB(31, 58, 95), 8
    Botao "INSERIR_PNEUS", "btn_pn_salvar", "D17:E18", "SALVAR", "SalvarPneuLancamento", RGB(46, 139, 87), 11
    Botao "INSERIR_PNEUS", "btn_pn_limpar", "F17:F18", "LIMPAR", "LimparPneuLancamento", RGB(128, 128, 128), 10
    Botao "INSERIR_PNEUS", "btn_pn_voltar", "G17:H18", "VOLTAR AO PAINEL", "Ir_PAINEL_PRINCIPAL", RGB(31, 58, 95), 10
    Botao "INSERIR_REVISAO", "btn_rv_topo_voltar", "H1:H1", "« PAINEL", "Ir_PAINEL_PRINCIPAL", RGB(31, 58, 95), 8
    Botao "INSERIR_REVISAO", "btn_rv_salvar", "D18:E19", "SALVAR", "SalvarRevisao", RGB(46, 139, 87), 11
    Botao "INSERIR_REVISAO", "btn_rv_limpar", "F18:F19", "LIMPAR", "LimparRevisao", RGB(128, 128, 128), 10
    Botao "INSERIR_REVISAO", "btn_rv_voltar", "G18:H19", "VOLTAR AO PAINEL", "Ir_PAINEL_PRINCIPAL", RGB(31, 58, 95), 10
    Botao "CAD_VEICULO", "btn_cv_topo_voltar", "H1:H1", "« PAINEL", "Ir_PAINEL_PRINCIPAL", RGB(31, 58, 95), 8
    Botao "CAD_VEICULO", "btn_cv_salvar", "D13:E14", "SALVAR", "SalvarVeiculo", RGB(46, 139, 87), 11
    Botao "CAD_VEICULO", "btn_cv_limpar", "F13:F14", "LIMPAR", "LimparVeiculo", RGB(128, 128, 128), 10
    Botao "CAD_VEICULO", "btn_cv_voltar", "G13:H14", "VOLTAR AO PAINEL", "Ir_PAINEL_PRINCIPAL", RGB(31, 58, 95), 10
    Botao "CAD_MOTORISTA", "btn_cm_topo_voltar", "H1:H1", "« PAINEL", "Ir_PAINEL_PRINCIPAL", RGB(31, 58, 95), 8
    Botao "CAD_MOTORISTA", "btn_cm_salvar", "D10:E11", "SALVAR", "SalvarMotorista", RGB(46, 139, 87), 11
    Botao "CAD_MOTORISTA", "btn_cm_limpar", "F10:F11", "LIMPAR", "LimparMotorista", RGB(128, 128, 128), 10
    Botao "CAD_MOTORISTA", "btn_cm_voltar", "G10:H11", "VOLTAR AO PAINEL", "Ir_PAINEL_PRINCIPAL", RGB(31, 58, 95), 10
    Botao "CAD_COMBUSTIVEL", "btn_cc_topo_voltar", "H1:H1", "« PAINEL", "Ir_PAINEL_PRINCIPAL", RGB(31, 58, 95), 8
    Botao "CAD_COMBUSTIVEL", "btn_cc_salvar", "D10:E11", "SALVAR", "SalvarCombustivel", RGB(46, 139, 87), 11
    Botao "CAD_COMBUSTIVEL", "btn_cc_limpar", "F10:F11", "LIMPAR", "LimparCombustivel", RGB(128, 128, 128), 10
    Botao "CAD_COMBUSTIVEL", "btn_cc_voltar", "G10:H11", "VOLTAR AO PAINEL", "Ir_PAINEL_PRINCIPAL", RGB(31, 58, 95), 10
    Botao "CAD_FORNECEDOR", "btn_cf_topo_voltar", "H1:H1", "« PAINEL", "Ir_PAINEL_PRINCIPAL", RGB(31, 58, 95), 8
    Botao "CAD_FORNECEDOR", "btn_cf_salvar", "D12:E13", "SALVAR", "SalvarFornecedor", RGB(46, 139, 87), 11
    Botao "CAD_FORNECEDOR", "btn_cf_limpar", "F12:F13", "LIMPAR", "LimparFornecedor", RGB(128, 128, 128), 10
    Botao "CAD_FORNECEDOR", "btn_cf_voltar", "G12:H13", "VOLTAR AO PAINEL", "Ir_PAINEL_PRINCIPAL", RGB(31, 58, 95), 10
    Botao "CAD_PNEU", "btn_cp_topo_voltar", "H1:H1", "« PAINEL", "Ir_PAINEL_PRINCIPAL", RGB(31, 58, 95), 8
    Botao "CAD_PNEU", "btn_cp_salvar", "D10:E11", "SALVAR", "SalvarPneuCadastro", RGB(46, 139, 87), 11
    Botao "CAD_PNEU", "btn_cp_limpar", "F10:F11", "LIMPAR", "LimparPneuCadastro", RGB(128, 128, 128), 10
    Botao "CAD_PNEU", "btn_cp_voltar", "G10:H11", "VOLTAR AO PAINEL", "Ir_PAINEL_PRINCIPAL", RGB(31, 58, 95), 10
    Botao "CONS_VEICULOS", "btn_Veic_xls", "A5:B6", "EXPORTAR EXCEL", "Veic_ExportarExcel", RGB(91, 75, 138), 9
    Botao "CONS_VEICULOS", "btn_Veic_csv", "C5:D6", "EXPORTAR CSV", "Veic_ExportarCSV", RGB(91, 75, 138), 9
    Botao "CONS_VEICULOS", "btn_Veic_imp", "E5:F6", "IMPRIMIR", "Veic_Imprimir", RGB(91, 75, 138), 9
    Botao "CONS_VEICULOS", "btn_Veic_voltar", "J5:L6", "VOLTAR AO PAINEL", "Ir_PAINEL_PRINCIPAL", RGB(31, 58, 95), 9
    Botao "CONS_MOTORISTAS", "btn_Mot_xls", "A5:B6", "EXPORTAR EXCEL", "Mot_ExportarExcel", RGB(91, 75, 138), 9
    Botao "CONS_MOTORISTAS", "btn_Mot_csv", "C5:D6", "EXPORTAR CSV", "Mot_ExportarCSV", RGB(91, 75, 138), 9
    Botao "CONS_MOTORISTAS", "btn_Mot_imp", "E5:F6", "IMPRIMIR", "Mot_Imprimir", RGB(91, 75, 138), 9
    Botao "CONS_MOTORISTAS", "btn_Mot_voltar", "J5:L6", "VOLTAR AO PAINEL", "Ir_PAINEL_PRINCIPAL", RGB(31, 58, 95), 9
    Botao "CONS_LANCAMENTOS", "btn_cl_pesquisar", "H5:I6", "PESQUISAR", "PesquisarLancamentos", RGB(31, 111, 178), 11
    Botao "CONS_LANCAMENTOS", "btn_cl_limpar", "J5:K6", "LIMPAR FILTROS", "LimparFiltrosLancamentos", RGB(128, 128, 128), 9
    Botao "CONS_LANCAMENTOS", "btn_cl_xls", "A9:B9", "EXPORTAR EXCEL", "Lanc_ExportarExcel", RGB(91, 75, 138), 8
    Botao "CONS_LANCAMENTOS", "btn_cl_csv", "C9:D9", "EXPORTAR CSV", "Lanc_ExportarCSV", RGB(91, 75, 138), 8
    Botao "CONS_LANCAMENTOS", "btn_cl_imp", "E9:F9", "IMPRIMIR", "Lanc_Imprimir", RGB(91, 75, 138), 8
    Botao "CONS_LANCAMENTOS", "btn_cl_voltar", "H9:K9", "VOLTAR AO PAINEL", "Ir_PAINEL_PRINCIPAL", RGB(31, 58, 95), 8
    Botao "HISTORICO_PLACA", "btn_hp_gerar", "E5:F6", "GERAR HISTÓRICO", "GerarHistorico", RGB(31, 111, 178), 10
    Botao "HISTORICO_PLACA", "btn_hp_xls", "G5:H5", "EXPORTAR EXCEL", "Hist_ExportarExcel", RGB(91, 75, 138), 8
    Botao "HISTORICO_PLACA", "btn_hp_csv", "G6:H6", "EXPORTAR CSV", "Hist_ExportarCSV", RGB(91, 75, 138), 8
    Botao "HISTORICO_PLACA", "btn_hp_imp", "I5:J6", "IMPRIMIR", "Hist_Imprimir", RGB(91, 75, 138), 9
    Botao "HISTORICO_PLACA", "btn_hp_voltar", "K5:L6", "VOLTAR AO PAINEL", "Ir_PAINEL_PRINCIPAL", RGB(31, 58, 95), 9
    Botao "RELATORIOS", "btn_rel_atualizar", "N5:O6", "ATUALIZAR", "AtualizarRelatorios", RGB(31, 111, 178), 10
    Botao "RELATORIOS", "btn_rel_imprimir", "P5:Q6", "IMPRIMIR", "Rel_Imprimir", RGB(91, 75, 138), 10
    Botao "RELATORIOS", "btn_rel_voltar", "R5:T6", "VOLTAR AO PAINEL", "Ir_PAINEL_PRINCIPAL", RGB(31, 58, 95), 10
    Botao "CONFIG", "btn_cfg_escolher", "B10:B11", "ESCOLHER ARQUIVO JSON", "BotaoEscolherArquivo", RGB(31, 111, 178), 9
    Botao "CONFIG", "btn_cfg_atualizar", "C10:D11", "ATUALIZAR DADOS", "AtualizarDados", RGB(31, 111, 178), 9
    Botao "CONFIG", "btn_cfg_backup", "E10:F11", "FAZER BACKUP", "FazerBackup", RGB(217, 130, 43), 9
    Botao "CONFIG", "btn_cfg_restaurar", "G10:H11", "RESTAURAR BACKUP", "RestaurarBackup", RGB(192, 57, 43), 9
    Botao "CONFIG", "btn_cfg_voltar", "B13:B13", "VOLTAR AO PAINEL", "Ir_PAINEL_PRINCIPAL", RGB(31, 58, 95), 9
    Botao "COMO_USAR", "btn_ajuda_voltar", "C2:C2", "« PAINEL", "Ir_PAINEL_PRINCIPAL", RGB(31, 58, 95), 8
    Botao "KM_DIARIO", "btn_kd_gerar", "E5:F6", "GERAR", "GerarKmDiario", RGB(31, 111, 178), 11
    Botao "KM_DIARIO", "btn_kd_xls", "G5:H5", "EXPORTAR EXCEL", "KmDia_ExportarExcel", RGB(91, 75, 138), 8
    Botao "KM_DIARIO", "btn_kd_csv", "G6:H6", "EXPORTAR CSV", "KmDia_ExportarCSV", RGB(91, 75, 138), 8
    Botao "KM_DIARIO", "btn_kd_imp", "I5:I6", "IMPRIMIR", "KmDia_Imprimir", RGB(91, 75, 138), 9
    Botao "KM_DIARIO", "btn_kd_limpar", "E7:F7", "LIMPAR FILTROS", "LimparKmDiario", RGB(128, 128, 128), 8
    Botao "KM_DIARIO", "btn_kd_voltar", "J5:J6", "VOLTAR AO PAINEL", "Ir_PAINEL_PRINCIPAL", RGB(31, 58, 95), 9
    Botao "EDITAR_REGISTRO", "btn_ed_listar", "E5:E6", "LISTAR REGISTROS", "ListarRegistros", RGB(31, 111, 178), 9
    Botao "EDITAR_REGISTRO", "btn_ed_carregar", "E7:E8", "CARREGAR", "CarregarRegistro", RGB(31, 111, 178), 10
    Botao "EDITAR_REGISTRO", "btn_ed_salvar", "F5:F6", "SALVAR ALTERAÇÕES", "SalvarEdicao", RGB(46, 139, 87), 9
    Botao "EDITAR_REGISTRO", "btn_ed_excluir", "F7:F8", "EXCLUIR REGISTRO", "ExcluirRegistro", RGB(192, 57, 43), 9
    Botao "EDITAR_REGISTRO", "btn_ed_limpar", "G5:G6", "LIMPAR", "LimparEdicao", RGB(128, 128, 128), 9
    Botao "EDITAR_REGISTRO", "btn_ed_voltar", "G7:G8", "VOLTAR AO PAINEL", "Ir_PAINEL_PRINCIPAL", RGB(31, 58, 95), 9
    Botao "PLANO_MANUTENCAO", "btn_pm_gerar", "D5:E6", "GERAR", "GerarPlano", RGB(31, 111, 178), 11
    Botao "PLANO_MANUTENCAO", "btn_pm_xls", "F5:G5", "EXPORTAR EXCEL", "Plano_ExportarExcel", RGB(91, 75, 138), 8
    Botao "PLANO_MANUTENCAO", "btn_pm_csv", "F6:G6", "EXPORTAR CSV", "Plano_ExportarCSV", RGB(91, 75, 138), 8
    Botao "PLANO_MANUTENCAO", "btn_pm_imp", "H5:H6", "IMPRIMIR", "Plano_Imprimir", RGB(91, 75, 138), 9
    Botao "PLANO_MANUTENCAO", "btn_pm_voltar", "I5:J6", "VOLTAR AO PAINEL", "Ir_PAINEL_PRINCIPAL", RGB(31, 58, 95), 9
    Botao "PLANO_MANUTENCAO", "btn_pm_limpar", "D7:E7", "LIMPAR FILTROS", "LimparFiltrosPlano", RGB(128, 128, 128), 8
    Botao "PLANO_MANUTENCAO", "btn_pm_config", "F7:J7", "CONFIGURAR PLANO (grupos e itens)", "Ir_PLANO_CONFIG", RGB(192, 57, 43), 8
    Botao "PLANO_MANUTENCAO", "btn_pm_registrar", "K10:K11", "REGISTRAR TROCA", "RegistrarTrocaPlano", RGB(46, 139, 87), 9
    Botao "PLANO_CONFIG", "btn_pc_salvar", "A5:A6", "SALVAR PLANO", "SalvarPlanoConfig", RGB(46, 139, 87), 10
    Botao "PLANO_CONFIG", "btn_pc_recarregar", "B5:B6", "DESFAZER (recarregar do arquivo)", "CarregarPlanoConfig", RGB(128, 128, 128), 8
    Botao "PLANO_CONFIG", "btn_pc_voltar", "C5:C6", "VOLTAR AO PLANO", "Ir_PLANO_MANUTENCAO", RGB(31, 58, 95), 9
End Sub

Private Sub Botao(ByVal nomeAba As String, ByVal nome As String, ByVal ender As String, _
                  ByVal texto As String, ByVal macro As String, ByVal cor As Long, Optional ByVal tamanho As Single = 10)
    Dim ws As Worksheet, r As Range, shp As Shape
    Set ws = Aba(nomeAba)
    On Error Resume Next
    ws.Shapes(nome).Delete
    On Error GoTo 0
    Set r = ws.Range(ender)
    Set shp = ws.Shapes.AddShape(5, r.Left + 3, r.Top + 3, r.Width - 6, r.Height - 6)
    With shp
        .Name = nome
        .OnAction = macro
        .Fill.ForeColor.RGB = cor
        .Line.Visible = msoFalse
        .Placement = xlMove
        .Shadow.Visible = msoFalse
        With .TextFrame
            .Characters.Text = texto
            .HorizontalAlignment = xlHAlignCenter
            .VerticalAlignment = xlVAlignCenter
            .MarginLeft = 2
            .MarginRight = 2
            With .Characters.Font
                .Name = "Arial"
                .Size = tamanho
                .Bold = True
                .Color = RGB(255, 255, 255)
            End With
        End With
    End With
End Sub

Private Sub Ir(ByVal nomeAba As String)
    With Aba(nomeAba)
        .Visible = xlSheetVisible
        .Activate
        .Range("A1").Select
    End With
End Sub

Public Sub Ir_CAD_COMBUSTIVEL()
    Ir "CAD_COMBUSTIVEL"
End Sub

Public Sub Ir_CAD_FORNECEDOR()
    Ir "CAD_FORNECEDOR"
End Sub

Public Sub Ir_CAD_MOTORISTA()
    Ir "CAD_MOTORISTA"
End Sub

Public Sub Ir_CAD_PNEU()
    Ir "CAD_PNEU"
End Sub

Public Sub Ir_CAD_VEICULO()
    Ir "CAD_VEICULO"
End Sub

Public Sub Ir_COMO_USAR()
    Ir "COMO_USAR"
End Sub

Public Sub Ir_CONFIG()
    Ir "CONFIG"
End Sub

Public Sub Ir_CONS_LANCAMENTOS()
    Ir "CONS_LANCAMENTOS"
End Sub

Public Sub Ir_CONS_MOTORISTAS()
    Ir "CONS_MOTORISTAS"
End Sub

Public Sub Ir_CONS_VEICULOS()
    Ir "CONS_VEICULOS"
End Sub

Public Sub Ir_HISTORICO_PLACA()
    Ir "HISTORICO_PLACA"
End Sub

Public Sub Ir_INSERIR_ABASTECIMENTO()
    Ir "INSERIR_ABASTECIMENTO"
End Sub

Public Sub Ir_INSERIR_KM()
    Ir "INSERIR_KM"
End Sub

Public Sub Ir_INSERIR_MANUTENCAO()
    Ir "INSERIR_MANUTENCAO"
End Sub

Public Sub Ir_INSERIR_PNEUS()
    Ir "INSERIR_PNEUS"
End Sub

Public Sub Ir_INSERIR_REVISAO()
    Ir "INSERIR_REVISAO"
End Sub

Public Sub Ir_PAINEL_PRINCIPAL()
    Ir "PAINEL_PRINCIPAL"
End Sub

Public Sub Ir_RELATORIOS()
    Ir "RELATORIOS"
End Sub

Public Sub Ir_KM_DIARIO()
    Ir "KM_DIARIO"
End Sub

Public Sub Ir_EDITAR_REGISTRO()
    Ir "EDITAR_REGISTRO"
End Sub

Public Sub Ir_PLANO_MANUTENCAO()
    Ir "PLANO_MANUTENCAO"
    GerarPlano
End Sub

Public Sub Ir_PLANO_CONFIG()
    Ir "PLANO_CONFIG"
    CarregarPlanoConfig
End Sub
