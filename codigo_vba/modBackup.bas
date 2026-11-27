Attribute VB_Name = "modBackup"
Option Explicit
' ============================================================
' modBackup - copias de seguranca e recuperacao
' As copias ficam na pasta "backups", ao lado do arquivo JSON.
' ============================================================

Public Function PastaBackups() As String
    Dim p As String
    p = PastaBanco() & Application.PathSeparator & "backups"
    If Len(Dir$(p, vbDirectory)) = 0 Then MkDir p
    PastaBackups = p
End Function

' pasta extra (fora do servidor) indicada em CONFIGURACOES; vazia = desligada
Public Function PastaBackupExtra() As String
    Dim c As String
    On Error Resume Next
    c = Trim$(CStr(NR("cfg_backup2").Cells(1, 1).Value))
    If c = "" Then Exit Function
    If Right$(c, 1) = Application.PathSeparator Then c = Left$(c, Len(c) - 1)
    CriarPasta c
    If Len(Dir$(c, vbDirectory)) > 0 Then PastaBackupExtra = c
End Function

Private Sub CriarPasta(ByVal c As String)
    Dim partes() As String, i As Long, atual As String
    On Error Resume Next
    If Len(Dir$(c, vbDirectory)) > 0 Then Exit Sub
    partes = Split(c, Application.PathSeparator)
    atual = partes(0)
    For i = 1 To UBound(partes)
        atual = atual & Application.PathSeparator & partes(i)
        If Len(Dir$(atual, vbDirectory)) = 0 Then MkDir atual
    Next
End Sub

' copia o arquivo para a pasta extra com o mesmo nome (se sobrescrever = False, so quando ainda nao existe)
Private Sub CopiarParaExtra(ByVal arquivo As String, ByVal sobrescrever As Boolean)
    Dim extra As String, destino As String
    On Error Resume Next
    extra = PastaBackupExtra()
    If extra = "" Then Exit Sub
    destino = extra & Application.PathSeparator & Mid$(arquivo, InStrRev(arquivo, Application.PathSeparator) + 1)
    If sobrescrever Or Not ArquivoExiste(destino) Then FileCopy arquivo, destino
End Sub

Public Sub BackupDiario()
    ' uma copia automatica por dia, feita antes da primeira gravacao do dia
    Dim f As String, destino As String
    On Error Resume Next
    f = CaminhoBanco()
    If Not ArquivoExiste(f) Then Exit Sub
    destino = PastaBackups() & Application.PathSeparator & "controle_de_frota_" & Format$(Date, "yyyy-mm-dd") & "_automatico.json"
    If Not ArquivoExiste(destino) Then FileCopy f, destino
    If ArquivoExiste(destino) Then CopiarParaExtra destino, False
End Sub

Public Function CriarBackup() As String
    Dim f As String, destino As String
    f = CaminhoBanco()
    If Not ArquivoExiste(f) Then Exit Function
    destino = PastaBackups() & Application.PathSeparator & "controle_de_frota_" & Format$(Now, "yyyy-mm-dd_hh\hnn\mss\s") & ".json"
    FileCopy f, destino
    CopiarParaExtra destino, True
    CriarBackup = destino
End Function

Public Sub FazerBackup()
    Dim destino As String
    On Error GoTo falha
    destino = CriarBackup()
    If destino = "" Then
        MsgBox "Arquivo de dados não encontrado: " & CaminhoBanco(), vbExclamation, titulo
    Else
        MsgBox "Backup criado com sucesso:" & vbCrLf & vbCrLf & destino & _
               IIf(PastaBackupExtra() <> "", vbCrLf & vbCrLf & "Cópia extra em: " & PastaBackupExtra(), ""), vbInformation, titulo
    End If
    Exit Sub
falha:
    MsgBox "Não foi possível criar o backup: " & Err.Description, vbCritical, titulo
End Sub

Public Sub RestaurarBackup()
    Dim fd As Object, origem As String, teste As Object, seguranca As String
    Set fd = Application.FileDialog(3)
    With fd
        .Title = "Escolha o backup que deseja restaurar"
        .AllowMultiSelect = False
        .Filters.Clear
        .Filters.Add "Arquivo JSON", "*.json"
        On Error Resume Next
        .InitialFileName = PastaBackups() & Application.PathSeparator
        On Error GoTo 0
        If .Show <> -1 Then Exit Sub
        origem = .SelectedItems(1)
    End With
    On Error GoTo falha
    Set teste = JsonParse(LerArquivoUTF8(origem))
    If Not teste.Exists("veiculos") Then
        MsgBox "Este arquivo não parece ser um banco da Gestão de Frota (não tem a lista de veículos).", vbExclamation, titulo
        Exit Sub
    End If
    If MsgBox("Restaurar o backup abaixo?" & vbCrLf & vbCrLf & origem & vbCrLf & vbCrLf & _
              "Os dados atuais serão substituídos. Antes disso, uma cópia dos dados atuais será guardada na pasta de backups.", _
              vbYesNo + vbExclamation, titulo) <> vbYes Then Exit Sub
    seguranca = CriarBackup()
    FileCopy origem, CaminhoBanco()
    CarregarBanco True
    MsgBox "Backup restaurado." & vbCrLf & vbCrLf & "Cópia dos dados anteriores: " & seguranca, vbInformation, titulo
    Exit Sub
falha:
    MsgBox "Não foi possível restaurar: " & Err.Description, vbCritical, titulo
End Sub
