Attribute VB_Name = "modBanco"
Option Explicit
' ============================================================
' modBanco - ligacao entre o arquivo JSON e as abas internas
' O JSON e a unica fonte dos dados. As abas DB_* sao apenas
' uma copia de leitura, refeita a cada carga.
' ============================================================

Public Const ARQ_PADRAO As String = "controle_de_frota.json"
Public Const LINHAS_MAX As Long = 10000

' dados conferidos na ultima gravacao: a proxima AbrirBanco usa estes em vez de ler o arquivo de novo
Private cacheRoot As Object, cacheArq As String, cacheData As Date, cacheTam As Long

Public Function titulo() As String
    titulo = "Sistema de Gestão de Frota"
End Function

Public Function NR(ByVal nome As String) As Range
    Set NR = ThisWorkbook.Names(nome).RefersToRange
End Function

Public Function Aba(ByVal nome As String) As Worksheet
    Set Aba = ThisWorkbook.Worksheets(nome)
End Function

Public Function Norm(ByVal t As Variant) As String
    If IsNull(t) Or IsEmpty(t) Then Norm = "": Exit Function
    Norm = UCase$(Replace(Replace(Trim$(CStr(t)), " ", ""), "-", ""))
End Function

Public Function Campo(ByVal rec As Scripting.Dictionary, ByVal k As String) As Variant
    ' Le um campo sem criar a chave quando ela nao existe
    If rec.Exists(k) Then
        If IsObject(rec.Item(k)) Then
            Campo = Null
        Else
            Campo = rec.Item(k)
        End If
    Else
        Campo = Null
    End If
End Function

Public Function TextoCampo(ByVal rec As Scripting.Dictionary, ByVal k As String) As String
    Dim v As Variant
    v = Campo(rec, k)
    If IsNull(v) Or IsEmpty(v) Then TextoCampo = "" Else TextoCampo = Trim$(CStr(v))
End Function

Public Function CaminhoBanco() As String
    Dim c As String
    c = Trim$(CStr(NR("cfg_caminho").Value))
    If c = "" Then c = ThisWorkbook.Path & Application.PathSeparator & ARQ_PADRAO
    CaminhoBanco = c
End Function

Public Function PastaBanco() As String
    Dim c As String
    c = CaminhoBanco()
    PastaBanco = Left$(c, InStrRev(c, Application.PathSeparator) - 1)
End Function

Public Function ArquivoExiste(ByVal f As String) As Boolean
    On Error GoTo nao
    If Len(f) = 0 Then Exit Function
    If Len(Dir$(f)) = 0 Then Exit Function
    ArquivoExiste = ((GetAttr(f) And vbDirectory) = 0)
    Exit Function
nao:
    ArquivoExiste = False
End Function

Public Function EscolherArquivoBanco() As Boolean
    Dim fd As Object
    Set fd = Application.FileDialog(3)
    With fd
        .Title = "Selecione o arquivo de dados (controle_de_frota.json)"
        .AllowMultiSelect = False
        .Filters.Clear
        .Filters.Add "Arquivo JSON", "*.json"
        If .Show = -1 Then
            NR("cfg_caminho").Value = .SelectedItems(1)
            EscolherArquivoBanco = True
        End If
    End With
End Function

Public Sub BotaoEscolherArquivo()
    If EscolherArquivoBanco() Then
        CarregarBanco False
    End If
End Sub

Public Function AbrirBanco(Optional ByVal perguntar As Boolean = True) As Object
    Dim f As String
    f = CaminhoBanco()
    If Not ArquivoExiste(f) Then
        If Not perguntar Then Exit Function
        MsgBox "Não encontrei o arquivo de dados em:" & vbCrLf & f & vbCrLf & vbCrLf & _
               "Na próxima janela, selecione o arquivo controle_de_frota.json.", vbExclamation, titulo
        If Not EscolherArquivoBanco() Then Exit Function
        f = CaminhoBanco()
    End If
    On Error GoTo falha
    If Not cacheRoot Is Nothing Then
        If cacheArq = f And cacheData = FileDateTime(f) And cacheTam = FileLen(f) Then Set AbrirBanco = cacheRoot
        Set cacheRoot = Nothing
        If Not AbrirBanco Is Nothing Then Exit Function
    End If
    Set AbrirBanco = JsonParse(LerArquivoUTF8(f))
    Exit Function
falha:
    MsgBox "Não foi possível ler o arquivo de dados:" & vbCrLf & f & vbCrLf & vbCrLf & _
           Err.Description & vbCrLf & vbCrLf & "Nenhum dado foi alterado.", vbCritical, titulo
    Set AbrirBanco = Nothing
End Function

Public Function SalvarBanco(ByVal root As Object) As Boolean
    Dim f As String, tmp As String, bak As String, chk As Object, desc As String, renomeado As Boolean
    On Error GoTo falha
    f = CaminhoBanco()
    tmp = f & ".tmp"
    bak = f & ".bak"
    GravarArquivoUTF8 tmp, JsonStringify(root)
    ' confere o arquivo temporario (quantidade de registros de cada lista) antes de substituir o original
    Set chk = JsonParse(LerArquivoUTF8(tmp))
    If ResumoListas(chk) <> ResumoListas(root) Then Err.Raise vbObjectError + 50, titulo, "A conferência do arquivo gravado falhou."
    BackupDiario
    ' o original vira .bak (so renomeia, nao copia) e o temporario assume o lugar dele
    If ArquivoExiste(f) Then
        If ArquivoExiste(bak) Then Kill bak
        Name f As bak
        renomeado = True
    End If
    Name tmp As f
    Set cacheRoot = chk: cacheArq = f: cacheData = FileDateTime(f): cacheTam = FileLen(f)
    SalvarBanco = True
    Exit Function
falha:
    desc = Err.Description
    Resume desfazer
desfazer:
    ' se o original ja tinha sido renomeado, devolve-o ao lugar
    On Error Resume Next
    If renomeado And Not ArquivoExiste(f) Then Name bak As f
    On Error GoTo 0
    MsgBox "ERRO ao gravar o arquivo de dados." & vbCrLf & vbCrLf & desc & vbCrLf & vbCrLf & _
           "O lançamento NÃO foi gravado. O arquivo anterior continua preservado" & vbCrLf & _
           "(se necessário, há uma cópia em " & bak & ").", vbCritical, titulo
    SalvarBanco = False
End Function

' "chave:quantidade|..." de cada lista do arquivo, para conferir a gravacao
Private Function ResumoListas(ByVal root As Object) As String
    Dim k As Variant, t As String
    For Each k In root.Keys
        If IsObject(root.Item(k)) Then
            t = t & k & ":" & root.Item(k).Count & "|"
        Else
            t = t & k & "|"
        End If
    Next
    ResumoListas = t
End Function

Public Function Lista(ByVal root As Object, ByVal chave As String) As Collection
    If Not root.Exists(chave) Then root.Add chave, New Collection
    Set Lista = root.Item(chave)
End Function

Public Function ProximoId(ByVal col As Collection, ByVal chave As String) As Long
    Dim it As Variant, v As Variant, mx As Double
    mx = 0
    For Each it In col
        If IsObject(it) Then
            v = Campo(it, chave)
            If Not IsNull(v) Then
                If IsNumeric(v) Then
                    If CDbl(v) > mx Then mx = CDbl(v)
                End If
            End If
        End If
    Next
    ProximoId = CLng(Fix(mx)) + 1
End Function

Public Function NovoRegistro() As Object
    Set NovoRegistro = New Scripting.Dictionary
End Function

Public Function DataISO(ByVal d As Variant) As String
    DataISO = Format$(CDate(d), "yyyy-mm-dd")
End Function

Public Function AgoraISO() As String
    AgoraISO = Format$(Now, "yyyy-mm-dd hh:nn:ss")
End Function

Public Function IsoParaData(ByVal t As String, ByRef d As Date) As Boolean
    Dim a As Long, m As Long, dd As Long
    t = Trim$(t)
    If Not (t Like "####-##-##*") Then Exit Function
    a = CLng(Val(Left$(t, 4)))
    m = CLng(Val(Mid$(t, 6, 2)))
    dd = CLng(Val(Mid$(t, 9, 2)))
    If a < 1900 Or m < 1 Or m > 12 Or dd < 1 Or dd > 31 Then Exit Function
    d = DateSerial(a, m, dd)
    IsoParaData = (Month(d) = m And Day(d) = dd)
End Function

Public Function EhCampoData(ByVal k As String) As Boolean
    EhCampoData = (Left$(k, 4) = "data" Or Left$(k, 10) = "vencimento" Or k = "preco_vigencia")
End Function

Public Function ValorCelula(ByVal rec As Scripting.Dictionary, ByVal k As String) As Variant
    Dim v As Variant, d As Date
    ValorCelula = Empty
    If Not rec.Exists(k) Then Exit Function
    If IsObject(rec.Item(k)) Then Exit Function
    v = rec.Item(k)
    If IsNull(v) Or IsEmpty(v) Then Exit Function
    Select Case VarType(v)
        Case vbString
            If Len(v) = 0 Then Exit Function
            If EhCampoData(k) Then
                If IsoParaData(CStr(v), d) Then
                    ValorCelula = d
                    Exit Function
                End If
            End If
            If IsNumeric(v) Or IsDate(v) Or InStr(1, "=+-@#", Left$(v, 1), vbBinaryCompare) > 0 Then
                ValorCelula = "'" & v
            Else
                ValorCelula = v
            End If
        Case vbBoolean
            ValorCelula = IIf(v, "SIM", "NÃO")
        Case Else
            ValorCelula = v
    End Select
End Function

Private Sub PreencherAba(ByVal root As Object, ByVal chave As String, ByVal nomeAba As String, ByVal colunas As String)
    Dim ws As Worksheet, cols() As String, n As Long, m As Long, i As Long, j As Long
    Dim arr() As Variant, rec As Variant, col As Object
    Set ws = Aba(nomeAba)
    cols = Split(colunas, ",")
    m = UBound(cols) + 1
    ws.Range(ws.Cells(2, 1), ws.Cells(LINHAS_MAX, m)).ClearContents
    For j = 1 To m
        cols(j - 1) = Trim$(cols(j - 1))
        ws.Cells(1, j).Value = cols(j - 1)
    Next
    If Not root.Exists(chave) Then Exit Sub
    If Not IsObject(root.Item(chave)) Then Exit Sub
    Set col = root.Item(chave)
    n = col.Count
    If n = 0 Then Exit Sub
    If n > LINHAS_MAX - 1 Then
        MsgBox "A lista '" & chave & "' tem " & n & " registros; somente os primeiros " & (LINHAS_MAX - 1) & _
               " aparecem nas consultas. Os dados continuam completos no arquivo JSON.", vbExclamation, titulo
        n = LINHAS_MAX - 1
    End If
    ReDim arr(1 To n, 1 To m)
    i = 0
    For Each rec In col
        i = i + 1
        If i > n Then Exit For
        If IsObject(rec) Then
            For j = 1 To m
                arr(i, j) = ValorCelula(rec, cols(j - 1))
            Next
        End If
    Next
    ws.Range(ws.Cells(2, 1), ws.Cells(n + 1, m)).Value = arr
End Sub

Public Sub CarregarBanco(Optional ByVal silencioso As Boolean = False)
    Dim root As Object, sch As Range, r As Long
    Set root = AbrirBanco(True)
    If root Is Nothing Then Exit Sub
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    On Error GoTo falha
    Set sch = NR("cfg_schema")
    For r = 1 To sch.Rows.Count
        If Trim$(CStr(sch.Cells(r, 1).Value)) <> "" Then
            PreencherAba root, CStr(sch.Cells(r, 1).Value), CStr(sch.Cells(r, 2).Value), CStr(sch.Cells(r, 3).Value)
        End If
    Next
    OrdenarListas
    NR("cfg_carregado").Value = Now
    NR("cfg_caminho_atual").Value = CaminhoBanco()
continuar:
    On Error Resume Next
    Application.Calculation = xlCalculationAutomatic
    CalcularKM
    AtualizarAvisosPainel root
    AjustarGraficos
    Application.ScreenUpdating = True
    On Error GoTo 0
    If Not silencioso Then MsgBox "Dados atualizados a partir de:" & vbCrLf & CaminhoBanco(), vbInformation, titulo
    Exit Sub
falha:
    MsgBox "Erro ao montar as abas de consulta: " & Err.Description, vbCritical, titulo
    Resume continuar
End Sub

Public Sub AtualizarDados()
    CarregarBanco False
End Sub

Public Function PlacaCadastrada(ByVal root As Object, ByVal placa As String) As Boolean
    Dim it As Variant
    For Each it In Lista(root, "veiculos")
        If IsObject(it) Then
            If Norm(Campo(it, "placa")) = Norm(placa) Then PlacaCadastrada = True: Exit Function
        End If
    Next
End Function

Public Function IdMotorista(ByVal root As Object, ByVal nome As String) As Variant
    Dim it As Variant
    IdMotorista = Null
    For Each it In Lista(root, "motoristas")
        If IsObject(it) Then
            If UCase$(TextoCampo(it, "nome")) = UCase$(Trim$(nome)) Then IdMotorista = Campo(it, "id"): Exit Function
        End If
    Next
End Function

Public Function Rotulo(ByVal chave As String) As String
    Dim r As Range, i As Long
    Set r = NR("cfg_rotulos")
    For i = 1 To r.Rows.Count
        If CStr(r.Cells(i, 1).Value) = chave Then Rotulo = CStr(r.Cells(i, 2).Value): Exit Function
    Next
    Rotulo = chave
End Function

' ---------- listas das caixas de selecao (copiadas e ordenadas na aba LISTAS) ----------
Private Sub OrdenarListas()
    CopiarLista "DB_VEICULOS", 2, 14, True
    CopiarLista "DB_MOTORISTAS", 2, 15, True
    CopiarLista "DB_FORNECEDORES", 2, 16, True
    CopiarLista "DB_POSTOS", 2, 17, True
    CopiarLista "DB_COMBUSTIVEIS", 2, 18, True
    CopiarLista "DB_TIPOS_VEICULO", 2, 19, True
    CopiarLista "DB_PNEUS", 11, 20, False
End Sub

Private Sub CopiarLista(ByVal origem As String, ByVal colOrigem As Long, ByVal colDestino As Long, ByVal ordenar As Boolean)
    Dim wsO As Worksheet, wsL As Worksheet, ultima As Long, i As Long, n As Long, v As Variant, arr() As Variant
    Set wsO = Aba(origem)
    Set wsL = Aba("LISTAS")
    wsL.Range(wsL.Cells(1, colDestino), wsL.Cells(LINHAS_MAX, colDestino)).ClearContents
    ultima = wsO.Cells(LINHAS_MAX, 1).End(xlUp).Row
    If ultima < 2 Then Exit Sub
    ReDim arr(1 To ultima, 1 To 1)
    For i = 2 To ultima
        v = wsO.Cells(i, colOrigem).Value
        If Not IsError(v) Then
            If Trim$(CStr(v)) <> "" Then
                n = n + 1
                arr(n, 1) = CStr(v)
            End If
        End If
    Next
    If n = 0 Then Exit Sub
    For i = 1 To n
        If IsNumeric(arr(i, 1)) Or IsDate(arr(i, 1)) Then arr(i, 1) = "'" & arr(i, 1)
    Next
    wsL.Range(wsL.Cells(1, colDestino), wsL.Cells(ultima - 1, colDestino)).Value = arr
    If ordenar And n > 1 Then
        wsL.Range(wsL.Cells(1, colDestino), wsL.Cells(n, colDestino)).Sort _
            Key1:=wsL.Cells(1, colDestino), Order1:=xlAscending, Header:=xlNo, MatchCase:=False
    End If
End Sub

Public Sub PreencherDatas()
    Dim nm As Name, r As Range
    For Each nm In ThisWorkbook.Names
        If Right$(nm.Name, 5) = "_data" Then
            Set r = Nothing
            On Error Resume Next
            Set r = nm.RefersToRange
            On Error GoTo 0
            If Not r Is Nothing Then
                If Trim$(CStr(r.Cells(1, 1).Value)) = "" Then r.Cells(1, 1).Value = Date
            End If
        End If
    Next
End Sub
