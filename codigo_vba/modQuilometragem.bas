Attribute VB_Name = "modQuilometragem"
Option Explicit
' ============================================================
' modQuilometragem - KM rodado a partir das leituras do odometro
'
' Leituras usadas: lista "km_atual" (aba DB_KM) e o KM informado
' nos abastecimentos (aba DB_ABAST).
' - Leituras marcadas como INCONSISTENTE ficam fora do calculo.
' - Para cada veiculo fica a maior sequencia de leituras coerentes
'   entre si: o KM nunca diminui e nao passa de KM_MAX_DIA por dia.
'   As leituras de INSERIR KM valem mais que as de abastecimento.
'   As que sobram (provavel erro de digitacao) ficam de fora e sao
'   listadas na tela KM RODADO POR DIA.
' - Varias leituras no mesmo dia: vale a maior.
' Trecho = de uma leitura ate a leitura seguinte mais proxima.
' KM do mes = soma dos trechos que terminam dentro do mes
'           (= ultima leitura do mes - ultima leitura anterior ao mes)
' Sem leituras suficientes -> celula vazia ("sem dados"), nunca zero.
' ============================================================

Private Const KM_MAX_DIA As Double = 1500   ' acima disso entre duas leituras = leitura errada
Private Const JANELA As Long = 60           ' leituras anteriores comparadas com cada leitura

' pontos: uma leitura por placa e dia, ordenados por placa e data
Public PtN As Long
Public PtPlaca() As String      ' placa normalizada (sem espacos e hifens)
Public PtTexto() As String      ' placa como foi digitada
Public PtData() As Date
Public PtKm() As Double
Public PtOrigem() As String

' leituras desconsideradas (incoerentes com as demais do veiculo)
Public PtDescartadas As Long
Public DsPlaca() As String
Public DsTexto() As String
Public DsData() As Date
Public DsKm() As Double
Public DsOrigem() As String

' leituras brutas (usadas na ordenacao e no filtro)
Private tN As Long
Private tPl() As String, tTx() As String, tDt() As Double, tKm() As Double, tOr() As String, tCod() As String

Public Sub CalcularKM()
    Dim a As Long
    CarregarPontos
    a = CLng(Val(NR("rel_ano").Value)): If a < 1900 Then a = Year(Date)
    CalcularBloco a, NR("calc_kmA")
    a = CLng(Val(NR("pnl_ano").Value)): If a < 1900 Then a = Year(Date)
    CalcularBloco a, NR("calc_kmB")
End Sub

Private Sub CalcularBloco(ByVal ano As Long, ByVal alvo As Range)
    Dim wsV As Worksheet, res() As Variant, linhas As Object, pn As String
    Dim j As Long, p As Long, m As Long
    Set wsV = Aba("DB_VEICULOS")
    ReDim res(1 To alvo.Rows.Count, 1 To 12)
    Set linhas = CreateObject("Scripting.Dictionary")
    For j = 1 To alvo.Rows.Count
        pn = Norm(wsV.Cells(j + 1, 2).Value)
        If pn <> "" Then
            If Not linhas.Exists(pn) Then linhas.Add pn, j
        End If
    Next
    For p = 2 To PtN
        If PtPlaca(p) = PtPlaca(p - 1) And Year(PtData(p)) = ano Then
            If linhas.Exists(PtPlaca(p)) Then
                j = linhas(PtPlaca(p))
                m = Month(PtData(p))
                If IsEmpty(res(j, m)) Then res(j, m) = 0#
                res(j, m) = res(j, m) + (PtKm(p) - PtKm(p - 1))
            End If
        End If
    Next
    alvo.Value = res
End Sub

' ---------- monta os pontos a partir das abas DB_KM e DB_ABAST ----------
Public Sub CarregarPontos()
    Dim idx() As Long, k As Long, i As Long, ini As Long

    tN = 0
    ReDim tPl(1 To 1): ReDim tTx(1 To 1): ReDim tDt(1 To 1): ReDim tKm(1 To 1): ReDim tOr(1 To 1): ReDim tCod(1 To 1)
    LerLeituras "DB_KM", 2, 3, 4, 5, "KM"
    LerLeituras "DB_ABAST", 2, 3, 5, 0, "Abastecimento"

    PtN = 0: PtDescartadas = 0
    If tN = 0 Then Exit Sub
    ReDim idx(1 To tN)
    For i = 1 To tN
        idx(i) = i
    Next
    If tN > 1 Then ordenar idx, 1, tN

    ReDim PtPlaca(1 To tN): ReDim PtTexto(1 To tN): ReDim PtData(1 To tN): ReDim PtKm(1 To tN): ReDim PtOrigem(1 To tN)
    ReDim DsPlaca(1 To tN): ReDim DsTexto(1 To tN): ReDim DsData(1 To tN): ReDim DsKm(1 To tN): ReDim DsOrigem(1 To tN)
    k = 1
    Do While k <= tN
        ini = k
        Do While k < tN
            If tPl(idx(k + 1)) <> tPl(idx(ini)) Then Exit Do
            k = k + 1
        Loop
        FiltrarPlaca idx, ini, k
        k = k + 1
    Loop
End Sub

' escolhe, entre as leituras de uma placa (idx(ini..fim), ja ordenadas por data),
' a sequencia coerente de maior peso; as demais vao para a lista de desconsideradas
Private Sub FiltrarPlaca(ByRef idx() As Long, ByVal ini As Long, ByVal fim As Long)
    Dim n As Long, i As Long, j As Long, a As Long, b As Long, topo As Long, primeiroJ As Long
    Dim melhor() As Double, ant() As Long, mantem() As Boolean, mesmoDia As Boolean

    n = fim - ini + 1
    ReDim melhor(1 To n): ReDim ant(1 To n): ReDim mantem(1 To n)
    For i = 1 To n
        a = idx(ini + i - 1)
        melhor(i) = Peso(a)
        primeiroJ = i - JANELA: If primeiroJ < 1 Then primeiroJ = 1
        For j = primeiroJ To i - 1
            b = idx(ini + j - 1)
            If Compativel(b, a) Then
                If melhor(j) + Peso(a) > melhor(i) Then melhor(i) = melhor(j) + Peso(a): ant(i) = j
            End If
        Next
        If topo = 0 Then
            topo = i
        ElseIf melhor(i) >= melhor(topo) Then
            topo = i
        End If
    Next
    i = topo
    Do While i > 0
        mantem(i) = True
        i = ant(i)
    Loop

    For i = 1 To n
        a = idx(ini + i - 1)
        If mantem(i) Then
            mesmoDia = False
            If PtN > 0 Then mesmoDia = (PtPlaca(PtN) = tPl(a) And PtData(PtN) = CDate(tDt(a)))
            If mesmoDia Then
                ' mesmo dia: fica a maior leitura (a ultima na ordem)
                PtKm(PtN) = tKm(a)
                If InStr(1, PtOrigem(PtN), tOr(a), vbBinaryCompare) = 0 Then PtOrigem(PtN) = PtOrigem(PtN) & " + " & tOr(a)
            Else
                PtN = PtN + 1
                PtPlaca(PtN) = tPl(a)
                PtTexto(PtN) = tTx(a)
                PtData(PtN) = CDate(tDt(a))
                PtKm(PtN) = tKm(a)
                PtOrigem(PtN) = tOr(a)
            End If
        Else
            PtDescartadas = PtDescartadas + 1
            DsPlaca(PtDescartadas) = tPl(a)
            DsTexto(PtDescartadas) = tTx(a)
            DsData(PtDescartadas) = CDate(tDt(a))
            DsKm(PtDescartadas) = tKm(a)
            DsOrigem(PtDescartadas) = IIf(tOr(a) = "KM", "Leitura de KM", "Abastecimento") & " - código " & tCod(a)
        End If
    Next
End Sub

' b (anterior) e a (posterior) podem estar na mesma sequencia?
Private Function Compativel(ByVal b As Long, ByVal a As Long) As Boolean
    Dim dias As Double
    If tKm(a) < tKm(b) Then Exit Function
    dias = tDt(a) - tDt(b)
    If dias < 1 Then dias = 1
    Compativel = (tKm(a) - tKm(b) <= KM_MAX_DIA * dias)
End Function

Private Function Peso(ByVal a As Long) As Double
    If tOr(a) = "KM" Then Peso = 3 Else Peso = 2
End Function

Private Sub LerLeituras(ByVal nomeAba As String, ByVal cData As Long, ByVal cPlaca As Long, ByVal cKm As Long, _
                        ByVal cStatus As Long, ByVal origem As String)
    Dim ws As Worksheet, ultima As Long, dados As Variant, i As Long, v As Variant, k As Variant, pl As Variant, ok As Boolean
    Set ws = Aba(nomeAba)
    ultima = ws.Cells(LINHAS_MAX, 1).End(xlUp).Row
    If ultima < 2 Then Exit Sub
    dados = ws.Range(ws.Cells(2, 1), ws.Cells(ultima, 5)).Value
    ReDim Preserve tPl(1 To tN + ultima): ReDim Preserve tTx(1 To tN + ultima): ReDim Preserve tDt(1 To tN + ultima)
    ReDim Preserve tKm(1 To tN + ultima): ReDim Preserve tOr(1 To tN + ultima): ReDim Preserve tCod(1 To tN + ultima)
    For i = 1 To ultima - 1
        v = dados(i, cData): k = dados(i, cKm): pl = dados(i, cPlaca)
        ok = (VarType(v) = vbDate)
        If ok Then ok = Not IsError(k) And Not IsError(pl)
        If ok Then ok = (VarType(k) = vbDouble Or VarType(k) = vbLong Or VarType(k) = vbInteger Or VarType(k) = vbCurrency)
        If ok Then ok = (CDbl(k) > 0)
        If ok And cStatus > 0 Then
            If Not IsError(dados(i, cStatus)) Then ok = (Left$(UCase$(CStr(dados(i, cStatus))), 12) <> "INCONSISTENT")
        End If
        If ok Then ok = (Norm(pl) <> "")
        If ok Then
            tN = tN + 1
            tPl(tN) = Norm(pl)
            tTx(tN) = Trim$(CStr(pl))
            tDt(tN) = CDbl(Int(CDbl(v)))
            tKm(tN) = CDbl(k)
            tOr(tN) = origem
            If IsError(dados(i, 1)) Then tCod(tN) = "" Else tCod(tN) = CStr(dados(i, 1))
        End If
    Next
End Sub

Private Sub ordenar(ByRef idx() As Long, ByVal lo As Long, ByVal hi As Long)
    Dim i As Long, j As Long, piv As Long, t As Long
    i = lo: j = hi: piv = idx((lo + hi) \ 2)
    Do While i <= j
        Do While Compara(idx(i), piv) < 0: i = i + 1: Loop
        Do While Compara(idx(j), piv) > 0: j = j - 1: Loop
        If i <= j Then
            t = idx(i): idx(i) = idx(j): idx(j) = t
            i = i + 1: j = j - 1
        End If
    Loop
    If lo < j Then ordenar idx, lo, j
    If i < hi Then ordenar idx, i, hi
End Sub

Private Function Compara(ByVal a As Long, ByVal b As Long) As Long
    If tPl(a) <> tPl(b) Then Compara = IIf(tPl(a) < tPl(b), -1, 1): Exit Function
    If tDt(a) <> tDt(b) Then Compara = IIf(tDt(a) < tDt(b), -1, 1): Exit Function
    If tKm(a) <> tKm(b) Then Compara = IIf(tKm(a) < tKm(b), -1, 1): Exit Function
    If a <> b Then Compara = IIf(a < b, -1, 1)
End Function
