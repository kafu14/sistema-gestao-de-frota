Attribute VB_Name = "modJSON"
Option Explicit
' ============================================================
' modJSON - leitura e gravacao de JSON (sem bibliotecas externas)
' Objetos JSON  -> Scripting.Dictionary (mantem a ordem dos campos)
' Listas JSON   -> Collection
' null          -> Null
' Arquivos sempre em UTF-8 (ADODB.Stream)
' Usa a referencia "Microsoft Scripting Runtime": com o tipo declarado
' (Scripting.Dictionary em vez de Object) a leitura fica dezenas de vezes mais rapida.
' ============================================================
' texto com aspas, barra invertida ou caractere de controle (precisa escapar no JSON)
Private padraoEscape As String

Private p As Long
Private s As String
' posicao da proxima \ no texto (0 = nao ha mais). Guardada para nao varrer
' o arquivo inteiro a cada texto lido - era isso que deixava a leitura lenta.
Private proxBarra As Long

Public Function JsonParse(ByVal txt As String) As Object
    s = txt
    p = 1
    If Left$(s, 1) = ChrW$(&HFEFF) Then p = 2
    proxBarra = InStr(1, s, "\", vbBinaryCompare)
    PularEspacos
    If Mid$(s, p, 1) = "{" Then
        Set JsonParse = LerObjeto()
    ElseIf Mid$(s, p, 1) = "[" Then
        Set JsonParse = LerLista()
    Else
        Err.Raise vbObjectError + 1, "JSON", "O arquivo não começa com { ou ["
    End If
    s = ""
End Function

Private Sub PularEspacos()
    Dim c As String
    Do While p <= Len(s)
        c = Mid$(s, p, 1)
        If c = " " Or c = vbTab Or c = vbCr Or c = vbLf Then
            p = p + 1
        Else
            Exit Do
        End If
    Loop
End Sub

Private Function ProximoEhObjeto() As Boolean
    Dim c As String
    PularEspacos
    c = Mid$(s, p, 1)
    ProximoEhObjeto = (c = "{" Or c = "[")
End Function

Private Function LerObjetoOuLista() As Object
    If Mid$(s, p, 1) = "{" Then
        Set LerObjetoOuLista = LerObjeto()
    Else
        Set LerObjetoOuLista = LerLista()
    End If
End Function

Private Function LerObjeto() As Object
    Dim d As Scripting.Dictionary, k As String
    Set d = New Scripting.Dictionary
    p = p + 1
    PularEspacos
    If Mid$(s, p, 1) = "}" Then
        p = p + 1
        Set LerObjeto = d
        Exit Function
    End If
    Do
        PularEspacos
        If Mid$(s, p, 1) <> """" Then Err.Raise vbObjectError + 2, "JSON", "Esperado nome de campo na posição " & p
        k = LerTexto()
        PularEspacos
        If Mid$(s, p, 1) <> ":" Then Err.Raise vbObjectError + 3, "JSON", "Esperado ':' na posição " & p
        p = p + 1
        If d.Exists(k) Then d.Remove k
        If ProximoEhObjeto() Then
            d.Add k, LerObjetoOuLista()
        Else
            d.Add k, LerEscalar()
        End If
        PularEspacos
        Select Case Mid$(s, p, 1)
            Case ",": p = p + 1
            Case "}": p = p + 1: Exit Do
            Case Else: Err.Raise vbObjectError + 4, "JSON", "Esperado ',' ou '}' na posição " & p
        End Select
    Loop
    Set LerObjeto = d
End Function

Private Function LerLista() As Object
    Dim c As Collection
    Set c = New Collection
    p = p + 1
    PularEspacos
    If Mid$(s, p, 1) = "]" Then
        p = p + 1
        Set LerLista = c
        Exit Function
    End If
    Do
        If ProximoEhObjeto() Then
            c.Add LerObjetoOuLista()
        Else
            c.Add LerEscalar()
        End If
        PularEspacos
        Select Case Mid$(s, p, 1)
            Case ",": p = p + 1
            Case "]": p = p + 1: Exit Do
            Case Else: Err.Raise vbObjectError + 5, "JSON", "Esperado ',' ou ']' na posição " & p
        End Select
    Loop
    Set LerLista = c
End Function

Private Function LerEscalar() As Variant
    Dim c As String
    PularEspacos
    c = Mid$(s, p, 1)
    Select Case c
        Case """"
            LerEscalar = LerTexto()
        Case "t"
            If Mid$(s, p, 4) <> "true" Then Err.Raise vbObjectError + 6, "JSON", "Valor inválido na posição " & p
            p = p + 4: LerEscalar = True
        Case "f"
            If Mid$(s, p, 5) <> "false" Then Err.Raise vbObjectError + 6, "JSON", "Valor inválido na posição " & p
            p = p + 5: LerEscalar = False
        Case "n"
            If Mid$(s, p, 4) <> "null" Then Err.Raise vbObjectError + 6, "JSON", "Valor inválido na posição " & p
            p = p + 4: LerEscalar = Null
        Case Else
            LerEscalar = LerNumero()
    End Select
End Function

Private Function LerNumero() As Double
    Dim ini As Long, c As String
    ini = p
    Do While p <= Len(s)
        c = Mid$(s, p, 1)
        If InStr(1, "+-0123456789.eE", c, vbBinaryCompare) > 0 Then
            p = p + 1
        Else
            Exit Do
        End If
    Loop
    If p = ini Then Err.Raise vbObjectError + 7, "JSON", "Valor inválido na posição " & p
    LerNumero = Val(Mid$(s, ini, p - ini))
End Function

Private Function LerTexto() As String
    Dim res As String, q As Long, b As Long, c As String
    p = p + 1
    Do
        q = InStr(p, s, """", vbBinaryCompare)
        If proxBarra > 0 And proxBarra < p Then proxBarra = InStr(p, s, "\", vbBinaryCompare)
        b = proxBarra
        If q = 0 Then Err.Raise vbObjectError + 8, "JSON", "Texto sem aspas de fechamento"
        If b = 0 Or q < b Then
            res = res & Mid$(s, p, q - p)
            p = q + 1
            Exit Do
        End If
        res = res & Mid$(s, p, b - p)
        c = Mid$(s, b + 1, 1)
        Select Case c
            Case """", "\", "/": res = res & c: p = b + 2
            Case "b": res = res & Chr$(8): p = b + 2
            Case "f": res = res & Chr$(12): p = b + 2
            Case "n": res = res & vbLf: p = b + 2
            Case "r": res = res & vbCr: p = b + 2
            Case "t": res = res & vbTab: p = b + 2
            Case "u": res = res & ChrW$(CLng("&H" & Mid$(s, b + 2, 4))): p = b + 6
            Case Else: Err.Raise vbObjectError + 9, "JSON", "Escape inválido na posição " & b
        End Select
    Loop
    LerTexto = res
End Function

' ------------------------------------------------------------
' Gravacao
' ------------------------------------------------------------
Public Function JsonStringify(ByVal v As Variant) As String
    JsonStringify = Serializar(v, 0)
End Function

Private Function Serializar(ByVal v As Variant, ByVal nivel As Long) As String
    Dim partes() As String, i As Long, k As Variant, it As Variant
    Dim recuo As String, recuo2 As String, dic As Scripting.Dictionary
    If IsObject(v) Then
        recuo = vbLf & String$(nivel * 2, " ")
        recuo2 = vbLf & String$((nivel + 1) * 2, " ")
        ' TypeOf em vez de TypeName: TypeName num Dictionary leva ~1 ms (era metade do tempo de gravar)
        If TypeOf v Is Scripting.Dictionary Then
            Set dic = v
            If dic.Count = 0 Then Serializar = "{}": Exit Function
            ReDim partes(0 To dic.Count - 1)
            i = 0
            For Each k In dic.Keys
                partes(i) = recuo2 & TextoJson(CStr(k)) & ": " & Serializar(dic.Item(k), nivel + 1)
                i = i + 1
            Next
            Serializar = "{" & Join(partes, ",") & recuo & "}"
        ElseIf TypeOf v Is Collection Then
            If v.Count = 0 Then Serializar = "[]": Exit Function
            ReDim partes(0 To v.Count - 1)
            i = 0
            For Each it In v
                partes(i) = recuo2 & Serializar(it, nivel + 1)
                i = i + 1
            Next
            Serializar = "[" & Join(partes, ",") & recuo & "]"
        Else
            Serializar = "null"
        End If
        Exit Function
    End If
    If IsNull(v) Or IsEmpty(v) Then
        Serializar = "null"
        Exit Function
    End If
    Select Case VarType(v)
        Case vbBoolean
            Serializar = IIf(v, "true", "false")
        Case vbInteger, vbLong, vbSingle, vbDouble, vbCurrency, vbDecimal, vbByte
            Serializar = NumeroJson(CDbl(v))
        Case vbDate
            Serializar = TextoJson(Format$(v, "yyyy-mm-dd"))
        Case Else
            Serializar = TextoJson(CStr(v))
    End Select
End Function

Private Function NumeroJson(ByVal d As Double) As String
    Dim t As String
    If d = Fix(d) And Abs(d) < 1E+15 Then
        NumeroJson = Format$(d, "0")
        Exit Function
    End If
    t = Trim$(Str$(d))
    If Left$(t, 1) = "." Then t = "0" & t
    If Left$(t, 2) = "-." Then t = "-0" & Mid$(t, 2)
    NumeroJson = t
End Function

Private Function TextoJson(ByVal t As String) As String
    Dim i As Long
    ' caminho rapido: a maioria dos textos nao tem nada para escapar
    If padraoEscape = "" Then padraoEscape = "*[" & Chr$(1) & "-" & Chr$(31) & """\]*"
    If Not (t Like padraoEscape) Then
        If InStr(1, t, vbNullChar, vbBinaryCompare) = 0 Then TextoJson = """" & t & """": Exit Function
    End If
    t = Replace(t, "\", "\\")
    t = Replace(t, """", "\""")
    t = Replace(t, vbCr, "\r")
    t = Replace(t, vbLf, "\n")
    t = Replace(t, vbTab, "\t")
    For i = 0 To 31
        If i <> 9 And i <> 10 And i <> 13 Then
            If InStr(1, t, Chr$(i), vbBinaryCompare) > 0 Then
                t = Replace(t, Chr$(i), "\u00" & Right$("0" & Hex$(i), 2))
            End If
        End If
    Next
    TextoJson = """" & t & """"
End Function

' ------------------------------------------------------------
' Arquivos UTF-8
' ------------------------------------------------------------
Public Function LerArquivoUTF8(ByVal caminho As String) As String
    Dim st As Object
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2
    st.Charset = "utf-8"
    st.Open
    st.LoadFromFile caminho
    LerArquivoUTF8 = st.ReadText(-1)
    st.Close
End Function

Public Sub GravarArquivoUTF8(ByVal caminho As String, ByVal txt As String, Optional ByVal comBOM As Boolean = False)
    Dim st As Object, bin As Object
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2
    st.Charset = "utf-8"
    st.Open
    st.WriteText txt
    If comBOM Then
        st.SaveToFile caminho, 2
        st.Close
        Exit Sub
    End If
    st.Position = 0
    st.Type = 1
    st.Position = 3
    Set bin = CreateObject("ADODB.Stream")
    bin.Type = 1
    bin.Open
    st.CopyTo bin
    bin.SaveToFile caminho, 2
    bin.Close
    st.Close
End Sub
