Attribute VB_Name = "modJson"
' Minimal JSON for the MCP server.
' Objects parse into a Collection keyed by "k" & name; arrays into a Collection without keys.
' Output is always pure ASCII (everything else becomes \uXXXX), so 1 char = 1 byte on the wire.
Option Explicit

Private s As String
Private p As Long

' Replace ' with " so JSON can be written inside VB strings without doubling quotes.
Public Function Q(ByVal text As String) As String
    Q = Replace(text, "'", """")
End Function

Public Function JsonParseObject(ByVal text As String) As Object
    Dim v As Variant
    s = text
    p = 1
    On Error GoTo bad
    ParseValue v
    If IsObject(v) Then Set JsonParseObject = v
    Exit Function
bad:
    Set JsonParseObject = Nothing
End Function

Private Sub SkipWs()
    Do While p <= Len(s)
        Select Case Mid$(s, p, 1)
            Case " ", vbTab, vbCr, vbLf
                p = p + 1
            Case Else
                Exit Do
        End Select
    Loop
End Sub

Private Sub ParseValue(ByRef v As Variant)
    SkipWs
    Select Case Mid$(s, p, 1)
        Case "{"
            Set v = ParseObject()
        Case "["
            Set v = ParseArray()
        Case """"
            v = ParseString()
        Case "t"
            p = p + 4
            v = True
        Case "f"
            p = p + 5
            v = False
        Case "n"
            p = p + 4
            v = Null
        Case Else
            v = ParseNumber()
    End Select
End Sub

Private Function ParseObject() As Collection
    Dim c As New Collection, k As String, v As Variant
    p = p + 1
    SkipWs
    If Mid$(s, p, 1) = "}" Then
        p = p + 1
        Set ParseObject = c
        Exit Function
    End If
    Do
        SkipWs
        k = ParseString()
        SkipWs
        p = p + 1 ' the colon
        ParseValue v
        On Error Resume Next ' duplicate key: keep the first
        c.Add v, "k" & k
        On Error GoTo 0
        SkipWs
        If Mid$(s, p, 1) = "," Then
            p = p + 1
        Else
            p = p + 1
            Exit Do
        End If
    Loop
    Set ParseObject = c
End Function

Private Function ParseArray() As Collection
    Dim c As New Collection, v As Variant
    p = p + 1
    SkipWs
    If Mid$(s, p, 1) = "]" Then
        p = p + 1
        Set ParseArray = c
        Exit Function
    End If
    Do
        ParseValue v
        c.Add v
        SkipWs
        If Mid$(s, p, 1) = "," Then
            p = p + 1
        Else
            p = p + 1
            Exit Do
        End If
    Loop
    Set ParseArray = c
End Function

Private Function ParseString() As String
    Dim out As String, ch As String, runStart As Long
    p = p + 1 ' opening quote
    runStart = p
    Do
        ch = Mid$(s, p, 1)
        If ch = "" Then
            out = out & Mid$(s, runStart, p - runStart)
            Exit Do
        ElseIf ch = """" Then
            out = out & Mid$(s, runStart, p - runStart)
            p = p + 1
            Exit Do
        ElseIf ch = "\" Then
            out = out & Mid$(s, runStart, p - runStart)
            ch = Mid$(s, p + 1, 1)
            p = p + 2
            Select Case ch
                Case "n": out = out & vbLf
                Case "r": out = out & vbCr
                Case "t": out = out & vbTab
                Case "b": out = out & Chr$(8)
                Case "f": out = out & Chr$(12)
                Case "u"
                    out = out & ChrW$(Val("&H" & Mid$(s, p, 4) & "&"))
                    p = p + 4
                Case Else: out = out & ch
            End Select
            runStart = p
        Else
            p = p + 1
        End If
    Loop
    ParseString = out
End Function

Private Function ParseNumber() As Variant
    Dim startP As Long
    startP = p
    Do While p <= Len(s)
        If InStr("+-0123456789.eE", Mid$(s, p, 1)) = 0 Then Exit Do
        p = p + 1
    Loop
    ParseNumber = Val(Mid$(s, startP, p - startP)) ' Val always uses "." regardless of locale
End Function

' ---- Lookups (all safe on Nothing / missing keys) ----

Public Function JsonObj(ByVal obj As Variant, ByVal key As String) As Object
    Set JsonObj = Nothing
    If Not IsObject(obj) Then Exit Function
    If obj Is Nothing Then Exit Function
    On Error GoTo done
    If IsObject(obj.Item("k" & key)) Then Set JsonObj = obj.Item("k" & key)
done:
End Function

Public Function JsonStr(ByVal obj As Variant, ByVal key As String, Optional ByVal def As String = "") As String
    Dim v As Variant
    JsonStr = def
    If Not IsObject(obj) Then Exit Function
    If obj Is Nothing Then Exit Function
    On Error GoTo done
    If IsObject(obj.Item("k" & key)) Then Exit Function
    v = obj.Item("k" & key)
    JsonStr = ScalarText(v, def)
done:
End Function

Public Function JsonNum(ByVal obj As Variant, ByVal key As String, ByVal def As Double) As Double
    Dim t As String
    t = JsonStr(obj, key, "")
    If t = "" Then JsonNum = def Else JsonNum = Val(t)
End Function

Public Function JsonBool(ByVal obj As Variant, ByVal key As String) As Boolean
    JsonBool = (JsonStr(obj, key, "false") = "true")
End Function

' The request id as JSON text, or "" when absent (a notification).
Public Function JsonIdText(ByVal obj As Object) As String
    Dim v As Variant
    On Error GoTo done
    v = obj.Item("kid")
    If IsNull(v) Then
        JsonIdText = "null"
    ElseIf VarType(v) = vbString Then
        JsonIdText = JsonQuote(CStr(v))
    Else
        JsonIdText = ScalarText(v, "null")
    End If
done:
End Function

Private Function ScalarText(ByVal v As Variant, ByVal def As String) As String
    Select Case VarType(v)
        Case vbNull, vbEmpty: ScalarText = def
        Case vbBoolean: ScalarText = IIf(v, "true", "false") ' CStr would say "Verdadeiro" on pt-BR
        Case vbString: ScalarText = v
        Case Else: ScalarText = Trim$(Str$(v)) ' Str$ always uses "."
    End Select
End Function

Public Function JsonQuote(ByVal t As String) As String
    Dim i As Long, c As Long, parts() As String
    If Len(t) = 0 Then
        JsonQuote = """"""
        Exit Function
    End If
    ReDim parts(1 To Len(t))
    For i = 1 To Len(t)
        c = AscW(Mid$(t, i, 1)) And &HFFFF&
        Select Case c
            Case 34: parts(i) = "\"""
            Case 92: parts(i) = "\\"
            Case 10: parts(i) = "\n"
            Case 13: parts(i) = "\r"
            Case 9: parts(i) = "\t"
            Case 32 To 126: parts(i) = ChrW$(c)
            Case Else: parts(i) = "\u" & Right$("000" & Hex$(c), 4)
        End Select
    Next
    JsonQuote = """" & Join(parts, "") & """"
End Function
