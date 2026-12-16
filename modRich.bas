Attribute VB_Name = "modRich"
' The transcript: a read-only RichEdit with a few styles and a small Markdown
' renderer (headings, **bold**, `code`, ``` blocks, bullets). Claude's text
' streams in chunks, so it is rendered a line at a time as lines complete.
Option Explicit

Public Const STY_NORMAL As Long = 0
Public Const STY_BOLD As Long = 1
Public Const STY_CODE As Long = 2
Public Const STY_CODEBLOCK As Long = 3
Public Const STY_YOU As Long = 4
Public Const STY_CLAUDE As Long = 5
Public Const STY_TOOL As Long = 6
Public Const STY_NOTE As Long = 7
Public Const STY_ERROR As Long = 8

Private Const EM_EXLIMITTEXT As Long = &H435
Private Const EM_SETBKGNDCOLOR As Long = &H443
Private Const EM_SETCHARFORMAT As Long = &H444
Private Const SCF_SELECTION As Long = &H1
Private Const WM_VSCROLL As Long = &H115
Private Const SB_BOTTOM As Long = 7

Private Const CFM_BOLD As Long = &H1
Private Const CFM_ITALIC As Long = &H2
Private Const CFM_BACKCOLOR As Long = &H4000000
Private Const CFM_FACE As Long = &H20000000
Private Const CFM_COLOR As Long = &H40000000
Private Const CFM_SIZE As Long = &H80000000
Private Const CFE_BOLD As Long = &H1
Private Const CFE_ITALIC As Long = &H2
Private Const CFE_AUTOBACKCOLOR As Long = &H4000000
Private Const CFE_AUTOCOLOR As Long = &H40000000

Private hRich As Long
Private oldRichProc As Long
Private hTheme As Long
Private themeClass As String

' Visual styles (uxtheme.dll, XP and later). On Windows 2000 none of these are ever called.
Private Declare Function OpenThemeData Lib "uxtheme" (ByVal hwnd As Long, ByVal pszClassList As Long) As Long
Private Declare Function CloseThemeData Lib "uxtheme" (ByVal hTheme As Long) As Long
Private Declare Function DrawThemeBackground Lib "uxtheme" (ByVal hTheme As Long, ByVal hdc As Long, ByVal iPartId As Long, ByVal iStateId As Long, pRect As RECT, ByVal pClipRect As Long) As Long
Private Declare Function GetWindowDC Lib "user32" (ByVal hwnd As Long) As Long
Private Declare Function ExcludeClipRect Lib "gdi32" (ByVal hdc As Long, ByVal x1 As Long, ByVal y1 As Long, ByVal x2 As Long, ByVal y2 As Long) As Long

Private Const WM_NCPAINT As Long = &H85
Private Const WM_THEMECHANGED As Long = &H31A
Private Const SM_CXEDGE As Long = 45
Private Const EP_EDITTEXT As Long = 1
Private Const ETS_NORMAL As Long = 1
Private Const SWP_FRAMECHANGED As Long = &H37 ' FRAMECHANGED | NOMOVE | NOSIZE | NOZORDER | NOACTIVATE
Private fontFace As String
Private monoFace As String
Private fontTwips As Long
Private curStyle As Long
Private agentBuf As String
Private inCodeBlock As Boolean
Public AtLineStart As Boolean

' Load the best RichEdit this Windows has: 4.1 (msftedit, XP SP1+) or 2.0/3.0 (riched20).
Public Function RichClassName() As String
    If LoadLibraryW(StrPtr("msftedit.dll")) <> 0 Then
        RichClassName = "RICHEDIT50W"
    ElseIf LoadLibraryW(StrPtr("riched20.dll")) <> 0 Then
        RichClassName = "RichEdit20W"
    Else
        RichClassName = "EDIT"
    End If
End Function

Public Sub RichInit(ByVal h As Long, ByVal face As String, ByVal twips As Long)
    hRich = h
    fontFace = face
    fontTwips = twips
    If (GetVersion() And &HFF&) >= 6 Then monoFace = "Consolas" Else monoFace = "Courier New"
    SendMessageW hRich, EM_EXLIMITTEXT, 0, &H7FFFFFFE
    SendMessageW hRich, EM_SETBKGNDCOLOR, 1, 0 ' use the system window colour
    curStyle = -1
    AtLineStart = True
    ThemeInit
End Sub

' ---- Themed border ----
' RichEdit always draws the classic 3D client edge. Where visual styles are on,
' paint the theme's text-box border over it, like a plain EDIT gets for free.

Private Function FnPtr(ByVal p As Long) As Long
    FnPtr = p
End Function

Private Sub ThemeInit()
    If LoadLibraryW(StrPtr("uxtheme.dll")) = 0 Then Exit Sub ' Windows 2000: keep the classic edge
    themeClass = "Edit"
    hTheme = OpenThemeData(hRich, StrPtr(themeClass)) ' 0 when themes are off (e.g. XP Classic)
    oldRichProc = SetWindowLongW(hRich, GWL_WNDPROC, FnPtr(AddressOf RichProc))
    SetWindowPos hRich, 0, 0, 0, 0, 0, SWP_FRAMECHANGED
End Sub

Public Function RichProc(ByVal hwnd As Long, ByVal uMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
    RichProc = CallWindowProcW(oldRichProc, hwnd, uMsg, wParam, lParam)
    Select Case uMsg
        Case WM_NCPAINT
            If hTheme <> 0 Then PaintThemedBorder hwnd
        Case WM_THEMECHANGED ' the user switched between Luna/Aero and Classic
            If hTheme <> 0 Then CloseThemeData hTheme
            hTheme = OpenThemeData(hwnd, StrPtr(themeClass))
            SetWindowPos hwnd, 0, 0, 0, 0, 0, SWP_FRAMECHANGED
    End Select
End Function

Private Sub PaintThemedBorder(ByVal hwnd As Long)
    Dim hdc As Long, r As RECT, e As Long
    GetWindowRect hwnd, r
    r.Right = r.Right - r.Left
    r.Bottom = r.Bottom - r.Top
    r.Left = 0
    r.Top = 0
    e = GetSystemMetrics(SM_CXEDGE)
    hdc = GetWindowDC(hwnd)
    ExcludeClipRect hdc, e, e, r.Right - e, r.Bottom - e ' only the edge ring, not the text or scrollbar
    DrawThemeBackground hTheme, hdc, EP_EDITTEXT, ETS_NORMAL, r, 0
    ReleaseDC hwnd, hdc
End Sub

Private Sub PutLong(b() As Byte, ByVal off As Long, ByVal v As Long)
    CopyMemory b(off), v, 4
End Sub

Private Sub ApplyStyle(ByVal sty As Long)
    Dim cf(115) As Byte, face As String, eff As Long, color As Long, back As Long, n As Long
    face = fontFace
    color = -1
    back = -1
    Select Case sty
        Case STY_BOLD
            eff = CFE_BOLD
        Case STY_CODE
            face = monoFace
            back = &HEEEEEE
        Case STY_CODEBLOCK
            face = monoFace
            back = &HF4F4F4
        Case STY_YOU
            eff = CFE_BOLD
            color = &H8C4600 ' RGB(0,70,140)
        Case STY_CLAUDE
            eff = CFE_BOLD
            color = &H4264C9 ' RGB(201,100,66), Claude's orange
        Case STY_TOOL
            color = &H808080
        Case STY_NOTE
            eff = CFE_ITALIC
            color = &H808080
        Case STY_ERROR
            eff = CFE_BOLD
            color = &HC0& ' RGB(192,0,0)
    End Select
    If color = -1 Then eff = eff Or CFE_AUTOCOLOR
    If back = -1 Then eff = eff Or CFE_AUTOBACKCOLOR
    PutLong cf, 0, 116 ' cbSize of CHARFORMAT2W
    PutLong cf, 4, CFM_BOLD Or CFM_ITALIC Or CFM_COLOR Or CFM_BACKCOLOR Or CFM_FACE Or CFM_SIZE
    PutLong cf, 8, eff
    PutLong cf, 12, fontTwips
    If color <> -1 Then PutLong cf, 20, color
    n = Len(face)
    If n > 31 Then n = 31
    CopyMemory cf(26), ByVal StrPtr(face), n * 2
    If back <> -1 Then PutLong cf, 96, back
    SendMessageW hRich, EM_SETCHARFORMAT, SCF_SELECTION, VarPtr(cf(0))
End Sub

' Append text at the end in the given style.
Public Sub Emit(ByVal s As String, ByVal sty As Long)
    If Len(s) = 0 Then Exit Sub
    s = Replace(Replace(s, vbCrLf, vbLf), vbLf, vbCrLf)
    SendMessageW hRich, EM_SETSEL, &H7FFFFFFF, &H7FFFFFFF
    ApplyStyle sty
    SendMessageW hRich, EM_REPLACESEL, 0, StrPtr(s)
    SendMessageW hRich, WM_VSCROLL, SB_BOTTOM, 0
    AtLineStart = (Right$(s, 1) = vbLf)
End Sub

Public Sub RichClear()
    Dim empty_ As String, num As Long, den As Long
    ' Replacing the text resets RichEdit's zoom, so carry it over.
    SendMessageW hRich, EM_GETZOOM, VarPtr(num), VarPtr(den)
    SetWindowTextW hRich, StrPtr(empty_)
    If num > 0 And den > 0 Then SendMessageW hRich, EM_SETZOOM, num, den
    ResetMarkdown
    AtLineStart = True
End Sub

Public Sub RichScrollEnd()
    SendMessageW hRich, WM_VSCROLL, SB_BOTTOM, 0
End Sub

Public Sub EnsureNewLine()
    FlushAgent
    If Not AtLineStart Then Emit vbCrLf, STY_NORMAL
End Sub

' ---- Claude's Markdown, line by line ----

Public Sub AgentText(ByVal s As String)
    Dim p As Long
    agentBuf = agentBuf & s
    p = InStr(agentBuf, vbLf)
    Do While p > 0
        RenderLine Left$(agentBuf, p - 1), True
        agentBuf = Mid$(agentBuf, p + 1)
        p = InStr(agentBuf, vbLf)
    Loop
End Sub

' Render whatever is left of a line (end of turn, or a tool call interrupts).
Public Sub FlushAgent()
    If Len(agentBuf) > 0 Then
        RenderLine agentBuf, False
        agentBuf = ""
    End If
End Sub

Public Sub ResetMarkdown()
    agentBuf = ""
    inCodeBlock = False
End Sub

Private Sub RenderLine(ByVal t As String, ByVal withNewLine As Boolean)
    Dim trimmed As String, indent As String, nl As String
    If Right$(t, 1) = vbCr Then t = Left$(t, Len(t) - 1)
    If withNewLine Then nl = vbCrLf
    trimmed = LTrim$(t)
    If Left$(trimmed, 3) = "```" Then
        inCodeBlock = Not inCodeBlock
        Exit Sub
    End If
    If inCodeBlock Then
        Emit "    " & t & nl, STY_CODEBLOCK
        Exit Sub
    End If
    If Left$(trimmed, 1) = "#" Then
        Do While Left$(trimmed, 1) = "#"
            trimmed = Mid$(trimmed, 2)
        Loop
        Emit Replace(LTrim$(trimmed), "**", "") & nl, STY_BOLD
        Exit Sub
    End If
    indent = Left$(t, Len(t) - Len(trimmed))
    If Left$(trimmed, 2) = "- " Or Left$(trimmed, 2) = "* " Then
        trimmed = ChrW$(&H2022) & " " & Mid$(trimmed, 3)
        t = "  " & indent & trimmed
    End If
    EmitInline t
    If withNewLine Then Emit nl, STY_NORMAL
End Sub

' **bold** and `code` inside a line.
Private Sub EmitInline(ByVal t As String)
    Dim pos As Long, pTick As Long, pStar As Long, bold As Boolean, code As Boolean, sty As Long
    pos = 1
    Do While pos <= Len(t)
        pTick = InStr(pos, t, "`")
        If code Then pStar = 0 Else pStar = InStr(pos, t, "**")
        If code Then
            sty = STY_CODE
        ElseIf bold Then
            sty = STY_BOLD
        Else
            sty = STY_NORMAL
        End If
        If pTick = 0 And pStar = 0 Then
            Emit Mid$(t, pos), sty
            Exit Do
        End If
        If pStar = 0 Or (pTick > 0 And pTick < pStar) Then
            Emit Mid$(t, pos, pTick - pos), sty
            code = Not code
            pos = pTick + 1
        Else
            Emit Mid$(t, pos, pStar - pos), sty
            bold = Not bold
            pos = pStar + 2
        End If
    Loop
End Sub
