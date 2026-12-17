Attribute VB_Name = "modMain"
' ccdesk32: a native Win32 Claude Code client, the Petzold way.
' No forms and no OCXs: RegisterClassEx, CreateWindowEx and a message loop,
' so the same EXE looks native on Windows 2000, XP, 7, 8, 10 and 11.
'
' Layout:  [ sidebar | divider | transcript      ]
'          [         |         | input    | Send ]
' The sidebar lists conversations. The divider drags; the << button hides it,
' and the >> button that takes its place brings it back.
Option Explicit

Public g_hMain As Long
Private hTranscript As Long
Private hInput As Long
Private hSend As Long
Private hSide As Long
Private hNew As Long
Private hPin As Long
Private hShow As Long
Private hList As Long
Private hFont As Long
Private hReadFont As Long ' transcript and input: larger than the UI font
Private startZoom As Long
Private oldInputProc As Long
Private className As String
Private sideClassName As String
Private iconName As String
Private statusText As String
Private dpi As Long
Private lastRole As Long ' 0 none, 1 you, 2 Claude

Private sideW As Long
Private sideShown As Boolean
Private dragging As Boolean
Private sessIds() As String
Private sessCount As Long

Public CfgMode As String
Public CfgHost As String
Public CfgPort As Long
Public CfgCwd As String
Public CfgConnector As String

Private Const ID_SEND As Long = 1
Private Const ID_NEW As Long = 10
Private Const ID_PIN As Long = 11
Private Const ID_LIST As Long = 12
Private Const ID_SHOW As Long = 13
Private Const LOGPIXELSY As Long = 90

' VB6 only accepts AddressOf as an argument, hence this helper.
Private Function FnPtr(ByVal p As Long) As Long
    FnPtr = p
End Function

' Layout sizes are in 96-dpi pixels; the manifest declares us DPI-aware, so scale them.
Private Function Px(ByVal n As Long) As Long
    Px = n * dpi \ 96
End Function

Private Function IniValue(ByVal key As String, ByVal def As String) As String
    Dim buf As String, n As Long
    buf = String$(1024, vbNullChar)
    n = GetPrivateProfileStringA("ccdesk32", key, def, buf, 1024, App.Path & "\ccdesk32.ini")
    IniValue = Left$(buf, n)
End Function

' Remember the transcript zoom for next time; only touch the ini when it changed.
Private Sub SaveZoom()
    Dim num As Long, den As Long, pct As Long
    pct = 100
    If SendMessageW(hTranscript, EM_GETZOOM, VarPtr(num), VarPtr(den)) <> 0 Then
        If num > 0 And den > 0 Then pct = (num * 100 + den \ 2) \ den
    End If
    If pct <> startZoom Then WritePrivateProfileStringA "ccdesk32", "zoom", CStr(pct), App.Path & "\ccdesk32.ini"
End Sub

Private Sub ReadConfig()
    Dim localConnector As String
    localConnector = App.Path & "\claude-agent-acp.exe"
    ' Pipe mode (run the connector ourselves) when it sits next to the EXE; TCP to the VM bridge otherwise.
    CfgMode = LCase$(IniValue("mode", ""))
    If CfgMode = "" Then
        If Dir$(localConnector) <> "" Then CfgMode = "pipe" Else CfgMode = "tcp"
    End If
    CfgConnector = IniValue("connector", """" & localConnector & """")
    CfgHost = IniValue("host", "192.168.122.1")
    CfgPort = Val(IniValue("port", "8766"))
    If CfgMode = "pipe" Then
        CfgCwd = IniValue("cwd", Environ$("USERPROFILE"))
    Else
        CfgCwd = IniValue("cwd", "/home/david/win2k-share")
    End If
End Sub

Private Function RegisterClass(ByVal hInst As Long, ByRef name As String, ByVal proc As Long, ByVal withIcon As Boolean) As Boolean
    Dim wc As WNDCLASSEXW
    wc.cbSize = Len(wc)
    wc.lpfnWndProc = proc
    wc.hInstance = hInst
    wc.hCursor = LoadCursorW(0, IDC_ARROW)
    wc.hbrBackground = COLOR_BTNFACE + 1
    wc.lpszClassName = StrPtr(name)
    If withIcon Then
        ' The icon group "APPICON" comes from ccdesk32.res (see make_res.py).
        iconName = "APPICON"
        wc.hIcon = LoadImageW(hInst, StrPtr(iconName), 1, GetSystemMetrics(11), GetSystemMetrics(12), 0)
        wc.hIconSm = LoadImageW(hInst, StrPtr(iconName), 1, GetSystemMetrics(49), GetSystemMetrics(50), 0)
        If wc.hIcon = 0 Then wc.hIcon = LoadIconW(0, IDI_APPLICATION)
    End If
    RegisterClass = (RegisterClassExW(wc) <> 0)
End Function

Public Sub Main()
    Dim hInst As Long, m As MSG, title As String, hdc As Long
    Dim ncm(499) As Byte, face As String, lfHeight As Long, twips As Long, wd As String
    Dim pt As Long, readH As Long

    InitCommonControls ' with the manifest this loads ComCtl32 v6 (themes on XP and later)
    ReadConfig

    hdc = GetDC(0)
    dpi = GetDeviceCaps(hdc, LOGPIXELSY)
    ReleaseDC 0, hdc
    If dpi <= 0 Then dpi = 96

    hInst = GetModuleHandleW(0)
    className = "ccdesk32Main"
    sideClassName = "ccdesk32Side"
    If Not RegisterClass(hInst, className, FnPtr(AddressOf WndProc), True) Then Exit Sub
    RegisterClass hInst, sideClassName, FnPtr(AddressOf SideProc), False

    ' The system's message font: Tahoma on 2000/XP, Segoe UI on Vista and later.
    face = "Tahoma"
    lfHeight = -((8 * dpi + 36) \ 72) ' 8 pt, used if the query below fails
    ncm(0) = 244: ncm(1) = 1 ' cbSize = 500 (NONCLIENTMETRICSW without the Vista field)
    If SystemParametersInfoW(SPI_GETNONCLIENTMETRICS, 500, VarPtr(ncm(0)), 0) <> 0 Then
        hFont = CreateFontIndirectW(VarPtr(ncm(408))) ' lfMessageFont
        CopyMemory lfHeight, ncm(408), 4
        face = String$(32, vbNullChar)
        CopyMemory ByVal StrPtr(face), ncm(408 + 28), 64
        face = Left$(face, InStr(face & vbNullChar, vbNullChar) - 1)
    End If

    ' The message font is sized for dialogs; long text reads better 1.25x larger.
    ' fontsize= (points) in ccdesk32.ini overrides that.
    pt = Val(IniValue("fontsize", "0"))
    If pt > 0 And pt <= 72 Then readH = -((pt * dpi + 36) \ 72) Else readH = -((Abs(lfHeight) * 5 + 2) \ 4)
    twips = Abs(readH) * 1440 \ dpi
    If hFont <> 0 Then
        CopyMemory ncm(408), readH, 4 ' reuse lfMessageFont with the new height
        hReadFont = CreateFontIndirectW(VarPtr(ncm(408)))
    End If

    sideW = Px(200)
    sideShown = True
    title = "ccdesk32"
    g_hMain = CreateWindowExW(0, StrPtr(className), StrPtr(title), WS_OVERLAPPEDWINDOW Or WS_CLIPCHILDREN, _
        CW_USEDEFAULT, CW_USEDEFAULT, Px(860), Px(580), 0, 0, hInst, 0)

    hTranscript = MakeChild(g_hMain, WS_EX_CLIENTEDGE, RichClassName(), "", _
        WS_VSCROLL Or ES_MULTILINE Or ES_READONLY Or ES_AUTOVSCROLL, 0, hInst)
    RichInit hTranscript, face, twips
    ' Restore the Ctrl+wheel / Ctrl+Plus zoom from the last run (saved as a percentage).
    startZoom = Val(IniValue("zoom", "100"))
    If startZoom < 10 Or startZoom > 640 Then startZoom = 100
    If startZoom <> 100 Then SendMessageW hTranscript, EM_SETZOOM, startZoom, 100
    hInput = MakeChild(g_hMain, WS_EX_CLIENTEDGE, "EDIT", "", _
        WS_TABSTOP Or WS_VSCROLL Or ES_MULTILINE Or ES_AUTOVSCROLL Or ES_WANTRETURN, 0, hInst)
    If hReadFont <> 0 Then SendMessageW hInput, WM_SETFONT, hReadFont, 0
    hSend = MakeChild(g_hMain, 0, "BUTTON", "Send", WS_TABSTOP Or BS_DEFPUSHBUTTON, ID_SEND, hInst)
    EnableWindow hSend, 0
    oldInputProc = SetWindowLongW(hInput, GWL_WNDPROC, FnPtr(AddressOf InputProc))

    ' The sidebar is its own window, so it hides and moves as one piece.
    hSide = MakeChild(g_hMain, 0, sideClassName, "", WS_CLIPCHILDREN, 0, hInst)
    hNew = MakeChild(hSide, 0, "BUTTON", "New conversation", WS_TABSTOP, ID_NEW, hInst)
    hPin = MakeChild(hSide, 0, "BUTTON", ChrW$(&HAB), WS_TABSTOP, ID_PIN, hInst)
    hList = MakeChild(hSide, WS_EX_CLIENTEDGE, "LISTBOX", "", _
        WS_TABSTOP Or WS_VSCROLL Or LBS_NOTIFY Or LBS_NOINTEGRALHEIGHT, ID_LIST, hInst)
    hShow = MakeChild(g_hMain, 0, "BUTTON", ChrW$(&HBB), WS_TABSTOP, ID_SHOW, hInst)
    SetWindowPos hSide, HWND_TOP, 0, 0, 0, 0, SWP_NOMOVE Or SWP_NOSIZE Or SWP_NOACTIVATE

    ShowWindow g_hMain, SW_SHOWNORMAL
    UpdateWindow g_hMain
    SetFocus hInput

    UiStatus "connecting..."
    If CfgMode = "pipe" Then
        Emit "Starting the connector: " & CfgConnector & vbCrLf, STY_NOTE
        If Mid$(CfgCwd, 2, 1) = ":" Or Left$(CfgCwd, 2) = "\\" Then wd = CfgCwd
        If PipeStart(g_hMain, CfgConnector, wd) Then
            OnNetConnected
        Else
            OnNetFailed "could not start the connector (Win32 error " & PipeError & ")"
        End If
    Else
        Emit "Connecting to " & CfgHost & ":" & CfgPort & "..." & vbCrLf, STY_NOTE
        If Not NetConnect(g_hMain, CfgHost, CfgPort) Then OnNetFailed "could not start Winsock"
    End If

    Do While GetMessageW(m, 0, 0, 0) > 0
        TranslateMessage m
        DispatchMessageW m
    Loop
    NetClose
End Sub

Private Function MakeChild(ByVal parent As Long, ByVal exStyle As Long, ByVal cls As String, ByVal text As String, _
                           ByVal style As Long, ByVal id As Long, ByVal hInst As Long) As Long
    Dim h As Long
    h = CreateWindowExW(exStyle, StrPtr(cls), StrPtr(text), WS_CHILD Or WS_VISIBLE Or WS_CLIPSIBLINGS Or style, _
        0, 0, 10, 10, parent, id, hInst, 0)
    If hFont <> 0 Then SendMessageW h, WM_SETFONT, hFont, 0
    MakeChild = h
End Function

' ---- Layout ----

Private Function ContentLeft() As Long
    If sideShown Then ContentLeft = Px(8) + sideW + Px(6) Else ContentLeft = Px(8) + Px(26) + Px(6)
End Function

Private Sub Layout()
    Dim r As RECT, w As Long, h As Long, mg As Long, bw As Long, ih As Long, x As Long
    GetClientRect g_hMain, r
    w = r.Right
    h = r.Bottom
    mg = Px(8)
    bw = Px(80)
    ih = Px(56)
    If sideShown Then
        MoveWindow hSide, mg, mg, sideW, h - 2 * mg, 1
        ShowWindow hSide, SW_SHOWNA
        ShowWindow hShow, SW_HIDE
    Else
        ShowWindow hSide, SW_HIDE
        MoveWindow hShow, mg, mg, Px(26), Px(26), 1
        ShowWindow hShow, SW_SHOWNA
    End If
    x = ContentLeft()
    MoveWindow hTranscript, x, mg, w - x - mg, h - ih - 3 * mg, 1
    MoveWindow hInput, x, h - ih - mg, w - x - bw - 2 * mg, ih, 1
    MoveWindow hSend, w - bw - mg, h - ih - mg, bw, ih, 1
End Sub

Private Sub LayoutSide()
    Dim r As RECT, bh As Long, gap As Long, pw As Long
    GetClientRect hSide, r
    bh = Px(26)
    gap = Px(6)
    pw = Px(26)
    MoveWindow hNew, 0, 0, r.Right - pw - gap, bh, 1
    MoveWindow hPin, r.Right - pw, 0, pw, bh, 1
    MoveWindow hList, 0, bh + gap, r.Right, r.Bottom - bh - gap, 1
End Sub

Private Function OnDivider(ByVal x As Long, ByVal y As Long) As Boolean
    Dim a As Long
    If Not sideShown Then Exit Function
    a = Px(8) + sideW
    OnDivider = (x >= a And x < a + Px(6))
End Function

' Mouse messages carry where the event happened (signed 16-bit x and y in lParam);
' GetCursorPos would tell where the mouse is *now*, which may already be elsewhere.
Private Sub MsgPoint(ByVal lParam As Long, ByRef x As Long, ByRef y As Long)
    x = lParam And &HFFFF&
    If x > 32767 Then x = x - 65536
    y = (lParam \ &H10000) And &HFFFF&
    If y > 32767 Then y = y - 65536
End Sub

Private Sub ClientCursor(ByRef x As Long, ByRef y As Long)
    Dim pt As POINTAPI
    GetCursorPos pt
    ScreenToClient g_hMain, pt
    x = pt.x
    y = pt.y
End Sub

' ---- Showing and hiding the sidebar ----

Private Sub ToggleSide()
    sideShown = Not sideShown
    Layout
    If sideShown Then SetFocus hList Else SetFocus hInput
End Sub

' ---- Window procedures ----

Public Function WndProc(ByVal hwnd As Long, ByVal uMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
    Dim x As Long, y As Long
    On Error GoTo failed
    Select Case uMsg
        Case WM_SIZE
            Layout
            Exit Function
        Case WM_SETFOCUS
            SetFocus hInput
            Exit Function
        Case WM_COMMAND
            Select Case wParam And &HFFFF&
                Case ID_SEND
                    SendOrStop
                    Exit Function
                Case ID_NEW
                    NewConversation
                    Exit Function
                Case ID_PIN, ID_SHOW
                    ToggleSide
                    Exit Function
                Case ID_LIST
                    If ((wParam \ &H10000) And &HFFFF&) = LBN_SELCHANGE Then ListClicked
                    Exit Function
            End Select
        Case WM_SETCURSOR
            If wParam = g_hMain And (lParam And &HFFFF&) = HTCLIENT Then
                ClientCursor x, y
                If OnDivider(x, y) Or dragging Then
                    SetCursor LoadCursorW(0, IDC_SIZEWE)
                    WndProc = 1
                    Exit Function
                End If
            End If
        Case WM_MOUSEMOVE
            MsgPoint lParam, x, y
            If dragging Then
                sideW = x - Px(8) - Px(3)
                If sideW < Px(120) Then sideW = Px(120)
                If sideW > Px(480) Then sideW = Px(480)
                Layout
            End If
            Exit Function
        Case WM_LBUTTONDOWN
            MsgPoint lParam, x, y
            If OnDivider(x, y) Then
                dragging = True
                SetCapture g_hMain
            End If
            Exit Function
        Case WM_LBUTTONUP
            If dragging Then
                dragging = False
                ReleaseCapture
            End If
            Exit Function
        Case WM_TIMER
            If wParam = PIPE_TIMER Then PipePoll
            Exit Function
        Case WM_SOCKET
            NetOnSocket lParam
            Exit Function
        Case WM_APP_PERM
            AskPermission
            Exit Function
        Case WM_DESTROY
            SaveZoom
            PostQuitMessage 0
            Exit Function
    End Select
    WndProc = DefWindowProcW(hwnd, uMsg, wParam, lParam)
    Exit Function
failed:
    Emit vbCrLf & "[internal error " & Err.Number & ": " & Err.Description & "]" & vbCrLf, STY_ERROR
End Function

' The sidebar container: lays out its children and passes their commands up.
Public Function SideProc(ByVal hwnd As Long, ByVal uMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
    Select Case uMsg
        Case WM_SIZE
            LayoutSide
            Exit Function
        Case WM_COMMAND
            SideProc = SendMessageW(g_hMain, WM_COMMAND, wParam, lParam)
            Exit Function
    End Select
    SideProc = DefWindowProcW(hwnd, uMsg, wParam, lParam)
End Function

' The input box: Enter sends, Shift+Enter is a new line, Esc stops Claude, Ctrl+A selects all.
Public Function InputProc(ByVal hwnd As Long, ByVal uMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
    If uMsg = WM_KEYDOWN Then
        If wParam = VK_RETURN And GetKeyState(VK_SHIFT) >= 0 Then
            If Not Busy Then PostMessageW g_hMain, WM_COMMAND, ID_SEND, 0
            Exit Function
        ElseIf wParam = VK_ESCAPE Then
            AcpCancel
            Exit Function
        ElseIf wParam = &H41 And GetKeyState(VK_CONTROL) < 0 Then
            ' Ctrl+A: select all (plain EDIT controls only learned this in Vista)
            SendMessageW hwnd, EM_SETSEL, 0, -1
            Exit Function
        End If
    ElseIf uMsg = WM_CHAR Then
        If wParam = 1 Then Exit Function ' the Ctrl+A character itself would just beep
        If (wParam = 13 Or wParam = 10) And GetKeyState(VK_SHIFT) >= 0 Then Exit Function
        If wParam = 27 Then Exit Function
    End If
    InputProc = CallWindowProcW(oldInputProc, hwnd, uMsg, wParam, lParam)
End Function

' ---- Actions ----

Private Sub SendOrStop()
    Dim text As String
    If Busy Then
        AcpCancel
        Exit Sub
    End If
    If SessionId = "" Then Exit Sub
    text = GetText(hInput)
    If Trim$(Replace(Replace(text, vbCr, ""), vbLf, "")) = "" Then Exit Sub
    SetText hInput, ""
    UiUserText text
    EnsureNewLine
    AcpPrompt text
    SetText hSend, "Stop"
    UiStatus "working..."
End Sub

Private Sub NewConversation()
    If Busy Or Not Connected Then Exit Sub
    RichClear
    lastRole = 0
    Emit "New conversation." & vbCrLf, STY_NOTE
    EnableWindow hSend, 0
    UiStatus "starting session..."
    AcpNew
    SelectCurrent
    SetFocus hInput
End Sub

Private Sub ListClicked()
    Dim idx As Long
    idx = SendMessageW(hList, LB_GETCURSEL, 0, 0)
    If idx < 0 Or idx >= sessCount Then Exit Sub
    If sessIds(idx) = SessionId Then Exit Sub
    If Busy Then
        SelectCurrent ' finish (or stop) the current answer first
        Exit Sub
    End If
    RichClear
    lastRole = 0
    SendMessageW hTranscript, WM_SETREDRAW, 0, 0 ' replaying is much faster without repainting each line
    EnableWindow hSend, 0
    UiStatus "opening..."
    AcpLoad sessIds(idx)
End Sub

Private Sub SelectCurrent()
    Dim i As Long
    For i = 0 To sessCount - 1
        If sessIds(i) = SessionId Then
            SendMessageW hList, LB_SETCURSEL, i, 0
            Exit Sub
        End If
    Next
    SendMessageW hList, LB_SETCURSEL, -1, 0
End Sub

Private Sub AskPermission()
    Dim r As Long
    If Not PermPending Then Exit Sub
    If GetForegroundWindow() <> g_hMain Then FlashWindow g_hMain, 1
    r = MsgBox32(g_hMain, "Claude wants to use:" & vbCrLf & vbCrLf & PermText & vbCrLf & vbCrLf & "Allow it?", _
        "ccdesk32 - permission", MB_YESNO Or MB_ICONQUESTION)
    AcpAnswerPermission (r = IDYES)
    If r = IDYES Then UiNote "allowed" Else UiNote "denied"
End Sub

' ---- What modAcp and modNet report ----

Public Sub UiStatus(ByVal s As String)
    If s = statusText Then Exit Sub
    statusText = s
    SetText g_hMain, "ccdesk32 - " & s
End Sub

Public Sub UiReady()
    If CfgMode = "pipe" Then
        Emit "Ready. Claude is working in " & CfgCwd & "." & vbCrLf, STY_NOTE
    Else
        Emit "Ready. Claude is working in " & CfgCwd & " on the host." & vbCrLf, STY_NOTE
    End If
    EnableWindow hSend, 1
    UiStatus "ready"
End Sub

Public Sub UiSessions(ByVal arr As Object)
    Dim o As Variant, t As String
    SendMessageW hList, LB_RESETCONTENT, 0, 0
    sessCount = 0
    If arr Is Nothing Then Exit Sub
    If arr.Count = 0 Then Exit Sub
    ReDim sessIds(arr.Count - 1)
    For Each o In arr
        t = Trim$(Replace(Replace(JsonStr(o, "title"), vbCr, " "), vbLf, " "))
        If t = "" Then t = "(untitled)"
        SendMessageW hList, LB_ADDSTRING, 0, StrPtr(t)
        sessIds(sessCount) = JsonStr(o, "sessionId")
        sessCount = sessCount + 1
    Next
    SelectCurrent
End Sub

Public Sub UiLoaded()
    EnsureNewLine
    SendMessageW hTranscript, WM_SETREDRAW, 1, 0
    InvalidateRect hTranscript, 0, 1
    RichScrollEnd
    EnableWindow hSend, 1
    SetText hSend, "Send"
    UiStatus "ready"
    SelectCurrent
    SetFocus hInput
End Sub

Public Sub UiUserText(ByVal s As String)
    If lastRole <> 1 Then
        EnsureNewLine
        Emit vbCrLf & "You" & vbCrLf, STY_YOU
        lastRole = 1
    End If
    Emit s, STY_NORMAL
End Sub

Public Sub UiAgentText(ByVal s As String)
    If lastRole <> 2 Then
        EnsureNewLine
        Emit vbCrLf & "Claude" & vbCrLf, STY_CLAUDE
        lastRole = 2
    End If
    If Not Loading Then UiStatus "writing..."
    AgentText s
End Sub

Public Sub UiTool(ByVal title As String)
    EnsureNewLine
    Emit ChrW$(&HBB) & " " & title & vbCrLf, STY_TOOL
    If Not Loading Then UiStatus "using tools..."
End Sub

Public Sub UiNote(ByVal s As String)
    EnsureNewLine
    Emit s & vbCrLf, STY_NOTE
End Sub

Public Sub UiError(ByVal s As String)
    EnsureNewLine
    Emit "Error: " & s & vbCrLf, STY_ERROR
End Sub

Public Sub UiTurnEnded()
    EnsureNewLine
    SetText hSend, "Send"
    UiStatus "ready"
    AcpList ' titles appear (and change) as conversations go on
End Sub

Public Sub OnNetConnected()
    Emit "Connected. Starting Claude Code..." & vbCrLf, STY_NOTE
    UiStatus "starting Claude..."
    AcpStart
End Sub

Public Sub OnNetFailed(ByVal why As String)
    UiError why
    UiStatus "offline"
    EnableWindow hSend, 0
    SessionId = ""
    Busy = False
    Loading = False
    SendMessageW hTranscript, WM_SETREDRAW, 1, 0
End Sub
