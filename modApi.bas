Attribute VB_Name = "modApi"
' Win32 declarations. Every string goes in through StrPtr to the W functions,
' so the whole UI is Unicode even though VB6 itself would convert to ANSI.
Option Explicit

Public Type POINTAPI
    x As Long
    y As Long
End Type

Public Type MSG
    hwnd As Long
    message As Long
    wParam As Long
    lParam As Long
    time As Long
    pt As POINTAPI
End Type

Public Type WNDCLASSEXW
    cbSize As Long
    style As Long
    lpfnWndProc As Long
    cbClsExtra As Long
    cbWndExtra As Long
    hInstance As Long
    hIcon As Long
    hCursor As Long
    hbrBackground As Long
    lpszMenuName As Long
    lpszClassName As Long
    hIconSm As Long
End Type

Public Type RECT
    Left As Long
    Top As Long
    Right As Long
    Bottom As Long
End Type

Public Declare Function GetModuleHandleW Lib "kernel32" (ByVal lpModuleName As Long) As Long
Public Declare Function RegisterClassExW Lib "user32" (wc As WNDCLASSEXW) As Integer
Public Declare Function CreateWindowExW Lib "user32" (ByVal dwExStyle As Long, ByVal lpClassName As Long, ByVal lpWindowName As Long, ByVal dwStyle As Long, ByVal x As Long, ByVal y As Long, ByVal nWidth As Long, ByVal nHeight As Long, ByVal hWndParent As Long, ByVal hMenu As Long, ByVal hInstance As Long, ByVal lpParam As Long) As Long
Public Declare Function DefWindowProcW Lib "user32" (ByVal hwnd As Long, ByVal uMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Public Declare Function CallWindowProcW Lib "user32" (ByVal lpPrevWndFunc As Long, ByVal hwnd As Long, ByVal uMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Public Declare Function SetWindowLongW Lib "user32" (ByVal hwnd As Long, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long
Public Declare Function GetMessageW Lib "user32" (lpMsg As MSG, ByVal hwnd As Long, ByVal wMsgFilterMin As Long, ByVal wMsgFilterMax As Long) As Long
Public Declare Function TranslateMessage Lib "user32" (lpMsg As MSG) As Long
Public Declare Function DispatchMessageW Lib "user32" (lpMsg As MSG) As Long
Public Declare Sub PostQuitMessage Lib "user32" (ByVal nExitCode As Long)
Public Declare Function PostMessageW Lib "user32" (ByVal hwnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Public Declare Function SendMessageW Lib "user32" (ByVal hwnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Public Declare Function ShowWindow Lib "user32" (ByVal hwnd As Long, ByVal nCmdShow As Long) As Long
Public Declare Function UpdateWindow Lib "user32" (ByVal hwnd As Long) As Long
Public Declare Function MoveWindow Lib "user32" (ByVal hwnd As Long, ByVal x As Long, ByVal y As Long, ByVal nWidth As Long, ByVal nHeight As Long, ByVal bRepaint As Long) As Long
Public Declare Function SetFocus Lib "user32" (ByVal hwnd As Long) As Long
Public Declare Function EnableWindow Lib "user32" (ByVal hwnd As Long, ByVal bEnable As Long) As Long
Public Declare Function LoadCursorW Lib "user32" (ByVal hInstance As Long, ByVal lpCursorName As Long) As Long
Public Declare Function LoadIconW Lib "user32" (ByVal hInstance As Long, ByVal lpIconName As Long) As Long
Public Declare Function SetWindowTextW Lib "user32" (ByVal hwnd As Long, ByVal lpString As Long) As Long
Public Declare Function GetWindowTextW Lib "user32" (ByVal hwnd As Long, ByVal lpString As Long, ByVal nMaxCount As Long) As Long
Public Declare Function GetWindowTextLengthW Lib "user32" (ByVal hwnd As Long) As Long
Public Declare Function MessageBoxW Lib "user32" (ByVal hwnd As Long, ByVal lpText As Long, ByVal lpCaption As Long, ByVal wType As Long) As Long
Public Declare Function GetKeyState Lib "user32" (ByVal nVirtKey As Long) As Integer
Public Declare Function GetClientRect Lib "user32" (ByVal hwnd As Long, lpRect As RECT) As Long
Public Declare Function SystemParametersInfoW Lib "user32" (ByVal uAction As Long, ByVal uParam As Long, ByVal lpvParam As Long, ByVal fuWinIni As Long) As Long
Public Declare Function GetSysColor Lib "user32" (ByVal nIndex As Long) As Long
Public Declare Function GetSysColorBrush Lib "user32" (ByVal nIndex As Long) As Long
Public Declare Function FlashWindow Lib "user32" (ByVal hwnd As Long, ByVal bInvert As Long) As Long
Public Declare Function GetForegroundWindow Lib "user32" () As Long

Public Declare Function CreateFontIndirectW Lib "gdi32" (ByVal lpLogFont As Long) As Long
Public Declare Function SetBkColor Lib "gdi32" (ByVal hdc As Long, ByVal crColor As Long) As Long
Public Declare Function SetTextColor Lib "gdi32" (ByVal hdc As Long, ByVal crColor As Long) As Long

Public Declare Function WideCharToMultiByte Lib "kernel32" (ByVal CodePage As Long, ByVal dwFlags As Long, ByVal lpWideCharStr As Long, ByVal cchWideChar As Long, ByVal lpMultiByteStr As Long, ByVal cbMultiByte As Long, ByVal lpDefaultChar As Long, ByVal lpUsedDefaultChar As Long) As Long
Public Declare Function MultiByteToWideChar Lib "kernel32" (ByVal CodePage As Long, ByVal dwFlags As Long, ByVal lpMultiByteStr As Long, ByVal cbMultiByte As Long, ByVal lpWideCharStr As Long, ByVal cchWideChar As Long) As Long
Public Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (Destination As Any, Source As Any, ByVal Length As Long)
Public Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
Public Declare Function GetPrivateProfileStringA Lib "kernel32" (ByVal lpApplicationName As String, ByVal lpKeyName As String, ByVal lpDefault As String, ByVal lpReturnedString As String, ByVal nSize As Long, ByVal lpFileName As String) As Long
Public Declare Function WritePrivateProfileStringA Lib "kernel32" (ByVal lpApplicationName As String, ByVal lpKeyName As String, ByVal lpString As String, ByVal lpFileName As String) As Long

Public Declare Function LoadLibraryW Lib "kernel32" (ByVal lpLibFileName As Long) As Long
Public Declare Function GetVersion Lib "kernel32" () As Long
Public Declare Sub InitCommonControls Lib "comctl32" ()
Public Declare Function GetDC Lib "user32" (ByVal hwnd As Long) As Long
Public Declare Function ReleaseDC Lib "user32" (ByVal hwnd As Long, ByVal hdc As Long) As Long
Public Declare Function GetDeviceCaps Lib "gdi32" (ByVal hdc As Long, ByVal nIndex As Long) As Long

Public Declare Function GetSystemMetrics Lib "user32" (ByVal nIndex As Long) As Long
Public Declare Function LoadImageW Lib "user32" (ByVal hInst As Long, ByVal lpszName As Long, ByVal uType As Long, ByVal cxDesired As Long, ByVal cyDesired As Long, ByVal fuLoad As Long) As Long

Public Declare Function SetWindowPos Lib "user32" (ByVal hwnd As Long, ByVal hWndInsertAfter As Long, ByVal x As Long, ByVal y As Long, ByVal cx As Long, ByVal cy As Long, ByVal wFlags As Long) As Long
Public Declare Function GetWindowRect Lib "user32" (ByVal hwnd As Long, lpRect As RECT) As Long
Public Declare Function SetCapture Lib "user32" (ByVal hwnd As Long) As Long
Public Declare Function ReleaseCapture Lib "user32" () As Long
Public Declare Function SetCursor Lib "user32" (ByVal hCursor As Long) As Long
Public Declare Function GetCursorPos Lib "user32" (lpPoint As POINTAPI) As Long
Public Declare Function ScreenToClient Lib "user32" (ByVal hwnd As Long, lpPoint As POINTAPI) As Long
Public Declare Function AnimateWindow Lib "user32" (ByVal hwnd As Long, ByVal dwTime As Long, ByVal dwFlags As Long) As Long
Public Declare Function SetTimer Lib "user32" (ByVal hwnd As Long, ByVal nIDEvent As Long, ByVal uElapse As Long, ByVal lpTimerFunc As Long) As Long
Public Declare Function KillTimer Lib "user32" (ByVal hwnd As Long, ByVal nIDEvent As Long) As Long
Public Declare Function InvalidateRect Lib "user32" (ByVal hwnd As Long, ByVal lpRect As Long, ByVal bErase As Long) As Long
Public Declare Function FillRect Lib "user32" (ByVal hdc As Long, lpRect As RECT, ByVal hBrush As Long) As Long

' Window styles
Public Const WS_OVERLAPPEDWINDOW As Long = &HCF0000
Public Const WS_CHILD As Long = &H40000000
Public Const WS_VISIBLE As Long = &H10000000
Public Const WS_VSCROLL As Long = &H200000
Public Const WS_TABSTOP As Long = &H10000
Public Const WS_EX_CLIENTEDGE As Long = &H200
Public Const WS_CLIPSIBLINGS As Long = &H4000000
Public Const WS_CLIPCHILDREN As Long = &H2000000
Public Const LBS_NOTIFY As Long = &H1
Public Const LBS_NOINTEGRALHEIGHT As Long = &H100
Public Const LB_ADDSTRING As Long = &H180
Public Const LB_RESETCONTENT As Long = &H184
Public Const LB_SETCURSEL As Long = &H186
Public Const LB_GETCURSEL As Long = &H188
Public Const LBN_SELCHANGE As Long = 1
Public Const HWND_TOP As Long = 0
Public Const SWP_NOSIZE As Long = &H1
Public Const SWP_NOMOVE As Long = &H2
Public Const SWP_NOACTIVATE As Long = &H10
Public Const SW_HIDE As Long = 0
Public Const SW_SHOWNA As Long = 8
Public Const AW_HOR_POSITIVE As Long = &H1
Public Const AW_HOR_NEGATIVE As Long = &H2
Public Const AW_HIDE As Long = &H10000
Public Const AW_SLIDE As Long = &H40000
Public Const HTCLIENT As Long = 1
Public Const IDC_SIZEWE As Long = 32644
Public Const ES_MULTILINE As Long = &H4
Public Const ES_AUTOVSCROLL As Long = &H40
Public Const ES_READONLY As Long = &H800
Public Const ES_WANTRETURN As Long = &H1000
Public Const BS_DEFPUSHBUTTON As Long = &H1
Public Const CW_USEDEFAULT As Long = &H80000000
Public Const GWL_WNDPROC As Long = -4

' Messages
Public Const WM_DESTROY As Long = &H2
Public Const WM_SIZE As Long = &H5
Public Const WM_SETFOCUS As Long = &H7
Public Const WM_SETFONT As Long = &H30
Public Const EM_GETZOOM As Long = &H4E0
Public Const EM_SETZOOM As Long = &H4E1
Public Const WM_SETREDRAW As Long = &HB
Public Const WM_SETCURSOR As Long = &H20
Public Const WM_TIMER As Long = &H113
Public Const WM_MOUSEMOVE As Long = &H200
Public Const WM_LBUTTONDOWN As Long = &H201
Public Const WM_LBUTTONUP As Long = &H202
Public Const WM_PRINTCLIENT As Long = &H318
Public Const WM_KEYDOWN As Long = &H100
Public Const WM_CHAR As Long = &H102
Public Const WM_COMMAND As Long = &H111
Public Const WM_CTLCOLORSTATIC As Long = &H138
Public Const WM_APP As Long = &H8000&
Public Const WM_SOCKET As Long = WM_APP + 1     ' WSAAsyncSelect notifications
Public Const WM_APP_PERM As Long = WM_APP + 2   ' show a queued permission request
Public Const EM_SETSEL As Long = &HB1
Public Const EM_SCROLLCARET As Long = &HB7
Public Const EM_REPLACESEL As Long = &HC2
Public Const EM_SETLIMITTEXT As Long = &HC5

' Misc
Public Const VK_RETURN As Long = &HD
Public Const VK_SHIFT As Long = &H10
Public Const VK_CONTROL As Long = &H11
Public Const VK_ESCAPE As Long = &H1B
Public Const COLOR_WINDOW As Long = 5
Public Const COLOR_WINDOWTEXT As Long = 8
Public Const COLOR_BTNFACE As Long = 15
Public Const IDC_ARROW As Long = 32512
Public Const IDI_APPLICATION As Long = 32512
Public Const SPI_GETNONCLIENTMETRICS As Long = &H29
Public Const MB_YESNO As Long = &H4
Public Const MB_ICONQUESTION As Long = &H20
Public Const MB_ICONERROR As Long = &H10
Public Const IDYES As Long = 6
Public Const SW_SHOWNORMAL As Long = 1
Public Const CP_UTF8 As Long = 65001

' Unicode-safe helpers
Public Sub SetText(ByVal hwnd As Long, ByVal text As String)
    SetWindowTextW hwnd, StrPtr(text)
End Sub

Public Function GetText(ByVal hwnd As Long) As String
    Dim n As Long, s As String
    n = GetWindowTextLengthW(hwnd)
    If n = 0 Then Exit Function
    s = String$(n, vbNullChar)
    GetWindowTextW hwnd, StrPtr(s), n + 1
    GetText = s
End Function

Public Function MsgBox32(ByVal hwnd As Long, ByVal text As String, ByVal caption As String, ByVal flags As Long) As Long
    MsgBox32 = MessageBoxW(hwnd, StrPtr(text), StrPtr(caption), flags)
End Function
