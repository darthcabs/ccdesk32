Attribute VB_Name = "modNet"
' The connection to the ACP connector, newline-delimited JSON in UTF-8, two ways:
'  - TCP (the VMs): raw Winsock 2, event-driven through WSAAsyncSelect -> WM_SOCKET.
'  - Pipe (a real Windows 10/11): CreateProcess with redirected stdin/stdout,
'    polled every 30 ms with PeekNamedPipe from a WM_TIMER, so the UI never blocks.
Option Explicit

Private Type SOCKADDR_IN
    sin_family As Integer
    sin_port As Integer
    sin_addr As Long
    sin_zero(7) As Byte
End Type

Private Type SECURITY_ATTRIBUTES
    nLength As Long
    lpSecurityDescriptor As Long
    bInheritHandle As Long
End Type

Private Type STARTUPINFOW
    cb As Long
    lpReserved As Long
    lpDesktop As Long
    lpTitle As Long
    dwX As Long
    dwY As Long
    dwXSize As Long
    dwYSize As Long
    dwXCountChars As Long
    dwYCountChars As Long
    dwFillAttribute As Long
    dwFlags As Long
    wShowWindow As Integer
    cbReserved2 As Integer
    lpReserved2 As Long
    hStdInput As Long
    hStdOutput As Long
    hStdError As Long
End Type

Private Type PROCESS_INFORMATION
    hProcess As Long
    hThread As Long
    dwProcessId As Long
    dwThreadId As Long
End Type

Private Declare Function WSAStartup Lib "ws2_32.dll" (ByVal wVersionRequested As Integer, lpWSAData As Any) As Long
Private Declare Function ws_socket Lib "ws2_32.dll" Alias "socket" (ByVal af As Long, ByVal s_type As Long, ByVal protocol As Long) As Long
Private Declare Function ws_connect Lib "ws2_32.dll" Alias "connect" (ByVal s As Long, name As SOCKADDR_IN, ByVal namelen As Long) As Long
Private Declare Function ws_send Lib "ws2_32.dll" Alias "send" (ByVal s As Long, buf As Any, ByVal length As Long, ByVal flags As Long) As Long
Private Declare Function ws_recv Lib "ws2_32.dll" Alias "recv" (ByVal s As Long, buf As Any, ByVal length As Long, ByVal flags As Long) As Long
Private Declare Function closesocket Lib "ws2_32.dll" (ByVal s As Long) As Long
Private Declare Function WSAAsyncSelect Lib "ws2_32.dll" (ByVal s As Long, ByVal hwnd As Long, ByVal wMsg As Long, ByVal lEvent As Long) As Long
Private Declare Function htons Lib "ws2_32.dll" (ByVal hostshort As Integer) As Integer
Private Declare Function inet_addr Lib "ws2_32.dll" (ByVal cp As String) As Long

Private Declare Function CreatePipe Lib "kernel32" (phReadPipe As Long, phWritePipe As Long, lpPipeAttributes As SECURITY_ATTRIBUTES, ByVal nSize As Long) As Long
Private Declare Function SetHandleInformation Lib "kernel32" (ByVal hObject As Long, ByVal dwMask As Long, ByVal dwFlags As Long) As Long
Private Declare Function CreateProcessW Lib "kernel32" (ByVal lpApplicationName As Long, ByVal lpCommandLine As Long, ByVal lpProcessAttributes As Long, ByVal lpThreadAttributes As Long, ByVal bInheritHandles As Long, ByVal dwCreationFlags As Long, ByVal lpEnvironment As Long, ByVal lpCurrentDirectory As Long, lpStartupInfo As STARTUPINFOW, lpProcessInformation As PROCESS_INFORMATION) As Long
Private Declare Function CreateFileW Lib "kernel32" (ByVal lpFileName As Long, ByVal dwDesiredAccess As Long, ByVal dwShareMode As Long, lpSecurityAttributes As SECURITY_ATTRIBUTES, ByVal dwCreationDisposition As Long, ByVal dwFlagsAndAttributes As Long, ByVal hTemplateFile As Long) As Long
Private Declare Function PeekNamedPipe Lib "kernel32" (ByVal hNamedPipe As Long, ByVal lpBuffer As Long, ByVal nBufferSize As Long, ByVal lpBytesRead As Long, lpTotalBytesAvail As Long, ByVal lpBytesLeftThisMessage As Long) As Long
Private Declare Function ReadFile Lib "kernel32" (ByVal hFile As Long, lpBuffer As Any, ByVal nNumberOfBytesToRead As Long, lpNumberOfBytesRead As Long, ByVal lpOverlapped As Long) As Long
Private Declare Function WriteFile Lib "kernel32" (ByVal hFile As Long, lpBuffer As Any, ByVal nNumberOfBytesToWrite As Long, lpNumberOfBytesWritten As Long, ByVal lpOverlapped As Long) As Long
Private Declare Function CloseHandle Lib "kernel32" (ByVal hObject As Long) As Long
Private Declare Function TerminateProcess Lib "kernel32" (ByVal hProcess As Long, ByVal uExitCode As Long) As Long

Private Const AF_INET As Long = 2
Private Const SOCK_STREAM As Long = 1
Private Const IPPROTO_TCP As Long = 6
Private Const FD_READ As Long = &H1
Private Const FD_CONNECT As Long = &H10
Private Const FD_CLOSE As Long = &H20
Private Const WSAEWOULDBLOCK As Long = 10035
Private Const INVALID_SOCKET As Long = -1
Private Const HANDLE_FLAG_INHERIT As Long = 1
Private Const STARTF_USESTDHANDLES As Long = &H100
Private Const CREATE_NO_WINDOW As Long = &H8000000
Private Const GENERIC_WRITE As Long = &H40000000
Private Const FILE_SHARE_READ As Long = 1
Private Const CREATE_ALWAYS As Long = 2

Public Const PIPE_TIMER As Long = 1

Private sock As Long
Private pipeMode As Boolean
Private hChildIn As Long      ' we write requests here
Private hChildOut As Long     ' we read the connector's output here
Private hChild As Long
Private pollHwnd As Long
Private rx() As Byte
Private rxLen As Long
Private scanPos As Long
Public Connected As Boolean
Public ConnectorLog As String
Public PipeError As Long

Private Sub ResetBuffer()
    ReDim rx(65535)
    rxLen = 0
    scanPos = 0
End Sub

' ---- TCP ----

Public Function NetConnect(ByVal hwnd As Long, ByVal host As String, ByVal port As Long) As Boolean
    Dim wsa(399) As Byte, sa As SOCKADDR_IN, r As Long
    WSAStartup &H202, wsa(0)
    sock = ws_socket(AF_INET, SOCK_STREAM, IPPROTO_TCP)
    If sock = INVALID_SOCKET Then Exit Function
    ResetBuffer
    ' Async from here on: connect returns WOULDBLOCK and FD_CONNECT reports the outcome.
    WSAAsyncSelect sock, hwnd, WM_SOCKET, FD_CONNECT Or FD_READ Or FD_CLOSE
    sa.sin_family = AF_INET
    sa.sin_port = htons(CInt(port))
    sa.sin_addr = inet_addr(host)
    r = ws_connect(sock, sa, Len(sa))
    If r <> 0 Then
        If Err.LastDllError <> WSAEWOULDBLOCK Then Exit Function
    End If
    NetConnect = True
End Function

Public Sub NetOnSocket(ByVal lParam As Long)
    Dim ev As Long, er As Long
    ev = lParam And &HFFFF&
    er = (lParam \ &H10000) And &HFFFF&
    Select Case ev
        Case FD_CONNECT
            If er <> 0 Then
                OnNetFailed "could not connect (Winsock error " & er & ")"
            Else
                Connected = True
                OnNetConnected
            End If
        Case FD_READ
            ReadSocket
        Case FD_CLOSE
            ReadSocket
            NetClose
            OnNetFailed "connection closed by the host"
    End Select
End Sub

Private Sub ReadSocket()
    Dim buf(16383) As Byte, r As Long
    Do
        r = ws_recv(sock, buf(0), 16384, 0)
        If r <= 0 Then Exit Do
        AppendRx buf, r
    Loop
    ProcessLines
End Sub

' ---- Pipe: run the connector as a child process ----

Public Function PipeStart(ByVal hwnd As Long, ByVal cmdLine As String, ByVal workDir As String) As Boolean
    Dim sa As SECURITY_ATTRIBUTES, si As STARTUPINFOW, pi As PROCESS_INFORMATION
    Dim outW As Long, inR As Long, hErr As Long, cmd As String, wdPtr As Long

    sa.nLength = Len(sa)
    sa.bInheritHandle = 1
    PipeError = 0
    If CreatePipe(hChildOut, outW, sa, 0) = 0 Then Exit Function
    If CreatePipe(inR, hChildIn, sa, 0) = 0 Then Exit Function
    ' Our ends must not leak into the child, or it never sees end-of-file.
    SetHandleInformation hChildOut, HANDLE_FLAG_INHERIT, 0
    SetHandleInformation hChildIn, HANDLE_FLAG_INHERIT, 0
    ConnectorLog = Environ$("TEMP") & "\ccdesk32-connector.log"
    hErr = CreateFileW(StrPtr(ConnectorLog), GENERIC_WRITE, FILE_SHARE_READ, sa, CREATE_ALWAYS, 0, 0)

    si.cb = Len(si)
    si.dwFlags = STARTF_USESTDHANDLES
    si.hStdInput = inR
    si.hStdOutput = outW
    si.hStdError = hErr
    cmd = cmdLine ' CreateProcessW may write into the command line buffer
    If workDir <> "" Then wdPtr = StrPtr(workDir)
    If CreateProcessW(0, StrPtr(cmd), 0, 0, 1, CREATE_NO_WINDOW, 0, wdPtr, si, pi) = 0 Then
        PipeError = Err.LastDllError
        CloseHandle outW
        CloseHandle inR
        If hErr <> -1 Then CloseHandle hErr
        Exit Function
    End If
    CloseHandle outW ' the child holds its own copies now
    CloseHandle inR
    If hErr <> -1 Then CloseHandle hErr
    CloseHandle pi.hThread
    hChild = pi.hProcess

    ResetBuffer
    pipeMode = True
    Connected = True
    pollHwnd = hwnd
    SetTimer hwnd, PIPE_TIMER, 30, 0
    PipeStart = True
End Function

' WM_TIMER: read whatever the connector has written.
Public Sub PipePoll()
    Dim avail As Long, got As Long, buf(65535) As Byte, n As Long
    If Not pipeMode Then Exit Sub
    Do
        If PeekNamedPipe(hChildOut, 0, 0, 0, avail, 0) = 0 Then
            NetClose
            OnNetFailed "the connector exited (see " & ConnectorLog & ")"
            Exit Sub
        End If
        If avail = 0 Then Exit Do
        n = avail
        If n > 65536 Then n = 65536
        If ReadFile(hChildOut, buf(0), n, got, 0) = 0 Or got = 0 Then Exit Do
        AppendRx buf, got
    Loop
    ProcessLines
End Sub

' ---- Shared ----

Public Sub NetClose()
    If pipeMode Then
        KillTimer pollHwnd, PIPE_TIMER
        If hChildIn <> 0 Then CloseHandle hChildIn
        If hChildOut <> 0 Then CloseHandle hChildOut
        If hChild <> 0 Then
            TerminateProcess hChild, 0
            CloseHandle hChild
        End If
        hChildIn = 0
        hChildOut = 0
        hChild = 0
        pipeMode = False
    ElseIf sock <> 0 And sock <> INVALID_SOCKET Then
        closesocket sock
    End If
    sock = 0
    Connected = False
End Sub

Private Sub AppendRx(buf() As Byte, ByVal n As Long)
    If rxLen + n > UBound(rx) + 1 Then ReDim Preserve rx((rxLen + n) * 2)
    CopyMemory rx(rxLen), buf(0), n
    rxLen = rxLen + n
End Sub

Private Sub ProcessLines()
    Dim i As Long, lineStart As Long, oneLine As String
    lineStart = 0
    For i = scanPos To rxLen - 1
        If rx(i) = 10 Then
            If i > lineStart Then
                oneLine = DecodeUtf8(lineStart, i - lineStart)
                AcpHandleLine oneLine
            End If
            lineStart = i + 1
        End If
    Next
    If lineStart > 0 Then
        If lineStart < rxLen Then CopyMemory rx(0), rx(lineStart), rxLen - lineStart
        rxLen = rxLen - lineStart
    End If
    scanPos = rxLen ' the rest has no newline yet
End Sub

Private Function DecodeUtf8(ByVal start As Long, ByVal count As Long) As String
    Dim n As Long, s As String
    n = MultiByteToWideChar(CP_UTF8, 0, VarPtr(rx(start)), count, 0, 0)
    If n <= 0 Then Exit Function
    s = String$(n, vbNullChar)
    MultiByteToWideChar CP_UTF8, 0, VarPtr(rx(start)), count, StrPtr(s), n
    DecodeUtf8 = s
End Function

' Sends one JSON-RPC message (a line). Our JSON is pure ASCII, but encode properly anyway.
Public Function NetSendLine(ByVal text As String) As Boolean
    Dim b() As Byte, n As Long, off As Long, r As Long, written As Long
    If Not Connected Then Exit Function
    text = text & vbLf
    n = WideCharToMultiByte(CP_UTF8, 0, StrPtr(text), Len(text), 0, 0, 0, 0)
    ReDim b(n - 1)
    WideCharToMultiByte CP_UTF8, 0, StrPtr(text), Len(text), VarPtr(b(0)), n, 0, 0
    If pipeMode Then
        Do While off < n
            If WriteFile(hChildIn, b(off), n - off, written, 0) = 0 Then Exit Function
            off = off + written
        Loop
        NetSendLine = True
        Exit Function
    End If
    Do While off < n
        r = ws_send(sock, b(off), n - off, 0)
        If r < 0 Then
            If Err.LastDllError <> WSAEWOULDBLOCK Then Exit Function
            Sleep 10
        Else
            off = off + r
        End If
    Loop
    NetSendLine = True
End Function
