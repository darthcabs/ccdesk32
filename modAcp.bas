Attribute VB_Name = "modAcp"
' The Agent Client Protocol, as ccdesk speaks it: initialize, then session/list
' (the sidebar) and session/new or session/load, then session/prompt. The answer
' streams in as session/update notifications, and session/request_permission
' asks before Claude runs tools.
Option Explicit

Private nextId As Long
Private initId As Long
Private newId As Long
Private loadId As Long
Private listId As Long
Private promptId As Long
Public SessionId As String
Public Busy As Boolean
Public Loading As Boolean

' The permission request waiting to be shown (see WM_APP_PERM in modMain).
Public PermPending As Boolean
Public PermRequestId As String
Public PermText As String
Public PermAllowId As String
Public PermRejectId As String

Private Function NewRequestId() As Long
    nextId = nextId + 1
    NewRequestId = nextId
End Function

Private Function Request(ByVal method As String, ByVal paramsJson As String) As Long
    Dim id As Long
    id = NewRequestId()
    NetSendLine Q("{'jsonrpc':'2.0','id':") & id & Q(",'method':") & JsonQuote(method) & Q(",'params':") & paramsJson & "}"
    Request = id
End Function

Public Sub AcpStart()
    SessionId = ""
    initId = Request("initialize", Q("{'protocolVersion':1,") & _
        Q("'clientCapabilities':{'fs':{'readTextFile':false,'writeTextFile':false},'terminal':false},") & _
        Q("'clientInfo':{'name':'ccdesk32','version':'0.2'}}"))
End Sub

Public Sub AcpList()
    listId = Request("session/list", Q("{'cwd':") & JsonQuote(CfgCwd) & "}")
End Sub

Public Sub AcpNew()
    SessionId = ""
    Busy = True
    newId = Request("session/new", Q("{'cwd':") & JsonQuote(CfgCwd) & Q(",'mcpServers':[]}"))
End Sub

' Reopen an old conversation: the connector replays it as session/update messages.
Public Sub AcpLoad(ByVal id As String)
    SessionId = id
    Busy = True
    Loading = True
    loadId = Request("session/load", Q("{'sessionId':") & JsonQuote(id) & Q(",'cwd':") & JsonQuote(CfgCwd) & Q(",'mcpServers':[]}"))
End Sub

Public Sub AcpPrompt(ByVal text As String)
    Busy = True
    promptId = Request("session/prompt", Q("{'sessionId':") & JsonQuote(SessionId) & _
        Q(",'prompt':[{'type':'text','text':") & JsonQuote(text) & "}]}")
End Sub

Public Sub AcpCancel()
    If Busy And Not Loading And SessionId <> "" Then
        NetSendLine Q("{'jsonrpc':'2.0','method':'session/cancel','params':{'sessionId':") & JsonQuote(SessionId) & "}}"
    End If
End Sub

Public Sub AcpAnswerPermission(ByVal allow As Boolean)
    Dim opt As String
    If allow Then opt = PermAllowId Else opt = PermRejectId
    If opt = "" Then
        NetSendLine Q("{'jsonrpc':'2.0','id':") & PermRequestId & Q(",'result':{'outcome':{'outcome':'cancelled'}}}")
    Else
        NetSendLine Q("{'jsonrpc':'2.0','id':") & PermRequestId & Q(",'result':{'outcome':{'outcome':'selected','optionId':") & JsonQuote(opt) & "}}}"
    End If
    PermPending = False
End Sub

Public Sub AcpHandleLine(ByVal text As String)
    Dim m As Object, params As Object, method As String, idText As String
    Set m = JsonParseObject(text)
    If m Is Nothing Then Exit Sub
    method = JsonStr(m, "method")
    idText = JsonIdText(m)
    If method <> "" Then
        Set params = JsonObj(m, "params")
        If idText <> "" Then
            HandleAgentRequest method, idText, params
        ElseIf method = "session/update" Then
            ' Ignore stragglers from a conversation we already switched away from.
            If JsonStr(params, "sessionId") = SessionId Then HandleUpdate JsonObj(params, "update")
        End If
    ElseIf idText <> "" Then
        HandleResponse CLng(Val(idText)), m
    End If
End Sub

Private Sub HandleResponse(ByVal id As Long, ByVal m As Object)
    Dim errObj As Object, res As Object, stopReason As String
    Set errObj = JsonObj(m, "error")
    Set res = JsonObj(m, "result")
    Select Case id
        Case initId
            If Not errObj Is Nothing Then
                UiError JsonStr(errObj, "message", "initialize failed")
                Exit Sub
            End If
            UiStatus "starting session..."
            AcpList
            AcpNew
        Case listId
            If errObj Is Nothing Then UiSessions JsonObj(res, "sessions")
        Case newId
            Busy = False
            If Not errObj Is Nothing Then
                UiError JsonStr(errObj, "message", "could not start a session")
                Exit Sub
            End If
            SessionId = JsonStr(res, "sessionId")
            UiReady
        Case loadId
            Busy = False
            Loading = False
            If Not errObj Is Nothing Then UiError JsonStr(errObj, "message", "could not open the conversation")
            UiLoaded
        Case promptId
            Busy = False
            If Not errObj Is Nothing Then
                UiError JsonStr(errObj, "message", "unknown error")
            Else
                stopReason = JsonStr(res, "stopReason")
                If stopReason <> "end_turn" And stopReason <> "" Then UiNote "(" & stopReason & ")"
            End If
            UiTurnEnded
        Case Else
            If Not errObj Is Nothing Then UiError JsonStr(errObj, "message", "unknown error")
    End Select
End Sub

Private Sub HandleUpdate(ByVal u As Object)
    Dim c As Object, title As String
    If u Is Nothing Then Exit Sub
    Select Case JsonStr(u, "sessionUpdate")
        Case "agent_message_chunk"
            Set c = JsonObj(u, "content")
            If JsonStr(c, "type") = "text" Then UiAgentText JsonStr(c, "text")
        Case "user_message_chunk" ' only during session/load replays
            Set c = JsonObj(u, "content")
            If JsonStr(c, "type") = "text" Then UiUserText JsonStr(c, "text")
        Case "agent_thought_chunk"
            If Not Loading Then UiStatus "thinking..."
        Case "tool_call"
            title = JsonStr(u, "title", JsonStr(u, "kind", "tool"))
            UiTool title
        Case "tool_call_update"
            If JsonStr(u, "status") = "failed" Then UiNote "(tool failed)"
    End Select
End Sub

Private Sub HandleAgentRequest(ByVal method As String, ByVal idText As String, ByVal params As Object)
    Dim tc As Object, ri As Object, o As Variant, detail As String
    If method <> "session/request_permission" Then
        NetSendLine Q("{'jsonrpc':'2.0','id':") & idText & Q(",'error':{'code':-32601,'message':") & _
            JsonQuote("ccdesk32 does not support " & method) & "}}"
        Exit Sub
    End If
    Set tc = JsonObj(params, "toolCall")
    PermRequestId = idText
    PermText = JsonStr(tc, "title", "a tool")
    Set ri = JsonObj(tc, "rawInput")
    detail = JsonStr(ri, "command")
    If detail = "" Then detail = JsonStr(ri, "file_path")
    If detail <> "" And InStr(PermText, detail) = 0 Then PermText = PermText & vbCrLf & vbCrLf & detail
    PermAllowId = ""
    PermRejectId = ""
    If Not JsonObj(params, "options") Is Nothing Then
        For Each o In JsonObj(params, "options")
            Select Case JsonStr(o, "kind")
                Case "allow_once": PermAllowId = JsonStr(o, "optionId")
                Case "allow_always": If PermAllowId = "" Then PermAllowId = JsonStr(o, "optionId")
                Case "reject_once": PermRejectId = JsonStr(o, "optionId")
            End Select
        Next
    End If
    PermPending = True
    ' Don't open a modal box while we're still inside the socket handler.
    PostMessageW g_hMain, WM_APP_PERM, 0, 0
End Sub
