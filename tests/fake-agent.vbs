' A pretend ACP connector for testing ccdesk32's pipe mode without Claude:
' answers initialize / session/list / session/new / session/load / session/prompt.
' Run as: cscript //nologo fake-agent.vbs
Set rxId = New RegExp: rxId.Pattern = """id"":(\d+)"
Set rxMethod = New RegExp: rxMethod.Pattern = """method"":""([^""]+)"""
Set rxText = New RegExp: rxText.Pattern = """text"":""([^""]*)"""
Sub Send(s): WScript.StdOut.Write s & vbLf: End Sub
Sub Update(kind, text)
    Send "{""jsonrpc"":""2.0"",""method"":""session/update"",""params"":{""sessionId"":""fake-1"",""update"":{""sessionUpdate"":""" & kind & """,""content"":{""type"":""text"",""text"":""" & text & """}}}}"
End Sub
Do While Not WScript.StdIn.AtEndOfStream
    line = WScript.StdIn.ReadLine
    id = "": method = ""
    If rxId.Test(line) Then id = rxId.Execute(line)(0).SubMatches(0)
    If rxMethod.Test(line) Then method = rxMethod.Execute(line)(0).SubMatches(0)
    r = "{}"
    Select Case method
        Case "initialize": r = "{""protocolVersion"":1,""agentCapabilities"":{""loadSession"":true}}"
        Case "session/list": r = "{""sessions"":[{""sessionId"":""fake-1"",""title"":""Conversa pelo pipe"",""updatedAt"":""2026-12-15T00:00:00Z""},{""sessionId"":""fake-2"",""title"":""Outra conversa"",""updatedAt"":""2026-12-14T00:00:00Z""}]}"
        Case "session/new": r = "{""sessionId"":""fake-1""}"
        Case "session/load"
            Update "user_message_chunk", "Isto veio de um replay"
            Update "agent_message_chunk", "E esta é a **resposta** antiga.\n"
        Case "session/prompt"
            t = "": If rxText.Test(line) Then t = rxText.Execute(line)(0).SubMatches(0)
            Update "agent_message_chunk", "Pong pelo pipe! Você disse: `" & t & "`\n"
            r = "{""stopReason"":""end_turn""}"
    End Select
    If id <> "" Then Send "{""jsonrpc"":""2.0"",""id"":" & id & ",""result"":" & r & "}"
Loop
