s = ""
Do While Not WScript.StdIn.AtEndOfStream
  c = WScript.StdIn.Read(1)
  If c = vbLf Then WScript.Echo "line [" & s & "]" : s = "" Else s = s & c
Loop
WScript.Echo "end [" & s & "]"
