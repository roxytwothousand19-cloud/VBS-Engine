Dim i, s, t, d
t = Timer
s = 0
For i = 1 To 1000000
  s = s + i Mod 7
Next
WScript.Echo s, "loop 1M:", Round(Timer - t, 2), "s"
t = Timer
Set d = CreateObject("Scripting.Dictionary")
For i = 1 To 50000
  d.Add "k" & i, i
Next
s = 0
For i = 1 To 50000
  s = s + d("k" & i)
Next
WScript.Echo s, "dict 50k:", Round(Timer - t, 2), "s"
Function F(n) : F = n + 1 : End Function
t = Timer
For i = 1 To 200000 : s = F(i) : Next
WScript.Echo s, "200k calls:", Round(Timer - t, 2), "s"
