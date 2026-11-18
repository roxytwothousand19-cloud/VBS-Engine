Const PI = 3.14159, GREETING = "hi"
Const vbMyConst = &HFF
Dim total, i, j, s, o, w
total = 1 + _
        2 + _
        3
WScript.Echo total, PI, GREETING, vbMyConst, &H10, 1E3, .5, 1.5e-5
WScript.Echo "She said ""hi"" and left"   ' comment
Rem this is a comment
i = 0 : j = 0
While i < 3
  i = i + 1
  For j = 1 To 2
    If j = 2 Then Exit For
  Next
Wend
WScript.Echo i, j
Set o = Nothing
If o Is Nothing Then WScript.Echo "is nothing"
If Not o Is Nothing Then WScript.Echo "wrong" Else WScript.Echo "not set"
WScript.Echo #2024-03-05#, TypeName(#3/5/2024#), Month(#3/5/2024#)
WScript.Echo 7 \ 2, -7 \ 2, 7 Mod -3, -7 Mod 3, 2 ^ 0.5, 10 - 2 - 3, 2 ^ 3 ^ 2
WScript.Echo "10" + 5, "10" & 5, 10 & "5", "3" * "4", True + 1, CBool("1"), CBool(0)
WScript.Echo IsNull(Null + 1), IsNull(Null & "x"), IsEmpty(Empty + 0)
WScript.Echo 1 And 3, 5 Or 2, 6 Xor 3, Not 5, 1 Eqv 1, False Imp True
Function Add(ByVal a, ByVal b) : Add = a + b : End Function
Sub Show(x, Optional)
End Sub
WScript.Echo Add(2, 3), (Add(1, 1))
s = "abc"
WScript.Echo s & Chr(13) & Chr(10) & "x" = "abc" & vbCrLf & "x"
WScript.Echo Len(vbCrLf), vbTab = Chr(9)
w = Array(3, 1, 2)
WScript.Echo UBound(w), w(0), IsArray(w)
Dim e1(2): e1(0) = 1
WScript.Echo e1(0), IsEmpty(e1(1))
WScript.Echo FormatDateTime(#2024-03-05 14:30:00#, 4), TypeName(Timer)
WScript.Echo InStr(1, "Hello", "L", 1), InStr("Hello", "L"), InStrRev("a.b.c", "."), Left("abc", 10)
WScript.Echo LCase("ÄB"), Trim(" " & vbTab & "x ")
WScript.Echo CLng(2147483647), CDbl(1) / 3
WScript.Echo 0.1 + 0.2, 1 / 3, 100000000000, 1E15, 1E-7, 123456789.123456789
