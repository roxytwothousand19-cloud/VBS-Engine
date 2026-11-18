Option Explicit
Dim a, b, s, i, arr(3), d
a = 5 : b = 7
WScript.Echo "a+b=" & (a + b) & " a*b=" & a * b & " b/a=" & b / a & " b\a=" & b \ a & " b mod a=" & b Mod a
WScript.Echo "2^10=" & 2 ^ 10 & " -2^2=" & -2 ^ 2 & " 10/4=" & 10 / 4
WScript.Echo "concat: " & "x" & 1 & True & Null & Empty & "|"
WScript.Echo TypeName(1) & " " & TypeName(1.5) & " " & TypeName("s") & " " & TypeName(Null) & " " & TypeName(Empty) & " " & TypeName(Now) & " " & TypeName(Nothing) & " " & TypeName(Array(1,2))
WScript.Echo 32767 + 1, TypeName(32767 + 1), 2147483647 + 1, TypeName(2147483647 + 1)
For i = 1 To 3
  arr(i) = i * i
Next
WScript.Echo Join(arr, ","), UBound(arr), LBound(arr)
s = ""
For i = 10 To 1 Step -3 : s = s & i & " " : Next
WScript.Echo s
Do While a < 8 : a = a + 1 : Loop
WScript.Echo a
Do : a = a - 1 : Loop Until a <= 2
WScript.Echo a
If a = 2 Then WScript.Echo "single-line if" Else WScript.Echo "wrong"
If a > 5 Then
  WScript.Echo "big"
ElseIf a > 1 Then
  WScript.Echo "medium"
Else
  WScript.Echo "small"
End If
Select Case a
  Case 1, 2: WScript.Echo "case 1,2"
  Case Else: WScript.Echo "else"
End Select
Select Case True
  Case a > 10 : WScript.Echo "gt10"
  Case a > 1 : WScript.Echo "gt1"
End Select
WScript.Echo "Len=" & Len("hello") & " Left=" & Left("hello", 2) & " Mid=" & Mid("hello", 2, 3) & " Right=" & Right("hello", 2) & " UCase=" & UCase("abc") & " InStr=" & InStr("hello", "ll")
WScript.Echo Replace("a-b-c", "-", "+"), Trim("  x  "), "[" & Space(3) & "]", String(3, "z"), StrReverse("abc")
WScript.Echo Join(Split("a,b,c", ","), "|"), UBound(Split("a,b,c", ","))
WScript.Echo CInt(2.5), CInt(3.5), Round(2.5), Round(1.2345, 2), Int(-3.5), Fix(-3.5), Abs(-4), Sgn(-9)
WScript.Echo Hex(255), Oct(8), Chr(65), Asc("A"), CStr(12), CDbl("3.5")
WScript.Echo "IsNumeric:", IsNumeric("12"), IsNumeric("abc"), IsEmpty(d), IsNull(Null), IsArray(arr), IsObject(Nothing)
WScript.Echo 1 = 1, "a" = "A", "a" < "b", Not True, True And False, True Or False, True Xor True
WScript.Echo DateSerial(2024, 2, 29), Year(DateSerial(2024, 2, 29)), Weekday(DateSerial(2024, 2, 29)), DateAdd("d", 1, DateSerial(2024, 2, 29)), DateDiff("d", DateSerial(2024, 1, 1), DateSerial(2024, 12, 31))
WScript.Echo FormatNumber(1234.5678, 2), FormatPercent(0.256, 1)
