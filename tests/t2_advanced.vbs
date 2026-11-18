Option Explicit

Class Person
  Private m_name
  Public Age
  Private Sub Class_Initialize()
    m_name = "unknown"
    Age = 0
  End Sub
  Public Property Get Name()
    Name = m_name
  End Property
  Public Property Let Name(v)
    m_name = v
  End Property
  Public Function Describe()
    Describe = Name & " (" & Age & ")"
  End Function
  Public Sub Birthday()
    Age = Age + 1
  End Sub
End Class

Function Fact(n)
  If n <= 1 Then
    Fact = 1
  Else
    Fact = n * Fact(n - 1)
  End If
End Function

Sub Swap(ByRef x, ByRef y)
  Dim t
  t = x : x = y : y = t
End Sub

Function Fib(n)
  If n < 2 Then Fib = n Else Fib = Fib(n - 1) + Fib(n - 2)
End Function

Dim p, a, b, d, k, arr, s, c

Set p = New Person
p.Name = "Ramon"
p.Age = 40
p.Birthday
WScript.Echo p.Describe(), TypeName(p)

WScript.Echo "Fact(10)=" & Fact(10), "Fib(18)=" & Fib(18)
a = 1 : b = 2
Swap a, b
WScript.Echo "swap:", a, b

' error handling
On Error Resume Next
WScript.Echo 1 / 0
WScript.Echo "after error: Err=" & Err.Number & " " & Err.Description
Err.Clear
Dim x : x = CInt("abc")
WScript.Echo "type mismatch Err=" & Err.Number & " " & Err.Description
Err.Clear
Err.Raise 1234, "MySrc", "custom failure"
WScript.Echo "raised:", Err.Number, Err.Source, Err.Description
On Error GoTo 0

' dictionary
Set d = CreateObject("Scripting.Dictionary")
d.Add "one", 1
d("two") = 2
d.Item("three") = 3
WScript.Echo "dict count=" & d.Count, d.Exists("two"), d.Exists("nope"), d("three")
For Each k In d.Keys
  s = s & k & "=" & d(k) & ";"
Next
WScript.Echo s
d.Remove "two"
WScript.Echo Join(d.Keys, ","), Join(d.Items, ",")

' arrays
ReDim arr(2)
arr(0) = "a" : arr(1) = "b" : arr(2) = "c"
ReDim Preserve arr(4)
arr(4) = "e"
s = ""
For Each k In arr : s = s & "[" & k & "]" : Next
WScript.Echo s, UBound(arr)
Dim m(1, 2)
m(1, 2) = 42
WScript.Echo m(1, 2), UBound(m, 1), UBound(m, 2)

' with
Set d = CreateObject("Scripting.Dictionary")
With d
  .Add "k", "v"
  WScript.Echo .Item("k"), .Count
End With

' regex
Dim re, ms, mm
Set re = New RegExp
re.Pattern = "(\d+)-(\d+)"
re.Global = True
Set ms = re.Execute("10-20 and 30-40")
WScript.Echo ms.Count
For Each mm In ms
  WScript.Echo mm.Value, mm.SubMatches(0), mm.SubMatches(1), mm.FirstIndex
Next
WScript.Echo re.Replace("10-20 and 30-40", "$2/$1"), re.Test("abc"), re.Test("5-6")

' FSO
Dim fso, f, tmp, line
Set fso = CreateObject("Scripting.FileSystemObject")
tmp = fso.GetSpecialFolder(2) & "\vbsengine_test.txt"
Set f = fso.CreateTextFile(tmp, True)
f.WriteLine "line one"
f.WriteLine "line two"
f.Write "no newline"
f.Close
WScript.Echo fso.FileExists(tmp), fso.GetFile(tmp).Size, fso.GetFileName(tmp), fso.GetExtensionName(tmp), fso.GetBaseName(tmp)
Set f = fso.OpenTextFile(tmp, 1)
Do Until f.AtEndOfStream
  line = f.ReadLine
  WScript.Echo "read: " & line
Loop
f.Close
Set f = fso.OpenTextFile(tmp, 8)
f.WriteLine "appended"
f.Close
WScript.Echo Len(fso.OpenTextFile(tmp).ReadAll)
fso.DeleteFile tmp
WScript.Echo fso.FileExists(tmp)

' eval / execute
WScript.Echo Eval("3 * (4 + 5)"), Eval("""a"" & ""b"""), Eval("1 = 1")
Execute "Dim q : q = 99 : WScript.Echo ""executed q="" & q"

' string building / misc
c = 0
Do
  c = c + 1
  If c > 5 Then Exit Do
Loop
WScript.Echo "exit do at", c
For k = 1 To 100
  If k = 7 Then Exit For
Next
WScript.Echo "exit for at", k
WScript.Echo TypeName(Err), IsObject(Err)
WScript.Echo "done"
