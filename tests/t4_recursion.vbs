Function Down(n)
  If n = 0 Then
    Down = 0
  Else
    Down = 1 + Down(n - 1)
  End If
End Function
WScript.Echo Down(10)
WScript.Echo Down(100)
WScript.Echo Down(250)
WScript.Echo Down(290)
