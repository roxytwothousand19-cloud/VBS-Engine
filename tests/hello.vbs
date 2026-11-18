' Standaard testscript voor VBS-Engine
Dim naam, antwoord

naam = "Ramon"
MsgBox "Hallo " & naam & "!" & vbCrLf & "Dit is VBS-Engine, vandaag is het " & Date, vbInformation, "VBS-Engine"

antwoord = MsgBox("Werkt het?", vbYesNo + vbQuestion, "VBS-Engine")
If antwoord = vbYes Then
  MsgBox "Mooi, dan kunnen we met de ingewikkelde scripts beginnen.", vbOKOnly, "VBS-Engine"
Else
  MsgBox "Jammer. Laat het me weten wat er mis gaat.", vbExclamation, "VBS-Engine"
End If
