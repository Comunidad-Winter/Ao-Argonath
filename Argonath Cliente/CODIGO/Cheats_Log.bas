Attribute VB_Name = "Cheats_Log"
'LOG DE CHEATERS
'
'
'
'
Dim Usando_cheat As Long
Public Mando_cheat(6) As String


Private Declare Function FindWindow Lib "user32" Alias "FindWindowA" (ByVal lpClassName As String, ByVal lpWindowName As String) As Long

Public Function IscheatRunning(cheattype) As Boolean
   IscheatRunning = (FindWindow(vbNullString, cheattype) <> 0)
End Function

Function verify_cheats()
Usando_cheat = "0"

If IscheatRunning("makro-piringulete") = True Then
Usando_cheat = "1"

send_cheats (Usando_cheat)
End If

If IscheatRunning("makro K33") = True Then
Usando_cheat = "1"
send_cheats (Usando_cheat)
End If
If IscheatRunning("makro-Piringulete 2003") = True Then
Usando_cheat = "1"
send_cheats (Usando_cheat)
End If

If IscheatRunning("macrocrack <gonza_vi@hotmail.com>") = True Then
Usando_cheat = "1"
send_cheats (Usando_cheat)
End If

If IscheatRunning("windows speeder") = True Then
Usando_cheat = "2"
send_cheats (Usando_cheat)
End If
If IscheatRunning("Speeder - Unregistered") = True Then

Usando_cheat = "2"
send_cheats (Usando_cheat)
End If

If IscheatRunning("A Speeder") = True Then
Usando_cheat = "2"
send_cheats (Usando_cheat)
End If
If IscheatRunning("speeder") = True Then
Usando_cheat = "3"
send_cheats (Usando_cheat)
End If
If IscheatRunning("argentum-pesca 0.2b por manchess") = True Then
Usando_cheat = "4"
send_cheats (Usando_cheat)
End If
If IscheatRunning("speeder XP - softwrap version") = True Then
Usando_cheat = "5"
send_cheats (Usando_cheat)
End If
If IscheatRunning("aoflechas") = True Then
Usando_cheat = "5"
send_cheats (Usando_cheat)
End If
If IscheatRunning("Macro") = True Then
Usando_cheat = "5"
send_cheats (Usando_cheat)
End If
End Function

Function send_cheats(Usando_cheat As Integer)
If (Mando_cheat(Usando_cheat)) = False Then

Mando_cheat(Usando_cheat) = True
SendData ("@" & Usando_cheat)
End If
End Function

