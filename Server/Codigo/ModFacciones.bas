Attribute VB_Name = "ModFacciones"
'Argentum Online 0.9.0.2
'Copyright (C) 2002 Márquez Pablo Ignacio
'
'This program is free software; you can redistribute it and/or modify
'it under the terms of the GNU General Public License as published by
'the Free Software Foundation; either version 2 of the License, or
'any later version.
'
'This program is distributed in the hope that it will be useful,
'but WITHOUT ANY WARRANTY; without even the implied warranty of
'MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE.  See the
'GNU General Public License for more details.
'
'You should have received a copy of the GNU General Public License
'along with this program; if not, write to the Free Software
'Foundation, Inc., 59 Temple Place, Suite 330, Boston, MA  02111-1307  USA
'
'Argentum Online is based on Baronsoft's VB6 Online RPG
'You can contact the original creator of ORE at aaron@baronsoft.com
'for more information about ORE please visit http://www.baronsoft.com/
'
'
'You can contact me at:
'morgolock@speedy.com.ar
'www.geocities.com/gmorgolock
'Calle 3 número 983 piso 7 dto A
'La Plata - Pcia, Buenos Aires - Republica Argentina
'Código Postal 1900
'Pablo Ignacio Márquez


Option Explicit

Public ArmaduraImperial1 As Integer 'Primer jerarquia
Public ArmaduraImperial2 As Integer 'Segunda jerarquía
Public ArmaduraImperial3 As Integer 'Enanos
Public TunicaMagoImperial As Integer 'Magos
Public TunicaMagoImperialEnanos As Integer 'Magos


Public ArmaduraCaos1 As Integer
Public TunicaMagoCaos As Integer
Public TunicaMagoCaosEnanos As Integer
Public ArmaduraCaos2 As Integer
Public ArmaduraCaos3 As Integer

Public Const ExpAlUnirse = 100000
Public Const ExpX100 = 100000


Public Sub EnlistarArmadaReal(ByVal UserIndex As Integer)

If UserList(UserIndex).Faccion.ArmadaReal = 1 Then
    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Ya perteneces a las tropas de Rohan!!! Ve a combatir criminales!!!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
    Exit Sub
End If

If UserList(UserIndex).Faccion.FuerzasCaos = 1 Then
    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Maldito insolente!!! vete de aqui seguidor de las sombras!!!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
    Exit Sub
End If

If Criminal(UserIndex) Then
    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "No se permiten criminales en el ejercito Rohirrim!!!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
    Exit Sub
End If

If UserList(UserIndex).Faccion.CriminalesMatados < 50 Then
    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Para unirte a nuestras fuerzas debes matar al menos 50 criminales, solo has matado " & UserList(UserIndex).Faccion.CriminalesMatados & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
    Exit Sub
End If

If UserList(UserIndex).Stats.ELV < 30 Then
    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Para unirte a nuestras fuerzas debes ser al menos de nivel 30!!!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
    Exit Sub
End If
 
If UserList(UserIndex).Faccion.CiudadanosMatados > 5 Then
    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Has asesinado demasiada gente inocente, no aceptamos asesinos en las tropas de La Marca!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
    Exit Sub
End If

UserList(UserIndex).Faccion.ArmadaReal = 1
UserList(UserIndex).Faccion.RecompensasReal = UserList(UserIndex).Faccion.CriminalesMatados \ 50

Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Bienvenido a al Ejercito Rohirrim!!! Por cada 50 criminales que mates te daré un recompensa. ¡Buena suerte soldado!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))

If UserList(UserIndex).Faccion.RecibioArmaduraReal = 0 Then
    Dim MiObj As Obj
    Dim objcorn As Obj
    MiObj.Amount = 1
    objcorn.Amount = 1
    
    Select Case UCase$(UserList(UserIndex).Raza)
        Case "ENANO"
            MiObj.ObjIndex = 1463
        Case "HOBBIT"
            MiObj.ObjIndex = 1464
        Case Else
            MiObj.ObjIndex = 1462
    End Select

    If Not MeterItemEnInventario(UserIndex, MiObj) Then
            Call TirarItemAlPiso(UserList(UserIndex).Pos, MiObj)
    End If
    
    objcorn.ObjIndex = 1485
    If Not MeterItemEnInventario(UserIndex, objcorn) Then
            Call TirarItemAlPiso(UserList(UserIndex).Pos, objcorn)
    End If
    
    UserList(UserIndex).Faccion.RecibioArmaduraReal = 1
End If

If UserList(UserIndex).Faccion.RecibioExpInicialReal = 0 Then
    Call AddtoVar(UserList(UserIndex).Stats.Exp, ExpAlUnirse, MaxExp)
    Call SendData(ToIndex, UserIndex, 0, "||Has ganado " & ExpAlUnirse & " puntos de experiencia." & FONTTYPE_FIGHT)
    UserList(UserIndex).Faccion.RecibioExpInicialReal = 1
    Call CheckUserLevel(UserIndex)
End If


Call LogEjercitoReal(UserList(UserIndex).Name)

End Sub

Public Sub RecompensaArmadaReal(ByVal UserIndex As Integer)

If UserList(UserIndex).Faccion.CriminalesMatados \ 50 = _
   UserList(UserIndex).Faccion.RecompensasReal Then
    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Ya has recibido tu recompensa, mata 50 criminales mas para recibir la próxima!!!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
Else
    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Aqui tienes tu recompensa noble guerrero!!!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
    Call AddtoVar(UserList(UserIndex).Stats.Exp, ExpX100, MaxExp)
    Call SendData(ToIndex, UserIndex, 0, "||Has ganado " & ExpX100 & " puntos de experiencia." & FONTTYPE_FIGHT)
    UserList(UserIndex).Faccion.RecompensasReal = UserList(UserIndex).Faccion.RecompensasReal + 1
    Call CheckUserLevel(UserIndex)
    
    UserList(UserIndex).Stats.PuntosH = UserList(UserIndex).Stats.PuntosH + 25
    Call SendData(ToAll, 0, 0, "||A " & UserList(UserIndex).Name & " le han sido otorgados 25 puntos de hazaña." & FONTTYPE_PUNTOSH)
    Call SendData(ToAll, 0, 0, "||Lo que suma un total de " & UserList(UserIndex).Stats.PuntosH & " puntos de hazaña." & FONTTYPE_PUNTOSH)
    Call SaveUser(UserIndex, CharPath & UCase$(UserList(UserIndex).Name) & ".chr")
End If

If UserList(UserIndex).Faccion.RecibioArmaduraReal = 0 Then
    Dim MiObj As Obj
    Dim objcorn As Obj
    MiObj.Amount = 1
    objcorn.Amount = 1
    
    Select Case UCase$(UserList(UserIndex).Raza)
        Case "ENANO"
            MiObj.ObjIndex = 1463
        Case "HOBBIT"
            MiObj.ObjIndex = 1464
        Case Else
            MiObj.ObjIndex = 1462
    End Select

    If Not MeterItemEnInventario(UserIndex, MiObj) Then
            Call TirarItemAlPiso(UserList(UserIndex).Pos, MiObj)
    End If
    
    objcorn.ObjIndex = 1485
    If Not MeterItemEnInventario(UserIndex, objcorn) Then
            Call TirarItemAlPiso(UserList(UserIndex).Pos, objcorn)
    End If
    
    UserList(UserIndex).Faccion.RecibioArmaduraReal = 1
End If

End Sub

Public Sub ExpulsarFaccionReal(ByVal UserIndex As Integer)
UserList(UserIndex).Faccion.ArmadaReal = 0
Call SendData(ToIndex, UserIndex, 0, "||Has sido expulsado de las tropas de Rohan!!!." & FONTTYPE_FIGHT)
End Sub

Public Sub ExpulsarFaccionCaos(ByVal UserIndex As Integer)
UserList(UserIndex).Faccion.FuerzasCaos = 0
Call SendData(ToIndex, UserIndex, 0, "||Has sido expulsado de las fuerzas de Harad!!!." & FONTTYPE_FIGHT)
End Sub

Public Function TituloReal(ByVal UserIndex As Integer) As String

Select Case UserList(UserIndex).Faccion.RecompensasReal
    Case 1
        TituloReal = "Escudero de Rohan"
    Case 2
        TituloReal = "Caballero"
    Case 3
        TituloReal = "Teniente"
    Case 4
        TituloReal = "Comandante"
    Case 5
        TituloReal = "General"
    Case 6
        TituloReal = "Élite de Rohan"
    Case 7
        TituloReal = "Capitán"
    Case 8
        TituloReal = "Tercer Mariscal de la Marca"
    Case 9
        TituloReal = "Segundo Mariscal de la Marca"
    Case Else
        TituloReal = "Mariscal de la Marca"
End Select

End Function

Public Sub EnlistarCaos(ByVal UserIndex As Integer)

If Not Criminal(UserIndex) Then
    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Largate de aqui, bufon!!!!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
    Exit Sub
End If

If UserList(UserIndex).Faccion.FuerzasCaos = 1 Then
    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Ya perteneces a las tropas de Harad!!!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
    Exit Sub
End If

If UserList(UserIndex).Faccion.ArmadaReal = 1 Then
    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Las sombras reinaran en la Tierra Media, largate de aqui estúpido ciudadano.!!!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
    Exit Sub
End If

If Not Criminal(UserIndex) Then
    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Ja ja ja tu no eres bienvenido aqui!!!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
    Exit Sub
End If

If UserList(UserIndex).Faccion.CiudadanosMatados < 50 Then
    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Para unirte a nuestras fuerzas debes matar al menos 50 ciudadanos, solo has matado " & UserList(UserIndex).Faccion.CiudadanosMatados & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
    Exit Sub
End If

If UserList(UserIndex).Stats.ELV < 30 Then
    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Para unirte a nuestras fuerzas debes ser al menos de nivel 30!!!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
    Exit Sub
End If

UserList(UserIndex).Faccion.FuerzasCaos = 1
UserList(UserIndex).Faccion.RecompensasCaos = UserList(UserIndex).Faccion.CiudadanosMatados \ 50

Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Bienvenido al ejercito Haradrim!!! Por cada 50 ciudadanos que mates te daré un recompensa ¡Buena suerte soldado!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))

If UserList(UserIndex).Faccion.RecibioArmaduraCaos = 0 Then
Dim MiObj As Obj
Dim objcorn As Obj
    MiObj.Amount = 1
    objcorn.Amount = 1
    
    Select Case UCase$(UserList(UserIndex).Raza)
        Case "ENANO"
            MiObj.ObjIndex = 1460
        Case "HOBBIT"
            MiObj.ObjIndex = 1461
        Case Else
            MiObj.ObjIndex = 1459
    End Select

    If Not MeterItemEnInventario(UserIndex, MiObj) Then
            Call TirarItemAlPiso(UserList(UserIndex).Pos, MiObj)
    End If
    
    objcorn.ObjIndex = 1485
    If Not MeterItemEnInventario(UserIndex, objcorn) Then
            Call TirarItemAlPiso(UserList(UserIndex).Pos, objcorn)
    End If
    
    UserList(UserIndex).Faccion.RecibioArmaduraCaos = 1
End If

If UserList(UserIndex).Faccion.RecibioExpInicialCaos = 0 Then
    Call AddtoVar(UserList(UserIndex).Stats.Exp, ExpAlUnirse, MaxExp)
    Call SendData(ToIndex, UserIndex, 0, "||Has ganado " & ExpAlUnirse & " puntos de experiencia." & FONTTYPE_FIGHT)
    UserList(UserIndex).Faccion.RecibioExpInicialCaos = 1
    Call CheckUserLevel(UserIndex)
End If


Call LogEjercitoCaos(UserList(UserIndex).Name)

End Sub

Public Sub RecompensaCaos(ByVal UserIndex As Integer)

If UserList(UserIndex).Faccion.CiudadanosMatados \ 50 = _
   UserList(UserIndex).Faccion.RecompensasCaos Then
    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Ya has recibido tu recompensa, mata 50 ciudadanos mas para recibir la próxima!!!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
Else
    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Aquí tienes tu recompensa rata inmunda!!!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
    Call AddtoVar(UserList(UserIndex).Stats.Exp, ExpX100, MaxExp)
    Call SendData(ToIndex, UserIndex, 0, "||Has ganado " & ExpX100 & " puntos de experiencia." & FONTTYPE_FIGHT)
    UserList(UserIndex).Faccion.RecompensasCaos = UserList(UserIndex).Faccion.RecompensasCaos + 1
    Call CheckUserLevel(UserIndex)
    
    UserList(UserIndex).Stats.PuntosH = UserList(UserIndex).Stats.PuntosH + 25
    Call SendData(ToAll, 0, 0, "||A " & UserList(UserIndex).Name & " le han sido otorgados 25 puntos de hazaña." & FONTTYPE_PUNTOSH)
    Call SendData(ToAll, 0, 0, "||Lo que suma un total de " & UserList(UserIndex).Stats.PuntosH & " puntos de hazaña." & FONTTYPE_PUNTOSH)
    Call SaveUser(UserIndex, CharPath & UCase$(UserList(UserIndex).Name) & ".chr")

End If

If UserList(UserIndex).Faccion.RecibioArmaduraCaos = 0 Then
Dim MiObj As Obj
Dim objcorn As Obj
    MiObj.Amount = 1
    objcorn.Amount = 1
    
    Select Case UCase$(UserList(UserIndex).Raza)
        Case "ENANO"
            MiObj.ObjIndex = 1460
        Case "HOBBIT"
            MiObj.ObjIndex = 1461
        Case Else
            MiObj.ObjIndex = 1459
    End Select

    If Not MeterItemEnInventario(UserIndex, MiObj) Then
            Call TirarItemAlPiso(UserList(UserIndex).Pos, MiObj)
    End If
    
    objcorn.ObjIndex = 1485
    If Not MeterItemEnInventario(UserIndex, objcorn) Then
            Call TirarItemAlPiso(UserList(UserIndex).Pos, objcorn)
    End If
    UserList(UserIndex).Faccion.RecibioArmaduraCaos = 1
End If

End Sub

Public Sub ExpulsarCaos(ByVal UserIndex As Integer)
UserList(UserIndex).Faccion.FuerzasCaos = 0
Call SendData(ToIndex, UserIndex, 0, "||Has sido expulsado del ejercito de Harad!!!." & FONTTYPE_FIGHT)
End Sub

Public Function TituloCaos(ByVal UserIndex As Integer) As String
Select Case UserList(UserIndex).Faccion.RecompensasCaos
    Case 1
        TituloCaos = "Esclavo de Harad"
    Case 2
        TituloCaos = "Guerrero"
    Case 3
        TituloCaos = "Teniente"
    Case 4
        TituloCaos = "Comandante"
    Case 5
        TituloCaos = "General"
    Case 6
        TituloCaos = "Élite de Harad"
    Case 7
        TituloCaos = "Siervo de Sauron"
    Case 8
        TituloCaos = "Caballero de Sauron"
    Case 9
        TituloCaos = "Señor de la Sombra"
    Case Else
        TituloCaos = "Boca de Sauron"
End Select


End Function

