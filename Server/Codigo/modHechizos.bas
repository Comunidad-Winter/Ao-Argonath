Attribute VB_Name = "modHechizos"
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

Public Function UserEnArea(ByVal UserIndex As Integer, ByVal TempChr As Integer) As Boolean
Dim y As Integer
Dim x As Integer
Dim Existe As Boolean

Existe = False

    For y = UserList(UserIndex).Pos.y - MinYBorder + 1 To UserList(UserIndex).Pos.y + MinYBorder - 1
            For x = UserList(UserIndex).Pos.x - MinXBorder + 1 To UserList(UserIndex).Pos.x + MinXBorder - 1
                If x > 0 And y > 0 And x < 101 And y < 101 Then
                    If MapData(UserList(UserIndex).Pos.Map, x, y).UserIndex = TempChr Then
                        If UserList(TempChr).flags.Privilegios < 2 Then
                            Existe = True
                        End If
                    End If
                End If
            Next x
    Next y

If Existe = True Then UserEnArea = True

End Function

Public Function NPCEnArea(ByVal UserIndex As Integer, ByVal EsteNpcIndex As Integer) As Boolean
Dim y As Integer
Dim x As Integer
Dim Existe As Boolean

Existe = False

    For y = UserList(UserIndex).Pos.y - MinYBorder + 1 To UserList(UserIndex).Pos.y + MinYBorder - 1
            For x = UserList(UserIndex).Pos.x - MinXBorder + 1 To UserList(UserIndex).Pos.x + MinXBorder - 1
                If x > 0 And y > 0 And x < 101 And y < 101 Then
                    If MapData(UserList(UserIndex).Pos.Map, x, y).NpcIndex = EsteNpcIndex Then
                        Existe = True
                    End If
                End If
            Next x
    Next y

If Existe = True Then NPCEnArea = True

End Function

Public Function GolpeFinalMNPC(ByVal AtacanteIndex As Integer) As Boolean
    Dim Probable As Integer
    
    Probable = RandomNumber(1, 1500)
    
    Select Case Probable
    
        Case 66:    'El golpe final!!
            Call SendData(ToIndex, AtacanteIndex, 0, "||GOLPE FINAL: ¡¡Tu enemigo se tambalea peligrosamente, está punto de morir!!" & FONTTYPE_VENENO)
            GolpeFinalMNPC = True
        
        Case Else:
            GolpeFinalMNPC = False
            
    End Select
    
End Function

Public Function GolpeFinalMUser(ByVal AtacanteIndex As Integer, ByVal VictimaIndex As Integer) As Boolean
    Dim Probable As Integer
    
    Probable = RandomNumber(1, 1000)
    
    Select Case Probable
    
        Case 66:    'El golpe final!!
            Call SendData(ToIndex, AtacanteIndex, 0, "||GOLPE FINAL: ¡¡Tu enemigo se tambalea peligrosamente, está punto de morir!!" & FONTTYPE_VENENO)
            Call SendData(ToIndex, VictimaIndex, 0, "||GOLPE FINAL: ¡¡Has sufrido un golpe brutal, estás a punto de morir!!" & FONTTYPE_VENENO)
            GolpeFinalMUser = True
        
        Case Else:
            GolpeFinalMUser = False
            
    End Select
    
End Function

Public Function CriticoMNPC(ByVal AtacanteIndex As Integer) As Boolean
    Dim Probable As Integer
    
    Probable = RandomNumber(1, 900)
    
    Select Case Probable
    
        Case 1 To 3:    'Un crítico bien dado
            Call SendData(ToIndex, AtacanteIndex, 0, "||CRÍTICO: ¡¡Asestas un golpe certero sobre tu víctima!!" & FONTTYPE_VENENO)
            CriticoMNPC = True
        
        Case Else:
            CriticoMNPC = False
            
    End Select
    
End Function

'Public Function PifiaMNPC(ByVal AtacanteIndex As Integer) As Boolean
'    Dim Probable As Integer
'
'    Probable = RandomNumber(1, 900)
'
'    Select Case Probable
'
'        Case 1 To 3:    'Se daña a si mismo
'            Call SendData(ToIndex, AtacanteIndex, 0, "||PIFIA: ¡¡El hechizo se vuelve contra ti!!" & FONTTYPE_VENENO)
'
'            UserList(AtacanteIndex).flags.Estupidez = 1
'            UserList(AtacanteIndex).Counters.Ceguera = IntervaloParalizado
'            Call SendData(ToIndex, AtacanteIndex, 0, "DUMB")
'
'            PifiaMNPC = True
'
'        Case Else:
'            PifiaMNPC = False
'
'    End Select
'
'End Function

'Esta funcion calcula el daño que previene un ataque que afecte al HP
Function ResistenciaMagicaNPC(ByVal NpcIndex As Integer) As Integer

    Dim Porcentaje As Integer

    Select Case Npclist(NpcIndex).Stats.ResistenciaM
    
        Case 0 To 9:
            Porcentaje = 0
        Case 10 To 100:
            Porcentaje = Npclist(NpcIndex).Stats.ResistenciaM / 2
        Case Else
            Porcentaje = 0
            
    End Select
    
    ResistenciaMagicaNPC = Porcentaje
    
End Function

'Esta funcion calcula las probabilidades de que no afecte la paralisis, ceguera o estupidez
Function ResistenciaMagicaBNPC(ByVal NpcIndex As Integer) As Boolean

    Dim Porcentaje As Integer
    Dim Valor As Integer

    Select Case Npclist(NpcIndex).Stats.ResistenciaM
    
        Case 0 To 9:
            Porcentaje = 0
        Case 10 To 100:
            Porcentaje = Npclist(NpcIndex).Stats.ResistenciaM / 2
        Case Else
            Porcentaje = 0
            
    End Select
    
    Valor = RandomNumber(1, 100)
    
    If Valor <= Porcentaje Then
        ResistenciaMagicaBNPC = True
        Exit Function
    Else
        ResistenciaMagicaBNPC = False
        Exit Function
    End If



End Function

'Esta funcion calcula el daño que previene un ataque que afecte al HP
Function ResistenciaMagica(ByVal UserIndex As Integer) As Integer

    Dim Porcentaje As Integer

    Select Case UserList(UserIndex).Stats.UserSkills(Suerte)
    
        Case 0 To 9:
            Porcentaje = 0
        Case 10 To 100:
            Porcentaje = UserList(UserIndex).Stats.UserSkills(Suerte) / 2
        Case Else
            Porcentaje = 0
            
    End Select
    
    Call SubirSkill(UserIndex, Suerte)
    ResistenciaMagica = Porcentaje
    
End Function
'Esta funcion calcula las probabilidades de que nos afecte la paralisis, ceguera o estupidez
Function ResistenciaMagicaB(ByVal UserIndex As Integer) As Boolean

    Dim Porcentaje As Integer
    Dim Valor As Integer

    Select Case UserList(UserIndex).Stats.UserSkills(Suerte)
    
        Case 0 To 9:
            Porcentaje = 0
        Case 10 To 100:
            Porcentaje = UserList(UserIndex).Stats.UserSkills(Suerte) / 2
        Case Else
            Porcentaje = 0
            
    End Select
    
    Valor = RandomNumber(1, 100)
    
    Call SubirSkill(UserIndex, Suerte)
    If Valor <= Porcentaje Then
        ResistenciaMagicaB = True
        Exit Function
    Else
        ResistenciaMagicaB = False
        Exit Function
    End If



End Function


Sub NpcLanzaSpellSobreUser(ByVal NpcIndex As Integer, ByVal UserIndex As Integer, ByVal Spell As Integer)

If Npclist(NpcIndex).CanAttack = 0 Then Exit Sub
If UserList(UserIndex).flags.Invisible = 1 Then Exit Sub
If UserList(UserIndex).flags.Transformado = 1 Then Exit Sub

If UserList(UserIndex).flags.Dormido Then
    Call SendData(ToIndex, UserIndex, 0, "SOK")
    UserList(UserIndex).flags.Paralizado = 0
    Call SendData(ToIndex, UserIndex, 0, "PARADOK")
    UserList(UserIndex).flags.Ceguera = 0
    Call SendData(ToIndex, UserIndex, 0, "NSEGUE")
    Call SendData(ToIndex, UserIndex, 0, "||Te despiertas!!" & FONTTYPE_INFO)
    UserList(UserIndex).flags.Dormido = False
    UserList(UserIndex).flags.Dormir = 0
End If

Npclist(NpcIndex).CanAttack = 0
Dim daño As Variant
Dim Quitar As Integer

If Hechizos(Spell).SubeHP = 1 Then

    daño = RandomNumber(Hechizos(Spell).MinHP, Hechizos(Spell).MaxHP)
    Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "TW" & Hechizos(Spell).WAV)
    Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "CFX" & UserList(UserIndex).Char.CharIndex & "," & Hechizos(Spell).FXgrh & "," & Hechizos(Spell).loops)

    UserList(UserIndex).Stats.MinHP = UserList(UserIndex).Stats.MinHP + daño
    If UserList(UserIndex).Stats.MinHP > UserList(UserIndex).Stats.MaxHP Then UserList(UserIndex).Stats.MinHP = UserList(UserIndex).Stats.MaxHP
    daño = Fix(daño)
    If UserList(UserIndex).flags.Party = 1 Then ActualizarVidas (UserIndex)
    
    Call SendData(ToIndex, UserIndex, 0, "||" & Npclist(NpcIndex).Name & " te ha quitado " & daño & " puntos de vida." & FONTTYPE_FIGHT)

ElseIf Hechizos(Spell).SubeHP = 2 Then
    
    daño = RandomNumber(Hechizos(Spell).MinHP, Hechizos(Spell).MaxHP)
    Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "TW" & Hechizos(Spell).WAV)
    Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "CFX" & UserList(UserIndex).Char.CharIndex & "," & Hechizos(Spell).FXgrh & "," & Hechizos(Spell).loops)

    '<<<<<<<<<<<<<Resistencia a la magia>>>>>>>>>>>>>>>>>>
    
    Quitar = daño * (ResistenciaMagica(UserIndex) / 100)
    
    daño = daño - Quitar
    
    Call SendData(ToIndex, UserIndex, 0, "||La suerte te ha prevenido " & Quitar & " puntos de daño." & FONTTYPE_FIGHT)

    '<<<<<<<<<<<<<Resistencia a la magia>>>>>>>>>>>>>>>>>>
    
    If UserList(UserIndex).flags.Privilegios = 0 Then UserList(UserIndex).Stats.MinHP = UserList(UserIndex).Stats.MinHP - daño
    daño = Fix(daño)
    Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "||" & vbRed & "°" & daño & "°" & UserList(UserIndex).Char.CharIndex)
    
    Call SendData(ToIndex, UserIndex, 0, "||" & Npclist(NpcIndex).Name & " te ha quitado " & daño & " puntos de vida." & FONTTYPE_FIGHT)
    
    'Muere
    If UserList(UserIndex).Stats.MinHP < 1 Then
        UserList(UserIndex).Stats.MinHP = 0
        Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "||" & vbYellow & "°" & " " & "°" & UserList(UserIndex).Char.CharIndex)
        Call UserDie(UserIndex)
    End If
    If UserList(UserIndex).flags.Party = 1 Then ActualizarVidas (UserIndex)
    
End If

If Hechizos(Spell).Paraliza = 1 Then

        '<<<<<<<<<<<< Resistencia a determinados hechizos >>>>>>>>>>>>>>>>
        
            If ResistenciaMagicaB(UserIndex) Then
                Call SendData(ToIndex, UserIndex, 0, "||Has tenido suerte de no ser paralizado." & FONTTYPE_FIGHT)
                Exit Sub
            End If
            
        '<<<<<<<<<<<< Resistencia a determinados hechizos >>>>>>>>>>>>>>>>

     If UserList(UserIndex).flags.Paralizado = 0 Then
          UserList(UserIndex).flags.Paralizado = 1
          UserList(UserIndex).Counters.Paralisis = IntervaloParalizado
          Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "TW" & Hechizos(Spell).WAV)
          Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "CFX" & UserList(UserIndex).Char.CharIndex & "," & Hechizos(Spell).FXgrh & "," & Hechizos(Spell).loops)
          Call SendData(ToIndex, UserIndex, 0, "PARADOK")
     End If
End If


End Sub

Public Function TieneHechizo(ByVal i As Integer, ByVal UserIndex As Integer) As Boolean

On Error GoTo errhandler
    
    Dim j As Integer
    For j = 1 To MAXUSERHECHIZOS
        If UserList(UserIndex).Stats.UserHechizos(j) = i Then
            TieneHechizo = True
            Exit Function
        End If
    Next

Exit Function
errhandler:

End Function
Public Sub PonerHechizo(ByVal UserIndex As Integer, ByVal IndexH As Integer)
Dim hIndex As Integer
Dim j As Integer
hIndex = IndexH

If Not TieneHechizo(hIndex, UserIndex) Then
    'Buscamos un slot vacio
    For j = 1 To MAXUSERHECHIZOS
        If UserList(UserIndex).Stats.UserHechizos(j) = 0 Then Exit For
    Next j
        
    If UserList(UserIndex).Stats.UserHechizos(j) <> 0 Then
        Call SendData(ToIndex, UserIndex, 0, "||No tienes espacio para mas hechizos." & FONTTYPE_INFO)
    Else
        UserList(UserIndex).Stats.UserHechizos(j) = hIndex
        Call UpdateUserHechizos(False, UserIndex, CByte(j))
        'Quitamos del inv el item
        'Call QuitarUserInvItem(UserIndex, CByte(Slot), 1)
    End If
Else
    Call SendData(ToIndex, UserIndex, 0, "||Ya tienes ese hechizo." & FONTTYPE_INFO)
End If

End Sub


Sub AgregarHechizo(ByVal UserIndex As Integer, ByVal Slot As Integer)
Dim hIndex As Integer
Dim j As Integer
hIndex = ObjData(UserList(UserIndex).Invent.Object(Slot).ObjIndex).HechizoIndex

If Not TieneHechizo(hIndex, UserIndex) Then
    'Buscamos un slot vacio
    For j = 1 To MAXUSERHECHIZOS
        If UserList(UserIndex).Stats.UserHechizos(j) = 0 Then Exit For
    Next j
        
    If UserList(UserIndex).Stats.UserHechizos(j) <> 0 Then
        Call SendData(ToIndex, UserIndex, 0, "||No tienes espacio para mas hechizos." & FONTTYPE_INFO)
    Else
        UserList(UserIndex).Stats.UserHechizos(j) = hIndex
        Call UpdateUserHechizos(False, UserIndex, CByte(j))
        'Quitamos del inv el item
        Call QuitarUserInvItem(UserIndex, CByte(Slot), 1)
    End If
Else
    Call SendData(ToIndex, UserIndex, 0, "||Ya tienes ese hechizo." & FONTTYPE_INFO)
End If

End Sub
            
Sub DecirPalabrasMagicas(ByVal S As String, ByVal UserIndex As Integer)
On Error Resume Next

    Dim ind As String
    ind = UserList(UserIndex).Char.CharIndex
    Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "||" & vbCyan & "°" & S & "°" & ind)
    Exit Sub
End Sub
Function PuedeLanzar(ByVal UserIndex As Integer, ByVal HechizoIndex As Integer) As Boolean


If UserList(UserIndex).flags.Muerto = 0 Then
    Dim wp2 As WorldPos
    wp2.Map = UserList(UserIndex).flags.TargetMap
    wp2.x = UserList(UserIndex).flags.TargetX
    wp2.y = UserList(UserIndex).flags.TargetY
    
    If Distancia(UserList(UserIndex).Pos, wp2) > 18 Then
            'UserList(UserIndex).Flags.AdministrativeBan = 1
            'Call SendData(ToAll, 0, 0, "||Los Dioses han desterrado a " & UserList(UserIndex).Name & FONTTYPE_INFO)
            'Call LogHackAttemp(UserList(UserIndex).Name & " IP:" & UserList(UserIndex).ip & " trato de lanzar un spell desde otro mapa.")
            'Call Cerrar_Usuario(UserIndex)
            Exit Function
    End If
    
    If UserList(UserIndex).Stats.MinMAN >= Hechizos(HechizoIndex).ManaRequerido Then
        If UserList(UserIndex).Stats.UserSkills(Magia) >= Hechizos(HechizoIndex).MinSkill Then
            PuedeLanzar = (UserList(UserIndex).Stats.MinSta > 0)
        Else
            Call SendData(ToIndex, UserIndex, 0, "||No tienes suficientes puntos de magia para lanzar este hechizo." & FONTTYPE_INFO)
            PuedeLanzar = False
        End If
    Else
            Call SendData(ToIndex, UserIndex, 0, "||No tienes suficiente mana." & FONTTYPE_INFO)
            PuedeLanzar = False
    End If
Else
   Call SendData(ToIndex, UserIndex, 0, "||No puedes lanzar hechizos porque estas muerto." & FONTTYPE_INFO)
   PuedeLanzar = False
End If

End Function

Sub HechizoInvocacion(ByVal UserIndex As Integer, ByRef b As Boolean)

'Call LogTarea("HechizoInvocacion")
If UserList(UserIndex).NroMacotas >= MAXMASCOTAS Then Exit Sub

Dim H As Integer, j As Integer, ind As Integer, Index As Integer
Dim TargetPos As WorldPos


TargetPos.Map = UserList(UserIndex).flags.TargetMap
TargetPos.x = UserList(UserIndex).flags.TargetX
TargetPos.y = UserList(UserIndex).flags.TargetY

H = UserList(UserIndex).Stats.UserHechizos(UserList(UserIndex).flags.Hechizo)
    
    
For j = 1 To Hechizos(H).cant
    
    If UserList(UserIndex).NroMacotas < MAXMASCOTAS Then
        ind = SpawnNpc(Hechizos(H).NumNpc, TargetPos, True, False)
        If ind <= MAXNPCS Then
            UserList(UserIndex).NroMacotas = UserList(UserIndex).NroMacotas + 1
            
            Index = FreeMascotaIndex(UserIndex)
            
            UserList(UserIndex).MascotasIndex(Index) = ind
            UserList(UserIndex).MascotasType(Index) = Npclist(ind).Numero
            
            Npclist(ind).MaestroUser = UserIndex
            Npclist(ind).Contadores.TiempoExistencia = IntervaloInvocacion
            Npclist(ind).GiveGLD = 0
            
            Call FollowAmo(ind)
        End If
            
    Else
        Exit For
    End If
    
Next j


Call InfoHechizo(UserIndex)
b = True


End Sub

Sub HandleHechizoTerreno(ByVal UserIndex As Integer, ByVal uh As Integer)

Dim b As Boolean
Dim NuevoMana As Integer

'If UserList(UserIndex).flags.Privilegios < 1 And Not EsNewbie(UserIndex) Then
'    If PifiaMNPC(UserIndex) Then Exit Sub
'End If

Select Case Hechizos(uh).Tipo
    Case uInvocacion '
       Call HechizoInvocacion(UserIndex, b)
    
    Case uArea '
       Call HechizoPropAreaUsuario(UserIndex, b)
       Call HechizoPropAreaNPC(uh, UserIndex, b)

    
End Select

If b Then
    Call SubirSkill(UserIndex, Magia)
    'If Hechizos(uh).Resis = 1 Then Call SubirSkill(UserList(UserIndex).Flags.TargetUser, Resis)
    'Restar maná si lleva el báculo de mago
    'Si lleva el objeto del báculo equipado como arma y es un mago entonces...
    If UserList(UserIndex).Invent.WeaponEqpObjIndex = 588 And (UCase$(UserList(UserIndex).Clase) = "MAGO" Or UCase$(UserList(UserIndex).Clase) = "CLÉRIGO") Then
        'Calcula el resto de maná. Un 20% de la original
        NuevoMana = Hechizos(uh).ManaRequerido * 0.2
        'Le resta el nuevo maná a la cantidad que tiene el pj
        UserList(UserIndex).Stats.MinMAN = UserList(UserIndex).Stats.MinMAN - (Hechizos(uh).ManaRequerido - NuevoMana)
        If UserList(UserIndex).Stats.MinMAN < 0 Then UserList(UserIndex).Stats.MinMAN = 0
        Call SendUserStatsBox(UserIndex)
        'Muestra en pantalla el mensaje de ahorro
        Call SendData(ToIndex, UserIndex, 0, "||El báculo te ha ahorrado " & NuevoMana & " puntos de maná." & FONTTYPE_FIGHT)
    'Si lleva el báculo de Saruman
    ElseIf UserList(UserIndex).Invent.WeaponEqpObjIndex = 619 And UCase$(UserList(UserIndex).Clase) = "MAGO" Then
        'Calcula el resto de maná. Un 40% de la original
        NuevoMana = Hechizos(uh).ManaRequerido * 0.4
        'Le resta el nuevo maná a la cantidad que tiene el pj
        UserList(UserIndex).Stats.MinMAN = UserList(UserIndex).Stats.MinMAN - (Hechizos(uh).ManaRequerido - NuevoMana)
        If UserList(UserIndex).Stats.MinMAN < 0 Then UserList(UserIndex).Stats.MinMAN = 0
        Call SendUserStatsBox(UserIndex)
        'Muestra en pantalla el mensaje de ahorro
        Call SendData(ToIndex, UserIndex, 0, "||El báculo de Saruman te ha ahorrado " & NuevoMana & " puntos de maná." & FONTTYPE_FIGHT)
    'Si lleva el báculo de Gandalf
    ElseIf UserList(UserIndex).Invent.WeaponEqpObjIndex = 1458 And UCase$(UserList(UserIndex).Clase) = "MAGO" Then
        'Calcula el resto de maná. Un 60% de la original
        NuevoMana = Hechizos(uh).ManaRequerido * 0.6
        'Le resta el nuevo maná a la cantidad que tiene el pj
        UserList(UserIndex).Stats.MinMAN = UserList(UserIndex).Stats.MinMAN - (Hechizos(uh).ManaRequerido - NuevoMana)
        If UserList(UserIndex).Stats.MinMAN < 0 Then UserList(UserIndex).Stats.MinMAN = 0
        Call SendUserStatsBox(UserIndex)
        'Muestra en pantalla el mensaje de ahorro
        Call SendData(ToIndex, UserIndex, 0, "||El báculo de Gandalf te ha ahorrado " & NuevoMana & " puntos de maná." & FONTTYPE_FIGHT)
    Else
        'y sino, po se queda con el mana original del hechizo. :)
        UserList(UserIndex).Stats.MinMAN = UserList(UserIndex).Stats.MinMAN - Hechizos(uh).ManaRequerido
        If UserList(UserIndex).Stats.MinMAN < 0 Then UserList(UserIndex).Stats.MinMAN = 0
        Call SendUserStatsBox(UserIndex)
    End If
End If


End Sub

Sub HandleHechizoUsuario(ByVal UserIndex As Integer, ByVal uh As Integer)

Dim b As Boolean
Dim NuevoMana As Integer

'If UserList(UserIndex).flags.Privilegios < 1 And Not EsNewbie(UserIndex) Then
'    If PifiaMNPC(UserIndex) Then Exit Sub
'End If

Select Case Hechizos(uh).Tipo
    Case uEstado ' Afectan estados (por ejem : Envenenamiento)
       Call HechizoEstadoUsuario(UserIndex, b)
    Case uPropiedades ' Afectan HP,MANA,STAMINA,ETC
       Call HechizoPropUsuario(UserIndex, b)
    Case uPropyEst
        Call HechizoEstadoUsuario(UserIndex, b)
        Call HechizoPropUsuario(UserIndex, b)
End Select

If b Then
    Call SubirSkill(UserIndex, Magia)
    'If Hechizos(uh).Resis = 1 Then Call SubirSkill(UserList(UserIndex).Flags.TargetUser, Resis)
    'Restar maná si lleva el báculo de mago
    'Si lleva el objeto del báculo equipado como arma y es un mago entonces...
    If UserList(UserIndex).Invent.WeaponEqpObjIndex = 588 And (UCase$(UserList(UserIndex).Clase) = "MAGO" Or UCase$(UserList(UserIndex).Clase) = "CLÉRIGO") Then
        'Calcula el resto de maná. Un 20% de la original
        NuevoMana = Hechizos(uh).ManaRequerido * 0.2
        'Le resta el nuevo maná a la cantidad que tiene el pj
        UserList(UserIndex).Stats.MinMAN = UserList(UserIndex).Stats.MinMAN - (Hechizos(uh).ManaRequerido - NuevoMana)
        If UserList(UserIndex).Stats.MinMAN < 0 Then UserList(UserIndex).Stats.MinMAN = 0
        Call SendUserStatsBox(UserIndex)
        Call SendUserStatsBox(UserList(UserIndex).flags.TargetUser)
        UserList(UserIndex).flags.TargetUser = 0
        'Muestra en pantalla el mensaje de ahorro
        Call SendData(ToIndex, UserIndex, 0, "||El báculo te ha ahorrado " & NuevoMana & " puntos de maná." & FONTTYPE_FIGHT)
    'Si lleva el báculo de Saruman
    ElseIf UserList(UserIndex).Invent.WeaponEqpObjIndex = 619 And UCase$(UserList(UserIndex).Clase) = "MAGO" Then
        'Calcula el resto de maná. Un 40% de la original
        NuevoMana = Hechizos(uh).ManaRequerido * 0.4
        'Le resta el nuevo maná a la cantidad que tiene el pj
        UserList(UserIndex).Stats.MinMAN = UserList(UserIndex).Stats.MinMAN - (Hechizos(uh).ManaRequerido - NuevoMana)
        If UserList(UserIndex).Stats.MinMAN < 0 Then UserList(UserIndex).Stats.MinMAN = 0
        Call SendUserStatsBox(UserIndex)
        Call SendUserStatsBox(UserList(UserIndex).flags.TargetUser)
        UserList(UserIndex).flags.TargetUser = 0
        'Muestra en pantalla el mensaje de ahorro
        Call SendData(ToIndex, UserIndex, 0, "||El báculo de Saruman te ha ahorrado " & NuevoMana & " puntos de maná." & FONTTYPE_FIGHT)
    'Si lleva el báculo de Gandalf
    ElseIf UserList(UserIndex).Invent.WeaponEqpObjIndex = 1458 And UCase$(UserList(UserIndex).Clase) = "MAGO" Then
        'Calcula el resto de maná. Un 60% de la original
        NuevoMana = Hechizos(uh).ManaRequerido * 0.6
        'Le resta el nuevo maná a la cantidad que tiene el pj
        UserList(UserIndex).Stats.MinMAN = UserList(UserIndex).Stats.MinMAN - (Hechizos(uh).ManaRequerido - NuevoMana)
        If UserList(UserIndex).Stats.MinMAN < 0 Then UserList(UserIndex).Stats.MinMAN = 0
        Call SendUserStatsBox(UserIndex)
        'Muestra en pantalla el mensaje de ahorro
        Call SendData(ToIndex, UserIndex, 0, "||El báculo de Gandalf te ha ahorrado " & NuevoMana & " puntos de maná." & FONTTYPE_FIGHT)
    Else
        'y sino, po se queda con el mana original del hechizo. :)
        UserList(UserIndex).Stats.MinMAN = UserList(UserIndex).Stats.MinMAN - Hechizos(uh).ManaRequerido
        If UserList(UserIndex).Stats.MinMAN < 0 Then UserList(UserIndex).Stats.MinMAN = 0
        Call SendUserStatsBox(UserIndex)
        Call SendUserStatsBox(UserList(UserIndex).flags.TargetUser)
        UserList(UserIndex).flags.TargetUser = 0
    End If
End If

End Sub

Sub HandleHechizoNPC(ByVal UserIndex As Integer, ByVal uh As Integer)


Dim b As Boolean
Dim NuevoMana As Integer

'If UserList(UserIndex).flags.Privilegios < 1 And Not EsNewbie(UserIndex) Then
'    If PifiaMNPC(UserIndex) Then Exit Sub
'End If

Select Case Hechizos(uh).Tipo
    Case uEstado ' Afectan estados (por ejem : Envenenamiento)
       Call HechizoEstadoNPC(UserList(UserIndex).flags.TargetNpc, uh, b, UserIndex)
    Case uPropiedades ' Afectan HP,MANA,STAMINA,ETC
       Call HechizoPropNPC(uh, UserList(UserIndex).flags.TargetNpc, UserIndex, b)
    Case uPropyEst
        Call HechizoEstadoNPC(UserList(UserIndex).flags.TargetNpc, uh, b, UserIndex)
        Call HechizoPropNPC(uh, UserList(UserIndex).flags.TargetNpc, UserIndex, b)
End Select

If b Then
    Call SubirSkill(UserIndex, Magia)
    UserList(UserIndex).flags.TargetNpc = 0
    'Restar maná si lleva el báculo de mago
    'Si lleva el objeto del báculo equipado como arma y es un mago entonces...
    If UserList(UserIndex).Invent.WeaponEqpObjIndex = 588 And (UCase$(UserList(UserIndex).Clase) = "MAGO" Or UCase$(UserList(UserIndex).Clase) = "CLÉRIGO") Then
        'Calcula el resto de maná. Un 20% de la original
        NuevoMana = Hechizos(uh).ManaRequerido * 0.2
        'Le resta el nuevo maná a la cantidad que tiene el pj
        UserList(UserIndex).Stats.MinMAN = UserList(UserIndex).Stats.MinMAN - (Hechizos(uh).ManaRequerido - NuevoMana)
        'Muestra en pantalla el mensaje de ahorro
        Call SendData(ToIndex, UserIndex, 0, "||El báculo te ha ahorrado " & NuevoMana & " puntos de maná." & FONTTYPE_FIGHT)
    'Si lleva el báculo de Saruman
    ElseIf UserList(UserIndex).Invent.WeaponEqpObjIndex = 619 And UCase$(UserList(UserIndex).Clase) = "MAGO" Then
        'Calcula el resto de maná. Un 40% de la original
        NuevoMana = Hechizos(uh).ManaRequerido * 0.4
        'Le resta el nuevo maná a la cantidad que tiene el pj
        UserList(UserIndex).Stats.MinMAN = UserList(UserIndex).Stats.MinMAN - (Hechizos(uh).ManaRequerido - NuevoMana)
        'Muestra en pantalla el mensaje de ahorro
        Call SendData(ToIndex, UserIndex, 0, "||El báculo de Saruman te ha ahorrado " & NuevoMana & " puntos de maná." & FONTTYPE_FIGHT)
    'Si lleva el báculo de Gandalf
    ElseIf UserList(UserIndex).Invent.WeaponEqpObjIndex = 1458 And UCase$(UserList(UserIndex).Clase) = "MAGO" Then
        'Calcula el resto de maná. Un 60% de la original
        NuevoMana = Hechizos(uh).ManaRequerido * 0.6
        'Le resta el nuevo maná a la cantidad que tiene el pj
        UserList(UserIndex).Stats.MinMAN = UserList(UserIndex).Stats.MinMAN - (Hechizos(uh).ManaRequerido - NuevoMana)
        'Muestra en pantalla el mensaje de ahorro
        Call SendData(ToIndex, UserIndex, 0, "||El báculo de Gandalf te ha ahorrado " & NuevoMana & " puntos de maná." & FONTTYPE_FIGHT)
    Else
        'y sino, po se queda con el mana original del hechizo. :)
        UserList(UserIndex).Stats.MinMAN = UserList(UserIndex).Stats.MinMAN - Hechizos(uh).ManaRequerido
    End If
    If UserList(UserIndex).Stats.MinMAN < 0 Then UserList(UserIndex).Stats.MinMAN = 0
    Call SendUserStatsBox(UserIndex)
End If

End Sub
Sub LanzarHechizo(Index As Integer, UserIndex As Integer)



Dim uh As Integer
Dim exito As Boolean

uh = UserList(UserIndex).Stats.UserHechizos(Index)

If PuedeLanzar(UserIndex, uh) Then
    Select Case Hechizos(uh).Target
        
        Case uUsuarios
            If UserList(UserIndex).flags.TargetUser > 0 Then
                Call HandleHechizoUsuario(UserIndex, uh)
            Else
                Call SendData(ToIndex, UserIndex, 0, "||Este hechizo actúa sólo sobre usuarios." & FONTTYPE_INFO)
            End If
        Case uNPC
            If UserList(UserIndex).flags.TargetNpc > 0 Then
                Call HandleHechizoNPC(UserIndex, uh)
            Else
                Call SendData(ToIndex, UserIndex, 0, "||Este hechizo sólo afecta a los NPCs." & FONTTYPE_INFO)
            End If
        Case uUsuariosYnpc
            If UserList(UserIndex).flags.TargetUser > 0 Then
                Call HandleHechizoUsuario(UserIndex, uh)
            ElseIf UserList(UserIndex).flags.TargetNpc > 0 Then
                Call HandleHechizoNPC(UserIndex, uh)
            Else
                Call SendData(ToIndex, UserIndex, 0, "||Objetivo inválido." & FONTTYPE_INFO)
            End If
        Case uTerreno
            Call HandleHechizoTerreno(UserIndex, uh)
        Case uEnArea
            Call HandleHechizoTerreno(UserIndex, uh)
    End Select
    
End If
                

End Sub
Sub HechizoEstadoUsuario(ByVal UserIndex As Integer, ByRef b As Boolean)



Dim H As Integer, TU As Integer
H = UserList(UserIndex).Stats.UserHechizos(UserList(UserIndex).flags.Hechizo)
TU = UserList(UserIndex).flags.TargetUser

If UserList(TU).flags.Dormido Then
    Call SendData(ToIndex, TU, 0, "SOK")
    UserList(TU).flags.Paralizado = 0
    Call SendData(ToIndex, TU, 0, "PARADOK")
    UserList(TU).flags.Ceguera = 0
    Call SendData(ToIndex, TU, 0, "NSEGUE")
    Call SendData(ToIndex, TU, 0, "||Te despiertas!!" & FONTTYPE_INFO)
    UserList(TU).flags.Dormido = False
    UserList(TU).flags.Dormir = 0
End If

If Hechizos(H).Metamorfosis = 1 Then
            'If UserList(TU).flags.Montado = 1 Then
                'Call SendData(ToIndex, UserIndex, 0, "||¡No puedes transformar a alguien que esta montado a caballo!." & FONTTYPE_INFO)
                'Exit Sub
            'End If
            If UserList(TU).flags.Navegando = 1 Then
                Call SendData(ToIndex, UserIndex, 0, "||¡No puedes transformar a alguien que esta navegando!." & FONTTYPE_INFO)
                Exit Sub
            End If
            If UserList(TU).flags.Muerto = 1 Then
                Call SendData(ToIndex, UserIndex, 0, "||¡El usuario está muerto!." & FONTTYPE_INFO)
                Exit Sub
            End If
            If UserList(TU).flags.Transformado = 1 Then
                Call SendData(ToIndex, UserIndex, 0, "||¡El usuario ya está transformado!." & FONTTYPE_INFO)
                Exit Sub
            End If
        If UserList(TU).flags.HechizoMetamorfosis <> 0 Then
        Dim LoopX As Integer
        For LoopX = 1 To NUMATRIBUTOS
              UserList(TU).Stats.UserAtributos(LoopX) = UserList(TU).Stats.UserAtributosBackUP(LoopX)
        Next
        End If
        UserList(TU).flags.HechizoMetamorfosis = H
           UserList(TU).flags.Transformado = 1
           Call DoMetamorfosis(TU, Hechizos(H).Body, True)
           Call InfoHechizo(UserIndex)
           b = True
        End If

If Hechizos(H).Invisibilidad = 1 Then
   UserList(TU).flags.Invisible = 1
   Call SendData(ToMap, 0, UserList(TU).Pos.Map, "NOVER" & UserList(TU).Char.CharIndex & ",1")
   Call InfoHechizo(UserIndex)
   b = True
End If

If Hechizos(H).Envenena = 1 Then

        '<<<<<<<<<<<< Resistencia a determinados hechizos >>>>>>>>>>>>>>>>
        
            If ResistenciaMagicaB(TU) Then
                Call SendData(ToIndex, TU, 0, "||Has tenido suerte de no ser envenenado." & FONTTYPE_FIGHT)
                Exit Sub
            End If
            
        '<<<<<<<<<<<< Resistencia a determinados hechizos >>>>>>>>>>>>>>>>
        If Not PuedeAtacar(UserIndex, TU) Then Exit Sub
        If UserIndex <> TU Then
            Call UsuarioAtacadoPorUsuario(UserIndex, TU)
        End If
        UserList(TU).flags.Envenenado = 1
        Call InfoHechizo(UserIndex)
        b = True
End If

If Hechizos(H).CuraVeneno = 1 Then
        UserList(TU).flags.Envenenado = 0
        Call InfoHechizo(UserIndex)
        b = True
End If

If Hechizos(H).Maldicion = 1 Then

        '<<<<<<<<<<<< Resistencia a determinados hechizos >>>>>>>>>>>>>>>>
        
            If ResistenciaMagicaB(TU) Then
                Call SendData(ToIndex, TU, 0, "||Has tenido suerte de no ser maldito." & FONTTYPE_FIGHT)
                Exit Sub
            End If
            
        '<<<<<<<<<<<< Resistencia a determinados hechizos >>>>>>>>>>>>>>>>

        If Not PuedeAtacar(UserIndex, TU) Then Exit Sub
        If UserIndex <> TU Then
            Call UsuarioAtacadoPorUsuario(UserIndex, TU)
        End If
        UserList(TU).flags.Maldicion = 1
        Call InfoHechizo(UserIndex)
        b = True
End If

If Hechizos(H).RemoverMaldicion = 1 Then
        UserList(TU).flags.Maldicion = 0
        Call InfoHechizo(UserIndex)
        b = True
End If

If Hechizos(H).Bendicion = 1 Then
        UserList(TU).flags.Bendicion = 1
        Call InfoHechizo(UserIndex)
        b = True
End If

If Hechizos(H).Paraliza = 1 Then
        '<<<<<<<<<<<< Resistencia a determinados hechizos >>>>>>>>>>>>>>>>
        
            If ResistenciaMagicaB(TU) Then
                Call SendData(ToIndex, TU, 0, "||Has tenido suerte de no ser paralizado." & FONTTYPE_FIGHT)
                Exit Sub
            End If
            
        '<<<<<<<<<<<< Resistencia a determinados hechizos >>>>>>>>>>>>>>>>

     If UserList(TU).flags.Paralizado = 0 Then
            If Not PuedeAtacar(UserIndex, TU) Then Exit Sub
            
            If UserIndex <> TU Then
                Call UsuarioAtacadoPorUsuario(UserIndex, TU)
            End If
            
            UserList(TU).flags.Paralizado = 1
            UserList(TU).Counters.Paralisis = IntervaloParalizado
            Call SendData(ToIndex, TU, 0, "PARADOK")
            Call InfoHechizo(UserIndex)
            b = True
    End If
End If

If Hechizos(H).RemoverParalisis = 1 Then
    If UserList(TU).flags.Paralizado = 1 Then
                UserList(TU).flags.Paralizado = 0
                Call SendData(ToIndex, TU, 0, "PARADOK")
                Call InfoHechizo(UserIndex)
                b = True
    End If
End If

If Hechizos(H).Revivir = 1 Then
    If UserList(TU).flags.Muerto = 1 Then
        If Not Criminal(TU) Then
                If TU <> UserIndex Then
                    Call AddtoVar(UserList(UserIndex).Reputacion.NobleRep, 500, MAXREP)
                    Call SendData(ToIndex, UserIndex, 0, "||¡Los Dioses te sonrien, has ganado 500 puntos de nobleza!." & FONTTYPE_INFO)
                End If
        End If
        
        Call RevivirUsuario(TU)
    End If
    Call InfoHechizo(UserIndex)
    b = True
End If

If Hechizos(H).Ceguera = 1 Then
        '<<<<<<<<<<<< Resistencia a determinados hechizos >>>>>>>>>>>>>>>>
        
            If ResistenciaMagicaB(TU) Then
                Call SendData(ToIndex, TU, 0, "||Has tenido suerte de no ser cegado." & FONTTYPE_FIGHT)
                Exit Sub
            End If
            
        '<<<<<<<<<<<< Resistencia a determinados hechizos >>>>>>>>>>>>>>>>

        If Not PuedeAtacar(UserIndex, TU) Then Exit Sub
        If UserIndex <> TU Then
            Call UsuarioAtacadoPorUsuario(UserIndex, TU)
        End If
        UserList(TU).flags.Ceguera = 1
        UserList(TU).Counters.Ceguera = IntervaloParalizado
        Call SendData(ToIndex, TU, 0, "CEGU")
        Call InfoHechizo(UserIndex)
        b = True
End If

If Hechizos(H).Estupidez = 1 Then

        '<<<<<<<<<<<< Resistencia a determinados hechizos >>>>>>>>>>>>>>>>
        
            If ResistenciaMagicaB(TU) Then
                Call SendData(ToIndex, TU, 0, "||Has tenido suerte de no sufrir la estupidez." & FONTTYPE_FIGHT)
                Exit Sub
            End If
            
        '<<<<<<<<<<<< Resistencia a determinados hechizos >>>>>>>>>>>>>>>>

        If Not PuedeAtacar(UserIndex, TU) Then Exit Sub
        If UserIndex <> TU Then
            Call UsuarioAtacadoPorUsuario(UserIndex, TU)
        End If
        UserList(TU).flags.Estupidez = 1
        UserList(TU).Counters.Ceguera = IntervaloParalizado
        Call SendData(ToIndex, TU, 0, "DUMB")
        Call InfoHechizo(UserIndex)
        b = True
End If


'ORUS - TELETRANSPORTE



If Hechizos(H).Teletransporta = 1 Then
    
     Call InfoHechizo(UserIndex)
     
     If UserList(TU).flags.Privilegios > 0 And UserList(UserIndex).flags.Privilegios < 1 Then
            Call SendData(ToIndex, UserIndex, 0, "||Este hechizo no funciona sobre un Valar." & FONTTYPE_WARNING)
        Exit Sub
        End If
        
     If Not UserList(UserIndex).Stats.MinSue = 120 Then
          Call SendData(ToIndex, UserIndex, 0, "||Necesitas dormir para poder usar este hechizo." & FONTTYPE_WARNING)
         Exit Sub
        End If
        
    If (UserList(UserIndex).flags.Dormido) And UserList(UserIndex).flags.Privilegios < 1 Then
            Call SendData(ToIndex, UserIndex, 0, "||!!No puedes irte estando dormido!!." & FONTTYPE_WARNING)
         Exit Sub
        End If
     
     If (UserList(UserIndex).flags.Paralizado) And UserList(UserIndex).flags.Privilegios < 1 Then
            Call SendData(ToIndex, UserIndex, 0, "||!!No puedes irte estando paralizado!!." & FONTTYPE_WARNING)
          Exit Sub
        End If
        
    If (UserList(UserIndex).flags.Ceguera) And UserList(UserIndex).flags.Privilegios < 1 Then
            Call SendData(ToIndex, UserIndex, 0, "||!!No puedes irte estando cegado!!." & FONTTYPE_WARNING)
          Exit Sub
        End If
        
    If (UserList(UserIndex).flags.Estupidez) And UserList(UserIndex).flags.Privilegios < 1 Then
            Call SendData(ToIndex, UserIndex, 0, "||!!No puedes irte estando estupidizado!!." & FONTTYPE_WARNING)
          Exit Sub
        End If
     
     If UserIndex <> TU And UserList(TU).Pos.Map = Prision.Map Then
            Call SendData(ToIndex, UserIndex, 0, "||Tiene que cumplir la pena para poder irse." & FONTTYPE_WARNING)
            Call SendData(ToIndex, TU, 0, "||Hay que cumplir la pena para poder irse. " & FONTTYPE_WARNING)
        Exit Sub
        End If
        
    
     If UserList(TU).Pos.Map = Prision.Map Then
          Call SendData(ToIndex, TU, 0, "||Hay que cumplir la pena para poder irse. " & FONTTYPE_WARNING)
        Exit Sub
        End If
          
          
          
      If UserList(TU).flags.Muerto = 1 Then
         Call SendData(ToIndex, UserIndex, 0, "||Tiene que estar vivo para poder irse." & FONTTYPE_WARNING)
         Call SendData(ToIndex, TU, 0, "||Hay que estar vivo para poder irse." & FONTTYPE_WARNING)
        Exit Sub
        End If
        
    If UserList(UserIndex).Stats.ELV < 45 Then
        Call SendData(ToIndex, UserIndex, 0, "||Tienes que ser nivel 45 para poder lanzar este hechizo" & FONTTYPE_WARNING)
       Exit Sub
     End If
       
     
       Call WarpUserChar(TU, 316, 47, 72, True)
       
        UserList(UserIndex).Stats.MinSta = 0
        UserList(UserIndex).Stats.MinHam = 0
        UserList(UserIndex).Stats.MinAGU = 0
        UserList(UserIndex).flags.Hambre = 1
        UserList(UserIndex).flags.Sed = 1
        Call EnviarHambreYsed(UserIndex)
      
     
    
     b = True
    
    
    
End If

'/Orus



End Sub
Sub HechizoEstadoNPC(ByVal NpcIndex As Integer, ByVal hIndex As Integer, ByRef b As Boolean, ByVal UserIndex As Integer)



If Hechizos(hIndex).Invisibilidad = 1 Then
   Call InfoHechizo(UserIndex)
   Npclist(NpcIndex).flags.Invisible = 1
   b = True
End If

If Hechizos(hIndex).Envenena = 1 Then
   If Npclist(NpcIndex).Attackable = 0 Then
        Call SendData(ToIndex, UserIndex, 0, "||No puedes atacar a ese npc." & FONTTYPE_INFO)
        Exit Sub
   End If
   
   If Npclist(NpcIndex).MaestroUser > 0 And _
        MapInfo(Npclist(NpcIndex).Pos.Map).Pk = False Then
        Call SendData(ToIndex, UserIndex, 0, "||No puedes atacar mascotas en zonas seguras" & FONTTYPE_FIGHT)
        Exit Sub
    End If
    

   Call InfoHechizo(UserIndex)
   Npclist(NpcIndex).flags.Envenenado = 1
   b = True
End If

If Hechizos(hIndex).CuraVeneno = 1 Then
   Call InfoHechizo(UserIndex)
   Npclist(NpcIndex).flags.Envenenado = 0
   b = True
End If

If Hechizos(hIndex).Maldicion = 1 Then
   If Npclist(NpcIndex).Attackable = 0 Then
        Call SendData(ToIndex, UserIndex, 0, "||No puedes atacar a ese npc." & FONTTYPE_INFO)
        Exit Sub
   End If
   Call InfoHechizo(UserIndex)
   Npclist(NpcIndex).flags.Maldicion = 1
   b = True
End If

If Hechizos(hIndex).RemoverMaldicion = 1 Then
   Call InfoHechizo(UserIndex)
   Npclist(NpcIndex).flags.Maldicion = 0
   b = True
End If

If Hechizos(hIndex).Bendicion = 1 Then
   Call InfoHechizo(UserIndex)
   Npclist(NpcIndex).flags.Bendicion = 1
   b = True
End If

If Hechizos(hIndex).Paraliza = 1 Then
   If Npclist(NpcIndex).flags.AfectaParalisis = 0 Then
   
            '<<<<<<<<<<<< Resistencia a determinados hechizos >>>>>>>>>>>>>>>>
        
            If ResistenciaMagicaBNPC(NpcIndex) Then
                Call SendData(ToIndex, UserIndex, 0, "||El NPC no ha sido paralizado gracias a su resistencia a la magia." & FONTTYPE_FIGHT)
                Exit Sub
            End If
            
            '<<<<<<<<<<<< Resistencia a determinados hechizos >>>>>>>>>>>>>>>>
   
            Call InfoHechizo(UserIndex)
            Npclist(NpcIndex).flags.Paralizado = 1
            Npclist(NpcIndex).Contadores.Paralisis = IntervaloParalizado
            b = True
   Else
      Call SendData(ToIndex, UserIndex, 0, "||El npc es inmune a este hechizo." & FONTTYPE_FIGHT)
   End If
End If

If Hechizos(hIndex).RemoverParalisis = 1 Then
   If Npclist(NpcIndex).flags.Paralizado = 1 Then
            Call InfoHechizo(UserIndex)
            Npclist(NpcIndex).flags.Paralizado = 0
            Npclist(NpcIndex).Contadores.Paralisis = 0
            b = True
   Else
      Call SendData(ToIndex, UserIndex, 0, "||El npc no esta paralizado." & FONTTYPE_FIGHT)
   End If
End If

 


End Sub
Sub HechizoPropNPC(ByVal hIndex As Integer, ByVal NpcIndex As Integer, ByVal UserIndex As Integer, ByRef b As Boolean)
Dim bono As Integer
Dim daño As Variant
Dim experienciaporgolpe As Long
Dim Quitar As Integer

'Salud
If Hechizos(hIndex).SubeHP = 1 Then
daño = RandomNumber(Hechizos(hIndex).MinHP, Hechizos(hIndex).MaxHP)
daño = daño + Porcentaje(daño, 3 * UserList(UserIndex).Stats.ELV)

Call InfoHechizo(UserIndex)
Call AddtoVar(Npclist(NpcIndex).Stats.MinHP, daño, Npclist(NpcIndex).Stats.MaxHP)
daño = Fix(daño)
Call SendData(ToIndex, UserIndex, 0, "||Has curado " & daño & " puntos de salud a la criatura." & FONTTYPE_FIGHT)
b = True
ElseIf Hechizos(hIndex).SubeHP = 2 Then

If Npclist(NpcIndex).Attackable = 0 Then
Call SendData(ToIndex, UserIndex, 0, "||No puedes atacar a ese npc." & FONTTYPE_INFO)
Exit Sub
End If

If Npclist(NpcIndex).MaestroUser > 0 And _
    MapInfo(Npclist(NpcIndex).Pos.Map).Pk = False Then
    Call SendData(ToIndex, UserIndex, 0, "||No puedes atacar mascotas en zonas seguras" & FONTTYPE_FIGHT)
    Exit Sub
End If

'Prueba Orus atacar Mascotas
   If Npclist(NpcIndex).MaestroUser > 0 And _
        UserList(UserIndex).flags.Seguro = True Then
        Call SendData(ToIndex, UserIndex, 0, "||No puedes atacar mascotas con el seguro activado" & FONTTYPE_FIGHT)
        Exit Sub
    End If
    
'Hasta aqui

If UserList(UserIndex).Faccion.ArmadaReal = 0 And UserList(UserIndex).Faccion.FuerzasCaos = 0 Then
    If Npclist(NpcIndex).NPCtype = NPCTYPE_CONQUISTA Then
        Call SendData(ToIndex, UserIndex, 0, "||No puedes atacar a los personajes de conquistas si no perteneces a las armadas." & FONTTYPE_FIGHT)
        Exit Sub
    End If
End If

If UserList(UserIndex).Faccion.FuerzasCaos = 1 And MapInfo(UserList(UserIndex).Pos.Map).Criminal = 1 Then
    If Npclist(NpcIndex).NPCtype = NPCTYPE_CONQUISTA Then
        Call SendData(ToIndex, UserIndex, 0, "||No puedes atacar a los personajes de conquistas de tu ciudad." & FONTTYPE_FIGHT)
        Exit Sub
    End If
End If

If UserList(UserIndex).Faccion.ArmadaReal = 1 And MapInfo(UserList(UserIndex).Pos.Map).Criminal = 2 Then
    If Npclist(NpcIndex).NPCtype = NPCTYPE_CONQUISTA Then
        Call SendData(ToIndex, UserIndex, 0, "||No puedes atacar a los personajes de conquistas de tu ciudad." & FONTTYPE_FIGHT)
        Exit Sub
    End If
End If

daño = RandomNumber(Hechizos(hIndex).MinHP, Hechizos(hIndex).MaxHP)

If UserList(UserIndex).flags.Transformado = 1 Then
        If UserList(UserIndex).flags.HechizoMetamorfosis <> 0 Then
            bono = Porcentaje(daño, Hechizos(UserList(UserIndex).flags.HechizoMetamorfosis).Inteligencia)
        End If
    End If

daño = daño + Porcentaje(daño, 3 * UserList(UserIndex).Stats.ELV) + bono

'<<<<<<<<<<<<<Resistencia a la magia>>>>>>>>>>>>>>>>>>
    
    Quitar = daño * (ResistenciaMagicaNPC(NpcIndex) / 100)
    
    daño = daño - Quitar
    
    Call SendData(ToIndex, UserIndex, 0, "||La suerte ha prevenido " & Quitar & " puntos de daño a la criatura." & FONTTYPE_FIGHT)

'<<<<<<<<<<<<<Resistencia a la magia>>>>>>>>>>>>>>>>>>

Call InfoHechizo(UserIndex)
b = True
Call NpcAtacado(NpcIndex, UserIndex)
If Npclist(NpcIndex).flags.Snd2 > 0 Then Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "TW" & Npclist(NpcIndex).flags.Snd2)

Npclist(NpcIndex).Stats.MinHP = Npclist(NpcIndex).Stats.MinHP - _
daño
daño = Fix(daño)
Call SendData(ToPCArea, UserIndex, Npclist(NpcIndex).Pos.Map, "||" & vbRed & "°" & daño & "°" & Npclist(NpcIndex).Char.CharIndex)

'Llamada al crítico o al éxito total ;)
If CriticoMNPC(UserIndex) Then
    If Npclist(NpcIndex).Stats.MinHP > daño Then
        Npclist(NpcIndex).Stats.MinHP = Npclist(NpcIndex).Stats.MinHP - daño
        daño = daño * 2
        daño = Fix(daño)
        Call SendData(ToPCArea, UserIndex, Npclist(NpcIndex).Pos.Map, "||" & vbYellow & "°" & "Crítico: " & daño & "°" & Npclist(NpcIndex).Char.CharIndex)
    End If
End If

If Npclist(NpcIndex).Stats.MinHP <= (Npclist(NpcIndex).Stats.MaxHP / 3) Then
If GolpeFinalMNPC(UserIndex) Then
    If Npclist(NpcIndex).Stats.MinHP > 1 Then
        Npclist(NpcIndex).Stats.MinHP = 1
        Call SendData(ToPCArea, UserIndex, Npclist(NpcIndex).Pos.Map, "||" & vbYellow & "°" & "Golpe Final" & "°" & Npclist(NpcIndex).Char.CharIndex)
    End If
End If
End If

'experienciaporgolpe = ((daño * Npclist(NpcIndex).GiveEXP) / _
'Npclist(NpcIndex).Stats.MaxHP) / 2

'If experienciaporgolpe > Npclist(NpcIndex).GiveEXP Then
'experienciaporgolpe = Npclist(NpcIndex).GiveEXP / 2
'End If

'If daño >= 1 And experienciaporgolpe <= 0 Then
'experienciaporgolpe = 1
'End If

'Npclist(NpcIndex).GiveEXP = Npclist(NpcIndex).GiveEXP - _
'experienciaporgolpe

If Npclist(NpcIndex).Stats.MinHP < 0 Then
daño = Fix(daño)
    SendData ToIndex, UserIndex, 0, "||Le has causado " & daño & " puntos de daño a la criatura!" & "(0/" & Npclist(NpcIndex).Stats.MaxHP & ")" & FONTTYPE_FIGHT
Else
daño = Fix(daño)
    SendData ToIndex, UserIndex, 0, "||Le has causado " & daño & " puntos de daño a la criatura!" & "(" & Npclist(NpcIndex).Stats.MinHP & "/" & Npclist(NpcIndex).Stats.MaxHP & ")" & FONTTYPE_FIGHT
End If
'Call AddtoVar(UserList(UserIndex).Stats.Exp, experienciaporgolpe, MaxExp)
Call AddExp(UserIndex, PorcEXP(NpcIndex, daño))
Call CheckUserLevel(UserIndex)
'SendData ToIndex, UserIndex, 0, "||Has ganado " & experienciaporgolpe & " puntos de experiencia!" & FONTTYPE_FIGHT
If Npclist(NpcIndex).Stats.MinHP < 0 Then

End If
If Npclist(NpcIndex).Stats.MinHP < 1 Then
Npclist(NpcIndex).Stats.MinHP = 0
Call SendData(ToPCArea, UserIndex, Npclist(NpcIndex).Pos.Map, "||" & vbYellow & "°" & " " & "°" & Npclist(NpcIndex).Char.CharIndex)
Call MuereNpc(NpcIndex, UserIndex)
End If
End If

End Sub

Sub HechizoPropAreaNPC(ByVal hIndex As Integer, ByVal UserIndex As Integer, ByRef b As Boolean)
Dim bono As Integer
Dim daño As Variant
Dim experienciaporgolpe As Long
Dim NpcIndex As Integer
Dim Quitar As Integer

For NpcIndex = 1 To LastNPC

If NPCEnArea(UserIndex, NpcIndex) Then

'Salud
If Hechizos(hIndex).SubeHP = 1 And Not Hechizos(hIndex).Nombre = "Curación divina" Then
daño = RandomNumber(Hechizos(hIndex).MinHP, Hechizos(hIndex).MaxHP)
daño = daño + Porcentaje(daño, 3 * UserList(UserIndex).Stats.ELV)

Call InfoHechizo(UserIndex)
Call AddtoVar(Npclist(NpcIndex).Stats.MinHP, daño, Npclist(NpcIndex).Stats.MaxHP)
daño = Fix(daño)
Call SendData(ToIndex, UserIndex, 0, "||Has curado " & daño & " puntos de salud a la criatura." & FONTTYPE_FIGHT)
b = True
ElseIf Hechizos(hIndex).SubeHP = 2 Then

If Npclist(NpcIndex).Attackable = 0 Then
Call SendData(ToIndex, UserIndex, 0, "||No puedes atacar a ese npc." & FONTTYPE_INFO)
Exit Sub
End If

If Npclist(NpcIndex).MaestroUser > 0 And _
    MapInfo(Npclist(NpcIndex).Pos.Map).Pk = False Then
    Call SendData(ToIndex, UserIndex, 0, "||No puedes atacar mascotas en zonas seguras" & FONTTYPE_FIGHT)
    Exit Sub
End If

If UserList(UserIndex).Faccion.ArmadaReal = 0 And UserList(UserIndex).Faccion.FuerzasCaos = 0 Then
    If Npclist(NpcIndex).NPCtype = NPCTYPE_CONQUISTA Then
        Call SendData(ToIndex, UserIndex, 0, "||No puedes atacar a los personajes de conquistas si no perteneces a las armadas." & FONTTYPE_FIGHT)
        Exit Sub
    End If
End If

If UserList(UserIndex).Faccion.FuerzasCaos = 1 And MapInfo(UserList(UserIndex).Pos.Map).Criminal = 1 Then
    If Npclist(NpcIndex).NPCtype = NPCTYPE_CONQUISTA Then
        Call SendData(ToIndex, UserIndex, 0, "||No puedes atacar a los personajes de conquistas de tu ciudad." & FONTTYPE_FIGHT)
        Exit Sub
    End If
End If

If UserList(UserIndex).Faccion.ArmadaReal = 1 And MapInfo(UserList(UserIndex).Pos.Map).Criminal = 2 Then
    If Npclist(NpcIndex).NPCtype = NPCTYPE_CONQUISTA Then
        Call SendData(ToIndex, UserIndex, 0, "||No puedes atacar a los personajes de conquistas de tu ciudad." & FONTTYPE_FIGHT)
        Exit Sub
    End If
End If

daño = RandomNumber(Hechizos(hIndex).MinHP, Hechizos(hIndex).MaxHP)

If UserList(UserIndex).flags.Transformado = 1 Then
        If UserList(UserIndex).flags.HechizoMetamorfosis <> 0 Then
            bono = Porcentaje(daño, Hechizos(UserList(UserIndex).flags.HechizoMetamorfosis).Inteligencia)
        End If
    End If

daño = daño + Porcentaje(daño, 3 * UserList(UserIndex).Stats.ELV) + bono

'<<<<<<<<<<<<<Resistencia a la magia>>>>>>>>>>>>>>>>>>
    
    Quitar = daño * (ResistenciaMagicaNPC(NpcIndex) / 100)
    
    daño = daño - Quitar
    
    Call SendData(ToIndex, UserIndex, 0, "||La suerte ha prevenido " & Quitar & " puntos de daño a la criatura." & FONTTYPE_FIGHT)

'<<<<<<<<<<<<<Resistencia a la magia>>>>>>>>>>>>>>>>>>

Call InfoHechizo(UserIndex)
b = True
Call NpcAtacado(NpcIndex, UserIndex)
If Npclist(NpcIndex).flags.Snd2 > 0 Then Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "TW" & Npclist(NpcIndex).flags.Snd2)

Npclist(NpcIndex).Stats.MinHP = Npclist(NpcIndex).Stats.MinHP - _
daño
daño = Fix(daño)
Call SendData(ToPCArea, UserIndex, Npclist(NpcIndex).Pos.Map, "||" & vbRed & "°" & daño & "°" & Npclist(NpcIndex).Char.CharIndex)

'Llamada al crítico o al éxito total ;)
If CriticoMNPC(UserIndex) Then
    If Npclist(NpcIndex).Stats.MinHP > daño Then
        Npclist(NpcIndex).Stats.MinHP = Npclist(NpcIndex).Stats.MinHP - daño
        daño = daño * 2
        daño = Fix(daño)
        Call SendData(ToPCArea, UserIndex, Npclist(NpcIndex).Pos.Map, "||" & vbYellow & "°" & "Crítico: " & daño & "°" & Npclist(NpcIndex).Char.CharIndex)
    End If
End If

If Npclist(NpcIndex).Stats.MinHP <= (Npclist(NpcIndex).Stats.MaxHP / 3) Then
If GolpeFinalMNPC(UserIndex) Then
    If Npclist(NpcIndex).Stats.MinHP > 1 Then
        Npclist(NpcIndex).Stats.MinHP = 1
        Call SendData(ToPCArea, UserIndex, Npclist(NpcIndex).Pos.Map, "||" & vbYellow & "°" & "Golpe Final" & "°" & Npclist(NpcIndex).Char.CharIndex)
    End If
End If
End If

'experienciaporgolpe = ((daño * Npclist(NpcIndex).GiveEXP) / _
'Npclist(NpcIndex).Stats.MaxHP) / 2

'If experienciaporgolpe > Npclist(NpcIndex).GiveEXP Then
'experienciaporgolpe = Npclist(NpcIndex).GiveEXP / 2
'End If

'If daño >= 1 And experienciaporgolpe <= 0 Then
'experienciaporgolpe = 1
'End If

'Npclist(NpcIndex).GiveEXP = Npclist(NpcIndex).GiveEXP - _
'experienciaporgolpe

If Npclist(NpcIndex).Stats.MinHP < 0 Then
daño = Fix(daño)
    SendData ToIndex, UserIndex, 0, "||Le has causado " & daño & " puntos de daño a la criatura!" & "(0/" & Npclist(NpcIndex).Stats.MaxHP & ")" & FONTTYPE_FIGHT
Else
daño = Fix(daño)
    SendData ToIndex, UserIndex, 0, "||Le has causado " & daño & " puntos de daño a la criatura!" & "(" & Npclist(NpcIndex).Stats.MinHP & "/" & Npclist(NpcIndex).Stats.MaxHP & ")" & FONTTYPE_FIGHT
End If
'Call AddtoVar(UserList(UserIndex).Stats.Exp, experienciaporgolpe, MaxExp)
Call AddExp(UserIndex, PorcEXP(NpcIndex, daño))
Call CheckUserLevel(UserIndex)
'SendData ToIndex, UserIndex, 0, "||Has ganado " & experienciaporgolpe & " puntos de experiencia!" & FONTTYPE_FIGHT
If Npclist(NpcIndex).Stats.MinHP < 0 Then

End If
If Npclist(NpcIndex).Stats.MinHP < 1 Then
Npclist(NpcIndex).Stats.MinHP = 0
Call SendData(ToPCArea, UserIndex, Npclist(NpcIndex).Pos.Map, "||" & vbYellow & "°" & " " & "°" & Npclist(NpcIndex).Char.CharIndex)
Call MuereNpc(NpcIndex, UserIndex)
End If
End If

End If

Next NpcIndex

End Sub



Sub HechizoPropNPCb(ByVal hIndex As Integer, ByVal NpcIndex As Integer, ByVal UserIndex As Integer, ByRef b As Boolean)

Dim daño As Variant
Dim Quitar As Integer


'Salud
If Hechizos(hIndex).SubeHP = 1 Then
    daño = RandomNumber(Hechizos(hIndex).MinHP, Hechizos(hIndex).MaxHP)
    daño = daño + Porcentaje(daño, 3 * UserList(UserIndex).Stats.ELV)
    
    Call InfoHechizo(UserIndex)
    Call AddtoVar(Npclist(NpcIndex).Stats.MinHP, daño, Npclist(NpcIndex).Stats.MaxHP)
    daño = Fix(daño)
    Call SendData(ToIndex, UserIndex, 0, "||Has curado " & daño & " puntos de salud a la criatura." & FONTTYPE_FIGHT)
    b = True
ElseIf Hechizos(hIndex).SubeHP = 2 Then
    
    If Npclist(NpcIndex).Attackable = 0 Then
        Call SendData(ToIndex, UserIndex, 0, "||No puedes atacar a ese npc." & FONTTYPE_INFO)
        Exit Sub
    End If
    
    If Npclist(NpcIndex).MaestroUser > 0 And _
        MapInfo(Npclist(NpcIndex).Pos.Map).Pk = False Then
        Call SendData(ToIndex, UserIndex, 0, "||No puedes atacar mascotas en zonas seguras" & FONTTYPE_FIGHT)
        Exit Sub
    End If
    
    If UserList(UserIndex).Faccion.ArmadaReal = 0 And UserList(UserIndex).Faccion.FuerzasCaos = 0 Then
        If Npclist(NpcIndex).NPCtype = NPCTYPE_CONQUISTA Then
            Call SendData(ToIndex, UserIndex, 0, "||No puedes atacar a los personajes de conquistas si no perteneces a las armadas." & FONTTYPE_FIGHT)
            Exit Sub
        End If
    End If
    
    If UserList(UserIndex).Faccion.FuerzasCaos = 1 And MapInfo(UserList(UserIndex).Pos.Map).Criminal = 1 Then
    If Npclist(NpcIndex).NPCtype = NPCTYPE_CONQUISTA Then
        Call SendData(ToIndex, UserIndex, 0, "||No puedes atacar a los personajes de conquistas de tu ciudad." & FONTTYPE_FIGHT)
        Exit Sub
    End If
End If

If UserList(UserIndex).Faccion.ArmadaReal = 1 And MapInfo(UserList(UserIndex).Pos.Map).Criminal = 2 Then
    If Npclist(NpcIndex).NPCtype = NPCTYPE_CONQUISTA Then
        Call SendData(ToIndex, UserIndex, 0, "||No puedes atacar a los personajes de conquistas de tu ciudad." & FONTTYPE_FIGHT)
        Exit Sub
    End If
End If
    
    daño = RandomNumber(Hechizos(hIndex).MinHP, Hechizos(hIndex).MaxHP)
    daño = daño + Porcentaje(daño, 3 * UserList(UserIndex).Stats.ELV)
    
    '<<<<<<<<<<<<<Resistencia a la magia>>>>>>>>>>>>>>>>>>
    
    Quitar = daño * (ResistenciaMagicaNPC(NpcIndex) / 100)
    
    daño = daño - Quitar
    
    Call SendData(ToIndex, UserIndex, 0, "||La suerte ha prevenido " & Quitar & " puntos de daño a la criatura." & FONTTYPE_FIGHT)

    '<<<<<<<<<<<<<Resistencia a la magia>>>>>>>>>>>>>>>>>>
    
    Call InfoHechizo(UserIndex)
    b = True
    Call NpcAtacado(NpcIndex, UserIndex)
    If Npclist(NpcIndex).flags.Snd2 > 0 Then Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "TW" & Npclist(NpcIndex).flags.Snd2)
    
    Npclist(NpcIndex).Stats.MinHP = Npclist(NpcIndex).Stats.MinHP - _
    daño
    
    'Llamada al crítico o al éxito total ;)
    If CriticoMNPC(UserIndex) Then
        If Npclist(NpcIndex).Stats.MinHP > daño Then
            Npclist(NpcIndex).Stats.MinHP = Npclist(NpcIndex).Stats.MinHP - daño
            daño = daño * 2
        End If
    End If
   
    If Npclist(NpcIndex).Stats.MinHP <= (Npclist(NpcIndex).Stats.MaxHP / 3) Then
    If GolpeFinalMNPC(UserIndex) Then
        If Npclist(NpcIndex).Stats.MinHP > 1 Then
            Npclist(NpcIndex).Stats.MinHP = 1
        End If
    End If
    End If
    
If Npclist(NpcIndex).Stats.MinHP < 0 Then
daño = Fix(daño)
    SendData ToIndex, UserIndex, 0, "||Le has causado " & daño & " puntos de daño a la criatura!" & "(0/" & Npclist(NpcIndex).Stats.MaxHP & ")" & FONTTYPE_FIGHT
Else
daño = Fix(daño)
    SendData ToIndex, UserIndex, 0, "||Le has causado " & daño & " puntos de daño a la criatura!" & "(" & Npclist(NpcIndex).Stats.MinHP & "/" & Npclist(NpcIndex).Stats.MaxHP & ")" & FONTTYPE_FIGHT
End If
If Npclist(NpcIndex).Stats.MinHP < 1 Then
        Npclist(NpcIndex).Stats.MinHP = 0
        Call MuereNpc(NpcIndex, UserIndex)
    End If
End If

End Sub
Sub InfoHechizo(ByVal UserIndex As Integer)


    Dim H As Integer
    H = UserList(UserIndex).Stats.UserHechizos(UserList(UserIndex).flags.Hechizo)
    
    
    Call DecirPalabrasMagicas(Hechizos(H).PalabrasMagicas, UserIndex)
    Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "TW" & Hechizos(H).WAV)
    
    If UserList(UserIndex).flags.TargetUser > 0 Then
        Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "CFX" & UserList(UserList(UserIndex).flags.TargetUser).Char.CharIndex & "," & Hechizos(H).FXgrh & "," & Hechizos(H).loops)
    ElseIf UserList(UserIndex).flags.TargetNpc > 0 Then
        Call SendData(ToPCArea, UserIndex, Npclist(UserList(UserIndex).flags.TargetNpc).Pos.Map, "CFX" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & "," & Hechizos(H).FXgrh & "," & Hechizos(H).loops)
    End If
    
    If UserList(UserIndex).flags.TargetUser > 0 Then
        If UserIndex <> UserList(UserIndex).flags.TargetUser Then
            Call SendData(ToIndex, UserIndex, 0, "||" & Hechizos(H).HechizeroMsg & " " & UserList(UserList(UserIndex).flags.TargetUser).Name & FONTTYPE_FIGHT)
            Call SendData(ToIndex, UserList(UserIndex).flags.TargetUser, 0, "||" & UserList(UserIndex).Name & " " & Hechizos(H).TargetMsg & FONTTYPE_FIGHT)
        Else
            Call SendData(ToIndex, UserIndex, 0, "||" & Hechizos(H).PropioMsg & FONTTYPE_FIGHT)
        End If
    ElseIf UserList(UserIndex).flags.TargetNpc > 0 Then
        Call SendData(ToIndex, UserIndex, 0, "||" & Hechizos(H).HechizeroMsg & " " & "la criatura." & FONTTYPE_FIGHT)
    End If
    
End Sub

Sub HechizoPropUsuario(ByVal UserIndex As Integer, ByRef b As Boolean)

Dim H As Integer
Dim daño As Variant
Dim TempChr As Integer
Dim PierdeExp As Integer
Dim Quitar As Integer
    
H = UserList(UserIndex).Stats.UserHechizos(UserList(UserIndex).flags.Hechizo)
TempChr = UserList(UserIndex).flags.TargetUser
      
 If UserList(TempChr).flags.Dormido Then
    Call SendData(ToIndex, TempChr, 0, "SOK")
    UserList(TempChr).flags.Paralizado = 0
    Call SendData(ToIndex, TempChr, 0, "PARADOK")
    UserList(TempChr).flags.Ceguera = 0
    Call SendData(ToIndex, TempChr, 0, "NSEGUE")
    Call SendData(ToIndex, TempChr, 0, "||Te despiertas!!" & FONTTYPE_INFO)
    UserList(TempChr).flags.Dormido = False
    UserList(TempChr).flags.Dormir = 0
End If

'Hambre
If Hechizos(H).SubeHam = 1 Then
    
    Call InfoHechizo(UserIndex)
    
    daño = RandomNumber(Hechizos(H).MinHam, Hechizos(H).MaxHam)
    
    Call AddtoVar(UserList(TempChr).Stats.MinHam, _
         daño, UserList(TempChr).Stats.MaxHam)
    
    If UserIndex <> TempChr Then
    daño = Fix(daño)
        Call SendData(ToIndex, UserIndex, 0, "||Le has restaurado " & daño & " puntos de hambre a " & UserList(TempChr).Name & FONTTYPE_FIGHT)
        Call SendData(ToIndex, TempChr, 0, "||" & UserList(UserIndex).Name & " te ha restaurado " & daño & " puntos de hambre." & FONTTYPE_FIGHT)
    Else
    daño = Fix(daño)
        Call SendData(ToIndex, UserIndex, 0, "||Te has restaurado " & daño & " puntos de hambre." & FONTTYPE_FIGHT)
    End If
    
    Call EnviarHambreYsed(TempChr)
    b = True
    
ElseIf Hechizos(H).SubeHam = 2 Then
    If Not PuedeAtacar(UserIndex, TempChr) Then Exit Sub
    
    If UserIndex <> TempChr Then
        Call UsuarioAtacadoPorUsuario(UserIndex, TempChr)
    End If
    
    Call InfoHechizo(UserIndex)
    
    daño = RandomNumber(Hechizos(H).MinHam, Hechizos(H).MaxHam)
    
    UserList(TempChr).Stats.MinHam = UserList(TempChr).Stats.MinHam - daño
    
    If UserList(TempChr).Stats.MinHam < 0 Then UserList(TempChr).Stats.MinHam = 0
    
    If UserIndex <> TempChr Then
    daño = Fix(daño)
        Call SendData(ToIndex, UserIndex, 0, "||Le has quitado " & daño & " puntos de hambre a " & UserList(TempChr).Name & FONTTYPE_FIGHT)
        Call SendData(ToIndex, TempChr, 0, "||" & UserList(UserIndex).Name & " te ha quitado " & daño & " puntos de hambre." & FONTTYPE_FIGHT)
    Else
    daño = Fix(daño)
        Call SendData(ToIndex, UserIndex, 0, "||Te has quitado " & daño & " puntos de hambre." & FONTTYPE_FIGHT)
    End If
    
    Call EnviarHambreYsed(TempChr)
    
    b = True
    
    If UserList(TempChr).Stats.MinHam < 1 Then
        UserList(TempChr).Stats.MinHam = 0
        UserList(TempChr).flags.Hambre = 1
    End If
    
End If

'Sed
If Hechizos(H).SubeSed = 1 Then
    
    Call InfoHechizo(UserIndex)
    
    Call AddtoVar(UserList(TempChr).Stats.MinAGU, daño, _
         UserList(TempChr).Stats.MaxAGU)
         
    If UserIndex <> TempChr Then
    daño = Fix(daño)
      Call SendData(ToIndex, UserIndex, 0, "||Le has restaurado " & daño & " puntos de sed a " & UserList(TempChr).Name & FONTTYPE_FIGHT)
      Call SendData(ToIndex, TempChr, 0, "||" & UserList(UserIndex).Name & " te ha restaurado " & daño & " puntos de sed." & FONTTYPE_FIGHT)
    Else
    daño = Fix(daño)
      Call SendData(ToIndex, UserIndex, 0, "||Te has restaurado " & daño & " puntos de sed." & FONTTYPE_FIGHT)
    End If
    
    b = True
    
ElseIf Hechizos(H).SubeSed = 2 Then
    
    If Not PuedeAtacar(UserIndex, TempChr) Then Exit Sub
    
    If UserIndex <> TempChr Then
        Call UsuarioAtacadoPorUsuario(UserIndex, TempChr)
    End If
    
    Call InfoHechizo(UserIndex)
    
    UserList(TempChr).Stats.MinAGU = UserList(TempChr).Stats.MinAGU - daño
    
    If UserIndex <> TempChr Then
    daño = Fix(daño)
        Call SendData(ToIndex, UserIndex, 0, "||Le has quitado " & daño & " puntos de sed a " & UserList(TempChr).Name & FONTTYPE_FIGHT)
        Call SendData(ToIndex, TempChr, 0, "||" & UserList(UserIndex).Name & " te ha quitado " & daño & " puntos de sed." & FONTTYPE_FIGHT)
    Else
    daño = Fix(daño)
        Call SendData(ToIndex, UserIndex, 0, "||Te has quitado " & daño & " puntos de sed." & FONTTYPE_FIGHT)
    End If
    
    If UserList(TempChr).Stats.MinAGU < 1 Then
            UserList(TempChr).Stats.MinAGU = 0
            UserList(TempChr).flags.Sed = 1
    End If
    
    b = True
End If

' <-------- Agilidad ---------->
If Hechizos(H).SubeAgilidad = 1 Then

    If UserList(UserIndex).Invent.AnillosEqpObjIndex <> 0 Then
        Call SendData(ToIndex, UserIndex, 0, "||No puedes usar hechizos de agilidad o fuerza con anillos equipados." & FONTTYPE_FIGHT)
        Exit Sub
    End If
    
    Call InfoHechizo(UserIndex)
    daño = RandomNumber(Hechizos(H).MinAgilidad, Hechizos(H).MaxAgilidad)
    
    UserList(TempChr).flags.DuracionEfecto = 1200
    Call AddtoVar(UserList(TempChr).Stats.UserAtributos(Agilidad), daño, MAXATRIBUTOS)
    UserList(TempChr).flags.TomoPocion = True
    b = True
    
ElseIf Hechizos(H).SubeAgilidad = 2 Then
    
    If UserList(UserIndex).Invent.AnillosEqpObjIndex <> 0 Then
        Call SendData(ToIndex, UserIndex, 0, "||No puedes usar hechizos de agilidad o fuerza con anillos equipados." & FONTTYPE_FIGHT)
        Exit Sub
    End If
    
    If Not PuedeAtacar(UserIndex, TempChr) Then Exit Sub
    
    If UserIndex <> TempChr Then
        Call UsuarioAtacadoPorUsuario(UserIndex, TempChr)
    End If
    
    Call InfoHechizo(UserIndex)
    
    UserList(TempChr).flags.TomoPocion = True
    daño = RandomNumber(Hechizos(H).MinAgilidad, Hechizos(H).MaxAgilidad)
    UserList(TempChr).flags.DuracionEfecto = 700
    UserList(TempChr).Stats.UserAtributos(Agilidad) = UserList(TempChr).Stats.UserAtributos(Agilidad) - daño
    If UserList(TempChr).Stats.UserAtributos(Agilidad) < MINATRIBUTOS Then UserList(TempChr).Stats.UserAtributos(Agilidad) = MINATRIBUTOS
    b = True
    
End If

' <-------- Fuerza ---------->
If Hechizos(H).SubeFuerza = 1 Then

    If UserList(UserIndex).Invent.AnillosEqpObjIndex <> 0 Then
        Call SendData(ToIndex, UserIndex, 0, "||No puedes usar hechizos de agilidad o fuerza con anillos equipados." & FONTTYPE_FIGHT)
        Exit Sub
    End If
    
    Call InfoHechizo(UserIndex)
    daño = RandomNumber(Hechizos(H).MinFuerza, Hechizos(H).MaxFuerza)
    
    UserList(TempChr).flags.DuracionEfecto = 1200
    
    Call AddtoVar(UserList(TempChr).Stats.UserAtributos(Fuerza), daño, MAXATRIBUTOS)
    UserList(TempChr).flags.TomoPocion = True
    b = True
    
ElseIf Hechizos(H).SubeFuerza = 2 Then

    If UserList(UserIndex).Invent.AnillosEqpObjIndex <> 0 Then
        Call SendData(ToIndex, UserIndex, 0, "||No puedes usar hechizos de agilidad o fuerza con anillos equipados." & FONTTYPE_FIGHT)
        Exit Sub
    End If

    If Not PuedeAtacar(UserIndex, TempChr) Then Exit Sub
    
    If UserIndex <> TempChr Then
        Call UsuarioAtacadoPorUsuario(UserIndex, TempChr)
    End If
    
    Call InfoHechizo(UserIndex)
    
    UserList(TempChr).flags.TomoPocion = True
    
    daño = RandomNumber(Hechizos(H).MinFuerza, Hechizos(H).MaxFuerza)
    UserList(TempChr).flags.DuracionEfecto = 700
    UserList(TempChr).Stats.UserAtributos(Fuerza) = UserList(TempChr).Stats.UserAtributos(Fuerza) - daño
    If UserList(TempChr).Stats.UserAtributos(Fuerza) < MINATRIBUTOS Then UserList(TempChr).Stats.UserAtributos(Fuerza) = MINATRIBUTOS
    b = True
    
End If

'Salud
If Hechizos(H).SubeHP = 1 Then
    daño = RandomNumber(Hechizos(H).MinHP, Hechizos(H).MaxHP)
    daño = daño + Porcentaje(daño, 3 * UserList(UserIndex).Stats.ELV)
    
    Call InfoHechizo(UserIndex)
    
    Call AddtoVar(UserList(TempChr).Stats.MinHP, daño, _
         UserList(TempChr).Stats.MaxHP)
    If UserIndex <> TempChr Then
    daño = Fix(daño)
        Call SendData(ToIndex, UserIndex, 0, "||Le has restaurado " & daño & " puntos de vida a " & UserList(TempChr).Name & FONTTYPE_FIGHT)
        Call SendData(ToIndex, TempChr, 0, "||" & UserList(UserIndex).Name & " te ha restaurado " & daño & " puntos de vida." & FONTTYPE_FIGHT)
    Else
    daño = Fix(daño)
        Call SendData(ToIndex, UserIndex, 0, "||Te has restaurado " & daño & " puntos de vida." & FONTTYPE_FIGHT)
    End If
    
    b = True
    If UserList(UserIndex).flags.Party = 1 Then ActualizarVidas (UserIndex)
ElseIf Hechizos(H).SubeHP = 2 Then
    
    If UserIndex = TempChr Then
        Call SendData(ToIndex, UserIndex, 0, "||No puedes atacarte a ti mismo." & FONTTYPE_FIGHT)
        Exit Sub
    End If
    
    daño = RandomNumber(Hechizos(H).MinHP, Hechizos(H).MaxHP)
    
    Dim bono As Integer
    If UserList(UserIndex).flags.Transformado = 1 Then
        If UserList(UserIndex).flags.HechizoMetamorfosis <> 0 Then
            bono = Porcentaje(daño, Hechizos(UserList(UserIndex).flags.HechizoMetamorfosis).Inteligencia) + bono
        End If
    End If
    
    
    daño = daño + Porcentaje(daño, 3 * UserList(UserIndex).Stats.ELV)
    
    If Not PuedeAtacar(UserIndex, TempChr) Then Exit Sub
    
    If UserIndex <> TempChr Then
        Call UsuarioAtacadoPorUsuario(UserIndex, TempChr)
    End If
    
    '<<<<<<<<<<<<<Resistencia a la magia>>>>>>>>>>>>>>>>>>
    
    Quitar = daño * (ResistenciaMagica(TempChr) / 100)
    
    daño = daño - Quitar
    
    Call SendData(ToIndex, TempChr, 0, "||La suerte te ha prevenido " & Quitar & " puntos de daño." & FONTTYPE_FIGHT)

    '<<<<<<<<<<<<<Resistencia a la magia>>>>>>>>>>>>>>>>>>

    
    Call InfoHechizo(UserIndex)
    UserList(TempChr).Stats.MinHP = UserList(TempChr).Stats.MinHP - daño
    daño = Fix(daño)
    Call SendData(ToPCArea, UserIndex, UserList(TempChr).Pos.Map, "||" & vbRed & "°" & daño & "°" & UserList(TempChr).Char.CharIndex)
    
    'Llamada al crítico o al éxito total ;)
    If CriticoMNPC(UserIndex) Then
        If UserList(TempChr).Stats.MinHP > daño Then
            UserList(TempChr).Stats.MinHP = UserList(TempChr).Stats.MinHP - daño
            daño = daño * 2
            daño = Fix(daño)
            Call SendData(ToPCArea, UserIndex, UserList(TempChr).Pos.Map, "||" & vbYellow & "°" & "Crítico: " & daño & "°" & UserList(TempChr).Char.CharIndex)
        End If
    End If
    
    If GolpeFinalMUser(UserIndex, TempChr) Then
        If UserList(TempChr).Stats.MinHP > 1 Then
            UserList(TempChr).Stats.MinHP = 1
            Call SendData(ToPCArea, UserIndex, UserList(TempChr).Pos.Map, "||" & vbYellow & "°" & "Golpe Final" & "°" & UserList(TempChr).Char.CharIndex)
        End If
    End If
    daño = Fix(daño)
    Call SendData(ToIndex, UserIndex, 0, "||Le has quitado " & daño & " puntos de vida a " & UserList(TempChr).Name & FONTTYPE_FIGHT)
    Call SendData(ToIndex, TempChr, 0, "||" & UserList(UserIndex).Name & " te ha quitado " & daño & " puntos de vida." & FONTTYPE_FIGHT)
    
    'Muere
    If UserList(TempChr).Stats.MinHP < 1 Then
        '<<<<<<<<<< Modulo para ganar experiencia por matar otro user >>>>>>>>>
    '
    '    If Not EsNewbie(UserIndex) And Not EsNewbie(tempChr) Then
    '    If UserList(UserIndex).Stats.ELV < (UserList(tempChr).Stats.ELV + 5) Then
    '        'Comprobamos si tiene menos del 10% de exp q necesita pa subir
    '        If UserList(tempChr).Stats.Exp > UserList(tempChr).Stats.ELU * 0.1 Then
    '            PierdeExp = UserList(tempChr).Stats.ELU * 0.01
    '            PierdeExp = Round(PierdeExp, 0)
    '            If PierdeExp = 0 Then PierdeExp = 1
    '            Call AddtoVar(UserList(UserIndex).Stats.Exp, PierdeExp, MAXEXP)
    '            Call CheckUserLevel(UserIndex)
    '            Call SendData(ToIndex, UserIndex, 0, "||Has ganado " & PierdeExp & " puntos de experiencia" & FONTTYPE_FIGHT)
    '        Else
    '            PierdeExp = UserList(tempChr).Stats.Exp
    '            Call AddtoVar(UserList(UserIndex).Stats.Exp, PierdeExp, MAXEXP)
    '            Call CheckUserLevel(UserIndex)
    '            Call SendData(ToIndex, UserIndex, 0, "||Has ganado " & PierdeExp & " puntos de experiencia" & FONTTYPE_FIGHT)
    '        End If
    '        'Restamos la exp del derrotado
    '        If UserList(tempChr).Stats.Exp <= PierdeExp Then
    '                UserList(tempChr).Stats.Exp = 0
    '                Call SendData(ToIndex, tempChr, 0, "||Has perdido todos tus puntos de experiencia" & FONTTYPE_FIGHT)
    '            Else
    '                UserList(tempChr).Stats.Exp = UserList(tempChr).Stats.Exp - PierdeExp
    '                Call SendData(ToIndex, tempChr, 0, "||Has perdido " & PierdeExp & " puntos de experiencia" & FONTTYPE_FIGHT)
    '        End If
    '    End If
    '    End If
    '
    '<<<<<<<<<< Fin del modulo para ganar experiencia por matar otro user >>>>>>>>>
        Call ContarMuerte(TempChr, UserIndex)
        UserList(TempChr).Stats.MinHP = 0
        Call ActStats(TempChr, UserIndex)
        Call SendData(ToPCArea, TempChr, UserList(TempChr).Pos.Map, "||" & vbYellow & "°" & " " & "°" & UserList(TempChr).Char.CharIndex)
        Call UserDie(TempChr)
    End If
    
    b = True
    If UserList(UserIndex).flags.Party = 1 Then ActualizarVidas (UserIndex)
End If

'Mana
If Hechizos(H).SubeMana = 1 Then
    
    Call InfoHechizo(UserIndex)
    Call AddtoVar(UserList(TempChr).Stats.MinMAN, daño, UserList(TempChr).Stats.MaxMAN)
    
    If UserIndex <> TempChr Then
    daño = Fix(daño)
        Call SendData(ToIndex, UserIndex, 0, "||Le has restaurado " & daño & " puntos de mana a " & UserList(TempChr).Name & FONTTYPE_FIGHT)
        Call SendData(ToIndex, TempChr, 0, "||" & UserList(UserIndex).Name & " te ha restaurado " & daño & " puntos de mana." & FONTTYPE_FIGHT)
    Else
    daño = Fix(daño)
        Call SendData(ToIndex, UserIndex, 0, "||Te has restaurado " & daño & " puntos de mana." & FONTTYPE_FIGHT)
    End If
    
    b = True
    
ElseIf Hechizos(H).SubeMana = 2 Then
    If Not PuedeAtacar(UserIndex, TempChr) Then Exit Sub
    
    If UserIndex <> TempChr Then
        Call UsuarioAtacadoPorUsuario(UserIndex, TempChr)
    End If
    
    Call InfoHechizo(UserIndex)
    
    If UserIndex <> TempChr Then
    daño = Fix(daño)
        Call SendData(ToIndex, UserIndex, 0, "||Le has quitado " & daño & " puntos de mana a " & UserList(TempChr).Name & FONTTYPE_FIGHT)
        Call SendData(ToIndex, TempChr, 0, "||" & UserList(UserIndex).Name & " te ha quitado " & daño & " puntos de mana." & FONTTYPE_FIGHT)
    Else
    daño = Fix(daño)
        Call SendData(ToIndex, UserIndex, 0, "||Te has quitado " & daño & " puntos de mana." & FONTTYPE_FIGHT)
    End If
    
    UserList(TempChr).Stats.MinMAN = UserList(TempChr).Stats.MinMAN - daño
    If UserList(TempChr).Stats.MinMAN < 1 Then UserList(TempChr).Stats.MinMAN = 0
    b = True
    
End If

'Stamina
If Hechizos(H).SubeSta = 1 Then
    Call InfoHechizo(UserIndex)
    Call AddtoVar(UserList(TempChr).Stats.MinSta, daño, _
         UserList(TempChr).Stats.MaxSta)
    If UserIndex <> TempChr Then
    daño = Fix(daño)
         Call SendData(ToIndex, UserIndex, 0, "||Le has restaurado " & daño & " puntos de vitalidad a " & UserList(TempChr).Name & FONTTYPE_FIGHT)
         Call SendData(ToIndex, TempChr, 0, "||" & UserList(UserIndex).Name & " te ha restaurado " & daño & " puntos de vitalidad." & FONTTYPE_FIGHT)
    Else
    daño = Fix(daño)
        Call SendData(ToIndex, UserIndex, 0, "||Te has restaurado " & daño & " puntos de vitalidad." & FONTTYPE_FIGHT)
    End If
    b = True
ElseIf Hechizos(H).SubeMana = 2 Then
    If Not PuedeAtacar(UserIndex, TempChr) Then Exit Sub
    
    If UserIndex <> TempChr Then
        Call UsuarioAtacadoPorUsuario(UserIndex, TempChr)
    End If
    
    Call InfoHechizo(UserIndex)
    
    If UserIndex <> TempChr Then
    daño = Fix(daño)
        Call SendData(ToIndex, UserIndex, 0, "||Le has quitado " & daño & " puntos de vitalidad a " & UserList(TempChr).Name & FONTTYPE_FIGHT)
        Call SendData(ToIndex, TempChr, 0, "||" & UserList(UserIndex).Name & " te ha quitado " & daño & " puntos de vitalidad." & FONTTYPE_FIGHT)
    Else
    daño = Fix(daño)
        Call SendData(ToIndex, UserIndex, 0, "||Te has quitado " & daño & " puntos de vitalidad." & FONTTYPE_FIGHT)
    End If
    
    UserList(TempChr).Stats.MinSta = UserList(TempChr).Stats.MinSta - daño
    
    If UserList(TempChr).Stats.MinSta < 1 Then UserList(TempChr).Stats.MinSta = 0
    b = True
End If



End Sub





Sub HechizoPropAreaUsuario(ByVal UserIndex As Integer, ByRef b As Boolean)

Dim H As Integer
Dim daño As Variant
Dim TempChr As Integer
Dim PierdeExp As Integer
Dim Quitar As Integer
    
For TempChr = 1 To LastUser
 
 If UserList(TempChr).flags.Dormido Then
    Call SendData(ToIndex, TempChr, 0, "SOK")
    UserList(TempChr).flags.Paralizado = 0
    Call SendData(ToIndex, TempChr, 0, "PARADOK")
    UserList(TempChr).flags.Ceguera = 0
    Call SendData(ToIndex, TempChr, 0, "NSEGUE")
    Call SendData(ToIndex, TempChr, 0, "||Te despiertas!!" & FONTTYPE_INFO)
    UserList(TempChr).flags.Dormido = False
    UserList(TempChr).flags.Dormir = 0
End If
 
If TempChr <> UserIndex And (UserEnArea(UserIndex, TempChr)) Then
    
H = UserList(UserIndex).Stats.UserHechizos(UserList(UserIndex).flags.Hechizo)
'tempChr = UserList(UserIndex).flags.TargetUser
      
'Hambre
If Hechizos(H).SubeHam = 1 Then
    
    Call InfoHechizo(UserIndex)
    
    daño = RandomNumber(Hechizos(H).MinHam, Hechizos(H).MaxHam)
    
    Call AddtoVar(UserList(TempChr).Stats.MinHam, _
         daño, UserList(TempChr).Stats.MaxHam)
    
    If UserIndex <> TempChr Then
    daño = Fix(daño)
        Call SendData(ToIndex, UserIndex, 0, "||Le has restaurado " & daño & " puntos de hambre a " & UserList(TempChr).Name & FONTTYPE_FIGHT)
        Call SendData(ToIndex, TempChr, 0, "||" & UserList(UserIndex).Name & " te ha restaurado " & daño & " puntos de hambre." & FONTTYPE_FIGHT)
    Else
    daño = Fix(daño)
        Call SendData(ToIndex, UserIndex, 0, "||Te has restaurado " & daño & " puntos de hambre." & FONTTYPE_FIGHT)
    End If
    
    Call EnviarHambreYsed(TempChr)
    b = True
    
ElseIf Hechizos(H).SubeHam = 2 Then
    If Not PuedeAtacar(UserIndex, TempChr) Then Exit Sub
    
    If UserIndex <> TempChr Then
        Call UsuarioAtacadoPorUsuario(UserIndex, TempChr)
    End If
    
    Call InfoHechizo(UserIndex)
    
    daño = RandomNumber(Hechizos(H).MinHam, Hechizos(H).MaxHam)
    
    UserList(TempChr).Stats.MinHam = UserList(TempChr).Stats.MinHam - daño
    
    If UserList(TempChr).Stats.MinHam < 0 Then UserList(TempChr).Stats.MinHam = 0
    
    If UserIndex <> TempChr Then
    daño = Fix(daño)
        Call SendData(ToIndex, UserIndex, 0, "||Le has quitado " & daño & " puntos de hambre a " & UserList(TempChr).Name & FONTTYPE_FIGHT)
        Call SendData(ToIndex, TempChr, 0, "||" & UserList(UserIndex).Name & " te ha quitado " & daño & " puntos de hambre." & FONTTYPE_FIGHT)
    Else
    daño = Fix(daño)
        Call SendData(ToIndex, UserIndex, 0, "||Te has quitado " & daño & " puntos de hambre." & FONTTYPE_FIGHT)
    End If
    
    Call EnviarHambreYsed(TempChr)
    
    b = True
    
    If UserList(TempChr).Stats.MinHam < 1 Then
        UserList(TempChr).Stats.MinHam = 0
        UserList(TempChr).flags.Hambre = 1
    End If
    
End If

'Sed
If Hechizos(H).SubeSed = 1 Then
    
    Call InfoHechizo(UserIndex)
    
    Call AddtoVar(UserList(TempChr).Stats.MinAGU, daño, _
         UserList(TempChr).Stats.MaxAGU)
         
    If UserIndex <> TempChr Then
    daño = Fix(daño)
      Call SendData(ToIndex, UserIndex, 0, "||Le has restaurado " & daño & " puntos de sed a " & UserList(TempChr).Name & FONTTYPE_FIGHT)
      Call SendData(ToIndex, TempChr, 0, "||" & UserList(UserIndex).Name & " te ha restaurado " & daño & " puntos de sed." & FONTTYPE_FIGHT)
    Else
    daño = Fix(daño)
      Call SendData(ToIndex, UserIndex, 0, "||Te has restaurado " & daño & " puntos de sed." & FONTTYPE_FIGHT)
    End If
    
    b = True
    
ElseIf Hechizos(H).SubeSed = 2 Then
    
    If Not PuedeAtacar(UserIndex, TempChr) Then Exit Sub
    
    Call InfoHechizo(UserIndex)
    
    daño = RandomNumber(Hechizos(H).MinSed, Hechizos(H).MaxSed)
    
    daño = Fix(daño)
    
    UserList(TempChr).Stats.MinAGU = UserList(TempChr).Stats.MinAGU - daño
    
    If UserIndex <> TempChr Then
    daño = Fix(daño)
        Call SendData(ToIndex, UserIndex, 0, "||Le has quitado " & daño & " puntos de sed a " & UserList(TempChr).Name & FONTTYPE_FIGHT)
        Call SendData(ToIndex, TempChr, 0, "||" & UserList(UserIndex).Name & " te ha quitado " & daño & " puntos de sed." & FONTTYPE_FIGHT)
    Else
    daño = Fix(daño)
        Call SendData(ToIndex, UserIndex, 0, "||Te has quitado " & daño & " puntos de sed." & FONTTYPE_FIGHT)
    End If
    
    If UserList(TempChr).Stats.MinAGU < 1 Then
            UserList(TempChr).Stats.MinAGU = 0
            UserList(TempChr).flags.Sed = 1
    End If
    
    Call SendUserStatsBox(TempChr)
    
    b = True
End If

' <-------- Agilidad ---------->
If Hechizos(H).SubeAgilidad = 1 Then

    If UserList(UserIndex).Invent.AnillosEqpObjIndex <> 0 Then
        Call SendData(ToIndex, UserIndex, 0, "||No puedes usar hechizos de agilidad o fuerza con anillos equipados." & FONTTYPE_FIGHT)
        Exit Sub
    End If
    
    Call InfoHechizo(UserIndex)
    daño = RandomNumber(Hechizos(H).MinAgilidad, Hechizos(H).MaxAgilidad)
    
    UserList(TempChr).flags.DuracionEfecto = 1200
    Call AddtoVar(UserList(TempChr).Stats.UserAtributos(Agilidad), daño, MAXATRIBUTOS)
    UserList(TempChr).flags.TomoPocion = True
    b = True
    
ElseIf Hechizos(H).SubeAgilidad = 2 Then
    
    If UserList(UserIndex).Invent.AnillosEqpObjIndex <> 0 Then
        Call SendData(ToIndex, UserIndex, 0, "||No puedes usar hechizos de agilidad o fuerza con anillos equipados." & FONTTYPE_FIGHT)
        Exit Sub
    End If
    
    If Not PuedeAtacar(UserIndex, TempChr) Then Exit Sub
    
    If UserIndex <> TempChr Then
        Call UsuarioAtacadoPorUsuario(UserIndex, TempChr)
    End If
    
    Call InfoHechizo(UserIndex)
    
    UserList(TempChr).flags.TomoPocion = True
    daño = RandomNumber(Hechizos(H).MinAgilidad, Hechizos(H).MaxAgilidad)
    UserList(TempChr).flags.DuracionEfecto = 700
    UserList(TempChr).Stats.UserAtributos(Agilidad) = UserList(TempChr).Stats.UserAtributos(Agilidad) - daño
    If UserList(TempChr).Stats.UserAtributos(Agilidad) < MINATRIBUTOS Then UserList(TempChr).Stats.UserAtributos(Agilidad) = MINATRIBUTOS
    b = True
    
End If

' <-------- Fuerza ---------->
If Hechizos(H).SubeFuerza = 1 Then

    If UserList(UserIndex).Invent.AnillosEqpObjIndex <> 0 Then
        Call SendData(ToIndex, UserIndex, 0, "||No puedes usar hechizos de agilidad o fuerza con anillos equipados." & FONTTYPE_FIGHT)
        Exit Sub
    End If
    
    Call InfoHechizo(UserIndex)
    daño = RandomNumber(Hechizos(H).MinFuerza, Hechizos(H).MaxFuerza)
    
    UserList(TempChr).flags.DuracionEfecto = 1200
    
    Call AddtoVar(UserList(TempChr).Stats.UserAtributos(Fuerza), daño, MAXATRIBUTOS)
    UserList(TempChr).flags.TomoPocion = True
    b = True
    
ElseIf Hechizos(H).SubeFuerza = 2 Then

    If UserList(UserIndex).Invent.AnillosEqpObjIndex <> 0 Then
        Call SendData(ToIndex, UserIndex, 0, "||No puedes usar hechizos de agilidad o fuerza con anillos equipados." & FONTTYPE_FIGHT)
        Exit Sub
    End If

    If Not PuedeAtacar(UserIndex, TempChr) Then Exit Sub
    
    If UserIndex <> TempChr Then
        Call UsuarioAtacadoPorUsuario(UserIndex, TempChr)
    End If
    
    Call InfoHechizo(UserIndex)
    
    UserList(TempChr).flags.TomoPocion = True
    
    daño = RandomNumber(Hechizos(H).MinFuerza, Hechizos(H).MaxFuerza)
    UserList(TempChr).flags.DuracionEfecto = 700
    UserList(TempChr).Stats.UserAtributos(Fuerza) = UserList(TempChr).Stats.UserAtributos(Fuerza) - daño
    If UserList(TempChr).Stats.UserAtributos(Fuerza) < MINATRIBUTOS Then UserList(TempChr).Stats.UserAtributos(Fuerza) = MINATRIBUTOS
    b = True
    
End If

'Salud
If Hechizos(H).SubeHP = 1 Then
    daño = RandomNumber(Hechizos(H).MinHP, Hechizos(H).MaxHP)
    daño = daño + Porcentaje(daño, 3 * UserList(UserIndex).Stats.ELV)
    
    Call InfoHechizo(UserIndex)
    
    Call AddtoVar(UserList(TempChr).Stats.MinHP, daño, _
         UserList(TempChr).Stats.MaxHP)
    If UserIndex <> TempChr Then
    daño = Fix(daño)
        Call SendData(ToIndex, UserIndex, 0, "||Le has restaurado " & daño & " puntos de vida a " & UserList(TempChr).Name & FONTTYPE_FIGHT)
        Call SendData(ToIndex, TempChr, 0, "||" & UserList(UserIndex).Name & " te ha restaurado " & daño & " puntos de vida." & FONTTYPE_FIGHT)
    Else
    daño = Fix(daño)
        Call SendData(ToIndex, UserIndex, 0, "||Te has restaurado " & daño & " puntos de vida." & FONTTYPE_FIGHT)
    End If
    
    b = True
    If UserList(UserIndex).flags.Party = 1 Then ActualizarVidas (UserIndex)

ElseIf Hechizos(H).SubeHP = 2 Then
    
    If UserIndex = TempChr Then
        Call SendData(ToIndex, UserIndex, 0, "||No puedes atacarte a ti mismo." & FONTTYPE_FIGHT)
        Exit Sub
    End If
    
    daño = RandomNumber(Hechizos(H).MinHP, Hechizos(H).MaxHP)
    
    Dim bono As Integer
    If UserList(UserIndex).flags.Transformado = 1 Then
        If UserList(UserIndex).flags.HechizoMetamorfosis <> 0 Then
            bono = Porcentaje(daño, Hechizos(UserList(UserIndex).flags.HechizoMetamorfosis).Inteligencia) + bono
        End If
    End If
    
    
    daño = daño + Porcentaje(daño, 3 * UserList(UserIndex).Stats.ELV)
    
    If Not PuedeAtacar(UserIndex, TempChr) Then Exit Sub
    
    If UserIndex <> TempChr Then
        Call UsuarioAtacadoPorUsuario(UserIndex, TempChr)
    End If
    
    '<<<<<<<<<<<<<Resistencia a la magia>>>>>>>>>>>>>>>>>>
    
    Quitar = daño * (ResistenciaMagica(TempChr) / 100)
    
    daño = daño - Quitar
    
    Call SendData(ToIndex, TempChr, 0, "||La suerte te ha prevenido " & Quitar & " puntos de daño." & FONTTYPE_FIGHT)

    '<<<<<<<<<<<<<Resistencia a la magia>>>>>>>>>>>>>>>>>>

    
    Call InfoHechizo(UserIndex)
    UserList(TempChr).Stats.MinHP = UserList(TempChr).Stats.MinHP - daño
    daño = Fix(daño)
    Call SendData(ToPCArea, UserIndex, UserList(TempChr).Pos.Map, "||" & vbRed & "°" & daño & "°" & UserList(TempChr).Char.CharIndex)
    
    'Llamada al crítico o al éxito total ;)
    If CriticoMNPC(UserIndex) Then
        If UserList(TempChr).Stats.MinHP > daño Then
            UserList(TempChr).Stats.MinHP = UserList(TempChr).Stats.MinHP - daño
            daño = daño * 2
            daño = Fix(daño)
            Call SendData(ToPCArea, UserIndex, UserList(TempChr).Pos.Map, "||" & vbYellow & "°" & "Crítico: " & daño & "°" & UserList(TempChr).Char.CharIndex)
        End If
    End If
    
    If GolpeFinalMUser(UserIndex, TempChr) Then
        If UserList(TempChr).Stats.MinHP > 1 Then
            UserList(TempChr).Stats.MinHP = 1
            Call SendData(ToPCArea, UserIndex, UserList(TempChr).Pos.Map, "||" & vbRed & "°" & "Golpe Final" & "°" & UserList(TempChr).Char.CharIndex)
        End If
    End If
    daño = Fix(daño)
    Call SendData(ToIndex, UserIndex, 0, "||Le has quitado " & daño & " puntos de vida a " & UserList(TempChr).Name & FONTTYPE_FIGHT)
    Call SendData(ToIndex, TempChr, 0, "||" & UserList(UserIndex).Name & " te ha quitado " & daño & " puntos de vida." & FONTTYPE_FIGHT)
    
    'Muere
    If UserList(TempChr).Stats.MinHP < 1 Then
        '<<<<<<<<<< Modulo para ganar experiencia por matar otro user >>>>>>>>>
    '
    '    If Not EsNewbie(UserIndex) And Not EsNewbie(tempChr) Then
    '    If UserList(UserIndex).Stats.ELV < (UserList(tempChr).Stats.ELV + 5) Then
    '        'Comprobamos si tiene menos del 10% de exp q necesita pa subir
    '        If UserList(tempChr).Stats.Exp > UserList(tempChr).Stats.ELU * 0.1 Then
    '            PierdeExp = UserList(tempChr).Stats.ELU * 0.01
    '            PierdeExp = Round(PierdeExp, 0)
    '            If PierdeExp = 0 Then PierdeExp = 1
    '            Call AddtoVar(UserList(UserIndex).Stats.Exp, PierdeExp, MAXEXP)
    '            Call CheckUserLevel(UserIndex)
    '            Call SendData(ToIndex, UserIndex, 0, "||Has ganado " & PierdeExp & " puntos de experiencia" & FONTTYPE_FIGHT)
    '        Else
    '            PierdeExp = UserList(tempChr).Stats.Exp
    '            Call AddtoVar(UserList(UserIndex).Stats.Exp, PierdeExp, MAXEXP)
    '            Call CheckUserLevel(UserIndex)
    '            Call SendData(ToIndex, UserIndex, 0, "||Has ganado " & PierdeExp & " puntos de experiencia" & FONTTYPE_FIGHT)
    '        End If
    '        'Restamos la exp del derrotado
    '        If UserList(tempChr).Stats.Exp <= PierdeExp Then
    '                UserList(tempChr).Stats.Exp = 0
    '                Call SendData(ToIndex, tempChr, 0, "||Has perdido todos tus puntos de experiencia" & FONTTYPE_FIGHT)
    '            Else
    '                UserList(tempChr).Stats.Exp = UserList(tempChr).Stats.Exp - PierdeExp
    '                Call SendData(ToIndex, tempChr, 0, "||Has perdido " & PierdeExp & " puntos de experiencia" & FONTTYPE_FIGHT)
    '        End If
    '    End If
    '    End If
    '
    '<<<<<<<<<< Fin del modulo para ganar experiencia por matar otro user >>>>>>>>>
        Call ContarMuerte(TempChr, UserIndex)
        UserList(TempChr).Stats.MinHP = 0
        Call ActStats(TempChr, UserIndex)
        Call SendData(ToPCArea, UserIndex, UserList(TempChr).Pos.Map, "||" & vbYellow & "°" & " " & "°" & UserList(TempChr).Char.CharIndex)
        Call UserDie(TempChr)
    End If
    
    b = True
    If UserList(UserIndex).flags.Party = 1 Then ActualizarVidas (UserIndex)

End If

'Mana
If Hechizos(H).SubeMana = 1 Then
    
    Call InfoHechizo(UserIndex)
    Call AddtoVar(UserList(TempChr).Stats.MinMAN, daño, UserList(TempChr).Stats.MaxMAN)
    
    If UserIndex <> TempChr Then
    daño = Fix(daño)
        Call SendData(ToIndex, UserIndex, 0, "||Le has restaurado " & daño & " puntos de mana a " & UserList(TempChr).Name & FONTTYPE_FIGHT)
        Call SendData(ToIndex, TempChr, 0, "||" & UserList(UserIndex).Name & " te ha restaurado " & daño & " puntos de mana." & FONTTYPE_FIGHT)
    Else
    daño = Fix(daño)
        Call SendData(ToIndex, UserIndex, 0, "||Te has restaurado " & daño & " puntos de mana." & FONTTYPE_FIGHT)
    End If
    
    b = True
    
ElseIf Hechizos(H).SubeMana = 2 Then
    If Not PuedeAtacar(UserIndex, TempChr) Then Exit Sub
    
    If UserIndex <> TempChr Then
        Call UsuarioAtacadoPorUsuario(UserIndex, TempChr)
    End If
    
    Call InfoHechizo(UserIndex)
    
    If UserIndex <> TempChr Then
    daño = Fix(daño)
        Call SendData(ToIndex, UserIndex, 0, "||Le has quitado " & daño & " puntos de mana a " & UserList(TempChr).Name & FONTTYPE_FIGHT)
        Call SendData(ToIndex, TempChr, 0, "||" & UserList(UserIndex).Name & " te ha quitado " & daño & " puntos de mana." & FONTTYPE_FIGHT)
    Else
    daño = Fix(daño)
        Call SendData(ToIndex, UserIndex, 0, "||Te has quitado " & daño & " puntos de mana." & FONTTYPE_FIGHT)
    End If
    
    UserList(TempChr).Stats.MinMAN = UserList(TempChr).Stats.MinMAN - daño
    If UserList(TempChr).Stats.MinMAN < 1 Then UserList(TempChr).Stats.MinMAN = 0
    b = True
    
End If

'Stamina
If Hechizos(H).SubeSta = 1 Then
    Call InfoHechizo(UserIndex)
    
    If UserIndex <> TempChr Then
    
    daño = RandomNumber(Hechizos(H).MinSta, Hechizos(H).MaxSta)
    
    daño = Fix(daño)
    
    Call AddtoVar(UserList(TempChr).Stats.MinSta, daño, _
         UserList(TempChr).Stats.MaxSta)
    
         Call SendData(ToIndex, UserIndex, 0, "||Le has restaurado " & daño & " puntos de vitalidad a " & UserList(TempChr).Name & FONTTYPE_FIGHT)
         Call SendData(ToIndex, TempChr, 0, "||" & UserList(UserIndex).Name & " te ha restaurado " & daño & " puntos de vitalidad." & FONTTYPE_FIGHT)
    Else
    daño = Fix(daño)
        Call SendData(ToIndex, UserIndex, 0, "||Te has restaurado " & daño & " puntos de vitalidad." & FONTTYPE_FIGHT)
    End If
    
    Call SendUserStatsBox(TempChr)
    
    b = True
ElseIf Hechizos(H).SubeSta = 2 Then
    If Not PuedeAtacar(UserIndex, TempChr) Then Exit Sub
    
    If UserIndex <> TempChr Then
        Call UsuarioAtacadoPorUsuario(UserIndex, TempChr)
    End If
    
    Call InfoHechizo(UserIndex)
    
    If UserIndex <> TempChr Then
    daño = Fix(daño)
        Call SendData(ToIndex, UserIndex, 0, "||Le has quitado " & daño & " puntos de vitalidad a " & UserList(TempChr).Name & FONTTYPE_FIGHT)
        Call SendData(ToIndex, TempChr, 0, "||" & UserList(UserIndex).Name & " te ha quitado " & daño & " puntos de vitalidad." & FONTTYPE_FIGHT)
    Else
    daño = Fix(daño)
        Call SendData(ToIndex, UserIndex, 0, "||Te has quitado " & daño & " puntos de vitalidad." & FONTTYPE_FIGHT)
    End If
    
    UserList(TempChr).Stats.MinSta = UserList(TempChr).Stats.MinSta - daño
    
    If UserList(TempChr).Stats.MinSta < 1 Then UserList(TempChr).Stats.MinSta = 0
    b = True
End If

End If

Next TempChr


End Sub

Sub UpdateUserHechizos(ByVal UpdateAll As Boolean, ByVal UserIndex As Integer, ByVal Slot As Byte)

'Call LogTarea("Sub UpdateUserHechizos")

Dim LoopC As Byte

'Actualiza un solo slot
If Not UpdateAll Then

    'Actualiza el inventario
    If UserList(UserIndex).Stats.UserHechizos(Slot) > 0 Then
        Call ChangeUserHechizo(UserIndex, Slot, UserList(UserIndex).Stats.UserHechizos(Slot))
    Else
        Call ChangeUserHechizo(UserIndex, Slot, 0)
    End If

Else

'Actualiza todos los slots
For LoopC = 1 To MAXUSERHECHIZOS

        'Actualiza el inventario
        If UserList(UserIndex).Stats.UserHechizos(LoopC) > 0 Then
            Call ChangeUserHechizo(UserIndex, LoopC, UserList(UserIndex).Stats.UserHechizos(LoopC))
        Else
            Call ChangeUserHechizo(UserIndex, LoopC, 0)
        End If

Next LoopC

End If

End Sub

Public Function PorcEXP(ByVal NpcIndex As Integer, ByVal DAÑOE As Long) As Long
On Error GoTo errna:
'Evitar division por 0
If DAÑOE = 0 Then Exit Function
If Npclist(NpcIndex).GiveEXP = 0 Then Exit Function
If Npclist(NpcIndex).Stats.MinHP > 0 Then PorcEXP = Npclist(NpcIndex).GiveEXP / (Npclist(NpcIndex).Stats.MaxHP / IIf(DAÑOE > Npclist(NpcIndex).Stats.MaxHP, Npclist(NpcIndex).Stats.MaxHP, DAÑOE))
If Npclist(NpcIndex).Stats.MinHP <= 0 Then PorcEXP = Npclist(NpcIndex).GiveEXP / (Npclist(NpcIndex).Stats.MaxHP / (Npclist(NpcIndex).Stats.MinHP + DAÑOE))
Exit Function
errna:
Call LogError("Error en PorcExp" & " - " & Err.Description & " - " & NpcIndex & " - " & DAÑOE)
End Function

Sub ChangeUserHechizo(ByVal UserIndex As Integer, ByVal Slot As Byte, ByVal Hechizo As Integer)

'Call LogTarea("ChangeUserHechizo")

UserList(UserIndex).Stats.UserHechizos(Slot) = Hechizo


If Hechizo > 0 And Hechizo < NumeroHechizos + 1 Then

    Call SendData(ToIndex, UserIndex, 0, "SHS" & Slot & "," & Hechizo & "," & Hechizos(Hechizo).Nombre)

Else

    Call SendData(ToIndex, UserIndex, 0, "SHS" & Slot & "," & "0" & "," & "(None)")

End If


End Sub
