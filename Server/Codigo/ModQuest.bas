Attribute VB_Name = "ModQuest"
Public Pista As String
Public NumeroQuests As Long

Public Sub HacerQuest(ByVal UserIndex As Integer)
On Error GoTo errorhandler

Dim NpcPos As WorldPos
Dim NpcPos2 As WorldPos
Dim NpcPos3 As WorldPos
Dim NpcPos4 As WorldPos
Dim NpcPos5 As WorldPos
Dim NpcPos6 As WorldPos
Dim NpcPos7 As WorldPos
Dim NpcPos8 As WorldPos
Dim NpcPos9 As WorldPos
Dim NpcPos10 As WorldPos
Dim CoorD As WorldPos
Dim RNumber As Integer

If EsNewbie(UserIndex) Then
Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "¡Los newbies no pueden realizar estas quests!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
Exit Sub
End If

If UserList(UserIndex).Quest.EnQuest = 1 Then
Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "¡Debes terminar primero la quest que estás realizando para empezar otra!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
Exit Sub
End If

If UserList(UserIndex).Quest.Quest = NumeroQuests Then
Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "¡Ya has realizado todas las quest!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
Exit Sub
End If

UserList(UserIndex).Quest.Quest = UserList(UserIndex).Quest.Quest + 1
UserList(UserIndex).Quest.EnQuest = 1

Select Case Quests(UserList(UserIndex).Quest.Quest).Objetivo
    Case 1
        Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Debes matar " & Quests(UserList(UserIndex).Quest.Quest).NPCs & " npcs para recibir tu recompensa!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
    Case 2
        If UserList(UserIndex).Faccion.ArmadaReal = 0 And UserList(UserIndex).Faccion.FuerzasCaos = 0 Then
            Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Debes matar " & Quests(UserList(UserIndex).Quest.Quest).UsUaRiOs & " usuarios para recibir tu recompensa!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
        ElseIf UserList(UserIndex).Faccion.ArmadaReal = 1 Then
            Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Debes matar " & Quests(UserList(UserIndex).Quest.Quest).Criminales & " criminales para recibir tu recompensa!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
        ElseIf UserList(UserIndex).Faccion.FuerzasCaos = 1 Then
            Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Debes matar " & Quests(UserList(UserIndex).Quest.Quest).Ciudadanos & " ciudadanos para recibir tu recompensa!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
        End If
    Case 3
            
        NpcPos.Map = val(ReadField(1, GetVar(DatPath & "Quest.dat", "Quest" & UserList(UserIndex).Quest.Quest, "Coordenadas1"), 45))
        NpcPos.x = val(ReadField(2, GetVar(DatPath & "Quest.dat", "Quest" & UserList(UserIndex).Quest.Quest, "Coordenadas1"), 45))
        NpcPos.y = val(ReadField(3, GetVar(DatPath & "Quest.dat", "Quest" & UserList(UserIndex).Quest.Quest, "Coordenadas1"), 45))

        NpcPos2.Map = val(ReadField(1, GetVar(DatPath & "Quest.dat", "Quest" & UserList(UserIndex).Quest.Quest, "Coordenadas2"), 45))
        NpcPos2.x = val(ReadField(2, GetVar(DatPath & "Quest.dat", "Quest" & UserList(UserIndex).Quest.Quest, "Coordenadas2"), 45))
        NpcPos2.y = val(ReadField(3, GetVar(DatPath & "Quest.dat", "Quest" & UserList(UserIndex).Quest.Quest, "Coordenadas2"), 45))

        NpcPos3.Map = val(ReadField(1, GetVar(DatPath & "Quest.dat", "Quest" & UserList(UserIndex).Quest.Quest, "Coordenadas3"), 45))
        NpcPos3.x = val(ReadField(2, GetVar(DatPath & "Quest.dat", "Quest" & UserList(UserIndex).Quest.Quest, "Coordenadas3"), 45))
        NpcPos3.y = val(ReadField(3, GetVar(DatPath & "Quest.dat", "Quest" & UserList(UserIndex).Quest.Quest, "Coordenadas3"), 45))

        NpcPos4.Map = val(ReadField(1, GetVar(DatPath & "Quest.dat", "Quest" & UserList(UserIndex).Quest.Quest, "Coordenadas4"), 45))
        NpcPos4.x = val(ReadField(2, GetVar(DatPath & "Quest.dat", "Quest" & UserList(UserIndex).Quest.Quest, "Coordenadas4"), 45))
        NpcPos4.y = val(ReadField(3, GetVar(DatPath & "Quest.dat", "Quest" & UserList(UserIndex).Quest.Quest, "Coordenadas4"), 45))

        NpcPos5.Map = val(ReadField(1, GetVar(DatPath & "Quest.dat", "Quest" & UserList(UserIndex).Quest.Quest, "Coordenadas5"), 45))
        NpcPos5.x = val(ReadField(2, GetVar(DatPath & "Quest.dat", "Quest" & UserList(UserIndex).Quest.Quest, "Coordenadas5"), 45))
        NpcPos5.y = val(ReadField(3, GetVar(DatPath & "Quest.dat", "Quest" & UserList(UserIndex).Quest.Quest, "Coordenadas5"), 45))
        
        NpcPos6.Map = val(ReadField(1, GetVar(DatPath & "Quest.dat", "Quest" & UserList(UserIndex).Quest.Quest, "Coordenadas6"), 45))
        NpcPos6.x = val(ReadField(2, GetVar(DatPath & "Quest.dat", "Quest" & UserList(UserIndex).Quest.Quest, "Coordenadas6"), 45))
        NpcPos6.y = val(ReadField(3, GetVar(DatPath & "Quest.dat", "Quest" & UserList(UserIndex).Quest.Quest, "Coordenadas6"), 45))

        NpcPos7.Map = val(ReadField(1, GetVar(DatPath & "Quest.dat", "Quest" & UserList(UserIndex).Quest.Quest, "Coordenadas7"), 45))
        NpcPos7.x = val(ReadField(2, GetVar(DatPath & "Quest.dat", "Quest" & UserList(UserIndex).Quest.Quest, "Coordenadas7"), 45))
        NpcPos7.y = val(ReadField(3, GetVar(DatPath & "Quest.dat", "Quest" & UserList(UserIndex).Quest.Quest, "Coordenadas7"), 45))

        NpcPos8.Map = val(ReadField(1, GetVar(DatPath & "Quest.dat", "Quest" & UserList(UserIndex).Quest.Quest, "Coordenadas8"), 45))
        NpcPos8.x = val(ReadField(2, GetVar(DatPath & "Quest.dat", "Quest" & UserList(UserIndex).Quest.Quest, "Coordenadas8"), 45))
        NpcPos8.y = val(ReadField(3, GetVar(DatPath & "Quest.dat", "Quest" & UserList(UserIndex).Quest.Quest, "Coordenadas8"), 45))

        NpcPos9.Map = val(ReadField(1, GetVar(DatPath & "Quest.dat", "Quest" & UserList(UserIndex).Quest.Quest, "Coordenadas9"), 45))
        NpcPos9.x = val(ReadField(2, GetVar(DatPath & "Quest.dat", "Quest" & UserList(UserIndex).Quest.Quest, "Coordenadas9"), 45))
        NpcPos9.y = val(ReadField(3, GetVar(DatPath & "Quest.dat", "Quest" & UserList(UserIndex).Quest.Quest, "Coordenadas9"), 45))

        NpcPos10.Map = val(ReadField(1, GetVar(DatPath & "Quest.dat", "Quest" & UserList(UserIndex).Quest.Quest, "Coordenadas10"), 45))
        NpcPos10.x = val(ReadField(2, GetVar(DatPath & "Quest.dat", "Quest" & UserList(UserIndex).Quest.Quest, "Coordenadas10"), 45))
        NpcPos10.y = val(ReadField(3, GetVar(DatPath & "Quest.dat", "Quest" & UserList(UserIndex).Quest.Quest, "Coordenadas10"), 45))

        RNumber = RandomNumber(1, 10)

        If RNumber = 1 Then
            CoorD = NpcPos
        ElseIf RNumber = 2 Then
            CoorD = NpcPos2
        ElseIf RNumber = 3 Then
            CoorD = NpcPos3
        ElseIf RNumber = 4 Then
            CoorD = NpcPos4
        ElseIf RNumber = 5 Then
            CoorD = NpcPos5
        ElseIf RNumber = 6 Then
            CoorD = NpcPos6
        ElseIf RNumber = 7 Then
            CoorD = NpcPos7
        ElseIf RNumber = 8 Then
            CoorD = NpcPos8
        ElseIf RNumber = 9 Then
            CoorD = NpcPos9
        ElseIf RNumber = 10 Then
            CoorD = NpcPos10
        End If

        Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "¡Debes encontrar a mi viejo amigo Eldorën y poner /AMIGO sobre él para ganar! Si otro que está haciendo esta quest lo encuentra primero perderás, en tal caso debes pulsarme y escribir /MERINDO, dijo que tenía que ir a comprar algo pero no recuerdo a que remoto sitio se le habrá ocurrido ir...." & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
        Call SpawnNpc(Quests(UserList(UserIndex).Quest.Quest).AmigoNpc, CoorD, True, False)

    Case 4
        NpcPos.Map = val(ReadField(1, GetVar(DatPath & "Quest.dat", "Quest" & UserList(UserIndex).Quest.Quest, "Coordenadas1"), 45))
        NpcPos.x = val(ReadField(2, GetVar(DatPath & "Quest.dat", "Quest" & UserList(UserIndex).Quest.Quest, "Coordenadas1"), 45))
        NpcPos.y = val(ReadField(3, GetVar(DatPath & "Quest.dat", "Quest" & UserList(UserIndex).Quest.Quest, "Coordenadas1"), 45))

        NpcPos2.Map = val(ReadField(1, GetVar(DatPath & "Quest.dat", "Quest" & UserList(UserIndex).Quest.Quest, "Coordenadas2"), 45))
        NpcPos2.x = val(ReadField(2, GetVar(DatPath & "Quest.dat", "Quest" & UserList(UserIndex).Quest.Quest, "Coordenadas2"), 45))
        NpcPos2.y = val(ReadField(3, GetVar(DatPath & "Quest.dat", "Quest" & UserList(UserIndex).Quest.Quest, "Coordenadas2"), 45))

        NpcPos3.Map = val(ReadField(1, GetVar(DatPath & "Quest.dat", "Quest" & UserList(UserIndex).Quest.Quest, "Coordenadas3"), 45))
        NpcPos3.x = val(ReadField(2, GetVar(DatPath & "Quest.dat", "Quest" & UserList(UserIndex).Quest.Quest, "Coordenadas3"), 45))
        NpcPos3.y = val(ReadField(3, GetVar(DatPath & "Quest.dat", "Quest" & UserList(UserIndex).Quest.Quest, "Coordenadas3"), 45))

        NpcPos4.Map = val(ReadField(1, GetVar(DatPath & "Quest.dat", "Quest" & UserList(UserIndex).Quest.Quest, "Coordenadas4"), 45))
        NpcPos4.x = val(ReadField(2, GetVar(DatPath & "Quest.dat", "Quest" & UserList(UserIndex).Quest.Quest, "Coordenadas4"), 45))
        NpcPos4.y = val(ReadField(3, GetVar(DatPath & "Quest.dat", "Quest" & UserList(UserIndex).Quest.Quest, "Coordenadas4"), 45))

        NpcPos5.Map = val(ReadField(1, GetVar(DatPath & "Quest.dat", "Quest" & UserList(UserIndex).Quest.Quest, "Coordenadas5"), 45))
        NpcPos5.x = val(ReadField(2, GetVar(DatPath & "Quest.dat", "Quest" & UserList(UserIndex).Quest.Quest, "Coordenadas5"), 45))
        NpcPos5.y = val(ReadField(3, GetVar(DatPath & "Quest.dat", "Quest" & UserList(UserIndex).Quest.Quest, "Coordenadas5"), 45))

        RNumber = RandomNumber(1, 5)

        If RNumber = 1 Then
            CoorD = NpcPos
            Pista = Quests(UserList(UserIndex).Quest.Quest).Coordenadas1
        ElseIf RNumber = 2 Then
            CoorD = NpcPos2
            Pista = Quests(UserList(UserIndex).Quest.Quest).Coordenadas2
        ElseIf RNumber = 3 Then
            CoorD = NpcPos3
            Pista = Quests(UserList(UserIndex).Quest.Quest).Coordenadas3
        ElseIf RNumber = 4 Then
            CoorD = NpcPos4
            Pista = Quests(UserList(UserIndex).Quest.Quest).Coordenadas4
        ElseIf RNumber = 5 Then
            CoorD = NpcPos5
            Pista = Quests(UserList(UserIndex).Quest.Quest).Coordenadas5
        End If

        Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "¡Debes matar a la criatura que se encuentra en las coordenadas " & Pista & " para ganar! Si otro que está haciendo esta quest la encuentra primero perderás, en tal caso debes pulsarme y escribir /MERINDO" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))

        Call SpawnNpc(Quests(UserList(UserIndex).Quest.Quest).CriaturaIndex, NpcPos, True, False)
    Case 5
        Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Debes traerme " & Quests(UserList(UserIndex).Quest.Quest).TCantidad & " unidades del objeto: " & ObjData(Quests(UserList(UserIndex).Quest.Quest).TObj).Name & " y recibirás tu recompensa." & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
    End Select

errorhandler:
Call LogError(UserList(UserIndex).Name & "= Error en HacerQuest")

End Sub

Public Sub RecibirRecompensaQuest(ByVal UserIndex As Integer)
On Error GoTo errorhandler

Dim RObj As Obj

If EsNewbie(UserIndex) Then
Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "¡Los newbies no pueden realizar estas quests!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
Exit Sub
End If

If UserList(UserIndex).Quest.Quest <= 0 Then
Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "¡No has empezado ninguna Quest!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
Exit Sub
End If

If UserList(UserIndex).Quest.EnQuest = 1 Then
If UserList(UserIndex).Quest.Recompensa = UserList(UserIndex).Quest.Quest Then
Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "¡Ya has recibido tu recompensa por esta Quest!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
Exit Sub
End If

Select Case Quests(UserList(UserIndex).Quest.Quest).Objetivo
Case 1
    If UserList(UserIndex).Stats.NPCsMuertos >= Quests(UserList(UserIndex).Quest.Quest).NPCs Then

    If Quests(UserList(UserIndex).Quest.Quest).DaExp = 1 Then
        Call AddtoVar(UserList(UserIndex).Stats.Exp, Quests(UserList(UserIndex).Quest.Quest).Exp, MaxExp)
        Call CheckUserLevel(UserIndex)
        Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Como recompensa has recibido " & Quests(UserList(UserIndex).Quest.Quest).Exp & " puntos de experiencia!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
        UserList(UserIndex).Quest.RealizoQuest = 0
        UserList(UserIndex).Quest.Recompensa = UserList(UserIndex).Quest.Quest
        UserList(UserIndex).Quest.EnQuest = 0
    End If

    If Quests(UserList(UserIndex).Quest.Quest).DaOro = 1 Then
        Call AddtoVar(UserList(UserIndex).Stats.GLD, Quests(UserList(UserIndex).Quest.Quest).Oro, MAXORO)
        Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Como recompensa has recibido " & Quests(UserList(UserIndex).Quest.Quest).Oro & " monedas de oro!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
        UserList(UserIndex).Quest.RealizoQuest = 0
        UserList(UserIndex).Quest.Recompensa = UserList(UserIndex).Quest.Quest
        UserList(UserIndex).Quest.EnQuest = 0
    End If

    If Quests(UserList(UserIndex).Quest.Quest).DaObj = 1 Then

        RObj.Amount = 1
        RObj.ObjIndex = Quests(UserList(UserIndex).Quest.Quest).Obj

        If Not MeterItemEnInventario(UserIndex, RObj) Then
            Call TirarItemAlPiso(UserList(UserIndex).Pos, RObj)
        End If

        Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Como recompensa has recibido un objeto!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
        UserList(UserIndex).Quest.RealizoQuest = 0
        UserList(UserIndex).Quest.Recompensa = UserList(UserIndex).Quest.Quest
        UserList(UserIndex).Quest.EnQuest = 0
    End If

    Else
        Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Todavía no has realizado el objetivo!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
    End If
    
Case 2
    If UserList(UserIndex).Faccion.ArmadaReal = 0 And UserList(UserIndex).Faccion.FuerzasCaos = 0 Then
        If UserList(UserIndex).Faccion.CiudadanosMatados + UserList(UserIndex).Faccion.CriminalesMatados >= Quests(UserList(UserIndex).Quest.Quest).UsUaRiOs Then

            If Quests(UserList(UserIndex).Quest.Quest).DaExp = 1 Then
                Call AddtoVar(UserList(UserIndex).Stats.Exp, Quests(UserList(UserIndex).Quest.Quest).Exp, MaxExp)
                Call CheckUserLevel(UserIndex)
                Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Como recompensa has recibido " & Quests(UserList(UserIndex).Quest.Quest).Exp & " puntos de experiencia!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
                UserList(UserIndex).Quest.RealizoQuest = 0
                UserList(UserIndex).Quest.Recompensa = UserList(UserIndex).Quest.Quest
                UserList(UserIndex).Quest.EnQuest = 0
            End If

            If Quests(UserList(UserIndex).Quest.Quest).DaOro = 1 Then
                Call AddtoVar(UserList(UserIndex).Stats.GLD, Quests(UserList(UserIndex).Quest.Quest).Oro, MAXORO)
                Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Como recompensa has recibido " & Quests(UserList(UserIndex).Quest.Quest).Oro & " monedas de oro!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
                UserList(UserIndex).Quest.RealizoQuest = 0
                UserList(UserIndex).Quest.Recompensa = UserList(UserIndex).Quest.Quest
                UserList(UserIndex).Quest.EnQuest = 0
            End If
            
            If Quests(UserList(UserIndex).Quest.Quest).DaObj = 1 Then

                RObj.Amount = 1
                RObj.ObjIndex = Quests(UserList(UserIndex).Quest.Quest).Obj

                If Not MeterItemEnInventario(UserIndex, RObj) Then
                    Call TirarItemAlPiso(UserList(UserIndex).Pos, RObj)
                End If

                Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Como recompensa has recibido un objeto!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
                UserList(UserIndex).Quest.RealizoQuest = 0
                UserList(UserIndex).Quest.Recompensa = UserList(UserIndex).Quest.Quest
                UserList(UserIndex).Quest.EnQuest = 0
                Call QuitarNPC(UserList(UserIndex).flags.NpcAmigo)
            End If
        Else
            Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Todavía no has realizado el objetivo!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
        End If

    ElseIf UserList(UserIndex).Faccion.FuerzasCaos = 1 Then
        If UserList(UserIndex).Faccion.CiudadanosMatados >= Quests(UserList(UserIndex).Quest.Quest).Ciudadanos Then

            If Quests(UserList(UserIndex).Quest.Quest).DaExp = 1 Then
                Call AddtoVar(UserList(UserIndex).Stats.Exp, Quests(UserList(UserIndex).Quest.Quest).Exp, MaxExp)
                Call CheckUserLevel(UserIndex)
                Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Como recompensa has recibido " & Quests(UserList(UserIndex).Quest.Quest).Exp & " puntos de experiencia!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
                UserList(UserIndex).Quest.RealizoQuest = 0
                UserList(UserIndex).Quest.Recompensa = UserList(UserIndex).Quest.Quest
                UserList(UserIndex).Quest.EnQuest = 0
            End If

            If Quests(UserList(UserIndex).Quest.Quest).DaOro = 1 Then
                Call AddtoVar(UserList(UserIndex).Stats.GLD, Quests(UserList(UserIndex).Quest.Quest).Oro, MAXORO)
                Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Como recompensa has recibido " & Quests(UserList(UserIndex).Quest.Quest).Oro & " monedas de oro!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
                UserList(UserIndex).Quest.RealizoQuest = 0
                UserList(UserIndex).Quest.Recompensa = UserList(UserIndex).Quest.Quest
                UserList(UserIndex).Quest.EnQuest = 0
            End If

            If Quests(UserList(UserIndex).Quest.Quest).DaObj = 1 Then

                RObj.Amount = 1
                RObj.ObjIndex = Quests(UserList(UserIndex).Quest.Quest).Obj

                If Not MeterItemEnInventario(UserIndex, RObj) Then
                    Call TirarItemAlPiso(UserList(UserIndex).Pos, RObj)
                End If

                Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Como recompensa has recibido un objeto!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
                UserList(UserIndex).Quest.RealizoQuest = 0
                UserList(UserIndex).Quest.Recompensa = UserList(UserIndex).Quest.Quest
                UserList(UserIndex).Quest.EnQuest = 0
            End If

        Else
            Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Todavía no has realizado el objetivo!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
        End If
        
    ElseIf UserList(UserIndex).Faccion.ArmadaReal = 1 Then
        If UserList(UserIndex).Faccion.CriminalesMatados >= Quests(UserList(UserIndex).Quest.Quest).Criminales Then

            If Quests(UserList(UserIndex).Quest.Quest).DaExp = 1 Then
                Call AddtoVar(UserList(UserIndex).Stats.Exp, Quests(UserList(UserIndex).Quest.Quest).Exp, MaxExp)
                Call CheckUserLevel(UserIndex)
                Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Como recompensa has recibido " & Quests(UserList(UserIndex).Quest.Quest).Exp & " puntos de experiencia!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
                UserList(UserIndex).Quest.RealizoQuest = 0
                UserList(UserIndex).Quest.Recompensa = UserList(UserIndex).Quest.Quest
                UserList(UserIndex).Quest.EnQuest = 0
            End If

            If Quests(UserList(UserIndex).Quest.Quest).DaOro = 1 Then
                Call AddtoVar(UserList(UserIndex).Stats.GLD, Quests(UserList(UserIndex).Quest.Quest).Oro, MAXORO)
                Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Como recompensa has recibido " & Quests(UserList(UserIndex).Quest.Quest).Oro & " monedas de oro!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
                UserList(UserIndex).Quest.RealizoQuest = 0
                UserList(UserIndex).Quest.Recompensa = UserList(UserIndex).Quest.Quest
                UserList(UserIndex).Quest.EnQuest = 0
            End If

            If Quests(UserList(UserIndex).Quest.Quest).DaObj = 1 Then

                RObj.Amount = 1
                RObj.ObjIndex = Quests(UserList(UserIndex).Quest.Quest).Obj

                If Not MeterItemEnInventario(UserIndex, RObj) Then
                    Call TirarItemAlPiso(UserList(UserIndex).Pos, RObj)
                End If

                Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Como recompensa has recibido un objeto!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
                UserList(UserIndex).Quest.RealizoQuest = 0
                UserList(UserIndex).Quest.Recompensa = UserList(UserIndex).Quest.Quest
                UserList(UserIndex).Quest.EnQuest = 0
            End If

        Else
            Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Todavía no has realizado el objetivo!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
        End If
        
    End If

Case 3
    If UserList(UserIndex).Quest.RealizoQuest = 1 Then
        If Quests(UserList(UserIndex).Quest.Quest).DaExp = 1 Then
            Call AddtoVar(UserList(UserIndex).Stats.Exp, Quests(UserList(UserIndex).Quest.Quest).Exp, MaxExp)
            Call CheckUserLevel(UserIndex)
            Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Como recompensa has recibido " & Quests(UserList(UserIndex).Quest.Quest).Exp & " puntos de experiencia!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
            UserList(UserIndex).Quest.RealizoQuest = 0
            UserList(UserIndex).Quest.Recompensa = UserList(UserIndex).Quest.Quest
            UserList(UserIndex).Quest.EnQuest = 0
            Call QuitarNPC(UserList(UserIndex).flags.NpcAmigo)
        End If

    If Quests(UserList(UserIndex).Quest.Quest).DaOro = 1 Then
        Call AddtoVar(UserList(UserIndex).Stats.GLD, Quests(UserList(UserIndex).Quest.Quest).Oro, MAXORO)
        Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Como recompensa has recibido " & Quests(UserList(UserIndex).Quest.Quest).Oro & " monedas de oro!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
        UserList(UserIndex).Quest.RealizoQuest = 0
        UserList(UserIndex).Quest.Recompensa = UserList(UserIndex).Quest.Quest
        UserList(UserIndex).Quest.EnQuest = 0
        Call QuitarNPC(UserList(UserIndex).flags.NpcAmigo)
    End If

    If Quests(UserList(UserIndex).Quest.Quest).DaObj = 1 Then

        RObj.Amount = 1
        RObj.ObjIndex = Quests(UserList(UserIndex).Quest.Quest).Obj

        If Not MeterItemEnInventario(UserIndex, RObj) Then
            Call TirarItemAlPiso(UserList(UserIndex).Pos, RObj)
        End If

        Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Como recompensa has recibido un objeto!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
        UserList(UserIndex).Quest.RealizoQuest = 0
        UserList(UserIndex).Quest.Recompensa = UserList(UserIndex).Quest.Quest
        UserList(UserIndex).Quest.EnQuest = 0
        Call QuitarNPC(UserList(UserIndex).flags.NpcAmigo)
    End If
    Else
        Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Todavía no has logrado el objetivo!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
    End If

Case 4
    If UserList(UserIndex).Quest.RealizoQuest = 1 Then
        If Quests(UserList(UserIndex).Quest.Quest).DaExp = 1 Then
            Call AddtoVar(UserList(UserIndex).Stats.Exp, Quests(UserList(UserIndex).Quest.Quest).Exp, MaxExp)
            Call CheckUserLevel(UserIndex)
            Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Como recompensa has recibido " & Quests(UserList(UserIndex).Quest.Quest).Exp & " puntos de experiencia!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
            UserList(UserIndex).Quest.RealizoQuest = 0
            UserList(UserIndex).Quest.Recompensa = UserList(UserIndex).Quest.Quest
            UserList(UserIndex).Quest.EnQuest = 0
        End If

        If Quests(UserList(UserIndex).Quest.Quest).DaOro = 1 Then
            Call AddtoVar(UserList(UserIndex).Stats.GLD, Quests(UserList(UserIndex).Quest.Quest).Oro, MAXORO)
            Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Como recompensa has recibido " & Quests(UserList(UserIndex).Quest.Quest).Oro & " monedas de oro!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
            UserList(UserIndex).Quest.RealizoQuest = 0
            UserList(UserIndex).Quest.Recompensa = UserList(UserIndex).Quest.Quest
            UserList(UserIndex).Quest.EnQuest = 0
        End If

        If Quests(UserList(UserIndex).Quest.Quest).DaObj = 1 Then

            RObj.Amount = 1
            RObj.ObjIndex = Quests(UserList(UserIndex).Quest.Quest).Obj

        If Not MeterItemEnInventario(UserIndex, RObj) Then
            Call TirarItemAlPiso(UserList(UserIndex).Pos, RObj)
        End If

        Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Como recompensa has recibido un objeto!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
        UserList(UserIndex).Quest.RealizoQuest = 0
        UserList(UserIndex).Quest.Recompensa = UserList(UserIndex).Quest.Quest
        UserList(UserIndex).Quest.EnQuest = 0
    End If
    Else
        Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Todavía no has logrado el objetivo!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
    End If
Case 5
    If TieneObjetos(Quests(UserList(UserIndex).Quest.Quest).TObj, Quests(UserList(UserIndex).Quest.Quest).TCantidad, UserIndex) Then
        Call QuitarObjetos(Quests(UserList(UserIndex).Quest.Quest).TObj, Quests(UserList(UserIndex).Quest.Quest).TCantidad, UserIndex)
        If Quests(UserList(UserIndex).Quest.Quest).DaExp = 1 Then
            Call AddtoVar(UserList(UserIndex).Stats.Exp, Quests(UserList(UserIndex).Quest.Quest).Exp, MaxExp)
            Call CheckUserLevel(UserIndex)
            Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Como recompensa has recibido " & Quests(UserList(UserIndex).Quest.Quest).Exp & " puntos de experiencia!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
            UserList(UserIndex).Quest.RealizoQuest = 0
            UserList(UserIndex).Quest.Recompensa = UserList(UserIndex).Quest.Quest
            UserList(UserIndex).Quest.EnQuest = 0
        End If

        If Quests(UserList(UserIndex).Quest.Quest).DaOro = 1 Then
            Call AddtoVar(UserList(UserIndex).Stats.GLD, Quests(UserList(UserIndex).Quest.Quest).Oro, MAXORO)
            Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Como recompensa has recibido " & Quests(UserList(UserIndex).Quest.Quest).Oro & " monedas de oro!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
            UserList(UserIndex).Quest.RealizoQuest = 0
            UserList(UserIndex).Quest.Recompensa = UserList(UserIndex).Quest.Quest
            UserList(UserIndex).Quest.EnQuest = 0
        End If

        If Quests(UserList(UserIndex).Quest.Quest).DaObj = 1 Then

            RObj.Amount = 1
            RObj.ObjIndex = Quests(UserList(UserIndex).Quest.Quest).Obj

        If Not MeterItemEnInventario(UserIndex, RObj) Then
            Call TirarItemAlPiso(UserList(UserIndex).Pos, RObj)
        End If

        Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Como recompensa has recibido un objeto!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
        UserList(UserIndex).Quest.RealizoQuest = 0
        UserList(UserIndex).Quest.Recompensa = UserList(UserIndex).Quest.Quest
        UserList(UserIndex).Quest.EnQuest = 0
        End If
    Else
        Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Todavía no has logrado el objetivo!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
    End If
End Select

Else
    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "No te encuentras en ninguna Quest actualmente!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
End If

Call SendUserStatsBox(UserIndex)

errorhandler:
Call LogError(UserList(UserIndex).Name & "= Error en RecivirRecompensaQuest")

End Sub

Public Sub CheckNpcAmigo(ByVal UserIndex As Integer)

If UserList(UserIndex).Quest.EnQuest = 1 Then
    If Npclist(UserList(UserIndex).flags.TargetNpc).NPCtype = NPCTYPE_AMIGOQUEST Then
        If Quests(UserList(UserIndex).Quest.Quest).Objetivo = 3 Then
            UserList(UserIndex).Quest.RealizoQuest = 1
            UserList(UserIndex).flags.NpcAmigo = UserList(UserIndex).flags.TargetNpc
            Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Enhorabuena, me has encontrado, ahora debes volver con mi compañero a por tu recompensa" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
        Else
            Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "¡Yo correspondo a otra quest!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
        End If
    Else
        Call SendData(ToIndex, UserIndex, 0, "||Este Npc no es de la quest, sigue intentándolo." & FONTTYPE_INFO)
    End If
Else
    Call SendData(ToIndex, UserIndex, 0, "||No has comenzado ninguna quest" & FONTTYPE_INFO)
End If

End Sub

Public Sub SendInfoQuest(ByVal UserIndex As Integer)

If EsNewbie(UserIndex) Then
Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Los newbies no pueden realizar estas quests!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
Exit Sub
End If

Select Case Quests(UserList(UserIndex).Quest.Quest).Objetivo
Case 1
    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Debes matar " & Quests(UserList(UserIndex).Quest.Quest).NPCs & " npcs para recibir tu recompensa!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
Case 2
    If UserList(UserIndex).Faccion.ArmadaReal = 0 And UserList(UserIndex).Faccion.FuerzasCaos = 0 Then
        Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Debes matar " & Quests(UserList(UserIndex).Quest.Quest).UsUaRiOs & " usuarios para recibir tu recompensa!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
    ElseIf UserList(UserIndex).Faccion.ArmadaReal = 1 Then
        Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Debes matar " & Quests(UserList(UserIndex).Quest.Quest).Criminales & " criminales para recibir tu recompensa!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
    ElseIf UserList(UserIndex).Faccion.FuerzasCaos = 1 Then
        Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Debes matar " & Quests(UserList(UserIndex).Quest.Quest).Ciudadanos & " ciudadanos para recibir tu recompensa!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
    End If
Case 3
    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Debes encontrar a mi amigo npc para recibir tu recompensa! Pistas: Se puede encontrar en lugares característicos del juego, pero apresúrate porque si otro que está haciendo este tipo de quest lo encuentra primero puedes perderlo, en tal caso deberás clikearme y poner /MERINDO" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))

Case 4
    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Debes matar al npc que se encuentra en las coordenadas " & Pista & " para recibir tu recompensa! PD: Si no te apresuras y lo mata otro usuario perderás esta quest, en tal caso deberás clikearme y poner /MERINDO" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
'Orus
 Case 5
    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Debes traerme " & Quests(UserList(UserIndex).Quest.Quest).TCantidad & " unidades del objeto: " & ObjData(Quests(UserList(UserIndex).Quest.Quest).TObj).Name & " y recibirás tu recompensa." & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
'/Orus

End Select

End Sub

Public Sub UserSeRinde(ByVal UserIndex As Integer)
On Error GoTo errorhandler


If EsNewbie(UserIndex) Then
    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Los newbies no pueden realizar estas quests!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
    Exit Sub
End If

UserList(UserIndex).Quest.RealizoQuest = 0
UserList(UserIndex).Quest.Recompensa = UserList(UserIndex).Quest.Quest
UserList(UserIndex).Quest.EnQuest = 0

Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Te has rendido por lo tanto no has conseguido la recompensa, pero puedes continuar con la siguiente quest." & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))

errorhandler:
Call LogError(UserList(UserIndex).Name & "= Error en UserSeRinde")

End Sub

Public Sub CheckNpcEnemigo(ByVal UserIndex As Integer, ByVal NpcIndex As Integer)

If UserList(UserIndex).Quest.EnQuest = 1 Then
    If Npclist(NpcIndex).flags.DeQuest = 1 Then
        If Quests(UserList(UserIndex).Quest.Quest).Objetivo = 4 Then
            UserList(UserIndex).Quest.RealizoQuest = 1
            Call SendData(ToIndex, UserIndex, 0, "||Has encontrado y eliminado a la criatura de la quest ahora ve por tu recompensa!" & FONTTYPE_FIGHT)
        End If
    End If
End If

End Sub

