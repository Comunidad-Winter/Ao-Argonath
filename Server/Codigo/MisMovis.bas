Attribute VB_Name = "MisMovis"
Public Sub UsuarioChutando(ByVal UserIndex As Integer, ByVal NpcIndex As Integer)
If Distancia(UserList(UserIndex).Pos, Npclist(NpcIndex).Pos) > 1 Then
   Call SendData(ToIndex, UserIndex, 0, "||Estás muy lejos para chutar el balon." & FONTTYPE_FIGHT)
   Exit Sub
End If
Dim tHeading As Byte

If UserList(UserIndex).Pos.x = Npclist(NpcIndex).Pos.x Then
    If UserList(UserIndex).Pos.y > Npclist(NpcIndex).Pos.y Then
    tHeading = NORTH
    Else
    tHeading = SOUTH
    End If
ElseIf UserList(UserIndex).Pos.y = Npclist(NpcIndex).Pos.y Then
    If UserList(UserIndex).Pos.x < Npclist(NpcIndex).Pos.x Then
    tHeading = EAST
    Else
    tHeading = WEST
    End If
Else
    tHeading = RandomNumber(1, 4)
End If

Dim NewPos As WorldPos
Dim NewPosValid As Boolean
NewPos = Npclist(NpcIndex).Pos
Select Case tHeading
    Case NORTH
    NewPos.y = NewPos.y - 1
    NewPosValid = LegalPos(NewPos.Map, NewPos.x, NewPos.y)
    Case SOUTH
    NewPos.y = NewPos.y + 1
    NewPosValid = LegalPos(NewPos.Map, NewPos.x, NewPos.y)
    Case EAST
    NewPos.x = NewPos.x + 1
    NewPosValid = LegalPos(NewPos.Map, NewPos.x, NewPos.y)
    Case WEST
    NewPos.x = NewPos.x - 1
    NewPosValid = LegalPos(NewPos.Map, NewPos.x, NewPos.y)
End Select

If Not NewPosValid Then tHeading = RandomNumber(1, 4)

Call MoveNPCChar(NpcIndex, tHeading)

End Sub

Public Sub UsuarioChuta(ByVal UserIndex As Integer)

If UserList(UserIndex).flags.PuedeAtacar = 0 Then Exit Sub

If UserList(UserIndex).Stats.MinSta >= 10 Then
Call QuitarSta(UserIndex, RandomNumber(1, 10))
Else
Call SendData(ToIndex, UserIndex, 0, "||Estas muy cansado para jugar." & FONTTYPE_INFO)
Exit Sub
End If

UserList(UserIndex).flags.PuedeAtacar = 0

Dim AttackPos As WorldPos
AttackPos = UserList(UserIndex).Pos
Call HeadtoPos(UserList(UserIndex).Char.Heading, AttackPos)

If AttackPos.x < XMinMapSize Or AttackPos.x > XMaxMapSize Or AttackPos.y <= YMinMapSize Or AttackPos.y > YMaxMapSize Then
Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "TW" & SOUND_SWING)
Exit Sub
End If

Dim Index As Integer
Index = MapData(AttackPos.Map, AttackPos.x, AttackPos.y).UserIndex

If MapData(AttackPos.Map, AttackPos.x, AttackPos.y).NpcIndex > 0 Then
    
        If Npclist(MapData(AttackPos.Map, AttackPos.x, AttackPos.y).NpcIndex).Balon = 1 Then

        Call UsuarioChutando(UserIndex, MapData(AttackPos.Map, AttackPos.x, AttackPos.y).NpcIndex)
            
        Else
            Call SendData(ToIndex, UserIndex, 0, "||Esto no es un balon!" & FONTTYPE_FIGHT)
        End If
        
        Call SendUserStatsBox(UserIndex)
        
        Exit Sub
End If
    
    Call SendUserStatsBox(UserIndex)

End Sub
