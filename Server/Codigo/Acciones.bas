Attribute VB_Name = "Acciones"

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



Sub Accion(ByVal UserIndex As Integer, ByVal Map As Integer, ByVal x As Integer, ByVal y As Integer)
On Error Resume Next

'¿Posicion valida?
If InMapBounds(Map, x, y) Then
   
    Dim FoundChar As Byte
    Dim FoundSomething As Byte
    Dim TempCharIndex As Integer
       
    '¿Es un obj?
    If MapData(Map, x, y).OBJInfo.ObjIndex > 0 Then
        UserList(UserIndex).flags.TargetObj = MapData(Map, x, y).OBJInfo.ObjIndex
        
        Select Case ObjData(MapData(Map, x, y).OBJInfo.ObjIndex).ObjType
            
            Case OBJTYPE_PUERTAS 'Es una puerta
                Call AccionParaPuerta(Map, x, y, UserIndex)
            Case OBJTYPE_CARTELES 'Es un cartel
                Call AccionParaCartel(Map, x, y, UserIndex)
            Case OBJTYPE_FOROS 'Foro
                Call AccionParaForo(Map, x, y, UserIndex)
            Case OBJTYPE_LEÑA 'Leña
                If MapData(Map, x, y).OBJInfo.ObjIndex = FOGATA_APAG Then
                    Call AccionParaRamita(Map, x, y, UserIndex)
                End If
            Case OBJTYPE_CONTENEDORES 'Baul
                Call AccionParaBaul(Map, x, y, UserIndex)
            Case OBJTYPE_CAMAS
                Call AccionParaCama(Map, x, y, UserIndex)
        End Select
    '>>>>>>>>>>>OBJETOS QUE OCUPAM MAS DE UN TILE<<<<<<<<<<<<<
    ElseIf MapData(Map, x + 1, y).OBJInfo.ObjIndex > 0 Then
        UserList(UserIndex).flags.TargetObj = MapData(Map, x + 1, y).OBJInfo.ObjIndex
        Call SendData(ToIndex, UserIndex, 0, "SELE" & ObjData(MapData(Map, x + 1, y).OBJInfo.ObjIndex).ObjType & "," & ObjData(MapData(Map, x + 1, y).OBJInfo.ObjIndex).Name & "," & "OBJ")
        Select Case ObjData(MapData(Map, x + 1, y).OBJInfo.ObjIndex).ObjType
            
            Case 6 'Es una puerta
                Call AccionParaPuerta(Map, x + 1, y, UserIndex)
            
        End Select
    ElseIf MapData(Map, x + 1, y + 1).OBJInfo.ObjIndex > 0 Then
        UserList(UserIndex).flags.TargetObj = MapData(Map, x + 1, y + 1).OBJInfo.ObjIndex
        Call SendData(ToIndex, UserIndex, 0, "SELE" & ObjData(MapData(Map, x + 1, y + 1).OBJInfo.ObjIndex).ObjType & "," & ObjData(MapData(Map, x + 1, y + 1).OBJInfo.ObjIndex).Name & "," & "OBJ")
        Select Case ObjData(MapData(Map, x + 1, y + 1).OBJInfo.ObjIndex).ObjType
            
            Case 6 'Es una puerta
                Call AccionParaPuerta(Map, x + 1, y + 1, UserIndex)
            
        End Select
    ElseIf MapData(Map, x, y + 1).OBJInfo.ObjIndex > 0 Then
        UserList(UserIndex).flags.TargetObj = MapData(Map, x, y + 1).OBJInfo.ObjIndex
        Call SendData(ToIndex, UserIndex, 0, "SELE" & ObjData(MapData(Map, x, y + 1).OBJInfo.ObjIndex).ObjType & "," & ObjData(MapData(Map, x, y + 1).OBJInfo.ObjIndex).Name & "," & "OBJ")
        Select Case ObjData(MapData(Map, x, y + 1).OBJInfo.ObjIndex).ObjType
            
            Case 6 'Es una puerta
                Call AccionParaPuerta(Map, x, y + 1, UserIndex)
            
        End Select
 
 'Orus (Para interactuar con Npcs Con doble click, Boveda, Comercio)
 
 ElseIf UserList(UserIndex).flags.Muerto = 1 Then
                  Call SendData(ToIndex, UserIndex, 0, "||¡¡Estas muerto!!" & FONTTYPE_INFO)
                  Exit Sub
        End If
        '¿El target es un NPC valido?
        If UserList(UserIndex).flags.TargetNpc > 0 Then
              If Distancia(Npclist(UserList(UserIndex).flags.TargetNpc).Pos, UserList(UserIndex).Pos) > 3 Then
                  Call SendData(ToIndex, UserIndex, 0, "||Estas demasiado lejos del vendedor." & FONTTYPE_INFO)
                  Exit Sub
              End If
              If Npclist(UserList(UserIndex).flags.TargetNpc).NPCtype = 4 Then
                Call IniciarDeposito(UserIndex)
              End If
                 If Npclist(UserList(UserIndex).flags.TargetNpc).Comercia = 0 Then
                 If Len(Npclist(UserList(UserIndex).flags.TargetNpc).Desc) > 0 Then Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "||" & vbWhite & "°" & "No tengo ningun interes en comerciar." & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
                 Exit Sub
                 End If
               If Distancia(Npclist(UserList(UserIndex).flags.TargetNpc).Pos, UserList(UserIndex).Pos) > 3 Then
                  Call SendData(ToIndex, UserIndex, 0, "||Estás demasiado lejos del vendedor." & FONTTYPE_INFO)
                  Exit Sub
               End If
              'Iniciamos la rutina pa' comerciar.
              Call IniciarCOmercioNPC(UserIndex)
              
      '/Orus
  
    Else
        UserList(UserIndex).flags.TargetNpc = 0
        UserList(UserIndex).flags.TargetNpcTipo = 0
        UserList(UserIndex).flags.TargetUser = 0
        UserList(UserIndex).flags.TargetObj = 0
        Call SendData(ToIndex, UserIndex, 0, "||No ves nada interesante." & FONTTYPE_INFO)
    End If
End If


End Sub

Sub AccionParaRamita(ByVal Map As Integer, ByVal x As Integer, ByVal y As Integer, ByVal UserIndex As Integer)
On Error Resume Next

Dim Suerte As Byte
Dim exito As Byte
Dim Obj As Obj
Dim raise As Integer


If UserList(UserIndex).Stats.UserSkills(Supervivencia) > 1 And UserList(UserIndex).Stats.UserSkills(Supervivencia) < 6 Then
            Suerte = 3
ElseIf UserList(UserIndex).Stats.UserSkills(Supervivencia) >= 6 And UserList(UserIndex).Stats.UserSkills(Supervivencia) <= 10 Then
            Suerte = 2
ElseIf UserList(UserIndex).Stats.UserSkills(Supervivencia) >= 10 And UserList(UserIndex).Stats.UserSkills(Supervivencia) Then
            Suerte = 1
End If

exito = RandomNumber(1, Suerte)

If exito = 1 Then
    Obj.ObjIndex = FOGATA
    Obj.Amount = 1
    
    Call SendData(ToIndex, UserIndex, 0, "||Has prendido la fogata." & FONTTYPE_INFO)
    Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "FO")
    
    Call MakeObj(ToMap, 0, Map, Obj, Map, x, y)
    
    
Else
    Call SendData(ToIndex, UserIndex, 0, "||No has podido hacer fuego." & FONTTYPE_INFO)
End If

'Sino tiene hambre o sed quizas suba el skill supervivencia
If UserList(UserIndex).flags.Hambre = 0 And UserList(UserIndex).flags.Sed = 0 And UserList(UserIndex).flags.Dormir = 0 Then
    Call SubirSkill(UserIndex, Supervivencia)
End If

End Sub

Sub AccionParaCazar(ByVal Map As Integer, ByVal x As Integer, ByVal y As Integer, ByVal UserIndex As Integer)
On Error Resume Next

'¿Hay mensajes?
Dim sRuta As String, tit As String, auxcad As String
Dim i As Integer
Dim N As Integer

frmMain.File1.Path = App.Path & "\Foros"

For i = 0 To frmMain.File1.ListCount - 1
    sRuta = frmMain.File1.Path & "\" & frmMain.File1.List(i)
    
    If FileExist(sRuta, vbNormal) Then
    
        N = FreeFile
        Open sRuta For Input Shared As #N
        Input #N, tit
        Input #N, auxcad
        auxcad = Right$(auxcad, Len(auxcad) - 21)
        Close #N
        Call SendData(ToIndex, UserIndex, 0, "FCZP" & tit & Chr(176) & auxcad)
    
    End If
Next

Call SendData(ToIndex, UserIndex, 0, "MCZP")
End Sub

Sub AccionParaForo(ByVal Map As Integer, ByVal x As Integer, ByVal y As Integer, ByVal UserIndex As Integer)
On Error Resume Next

'¿Hay mensajes?
Dim f As String, tit As String, men As String, base As String, auxcad As String
f = App.Path & "\foros\" & UCase$(ObjData(MapData(Map, x, y).OBJInfo.ObjIndex).ForoID) & ".for"
If FileExist(f, vbNormal) Then
    Dim Num As Integer
    Num = val(GetVar(f, "INFO", "CantMSG"))
    base = Left$(f, Len(f) - 4)
    Dim i As Integer
    Dim N As Integer
    For i = 1 To Num
        N = FreeFile
        f = base & i & ".for"
        Open f For Input Shared As #N
        Input #N, tit
        men = ""
        auxcad = ""
        Do While Not EOF(N)
            Input #N, auxcad
            men = men & vbCrLf & auxcad
        Loop
        Close #N
        Call SendData(ToIndex, UserIndex, 0, "FMSG" & tit & Chr(176) & men)
        
    Next
End If
Call SendData(ToIndex, UserIndex, 0, "MFOR")
End Sub


Sub AccionParaPuerta(ByVal Map As Integer, ByVal x As Integer, ByVal y As Integer, ByVal UserIndex As Integer)
On Error Resume Next

Dim MiObj As Obj
Dim wp As WorldPos

If Not (Distance(UserList(UserIndex).Pos.x, UserList(UserIndex).Pos.y, x, y) > 2) Then
    If ObjData(MapData(Map, x, y).OBJInfo.ObjIndex).Llave = 0 Then
        If ObjData(MapData(Map, x, y).OBJInfo.ObjIndex).Cerrada = 1 Then
                'Abre la puerta
                If ObjData(MapData(Map, x, y).OBJInfo.ObjIndex).Llave = 0 Then
                          
                     MapData(Map, x, y).OBJInfo.ObjIndex = ObjData(MapData(Map, x, y).OBJInfo.ObjIndex).IndexAbierta
                                  
                     Call MakeObj(ToMap, 0, Map, MapData(Map, x, y).OBJInfo, Map, x, y)
                     
                     'Desbloquea
                     MapData(Map, x, y).Blocked = 0
                     MapData(Map, x - 1, y).Blocked = 0
                     
                     'Bloquea todos los mapas
                     Call Bloquear(ToMap, 0, Map, Map, x, y, 0)
                     Call Bloquear(ToMap, 0, Map, Map, x - 1, y, 0)
                     
                       
                     'Sonido
                     SendData ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "TW" & SND_PUERTA
                    
                Else
                     Call SendData(ToIndex, UserIndex, 0, "||La puerta esta cerrada con llave." & FONTTYPE_INFO)
                End If
        Else
                'Cierra puerta
                MapData(Map, x, y).OBJInfo.ObjIndex = ObjData(MapData(Map, x, y).OBJInfo.ObjIndex).IndexCerrada
                
                Call MakeObj(ToMap, 0, Map, MapData(Map, x, y).OBJInfo, Map, x, y)
                
                
                MapData(Map, x, y).Blocked = 1
                MapData(Map, x - 1, y).Blocked = 1
                
                
                Call Bloquear(ToMap, 0, Map, Map, x - 1, y, 1)
                Call Bloquear(ToMap, 0, Map, Map, x, y, 1)
                
                SendData ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "TW" & SND_PUERTA
        End If
        
        UserList(UserIndex).flags.TargetObj = MapData(Map, x, y).OBJInfo.ObjIndex
    Else
        Call SendData(ToIndex, UserIndex, 0, "||La puerta esta cerrada con llave." & FONTTYPE_INFO)
    End If
Else
    Call SendData(ToIndex, UserIndex, 0, "||Estas demasiado lejos." & FONTTYPE_INFO)
End If

End Sub

Sub AccionParaCartel(ByVal Map As Integer, ByVal x As Integer, ByVal y As Integer, ByVal UserIndex As Integer)
On Error Resume Next


Dim MiObj As Obj

If ObjData(MapData(Map, x, y).OBJInfo.ObjIndex).ObjType = 8 Then
  
  If Len(ObjData(MapData(Map, x, y).OBJInfo.ObjIndex).texto) > 0 Then
       Call SendData(ToIndex, UserIndex, 0, "MCAR" & _
        ObjData(MapData(Map, x, y).OBJInfo.ObjIndex).texto & _
        Chr(176) & ObjData(MapData(Map, x, y).OBJInfo.ObjIndex).GrhSecundario)
  End If
  
End If

End Sub

Sub AccionParaBaul(ByVal Map As Integer, ByVal x As Integer, ByVal y As Integer, ByVal UserIndex As Integer)
On Error Resume Next

Dim MiObj As Obj

    '¿Esta el user muerto? Si es asi no puede comerciar
        If UserList(UserIndex).flags.Muerto = 1 Then
                  Call SendData(ToIndex, UserIndex, 0, "||¡¡Estás muerto!!" & FONTTYPE_INFO)
                  Exit Sub
        End If
        
        If (Distance(UserList(UserIndex).Pos.x, UserList(UserIndex).Pos.y, x, y) > 1) Then
            Call SendData(ToIndex, UserIndex, 0, "||Acércate más al baúl." & FONTTYPE_INFO)
            Exit Sub
        Else
            Call IniciarDepositoBAUL(UserIndex)
            Exit Sub
        End If
              
End Sub

Sub AccionParaCama(ByVal Map As Integer, ByVal x As Integer, ByVal y As Integer, ByVal UserIndex As Integer)
On Error Resume Next

Dim MiObj As Obj

    '¿Esta el user muerto? Si es asi no puede comerciar
        If UserList(UserIndex).flags.Muerto = 1 Then
                  Call SendData(ToIndex, UserIndex, 0, "||¡¡Los muertos no duermen!!" & FONTTYPE_INFO)
                  Exit Sub
        End If
        
        If (Distance(UserList(UserIndex).Pos.x, UserList(UserIndex).Pos.y, x, y) > 2) Then
            Call SendData(ToIndex, UserIndex, 0, "||Acércate más a la cama." & FONTTYPE_INFO)
            Exit Sub
        Else
            
            If UserList(UserIndex).flags.Dormido Then
                Call SendData(ToIndex, UserIndex, 0, "||Ya estás durmiendo." & FONTTYPE_FIGHT)
                Exit Sub
            End If
    
            If UserList(UserIndex).Stats.MinSue > 10 Then
                Call SendData(ToIndex, UserIndex, 0, "||No tienes suficiente sueño para dormir." & FONTTYPE_FIGHT)
                Exit Sub
            End If
        'Orus
            If Lloviendo Then
                Call SendData(ToIndex, UserIndex, 0, "||¡La lluvia no te deja conciliar el sueño!." & FONTTYPE_FIGHT)
                Exit Sub
            End If
        '/Orus
            Call SendData(ToIndex, UserIndex, 0, "SOK")
                
            If UserList(UserIndex).flags.Dormir = 1 Then
                UserList(UserIndex).flags.Dormir = 0
            End If
                
            If Not UserList(UserIndex).flags.Dormido Then
                Call SendData(ToIndex, UserIndex, 0, "||Te acuestas y te duermes rápidamente." & FONTTYPE_INFO)
                UserList(UserIndex).flags.Paralizado = 1
                UserList(UserIndex).Counters.Paralisis = IntervaloDormido
                Call SendData(ToIndex, UserIndex, 0, "PARADOK")
                UserList(UserIndex).flags.Ceguera = 1
                UserList(UserIndex).Counters.Ceguera = IntervaloDormido
                Call SendData(ToIndex, UserIndex, 0, "CEGU")
            End If
            UserList(UserIndex).flags.Dormido = Not UserList(UserIndex).flags.Dormido

            Exit Sub
        End If
              
End Sub
