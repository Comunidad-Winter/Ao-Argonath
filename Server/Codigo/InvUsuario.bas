Attribute VB_Name = "InvUsuario"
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

Sub UsarAnillos(ByVal TipoRing As Integer, ByVal UserIndex As Integer)
    Dim i As Integer
    
    Select Case TipoRing

                Case 1 'el Anillo Unico si tocas la U te vuelve invisible hasta que vuelvas a tocar la U
                    
                    For i = 1 To LastUser
                        Call SendData(ToIndex, i, 0, "||¡¡ATENCIÓN!! " & UCase$(UserList(UserIndex).Name) & " HA USADO EL ANILLO ÚNICO EN EL MAPA " & UserList(UserIndex).Pos.Map & ", COORDENADAS: (" & UserList(UserIndex).Pos.x & "," & UserList(UserIndex).Pos.y & ") " & FONTTYPE_FIGHT)
                    Next i
                    
                    If UserList(UserIndex).flags.AdminInvisible = 0 Then
                        UserList(UserIndex).flags.AdminInvisible = 1
                        UserList(UserIndex).flags.Invisible = 1
                        UserList(UserIndex).flags.OldBody = UserList(UserIndex).Char.Body
                        UserList(UserIndex).flags.OldHead = UserList(UserIndex).Char.Head
                        UserList(UserIndex).Char.Body = 0
                        UserList(UserIndex).Char.Head = 0
                    Else
                        UserList(UserIndex).flags.AdminInvisible = 0
                        UserList(UserIndex).flags.Invisible = 0
                        UserList(UserIndex).Char.Body = UserList(UserIndex).flags.OldBody
                        UserList(UserIndex).Char.Head = UserList(UserIndex).flags.OldHead
                    End If
                    
                    Call ChangeUserChar(ToMap, 0, UserList(UserIndex).Pos.Map, UserIndex, UserList(UserIndex).Char.Body, UserList(UserIndex).Char.Head, UserList(UserIndex).Char.Heading, UserList(UserIndex).Char.WeaponAnim, UserList(UserIndex).Char.ShieldAnim, UserList(UserIndex).Char.CascoAnim)
                    
                Case 2 'Anillo de los hombres
                
                    'Featured:Weno mi idea con este anillo es que al tocar la U, pudiera teleportarse al mapa de Minas Morgûl, pero como el proyecto se estanco  ahi quedo:P
                    Call WarpUserChar(UserIndex, 57, 50, 50, True)
                    
                Case 3 'El Anillo de Angmar
                    
                    Call WarpUserChar(UserIndex, 57, 50, 50, True)
                    
                    If UserList(UserIndex).flags.Nazgul = False Then
                        UserList(UserIndex).flags.Nazgul = True
                        UserList(UserIndex).flags.Ant_Head = UserList(UserIndex).Char.Head
                        UserList(UserIndex).flags.Ant_Body = UserList(UserIndex).Char.Body
                        UserList(UserIndex).flags.Ant_Casco = UserList(UserIndex).Char.CascoAnim
                        UserList(UserIndex).flags.Ant_Arma = UserList(UserIndex).Char.WeaponAnim
                        UserList(UserIndex).flags.Ant_Escudo = UserList(UserIndex).Char.ShieldAnim
                        Call ChangeUserChar(ToMap, 0, UserList(UserIndex).Pos.Map, UserIndex, 188, 499, UserList(UserIndex).Char.Heading, 2, 2, 2)
                    Else
                        UserList(UserIndex).flags.Nazgul = False
                        Call ChangeUserChar(ToMap, 0, UserList(UserIndex).Pos.Map, UserIndex, UserList(UserIndex).flags.Ant_Body, UserList(UserIndex).flags.Ant_Head, UserList(UserIndex).Char.Heading, UserList(UserIndex).flags.Ant_Arma, UserList(UserIndex).flags.Ant_Escudo, UserList(UserIndex).flags.Ant_Casco)
                    End If
                    
                Case 4 'Anillo élfico

                    UserList(UserIndex).Stats.MinSta = UserList(UserIndex).Stats.MaxSta
                    UserList(UserIndex).Stats.MinHP = UserList(UserIndex).Stats.MaxHP

                Case 5 'Anillo de los Enanos
                    
                    UserList(UserIndex).Stats.MinAGU = UserList(UserIndex).Stats.MaxAGU
                    UserList(UserIndex).Stats.MinHam = UserList(UserIndex).Stats.MaxHam
                    
            End Select

End Sub

Function PerderAnillo(ByVal TipoAnillo As Integer) As Boolean
Dim Aleatorio As Integer

    Select Case TipoAnillo
        Case 1: 'anillo unico
        
            Aleatorio = RandomNumber(1, 3)
            If Aleatorio = 3 Then
                PerderAnillo = True
            Else
                PerderAnillo = False
            End If
        
        Case 2: 'anillo hombres
        
            Aleatorio = RandomNumber(1, 5)
            If Aleatorio = 5 Then
                PerderAnillo = True
            Else
                PerderAnillo = False
            End If
        
        Case 3: 'anillo angmar
        
            Aleatorio = RandomNumber(1, 4)
            If Aleatorio >= 4 Then
                PerderAnillo = True
            Else
                PerderAnillo = False
            End If
        
        Case 4: 'anillo elfos
        
            Aleatorio = RandomNumber(1, 5)
            If Aleatorio = 5 Then
                PerderAnillo = True
            Else
                PerderAnillo = False
            End If
        
        Case 5: 'anillo enanos
        
            Aleatorio = RandomNumber(1, 2)
            If Aleatorio = 5 Then
                PerderAnillo = True
            Else
                PerderAnillo = False
            End If
        
    End Select

End Function
Public Function UsoCarisma(ByVal UserIndex As Integer) As Boolean
    Dim Porcentaje As Integer
    Dim Valor As Integer

    Select Case UserList(UserIndex).Stats.UserAtributos(4)
    
        Case 1 To 8
            Porcentaje = 0
        Case 9
            Porcentaje = 6
        Case 10
            Porcentaje = 12
        Case 11
            Porcentaje = 18
        Case 12
            Porcentaje = 24
        Case 13
            Porcentaje = 30
        Case 14
            Porcentaje = 36
        Case 15
            Porcentaje = 42
        Case 16
            Porcentaje = 48
        Case 17
            Porcentaje = 54
        Case 18
            Porcentaje = 60
        Case 19
            Porcentaje = 66
        Case 20
            Porcentaje = 72
        Case 21
            Porcentaje = 78
        Case Is > 21
            Porcentaje = 84
        
    End Select
    
    Valor = RandomNumber(1, 100)
    
    If Valor <= Porcentaje Then
        UsoCarisma = True
        Exit Function
    Else
        UsoCarisma = False
        Exit Function
    End If

End Function

Public Function TieneObjetosRobables(ByVal UserIndex As Integer) As Boolean

'17/09/02
'Agregue que la función se asegure que el objeto no es un barco

On Error Resume Next

Dim i As Integer
Dim ObjIndex As Integer

For i = 1 To MAX_INVENTORY_SLOTS
    ObjIndex = UserList(UserIndex).Invent.Object(i).ObjIndex
    If ObjIndex > 0 Then
            If (ObjData(ObjIndex).ObjType <> OBJTYPE_LLAVES) Then
                  TieneObjetosRobables = True
                  Exit Function
            End If
    
    End If
Next i


End Function

Function ClasePuedeUsarItem(ByVal UserIndex As Integer, ByVal ObjIndex As Integer) As Boolean
On Error GoTo manejador

'Call LogTarea("ClasePuedeUsarItem")

Dim flag As Boolean

If ObjData(ObjIndex).ClaseProhibida(1) <> "" Then
    
    Dim i As Integer
    For i = 1 To NUMCLASES
        If UCase$(ObjData(ObjIndex).ClaseProhibida(i)) = UCase$(UserList(UserIndex).Clase) Then
                ClasePuedeUsarItem = False
                Exit Function
        End If
    Next i
    
Else
    
    

End If

ClasePuedeUsarItem = True

Exit Function

manejador:
    LogError ("Error en ClasePuedeUsarItem")
End Function

Sub QuitarNewbieObj(ByVal UserIndex As Integer)
Dim j As Integer
For j = 1 To MAX_INVENTORY_SLOTS
        If UserList(UserIndex).Invent.Object(j).ObjIndex > 0 Then
             
             If ObjData(UserList(UserIndex).Invent.Object(j).ObjIndex).Newbie = 1 Then _
                    Call QuitarUserInvItem(UserIndex, j, MAX_INVENTORY_OBJS)
                    Call UpdateUserInv(False, UserIndex, j)
        
        End If
Next

End Sub

Sub LimpiarInventario(ByVal UserIndex As Integer)


Dim j As Integer
For j = 1 To MAX_INVENTORY_SLOTS
        UserList(UserIndex).Invent.Object(j).ObjIndex = 0
        UserList(UserIndex).Invent.Object(j).Amount = 0
        UserList(UserIndex).Invent.Object(j).Equipped = 0
        
Next

UserList(UserIndex).Invent.NroItems = 0

UserList(UserIndex).Invent.ArmourEqpObjIndex = 0
UserList(UserIndex).Invent.ArmourEqpSlot = 0

UserList(UserIndex).Invent.WeaponEqpObjIndex = 0
UserList(UserIndex).Invent.WeaponEqpSlot = 0

UserList(UserIndex).Invent.CascoEqpObjIndex = 0
UserList(UserIndex).Invent.CascoEqpSlot = 0

UserList(UserIndex).Invent.EscudoEqpObjIndex = 0
UserList(UserIndex).Invent.EscudoEqpSlot = 0

UserList(UserIndex).Invent.HerramientaEqpObjIndex = 0
UserList(UserIndex).Invent.HerramientaEqpSlot = 0

UserList(UserIndex).Invent.MunicionEqpObjIndex = 0
UserList(UserIndex).Invent.MunicionEqpSlot = 0

UserList(UserIndex).Invent.BarcoObjIndex = 0
UserList(UserIndex).Invent.BarcoSlot = 0

UserList(UserIndex).Invent.MonturaObjIndex = 0
UserList(UserIndex).Invent.MonturaSlot = 0

UserList(UserIndex).Invent.AnillosEqpObjIndex = 0
UserList(UserIndex).Invent.AnillosEqpSlot = 0

UserList(UserIndex).Invent.CamaEqpObjIndex = 0
UserList(UserIndex).Invent.CamaEqpSlot = 0

End Sub

Sub TirarOro(ByVal Cantidad As Long, ByVal UserIndex As Integer)
On Error GoTo errhandler

'If Cantidad > 100000 Then Exit Sub eto e una mierdaaaa y lo quitamos pa rolear

If UsoCarisma(UserIndex) Then
    'Call SendData(ToIndex, UserIndex, 0, "||Gracias a tu carisma no has perdido el oro." & FONTTYPE_INFO)
    Exit Sub 'Perder los objetos o no
End If

'SI EL NPC TIENE ORO LO TIRAMOS
If (Cantidad > 0) And (Cantidad <= UserList(UserIndex).Stats.GLD) Then
        Dim i As Byte
        Dim MiObj As Obj
        'info debug
        Dim loops As Integer
        Do While (Cantidad > 0) And (UserList(UserIndex).Stats.GLD > 0)
            
            If Cantidad > MAX_INVENTORY_OBJS And UserList(UserIndex).Stats.GLD > MAX_INVENTORY_OBJS Then
                MiObj.Amount = MAX_INVENTORY_OBJS
                UserList(UserIndex).Stats.GLD = UserList(UserIndex).Stats.GLD - MAX_INVENTORY_OBJS
                Cantidad = Cantidad - MiObj.Amount
            Else
                MiObj.Amount = Cantidad
                UserList(UserIndex).Stats.GLD = UserList(UserIndex).Stats.GLD - Cantidad
                Cantidad = Cantidad - MiObj.Amount
            End If

            MiObj.ObjIndex = iORO
            
            If UserList(UserIndex).flags.Privilegios > 0 Then Call LogGM(UserList(UserIndex).Name, "Tiro cantidad:" & MiObj.Amount & " Objeto:" & ObjData(MiObj.ObjIndex).Name, False)
            
            Call TirarItemAlPiso(UserList(UserIndex).Pos, MiObj)
            
            'info debug
            loops = loops + 1
            If loops > 100 Then
                LogError ("Error en tiraroro")
                Exit Sub
            End If
            
        Loop
    
End If

Exit Sub

errhandler:

End Sub

Sub TirarOro2(ByVal Cantidad As Long, ByVal UserIndex As Integer)
On Error GoTo errhandler

'If Cantidad > 100000 Then Exit Sub eto e una mierdaaaa y lo quitamos pa rolear

'If UsoCarisma(UserIndex) Then
    'Call SendData(ToIndex, UserIndex, 0, "||Gracias a tu carisma no has perdido el oro." & FONTTYPE_INFO)
    'Exit Sub Perder los objetos o no
'End If

'SI EL NPC TIENE ORO LO TIRAMOS
If (Cantidad > 0) And (Cantidad <= UserList(UserIndex).Stats.GLD) Then
        Dim i As Byte
        Dim MiObj As Obj
        'info debug
        Dim loops As Integer
        Do While (Cantidad > 0) And (UserList(UserIndex).Stats.GLD > 0)
            
            If Cantidad > MAX_INVENTORY_OBJS And UserList(UserIndex).Stats.GLD > MAX_INVENTORY_OBJS Then
                MiObj.Amount = MAX_INVENTORY_OBJS
                UserList(UserIndex).Stats.GLD = UserList(UserIndex).Stats.GLD - MAX_INVENTORY_OBJS
                Cantidad = Cantidad - MiObj.Amount
            Else
                MiObj.Amount = Cantidad
                UserList(UserIndex).Stats.GLD = UserList(UserIndex).Stats.GLD - Cantidad
                Cantidad = Cantidad - MiObj.Amount
            End If

            MiObj.ObjIndex = iORO
            
            If UserList(UserIndex).flags.Privilegios > 0 Then Call LogGM(UserList(UserIndex).Name, "Tiro cantidad:" & MiObj.Amount & " Objeto:" & ObjData(MiObj.ObjIndex).Name, False)
            
            Call TirarItemAlPiso(UserList(UserIndex).Pos, MiObj)
            
            'info debug
            loops = loops + 1
            If loops > 100 Then
                LogError ("Error en tiraroro")
                Exit Sub
            End If
            
        Loop
    
End If

Exit Sub

errhandler:

End Sub


Sub QuitarUserInvItem(ByVal UserIndex As Integer, ByVal Slot As Byte, ByVal Cantidad As Integer)

Dim MiObj As Obj
'Desequipa
If Slot < 1 Or Slot > MAX_INVENTORY_SLOTS Then Exit Sub

'Le quitamos un peso de encima :P
UserList(UserIndex).Stats.MinPeso = UserList(UserIndex).Stats.MinPeso - (ObjData(UserList(UserIndex).Invent.Object(Slot).ObjIndex).Peso * Cantidad)
If UserList(UserIndex).Stats.MinPeso < 0 Then
    UserList(UserIndex).Stats.MinPeso = 0
End If
Call SendData(ToIndex, UserIndex, 0, "MINPESO" & UserList(UserIndex).Stats.MinPeso)
Call SendUserStatsBox(UserIndex)

If UserList(UserIndex).Invent.Object(Slot).Equipped = 1 Then Call Desequipar(UserIndex, Slot)

'Quita un objeto
UserList(UserIndex).Invent.Object(Slot).Amount = UserList(UserIndex).Invent.Object(Slot).Amount - Cantidad
'¿Quedan mas?
If UserList(UserIndex).Invent.Object(Slot).Amount <= 0 Then
    UserList(UserIndex).Invent.NroItems = UserList(UserIndex).Invent.NroItems - 1
    UserList(UserIndex).Invent.Object(Slot).ObjIndex = 0
    UserList(UserIndex).Invent.Object(Slot).Amount = 0
End If
    
End Sub

Sub UpdateUserInv(ByVal UpdateAll As Boolean, ByVal UserIndex As Integer, ByVal Slot As Byte)

Dim NullObj As UserOBJ
Dim LoopC As Byte

'Actualiza un solo slot
If Not UpdateAll Then

    'Actualiza el inventario
    If UserList(UserIndex).Invent.Object(Slot).ObjIndex > 0 Then
        Call ChangeUserInv(UserIndex, Slot, UserList(UserIndex).Invent.Object(Slot))
    Else
        Call ChangeUserInv(UserIndex, Slot, NullObj)
    End If

Else

'Actualiza todos los slots
    For LoopC = 1 To MAX_INVENTORY_SLOTS

        'Actualiza el inventario
        If UserList(UserIndex).Invent.Object(LoopC).ObjIndex > 0 Then
            Call ChangeUserInv(UserIndex, LoopC, UserList(UserIndex).Invent.Object(LoopC))
        Else
            
            Call ChangeUserInv(UserIndex, LoopC, NullObj)
            
        End If

    Next LoopC

End If

End Sub

Sub DropObj(ByVal UserIndex As Integer, ByVal Slot As Byte, ByVal Num As Integer, ByVal Map As Integer, ByVal x As Integer, ByVal y As Integer)

Dim Obj As Obj

'Le quitamos un peso de encima :P
'UserList(UserIndex).Stats.MinPeso = UserList(UserIndex).Stats.MinPeso - (ObjData(UserList(UserIndex).Invent.Object(Slot).ObjIndex).Peso * UserList(UserIndex).Invent.Object(Slot).Amount)
'Call SendData(ToIndex, UserIndex, 0, "MINPESO" & UserList(UserIndex).Stats.MinPeso)

If Num > 0 Then
  
  If Num > UserList(UserIndex).Invent.Object(Slot).Amount Then Num = UserList(UserIndex).Invent.Object(Slot).Amount
  
  'Check objeto en el suelo
  If MapData(UserList(UserIndex).Pos.Map, x, y).OBJInfo.ObjIndex = 0 Then
        If UserList(UserIndex).Invent.Object(Slot).Equipped = 1 Then Call Desequipar(UserIndex, Slot)
        Obj.ObjIndex = UserList(UserIndex).Invent.Object(Slot).ObjIndex
        
'        If ObjData(Obj.ObjIndex).Newbie = 1 And EsNewbie(UserIndex) Then
'            Call SendData(ToIndex, UserIndex, 0, "||No podes tirar el objeto." & FONTTYPE_INFO)
'            Exit Sub
'        End If
        
        Obj.Amount = Num
        
        Call MakeObj(ToMap, 0, Map, Obj, Map, x, y)
        Call QuitarUserInvItem(UserIndex, Slot, Num)
        Call UpdateUserInv(False, UserIndex, Slot)
        

        
        If UserList(UserIndex).flags.Privilegios > 0 Then Call LogGM(UserList(UserIndex).Name, "Tiro cantidad:" & Num & " Objeto:" & ObjData(Obj.ObjIndex).Name, False)
  Else
    Call SendData(ToIndex, UserIndex, 0, "||No hay espacio en el piso." & FONTTYPE_INFO)
  End If
    
End If

End Sub

Sub EraseObj(ByVal sndRoute As Byte, ByVal sndIndex As Integer, ByVal sndMap As Integer, ByVal Num As Integer, ByVal Map As Integer, ByVal x As Integer, ByVal y As Integer)

MapData(Map, x, y).OBJInfo.Amount = MapData(Map, x, y).OBJInfo.Amount - Num

If MapData(Map, x, y).OBJInfo.Amount <= 0 Then
    MapData(Map, x, y).OBJInfo.ObjIndex = 0
    MapData(Map, x, y).OBJInfo.Amount = 0
    Call SendData(sndRoute, sndIndex, sndMap, "BO" & x & "," & y)
End If

End Sub

Sub MakeObj(ByVal sndRoute As Byte, ByVal sndIndex As Integer, ByVal sndMap As Integer, Obj As Obj, Map As Integer, ByVal x As Integer, ByVal y As Integer)

'Crea un Objeto
MapData(Map, x, y).OBJInfo = Obj
Call SendData(sndRoute, sndIndex, sndMap, "HO" & ObjData(Obj.ObjIndex).GrhIndex & "," & x & "," & y)

End Sub

Function MeterItemEnInventario(ByVal UserIndex As Integer, ByRef MiObj As Obj) As Boolean
On Error GoTo errhandler

'Call LogTarea("MeterItemEnInventario")
 
Dim x As Integer
Dim y As Integer
Dim Slot As Byte

'Puede llevarlo o ya carga demasiado peso?
If UserList(UserIndex).Stats.MaxPeso < UserList(UserIndex).Stats.MinPeso + (ObjData(MiObj.ObjIndex).Peso * MiObj.Amount) Then
    Call SendData(ToIndex, UserIndex, 0, "||No puedes cargar mas objetos." & FONTTYPE_FIGHT)
    MeterItemEnInventario = False
    Exit Function
Else
    Call SendData(ToIndex, UserIndex, 0, "MINPESO" & UserList(UserIndex).Stats.MinPeso)
    UserList(UserIndex).Stats.MinPeso = UserList(UserIndex).Stats.MinPeso + (ObjData(MiObj.ObjIndex).Peso * MiObj.Amount)
    Call SendUserStatsBox(UserIndex)
End If

'¿el user ya tiene un objeto del mismo tipo?
Slot = 1
Do Until UserList(UserIndex).Invent.Object(Slot).ObjIndex = MiObj.ObjIndex And _
         UserList(UserIndex).Invent.Object(Slot).Amount + MiObj.Amount <= MAX_INVENTORY_OBJS
   Slot = Slot + 1
   If Slot > MAX_INVENTORY_SLOTS Then
         Exit Do
   End If
Loop
    
'Sino busca un slot vacio
If Slot > MAX_INVENTORY_SLOTS Then
   Slot = 1
   Do Until UserList(UserIndex).Invent.Object(Slot).ObjIndex = 0
       Slot = Slot + 1
       If Slot > MAX_INVENTORY_SLOTS Then
           Call SendData(ToIndex, UserIndex, 0, "||No puedes cargar mas objetos." & FONTTYPE_FIGHT)
           MeterItemEnInventario = False
           Exit Function
       End If
   Loop
   UserList(UserIndex).Invent.NroItems = UserList(UserIndex).Invent.NroItems + 1
End If
    
'Mete el objeto
If UserList(UserIndex).Invent.Object(Slot).Amount + MiObj.Amount <= MAX_INVENTORY_OBJS Then
   'Menor que MAX_INV_OBJS
   UserList(UserIndex).Invent.Object(Slot).ObjIndex = MiObj.ObjIndex
   UserList(UserIndex).Invent.Object(Slot).Amount = UserList(UserIndex).Invent.Object(Slot).Amount + MiObj.Amount
Else
   UserList(UserIndex).Invent.Object(Slot).Amount = MAX_INVENTORY_OBJS
End If
    

MeterItemEnInventario = True
       
Call UpdateUserInv(False, UserIndex, Slot)


Exit Function
errhandler:

End Function


Sub GetObj(ByVal UserIndex As Integer)

Dim Obj As ObjData
Dim MiObj As Obj

'¿Hay algun obj?
If MapData(UserList(UserIndex).Pos.Map, UserList(UserIndex).Pos.x, UserList(UserIndex).Pos.y).OBJInfo.ObjIndex > 0 Then
    '¿Esta permitido agarrar este obj?
    If ObjData(MapData(UserList(UserIndex).Pos.Map, UserList(UserIndex).Pos.x, UserList(UserIndex).Pos.y).OBJInfo.ObjIndex).Agarrable <> 1 Then
        Dim x As Integer
        Dim y As Integer
        Dim Slot As Byte
        
        x = UserList(UserIndex).Pos.x
        y = UserList(UserIndex).Pos.y
        Obj = ObjData(MapData(UserList(UserIndex).Pos.Map, UserList(UserIndex).Pos.x, UserList(UserIndex).Pos.y).OBJInfo.ObjIndex)
        MiObj.Amount = MapData(UserList(UserIndex).Pos.Map, x, y).OBJInfo.Amount
        MiObj.ObjIndex = MapData(UserList(UserIndex).Pos.Map, x, y).OBJInfo.ObjIndex
        
        '---------para meter el oro en el bolsillo directamente------
        If MiObj.ObjIndex = 12 Then
        UserList(UserIndex).Stats.GLD = UserList(UserIndex).Stats.GLD + MiObj.Amount
        Call EraseObj(ToMap, 0, UserList(UserIndex).Pos.Map, MapData(UserList(UserIndex).Pos.Map, x, y).OBJInfo.Amount, UserList(UserIndex).Pos.Map, UserList(UserIndex).Pos.x, UserList(UserIndex).Pos.y)
        Call SendUserStatsBox(UserIndex)
        Exit Sub
        End If
        '---------FIN (para meter el oro en el bolsillo directamente)------

        
        If Not MeterItemEnInventario(UserIndex, MiObj) Then
            Call SendData(ToIndex, UserIndex, 0, "||No puedo cargar mas objetos." & FONTTYPE_INFO)
        Else
            'Quitamos el objeto
            Call EraseObj(ToMap, 0, UserList(UserIndex).Pos.Map, MapData(UserList(UserIndex).Pos.Map, x, y).OBJInfo.Amount, UserList(UserIndex).Pos.Map, UserList(UserIndex).Pos.x, UserList(UserIndex).Pos.y)
            If UserList(UserIndex).flags.Privilegios > 0 Then Call LogGM(UserList(UserIndex).Name, "Agarro:" & MiObj.Amount & " Objeto:" & ObjData(MiObj.ObjIndex).Name, False)
        End If
        
    End If
Else
    Call SendData(ToIndex, UserIndex, 0, "||No hay nada aqui." & FONTTYPE_INFO)
End If

End Sub

Sub Desequipar(ByVal UserIndex As Integer, ByVal Slot As Byte)
'Desequipa el item slot del inventario


Dim Obj As ObjData
If Slot = 0 Then Exit Sub
If UserList(UserIndex).Invent.Object(Slot).ObjIndex = 0 Then Exit Sub
If UserList(UserIndex).flags.Dormido Then Exit Sub

Obj = ObjData(UserList(UserIndex).Invent.Object(Slot).ObjIndex)

Select Case Obj.ObjType


    Case OBJTYPE_WEAPON

        UserList(UserIndex).Invent.Object(Slot).Equipped = 0
        UserList(UserIndex).Invent.WeaponEqpObjIndex = 0
        UserList(UserIndex).Invent.WeaponEqpSlot = 0
        
        UserList(UserIndex).Char.WeaponAnim = NingunArma
        Call ChangeUserChar(ToMap, 0, UserList(UserIndex).Pos.Map, UserIndex, UserList(UserIndex).Char.Body, UserList(UserIndex).Char.Head, UserList(UserIndex).Char.Heading, UserList(UserIndex).Char.WeaponAnim, UserList(UserIndex).Char.ShieldAnim, UserList(UserIndex).Char.CascoAnim)

    Case OBJTYPE_FLECHAS
    
        UserList(UserIndex).Invent.Object(Slot).Equipped = 0
        UserList(UserIndex).Invent.MunicionEqpObjIndex = 0
        UserList(UserIndex).Invent.MunicionEqpSlot = 0
    
    Case OBJTYPE_HERRAMIENTAS
        
        If UserList(UserIndex).Invent.HerramientaEqpObjIndex = BOTAS_ASESINO And _
        UCase$(UserList(UserIndex).Clase) = "ASESINO" Then
            Call SendData(ToIndex, UserIndex, 0, "BN" & UserList(UserIndex).Char.CharIndex)
        End If
    
        UserList(UserIndex).Invent.Object(Slot).Equipped = 0
        UserList(UserIndex).Invent.HerramientaEqpObjIndex = 0
        UserList(UserIndex).Invent.HerramientaEqpSlot = 0
        
    Case OBJTYPE_ANILLOS
        UserList(UserIndex).Invent.Object(Slot).Equipped = 0
        UserList(UserIndex).Invent.AnillosEqpObjIndex = 0
        UserList(UserIndex).Invent.AnillosEqpSlot = 0

        Select Case UserList(UserIndex).flags.TipoAnillo

            Case 1 'Anillo unico
                UserList(UserIndex).Stats.UserAtributos(Fuerza) = UserList(UserIndex).Stats.UserAtributos(Fuerza) - 10
                UserList(UserIndex).Stats.UserAtributos(Agilidad) = UserList(UserIndex).Stats.UserAtributos(Agilidad) - 10
                'UserList(UserIndex).Stats.MaxHP = UserList(UserIndex).Stats.MaxHP - 100
                'UserList(UserIndex).Stats.MaxMAN = UserList(UserIndex).Stats.MaxMAN - 400

            Case 2 'Anillo humano
                UserList(UserIndex).Stats.MaxHIT = UserList(UserIndex).Stats.MaxHIT - 20
                UserList(UserIndex).Stats.MinHIT = UserList(UserIndex).Stats.MinHIT - 20
                UserList(UserIndex).Stats.UserAtributos(Constitucion) = UserList(UserIndex).Stats.UserAtributos(Constitucion) - 2

            Case 3 'Anillo Angmar

                UserList(UserIndex).Stats.MaxHIT = UserList(UserIndex).Stats.MaxHIT - 20
                UserList(UserIndex).Stats.MinHIT = UserList(UserIndex).Stats.MinHIT - 20
                UserList(UserIndex).Stats.UserAtributos(Constitucion) = UserList(UserIndex).Stats.UserAtributos(Constitucion) - 5
                UserList(UserIndex).Stats.UserAtributos(Inteligencia) = UserList(UserIndex).Stats.UserAtributos(Inteligencia) - 5
                'UserList(UserIndex).Stats.MaxMAN = UserList(UserIndex).Stats.MaxMAN - 400

            Case 4 'Anillo elfico

                'UserList(UserIndex).Stats.MaxMAN = UserList(UserIndex).Stats.MaxMAN - 500
                UserList(UserIndex).Stats.UserAtributos(Inteligencia) = UserList(UserIndex).Stats.UserAtributos(Inteligencia) - 3
                UserList(UserIndex).Stats.UserAtributos(Carisma) = UserList(UserIndex).Stats.UserAtributos(Carisma) - 5
                
            Case 5 'Anillo enano
                'UserList(UserIndex).Stats.MaxHP = UserList(UserIndex).Stats.MaxHP - 100
                UserList(UserIndex).Stats.UserAtributos(Fuerza) = UserList(UserIndex).Stats.UserAtributos(Fuerza) - 5
                UserList(UserIndex).Stats.UserAtributos(Agilidad) = UserList(UserIndex).Stats.UserAtributos(Agilidad) - 5
                        
        End Select
    
    Case OBJTYPE_ARMOUR
        
        Select Case Obj.SubTipo
        
            Case OBJTYPE_ARMADURA
                UserList(UserIndex).Invent.Object(Slot).Equipped = 0
                UserList(UserIndex).Invent.ArmourEqpObjIndex = 0
                UserList(UserIndex).Invent.ArmourEqpSlot = 0
                Call DarCuerpoDesnudo(UserIndex)
                
                If UserList(UserIndex).Invent.Object(Slot).ObjIndex = 576 Or UserList(UserIndex).Invent.Object(Slot).ObjIndex = 599 Or UserList(UserIndex).Invent.Object(Slot).ObjIndex = 592 Then
                    If UserList(UserIndex).Invent.EscudoEqpObjIndex > 0 Then _
                        UserList(UserIndex).Char.ShieldAnim = ObjData(UserList(UserIndex).Invent.EscudoEqpObjIndex).ShieldAnim
                    If UserList(UserIndex).Invent.WeaponEqpObjIndex > 0 Then _
                        UserList(UserIndex).Char.WeaponAnim = ObjData(UserList(UserIndex).Invent.WeaponEqpObjIndex).WeaponAnim
                    If UserList(UserIndex).Invent.CascoEqpObjIndex > 0 Then _
                        UserList(UserIndex).Char.CascoAnim = ObjData(UserList(UserIndex).Invent.CascoEqpObjIndex).CascoAnim
                End If
                
                Call ChangeUserChar(ToMap, 0, UserList(UserIndex).Pos.Map, UserIndex, UserList(UserIndex).Char.Body, UserList(UserIndex).Char.Head, UserList(UserIndex).Char.Heading, UserList(UserIndex).Char.WeaponAnim, UserList(UserIndex).Char.ShieldAnim, UserList(UserIndex).Char.CascoAnim)
                
            Case OBJTYPE_CASCO
                UserList(UserIndex).Invent.Object(Slot).Equipped = 0
                UserList(UserIndex).Invent.CascoEqpObjIndex = 0
                UserList(UserIndex).Invent.CascoEqpSlot = 0
                UserList(UserIndex).Char.CascoAnim = NingunCasco
                Call ChangeUserChar(ToMap, 0, UserList(UserIndex).Pos.Map, UserIndex, UserList(UserIndex).Char.Body, UserList(UserIndex).Char.Head, UserList(UserIndex).Char.Heading, UserList(UserIndex).Char.WeaponAnim, UserList(UserIndex).Char.ShieldAnim, UserList(UserIndex).Char.CascoAnim)
            Case OBJTYPE_ESCUDO
                UserList(UserIndex).Invent.Object(Slot).Equipped = 0
                UserList(UserIndex).Invent.EscudoEqpObjIndex = 0
                UserList(UserIndex).Invent.EscudoEqpSlot = 0
                UserList(UserIndex).Char.ShieldAnim = NingunEscudo
                Call ChangeUserChar(ToMap, 0, UserList(UserIndex).Pos.Map, UserIndex, UserList(UserIndex).Char.Body, UserList(UserIndex).Char.Head, UserList(UserIndex).Char.Heading, UserList(UserIndex).Char.WeaponAnim, UserList(UserIndex).Char.ShieldAnim, UserList(UserIndex).Char.CascoAnim)
            'Case OBJTYPE_CAMAS
            '    UserList(UserIndex).Invent.Object(Slot).Equipped = 0
            '    UserList(UserIndex).Invent.CamaEqpObjIndex = 0
            '    UserList(UserIndex).Invent.CamaEqpSlot = 0
            '    If UserList(UserIndex).Invent.EscudoEqpObjIndex > 0 Then _
            '        UserList(UserIndex).Char.ShieldAnim = ObjData(UserList(UserIndex).Invent.EscudoEqpObjIndex).ShieldAnim
            '    If UserList(UserIndex).Invent.WeaponEqpObjIndex > 0 Then _
            '        UserList(UserIndex).Char.WeaponAnim = ObjData(UserList(UserIndex).Invent.WeaponEqpObjIndex).WeaponAnim
            '    If UserList(UserIndex).Invent.CascoEqpObjIndex > 0 Then _
            '        UserList(UserIndex).Char.CascoAnim = ObjData(UserList(UserIndex).Invent.CascoEqpObjIndex).CascoAnim
            '    If UserList(UserIndex).Invent.CascoEqpObjIndex > 0 Then _
            '        UserList(UserIndex).Char.CascoAnim = ObjData(UserList(UserIndex).Invent.CascoEqpObjIndex).CascoAnim
            '    Call DarCuerpoDesnudo(UserIndex)
            '
            '    Call ChangeUserChar(ToMap, 0, UserList(UserIndex).Pos.Map, UserIndex, UserList(UserIndex).Char.Body, UserList(UserIndex).Char.Head, UserList(UserIndex).Char.Heading, UserList(UserIndex).Char.WeaponAnim, UserList(UserIndex).Char.ShieldAnim, UserList(UserIndex).Char.CascoAnim)
        End Select
        
    
End Select

Call SendUserStatsBox(UserIndex)
Call UpdateUserInv(False, UserIndex, Slot)

End Sub
Function SexoPuedeUsarItem(ByVal UserIndex As Integer, ByVal ObjIndex As Integer) As Boolean
On Error GoTo errhandler

If ObjData(ObjIndex).Mujer = 1 Then
    SexoPuedeUsarItem = UCase$(UserList(UserIndex).Genero) <> "HOMBRE"
ElseIf ObjData(ObjIndex).Hombre = 1 Then
    SexoPuedeUsarItem = UCase$(UserList(UserIndex).Genero) <> "MUJER"
Else
    SexoPuedeUsarItem = True
End If

Exit Function
errhandler:
    Call LogError("SexoPuedeUsarItem")
End Function

Function NivelPuedeUsarItem(ByVal UserIndex As Integer, ByVal ObjIndex As Integer) As Boolean
On Error GoTo errhandler

If ObjData(ObjIndex).Nivel > UserList(UserIndex).Stats.ELV Then
    NivelPuedeUsarItem = False
Else
    NivelPuedeUsarItem = True
End If

Exit Function
errhandler:
    Call LogError("NivelPuedeUsarItem")
End Function

Function FaccionPuedeUsarItem(ByVal UserIndex As Integer, ByVal ObjIndex As Integer) As Boolean

If ObjData(ObjIndex).Real = 1 Then
    If Not Criminal(UserIndex) Then
        FaccionPuedeUsarItem = UserList(UserIndex).Faccion.ArmadaReal = 1
    Else
        FaccionPuedeUsarItem = False
    End If
ElseIf ObjData(ObjIndex).Caos = 1 Then
    If Criminal(UserIndex) Then
        FaccionPuedeUsarItem = UserList(UserIndex).Faccion.FuerzasCaos = 1
    Else
        FaccionPuedeUsarItem = False
    End If
Else
    FaccionPuedeUsarItem = 1
End If

End Function

Sub EquiparInvItem(ByVal UserIndex As Integer, ByVal Slot As Byte)
On Error GoTo errhandler

'Equipa un item del inventario
Dim Obj As ObjData
Dim ObjIndex As Integer

If UserList(UserIndex).flags.Dormido Then Exit Sub

ObjIndex = UserList(UserIndex).Invent.Object(Slot).ObjIndex
Obj = ObjData(ObjIndex)

If Obj.Newbie = 1 And Not EsNewbie(UserIndex) Then
     Call SendData(ToIndex, UserIndex, 0, "||Solo los newbies pueden usar este objeto." & FONTTYPE_INFO)
     Exit Sub
End If
        
Select Case Obj.ObjType
    Case OBJTYPE_WEAPON
        If Not NivelPuedeUsarItem(UserIndex, ObjIndex) Then
            Call SendData(ToIndex, UserIndex, 0, "||Debes ser nivel " & ObjData(ObjIndex).Nivel & " al menos para equipar este objeto. " & FONTTYPE_FIGHT)
            Exit Sub
        End If
    
       If ClasePuedeUsarItem(UserIndex, ObjIndex) And _
          FaccionPuedeUsarItem(UserIndex, ObjIndex) Then
                'Si esta equipado lo quita
                If UserList(UserIndex).Invent.Object(Slot).Equipped Then
                    'Quitamos del inv el item
                    Call Desequipar(UserIndex, Slot)
                    'Animacion por defecto
                    UserList(UserIndex).Char.WeaponAnim = NingunArma
                    Call ChangeUserChar(ToMap, 0, UserList(UserIndex).Pos.Map, UserIndex, UserList(UserIndex).Char.Body, UserList(UserIndex).Char.Head, UserList(UserIndex).Char.Heading, UserList(UserIndex).Char.WeaponAnim, UserList(UserIndex).Char.ShieldAnim, UserList(UserIndex).Char.CascoAnim)
                    Exit Sub
                End If
                
                'Quitamos el elemento anterior
                If UserList(UserIndex).Invent.WeaponEqpObjIndex > 0 Then
                    Call Desequipar(UserIndex, UserList(UserIndex).Invent.WeaponEqpSlot)
                End If
        
                UserList(UserIndex).Invent.Object(Slot).Equipped = 1
                UserList(UserIndex).Invent.WeaponEqpObjIndex = UserList(UserIndex).Invent.Object(Slot).ObjIndex
                UserList(UserIndex).Invent.WeaponEqpSlot = Slot
                
                'Sonido
                Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "TW" & SOUND_SACARARMA)
                
                If UserList(UserIndex).Invent.ArmourEqpObjIndex = 576 Or UserList(UserIndex).Invent.Object(Slot).ObjIndex = 599 Or UserList(UserIndex).Invent.Object(Slot).ObjIndex = 592 Then
                    UserList(UserIndex).Char.WeaponAnim = NingunArma
                Else
                    UserList(UserIndex).Char.WeaponAnim = Obj.WeaponAnim
                End If
                
                Call ChangeUserChar(ToMap, 0, UserList(UserIndex).Pos.Map, UserIndex, UserList(UserIndex).Char.Body, UserList(UserIndex).Char.Head, UserList(UserIndex).Char.Heading, UserList(UserIndex).Char.WeaponAnim, UserList(UserIndex).Char.ShieldAnim, UserList(UserIndex).Char.CascoAnim)
       Else
            Call SendData(ToIndex, UserIndex, 0, "||Tu clase no puede usar este objeto." & FONTTYPE_INFO)
       End If
    Case OBJTYPE_HERRAMIENTAS
       If ClasePuedeUsarItem(UserIndex, ObjIndex) Then
                'Si esta equipado lo quita
                If UserList(UserIndex).Invent.Object(Slot).Equipped Then
                    'Quitamos del inv el item
                    Call Desequipar(UserIndex, Slot)
                    Exit Sub
                End If
                
                'Quitamos el elemento anterior
                If UserList(UserIndex).Invent.HerramientaEqpObjIndex > 0 Then
                    Call Desequipar(UserIndex, UserList(UserIndex).Invent.HerramientaEqpSlot)
                End If
        
                UserList(UserIndex).Invent.Object(Slot).Equipped = 1
                UserList(UserIndex).Invent.HerramientaEqpObjIndex = ObjIndex
                UserList(UserIndex).Invent.HerramientaEqpSlot = Slot
                
                If UserList(UserIndex).Invent.HerramientaEqpObjIndex = BOTAS_ASESINO And _
                UCase$(UserList(UserIndex).Clase) = "ASESINO" Then
                    Call SendData(ToIndex, UserIndex, 0, "BT" & UserList(UserIndex).Char.CharIndex)
                End If
                
       Else
            Call SendData(ToIndex, UserIndex, 0, "||Tu clase no puede usar este objeto." & FONTTYPE_INFO)
       End If
       
    '[Leandro]
    'Aca Dice che mira es OBJTYPE_ANILLOS asique si lo equipa hace algo
    Case OBJTYPE_ANILLOS


    '[Leandro]
    'Se Fija si el anillo pide q sea para Razas
    '[/Leandro]
        'If CheckItemRaza(UserIndex, UserList(UserIndex).Invent.Object(Slot).ObjIndex) And _
        CheckItemRazab(UserIndex, UserList(UserIndex).Invent.Object(Slot).ObjIndex) And _
        CheckItemRazac(UserIndex, UserList(UserIndex).Invent.Object(Slot).ObjIndex) And _
        CheckItemRazaAll(UserIndex, UserList(UserIndex).Invent.Object(Slot).ObjIndex) Then
            
            'Si ha modificado los atributos no se va a equipar nada :)
            If UserList(UserIndex).Stats.UserAtributos(Fuerza) <> UserList(UserIndex).Stats.UserAtributosBackUP(Fuerza) Or _
            UserList(UserIndex).Stats.UserAtributos(Agilidad) <> UserList(UserIndex).Stats.UserAtributosBackUP(Agilidad) Or _
            UserList(UserIndex).Stats.UserAtributos(Constitucion) <> UserList(UserIndex).Stats.UserAtributosBackUP(Constitucion) Or _
            UserList(UserIndex).Stats.UserAtributos(Carisma) <> UserList(UserIndex).Stats.UserAtributosBackUP(Carisma) Or _
            UserList(UserIndex).Stats.UserAtributos(Inteligencia) <> UserList(UserIndex).Stats.UserAtributosBackUP(Inteligencia) Then
                Call SendData(ToIndex, UserIndex, 0, "||Tus atributos han sido modificados por alguna poción o hechizo, no puedes equiparte anillos hasta que no se te haya pasado el efecto." & FONTTYPE_INFO)
                Exit Sub
            End If

            'Si esta equipado lo quita
            If UserList(UserIndex).Invent.Object(Slot).Equipped Then
                'Quitamos del inv el item
                Call Desequipar(UserIndex, Slot)
                Exit Sub
            End If

            'Quita el anterior
            If UserList(UserIndex).Invent.AnillosEqpObjIndex > 0 Then
                Call Desequipar(UserIndex, UserList(UserIndex).Invent.AnillosEqpSlot)
            End If

            'Lo equipa
            UserList(UserIndex).Invent.Object(Slot).Equipped = 1
            UserList(UserIndex).Invent.AnillosEqpObjIndex = UserList(UserIndex).Invent.Object(Slot).ObjIndex
            UserList(UserIndex).Invent.AnillosEqpSlot = Slot
        'Else
            'Call SendData(ToIndex, UserIndex, 0, "||Tu Raza no puede usar este objeto." & FONTTYPE_INFO)
            'Exit Sub
            
        'End If
        UserList(UserIndex).flags.TipoAnillo = Obj.TipoAnillo

        Select Case UserList(UserIndex).flags.TipoAnillo

            Case 1 'Anillo unico
                UserList(UserIndex).Stats.UserAtributos(Fuerza) = UserList(UserIndex).Stats.UserAtributos(Fuerza) + 10
                UserList(UserIndex).Stats.UserAtributos(Agilidad) = UserList(UserIndex).Stats.UserAtributos(Agilidad) + 10
                'UserList(UserIndex).Stats.MaxHP = UserList(UserIndex).Stats.MaxHP + 100
                'UserList(UserIndex).Stats.MaxMAN = UserList(UserIndex).Stats.MaxMAN + 400

            Case 2 'Anillo humano
                UserList(UserIndex).Stats.MaxHIT = UserList(UserIndex).Stats.MaxHIT + 20
                UserList(UserIndex).Stats.MinHIT = UserList(UserIndex).Stats.MinHIT + 20
                UserList(UserIndex).Stats.UserAtributos(Constitucion) = UserList(UserIndex).Stats.UserAtributos(Constitucion) + 2

            Case 3 'Anillo Angmar

                UserList(UserIndex).Stats.MaxHIT = UserList(UserIndex).Stats.MaxHIT + 20
                UserList(UserIndex).Stats.MinHIT = UserList(UserIndex).Stats.MinHIT + 20
                UserList(UserIndex).Stats.UserAtributos(Constitucion) = UserList(UserIndex).Stats.UserAtributos(Constitucion) + 5
                UserList(UserIndex).Stats.UserAtributos(Inteligencia) = UserList(UserIndex).Stats.UserAtributos(Inteligencia) + 5
                'UserList(UserIndex).Stats.MaxMAN = UserList(UserIndex).Stats.MaxMAN + 400

            Case 4 'Anillo elfico

                'UserList(UserIndex).Stats.MaxMAN = UserList(UserIndex).Stats.MaxMAN + 500
                UserList(UserIndex).Stats.UserAtributos(Inteligencia) = UserList(UserIndex).Stats.UserAtributos(Inteligencia) + 3
                UserList(UserIndex).Stats.UserAtributos(Carisma) = UserList(UserIndex).Stats.UserAtributos(Carisma) + 5
            
            Case 5 'Anillo enano
                'UserList(UserIndex).Stats.MaxHP = UserList(UserIndex).Stats.MaxHP + 100
                UserList(UserIndex).Stats.UserAtributos(Fuerza) = UserList(UserIndex).Stats.UserAtributos(Fuerza) + 5
                UserList(UserIndex).Stats.UserAtributos(Agilidad) = UserList(UserIndex).Stats.UserAtributos(Agilidad) + 5
                        
            End Select
    
    Case OBJTYPE_FLECHAS
       If ClasePuedeUsarItem(UserIndex, UserList(UserIndex).Invent.Object(Slot).ObjIndex) And _
          FaccionPuedeUsarItem(UserIndex, UserList(UserIndex).Invent.Object(Slot).ObjIndex) Then
                
                'Si esta equipado lo quita
                If UserList(UserIndex).Invent.Object(Slot).Equipped Then
                    'Quitamos del inv el item
                    Call Desequipar(UserIndex, Slot)
                    Exit Sub
                End If
                
                'Quitamos el elemento anterior
                If UserList(UserIndex).Invent.MunicionEqpObjIndex > 0 Then
                    Call Desequipar(UserIndex, UserList(UserIndex).Invent.MunicionEqpSlot)
                End If
        
                UserList(UserIndex).Invent.Object(Slot).Equipped = 1
                UserList(UserIndex).Invent.MunicionEqpObjIndex = UserList(UserIndex).Invent.Object(Slot).ObjIndex
                UserList(UserIndex).Invent.MunicionEqpSlot = Slot
                
       Else
            Call SendData(ToIndex, UserIndex, 0, "||Tu clase no puede usar este objeto." & FONTTYPE_INFO)
       End If
    
    Case OBJTYPE_ARMOUR
         
         If UserList(UserIndex).flags.Navegando = 1 Then Exit Sub
         
         If Not NivelPuedeUsarItem(UserIndex, ObjIndex) Then
            Call SendData(ToIndex, UserIndex, 0, "||Debes ser nivel " & ObjData(ObjIndex).Nivel & " al menos para equipar este objeto. " & FONTTYPE_FIGHT)
            Exit Sub
         End If
         
         Select Case Obj.SubTipo
         
            Case OBJTYPE_ARMADURA
                'Nos aseguramos que puede usarla
                If ClasePuedeUsarItem(UserIndex, UserList(UserIndex).Invent.Object(Slot).ObjIndex) And _
                   SexoPuedeUsarItem(UserIndex, UserList(UserIndex).Invent.Object(Slot).ObjIndex) And _
                   CheckRazaUsaRopa(UserIndex, UserList(UserIndex).Invent.Object(Slot).ObjIndex) And _
                   FaccionPuedeUsarItem(UserIndex, UserList(UserIndex).Invent.Object(Slot).ObjIndex) Then
                   
                   'Si esta equipado lo quita
                    If UserList(UserIndex).Invent.Object(Slot).Equipped Then
                        Call Desequipar(UserIndex, Slot)
                        Call DarCuerpoDesnudo(UserIndex)
                        Call ChangeUserChar(ToMap, 0, UserList(UserIndex).Pos.Map, UserIndex, UserList(UserIndex).Char.Body, UserList(UserIndex).Char.Head, UserList(UserIndex).Char.Heading, UserList(UserIndex).Char.WeaponAnim, UserList(UserIndex).Char.ShieldAnim, UserList(UserIndex).Char.CascoAnim)
                        Exit Sub
                    End If
            
                    'Quita el anterior
                    If UserList(UserIndex).Invent.ArmourEqpObjIndex > 0 Then
                        Call Desequipar(UserIndex, UserList(UserIndex).Invent.ArmourEqpSlot)
                    End If
            
                    'Lo equipa
                    UserList(UserIndex).Invent.Object(Slot).Equipped = 1
                    UserList(UserIndex).Invent.ArmourEqpObjIndex = UserList(UserIndex).Invent.Object(Slot).ObjIndex
                    UserList(UserIndex).Invent.ArmourEqpSlot = Slot
                        
                    UserList(UserIndex).Char.Body = Obj.Ropaje
                        
                    UserList(UserIndex).flags.Desnudo = 0
                        
                    Call ChangeUserChar(ToMap, 0, UserList(UserIndex).Pos.Map, UserIndex, UserList(UserIndex).Char.Body, UserList(UserIndex).Char.Head, UserList(UserIndex).Char.Heading, UserList(UserIndex).Char.WeaponAnim, UserList(UserIndex).Char.ShieldAnim, UserList(UserIndex).Char.CascoAnim)
                    
                    '<<<<<<<<<<<<<<<<<<<<< mirar
                    If ObjIndex = 576 Or ObjIndex = 599 Or ObjIndex = 592 Then
                        
                    'If UserList(UserIndex).Invent.Object(Slot).Equipped Then
                        'If UserList(UserIndex).Invent.EscudoEqpObjIndex > 0 Then _
                            UserList(UserIndex).Char.ShieldAnim = ObjData(UserList(UserIndex).Invent.EscudoEqpObjIndex).ShieldAnim
                        'If UserList(UserIndex).Invent.WeaponEqpObjIndex > 0 Then _
                            UserList(UserIndex).Char.WeaponAnim = ObjData(UserList(UserIndex).Invent.WeaponEqpObjIndex).WeaponAnim
                        'If UserList(UserIndex).Invent.CascoEqpObjIndex > 0 Then _
                            UserList(UserIndex).Char.CascoAnim = ObjData(UserList(UserIndex).Invent.CascoEqpObjIndex).CascoAnim
                    'Else
                        UserList(UserIndex).Char.Body = ObjData(UserList(UserIndex).Invent.ArmourEqpObjIndex).Ropaje
                        UserList(UserIndex).Char.Head = UserList(UserIndex).OrigChar.Head
                        UserList(UserIndex).Char.WeaponAnim = NingunArma
                        UserList(UserIndex).Char.ShieldAnim = NingunEscudo
                        If UserList(UserIndex).Invent.CascoEqpObjIndex > 0 Then _
                            UserList(UserIndex).Char.CascoAnim = ObjData(UserList(UserIndex).Invent.CascoEqpObjIndex).CascoAnim

                    'End If
                        Call ChangeUserChar(ToMap, 0, UserList(UserIndex).Pos.Map, UserIndex, UserList(UserIndex).Char.Body, UserList(UserIndex).Char.Head, UserList(UserIndex).Char.Heading, UserList(UserIndex).Char.WeaponAnim, UserList(UserIndex).Char.ShieldAnim, UserList(UserIndex).Char.CascoAnim)
                    
            End If

                Else
                    Call SendData(ToIndex, UserIndex, 0, "||Tu clase,genero o raza no puede usar este objeto." & FONTTYPE_INFO)
                End If
            Case OBJTYPE_CASCO
                If ClasePuedeUsarItem(UserIndex, UserList(UserIndex).Invent.Object(Slot).ObjIndex) Then
                    'Si esta equipado lo quita
                    If UserList(UserIndex).Invent.Object(Slot).Equipped Then
                        Call Desequipar(UserIndex, Slot)
                        UserList(UserIndex).Char.CascoAnim = NingunCasco
                        Call ChangeUserChar(ToMap, 0, UserList(UserIndex).Pos.Map, UserIndex, UserList(UserIndex).Char.Body, UserList(UserIndex).Char.Head, UserList(UserIndex).Char.Heading, UserList(UserIndex).Char.WeaponAnim, UserList(UserIndex).Char.ShieldAnim, UserList(UserIndex).Char.CascoAnim)
                        Exit Sub
                    End If
            
                    'Quita el anterior
                    If UserList(UserIndex).Invent.CascoEqpObjIndex > 0 Then
                        Call Desequipar(UserIndex, UserList(UserIndex).Invent.CascoEqpSlot)
                    End If
            
                    'Lo equipa
                    
                    UserList(UserIndex).Invent.Object(Slot).Equipped = 1
                    UserList(UserIndex).Invent.CascoEqpObjIndex = UserList(UserIndex).Invent.Object(Slot).ObjIndex
                    UserList(UserIndex).Invent.CascoEqpSlot = Slot
                    
                    UserList(UserIndex).Char.CascoAnim = Obj.CascoAnim
                    Call ChangeUserChar(ToMap, 0, UserList(UserIndex).Pos.Map, UserIndex, UserList(UserIndex).Char.Body, UserList(UserIndex).Char.Head, UserList(UserIndex).Char.Heading, UserList(UserIndex).Char.WeaponAnim, UserList(UserIndex).Char.ShieldAnim, UserList(UserIndex).Char.CascoAnim)
                Else
                    Call SendData(ToIndex, UserIndex, 0, "||Tu clase no puede usar este objeto." & FONTTYPE_INFO)
                End If
                
            Case OBJTYPE_ESCUDO
                If ClasePuedeUsarItem(UserIndex, UserList(UserIndex).Invent.Object(Slot).ObjIndex) Then
       
                    'Si esta equipado lo quita
                    If UserList(UserIndex).Invent.Object(Slot).Equipped Then
                        Call Desequipar(UserIndex, Slot)
                        UserList(UserIndex).Char.ShieldAnim = NingunEscudo
                        Call ChangeUserChar(ToMap, 0, UserList(UserIndex).Pos.Map, UserIndex, UserList(UserIndex).Char.Body, UserList(UserIndex).Char.Head, UserList(UserIndex).Char.Heading, UserList(UserIndex).Char.WeaponAnim, UserList(UserIndex).Char.ShieldAnim, UserList(UserIndex).Char.CascoAnim)
                        Exit Sub
                    End If
            
                    'Quita el anterior
                    If UserList(UserIndex).Invent.EscudoEqpObjIndex > 0 Then
                        Call Desequipar(UserIndex, UserList(UserIndex).Invent.EscudoEqpSlot)
                    End If
            
                    'Lo equipa
                    
                    UserList(UserIndex).Invent.Object(Slot).Equipped = 1
                    UserList(UserIndex).Invent.EscudoEqpObjIndex = UserList(UserIndex).Invent.Object(Slot).ObjIndex
                    UserList(UserIndex).Invent.EscudoEqpSlot = Slot
                    
                    If UserList(UserIndex).Invent.ArmourEqpObjIndex = 576 Or UserList(UserIndex).Invent.Object(Slot).ObjIndex = 599 Or UserList(UserIndex).Invent.Object(Slot).ObjIndex = 592 Then
                        UserList(UserIndex).Char.ShieldAnim = NingunEscudo
                    Else
                        UserList(UserIndex).Char.ShieldAnim = Obj.ShieldAnim
                    End If
                    
                    Call ChangeUserChar(ToMap, 0, UserList(UserIndex).Pos.Map, UserIndex, UserList(UserIndex).Char.Body, UserList(UserIndex).Char.Head, UserList(UserIndex).Char.Heading, UserList(UserIndex).Char.WeaponAnim, UserList(UserIndex).Char.ShieldAnim, UserList(UserIndex).Char.CascoAnim)
                Else
                    Call SendData(ToIndex, UserIndex, 0, "||Tu clase no puede usar este objeto." & FONTTYPE_INFO)
                End If
        End Select
End Select

'Actualiza
Call UpdateUserInv(True, UserIndex, 0)

Exit Sub
errhandler:
Call LogError("EquiparInvItem Slot:" & Slot)
End Sub

Private Function CheckRazaUsaRopa(ByVal UserIndex As Integer, ItemIndex As Integer) As Boolean
Dim LaRaza As String
On Error GoTo errhandler

'Verifica si la raza puede usar la ropa
'If UserList(UserIndex).Raza = "Humano" Or _
   'UserList(UserIndex).Raza = "Elfo" Then
        'CheckRazaUsaRopa = (ObjData(ItemIndex).RazaEnana = 0)
        'CheckRazaUsaRopa = (ObjData(ItemIndex).RazaHobbit = 0)
        'CheckRazaUsaRopa = (ObjData(ItemIndex).RazaUruk = 0)
        'CheckRazaUsaRopa = (ObjData(ItemIndex).RazaDunedain = 0)
        'CheckRazaUsaRopa = (ObjData(ItemIndex).RazaOrca = 0)
        'CheckRazaUsaRopa = (ObjData(ItemIndex).RazaNormal = 1)
        
'ElseIf UserList(UserIndex).Raza = "Hobbit" Then
        'CheckRazaUsaRopa = (ObjData(ItemIndex).RazaHobbit = 1)
        
'ElseIf UserList(UserIndex).Raza = "Uruk" Then
        'CheckRazaUsaRopa = (ObjData(ItemIndex).RazaUruk = 1)
        
'ElseIf UserList(UserIndex).Raza = "Dunedain" Then
        'CheckRazaUsaRopa = (ObjData(ItemIndex).RazaDunedain = 1)
        
'ElseIf UserList(UserIndex).Raza = "Orco" Then
        'CheckRazaUsaRopa = (ObjData(ItemIndex).RazaOrca = 1)

'Else
        'CheckRazaUsaRopa = (ObjData(ItemIndex).RazaEnana = 1)
'End If

LaRaza = UCase$(UserList(UserIndex).Raza)

Select Case LaRaza
    
    Case "HUMANO"
        If (ObjData(ItemIndex).RazaNormal = 1) Then
            CheckRazaUsaRopa = True
        Else
            CheckRazaUsaRopa = False
        End If
        
    Case "ELFO"
        If (ObjData(ItemIndex).RazaNormal = 1) Then
            CheckRazaUsaRopa = True
        Else
            CheckRazaUsaRopa = False
        End If
        
    Case "MEDIO ELFO"
        If (ObjData(ItemIndex).RazaNormal = 1) Then
            CheckRazaUsaRopa = True
        Else
            CheckRazaUsaRopa = False
        End If
    
    Case "ELFO OSCURO"
        If (ObjData(ItemIndex).RazaNormal = 1) Then
            CheckRazaUsaRopa = True
        Else
            CheckRazaUsaRopa = False
        End If
        
    Case "HOBBIT"
        If (ObjData(ItemIndex).RazaHobbit = 1) Then
            CheckRazaUsaRopa = True
        Else
            CheckRazaUsaRopa = False
        End If
    
    Case "URUK"
        If (ObjData(ItemIndex).RazaUruk = 1) Then
            CheckRazaUsaRopa = True
        Else
            CheckRazaUsaRopa = False
        End If
    
    Case "DUNEDAIN"
        If (ObjData(ItemIndex).RazaDunedain = 1) Then
            CheckRazaUsaRopa = True
        Else
            CheckRazaUsaRopa = False
        End If
    
    Case "ORCO"
        If (ObjData(ItemIndex).RazaOrca = 1) Then
            CheckRazaUsaRopa = True
        Else
            CheckRazaUsaRopa = False
        End If
    
    Case "ENANO"
        If (ObjData(ItemIndex).RazaEnana = 1) Then
            CheckRazaUsaRopa = True
        Else
            CheckRazaUsaRopa = False
        End If
    
    Case Else
        If (ObjData(ItemIndex).RazaNormal = 1) Then
            CheckRazaUsaRopa = True
        Else
            CheckRazaUsaRopa = False
        End If
    
End Select

Exit Function
errhandler:
    Call LogError("Error CheckRazaUsaRopa ItemIndex:" & ItemIndex)

End Function

Sub UseInvItem(ByVal UserIndex As Integer, ByVal Slot As Byte)

'Usa un item del inventario
Dim Obj As ObjData
Dim ObjIndex As Integer
Dim TargObj As ObjData
Dim MiObj As Obj
Dim i As Integer
Dim PosAnillo As WorldPos

If UserList(UserIndex).flags.Dormido Then Exit Sub

Obj = ObjData(UserList(UserIndex).Invent.Object(Slot).ObjIndex)

If Obj.Newbie = 1 And Not EsNewbie(UserIndex) Then
    Call SendData(ToIndex, UserIndex, 0, "||Sólo los newbies pueden usar estos objetos." & FONTTYPE_INFO)
    Exit Sub
End If

ObjIndex = UserList(UserIndex).Invent.Object(Slot).ObjIndex
UserList(UserIndex).flags.TargetObjInvIndex = ObjIndex
UserList(UserIndex).flags.TargetObjInvSlot = Slot

'<<<<<< Manuales pa aprender
    If UserList(UserIndex).Invent.Object(Slot).ObjIndex = 850 Then
        Call AddtoVar(UserList(UserIndex).Stats.UserSkills(Supervivencia), 1, MAXSKILLPOINTS)
        Call SendData(ToIndex, UserIndex, 0, "||¡Has mejorado tu skill " & SkillsNames(Supervivencia) & " en un punto!. Ahora tienes " & UserList(UserIndex).Stats.UserSkills(Supervivencia) & " pts." & FONTTYPE_INFO)
        Call QuitarUserInvItem(UserIndex, Slot, 1)
        
    ElseIf UserList(UserIndex).Invent.Object(Slot).ObjIndex = 851 Then
        Call AddtoVar(UserList(UserIndex).Stats.UserSkills(Defensa), 1, MAXSKILLPOINTS)
        Call SendData(ToIndex, UserIndex, 0, "||¡Has mejorado tu skill " & SkillsNames(Defensa) & " en un punto!. Ahora tienes " & UserList(UserIndex).Stats.UserSkills(Defensa) & " pts." & FONTTYPE_INFO)
        Call QuitarUserInvItem(UserIndex, Slot, 1)
        
    ElseIf UserList(UserIndex).Invent.Object(Slot).ObjIndex = 852 Then
        Call AddtoVar(UserList(UserIndex).Stats.UserSkills(Robar), 1, MAXSKILLPOINTS)
        Call SendData(ToIndex, UserIndex, 0, "||¡Has mejorado tu skill " & SkillsNames(Robar) & " en un punto!. Ahora tienes " & UserList(UserIndex).Stats.UserSkills(Robar) & " pts." & FONTTYPE_INFO)
        Call QuitarUserInvItem(UserIndex, Slot, 1)
        
    ElseIf UserList(UserIndex).Invent.Object(Slot).ObjIndex = 853 Then
        Call AddtoVar(UserList(UserIndex).Stats.UserSkills(Armas), 1, MAXSKILLPOINTS)
        Call SendData(ToIndex, UserIndex, 0, "||¡Has mejorado tu skill " & SkillsNames(Armas) & " en un punto!. Ahora tienes " & UserList(UserIndex).Stats.UserSkills(Armas) & " pts." & FONTTYPE_INFO)
        Call QuitarUserInvItem(UserIndex, Slot, 1)
        
    ElseIf UserList(UserIndex).Invent.Object(Slot).ObjIndex = 854 Then
        Call AddtoVar(UserList(UserIndex).Stats.UserSkills(Apuñalar), 1, MAXSKILLPOINTS)
        Call SendData(ToIndex, UserIndex, 0, "||¡Has mejorado tu skill " & SkillsNames(Apuñalar) & " en un punto!. Ahora tienes " & UserList(UserIndex).Stats.UserSkills(Apuñalar) & " pts." & FONTTYPE_INFO)
        Call QuitarUserInvItem(UserIndex, Slot, 1)
        
    End If
'<<<<<< Manuales pa aprender

Dim uO As Integer


Select Case Obj.ObjType

    Case OBJTYPE_USEONCE
        If UserList(UserIndex).flags.Muerto = 1 Then
            Call SendData(ToIndex, UserIndex, 0, "||¡¡Estás muerto!! Sólo puedes usar objetos cuando estás vivo. " & FONTTYPE_INFO)
            Exit Sub
        End If

        'Usa el item
        Call AddtoVar(UserList(UserIndex).Stats.MinHam, Obj.MinHam, UserList(UserIndex).Stats.MaxHam)
        UserList(UserIndex).flags.Hambre = 0
        Call EnviarHambreYsed(UserIndex)
        'Sonido
        SendData ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "TW" & SOUND_COMIDA
        
        'Quitamos del inv el item
        Call QuitarUserInvItem(UserIndex, Slot, 1)
        

            
    Case OBJTYPE_GUITA
    
        If UserList(UserIndex).flags.Muerto = 1 Then
            Call SendData(ToIndex, UserIndex, 0, "||¡¡Estás muerto!! Sólo puedes usar objetos cuando estás vivo. " & FONTTYPE_INFO)
            Exit Sub
        End If
        
        UserList(UserIndex).Stats.GLD = UserList(UserIndex).Stats.GLD + UserList(UserIndex).Invent.Object(Slot).Amount
        UserList(UserIndex).Invent.Object(Slot).Amount = 0
        UserList(UserIndex).Invent.Object(Slot).ObjIndex = 0
        UserList(UserIndex).Invent.NroItems = UserList(UserIndex).Invent.NroItems - 1
        
    Case OBJTYPE_WEAPON
        Dim Pillado As Boolean
        
        If UserList(UserIndex).flags.Muerto = 1 Then
                Call SendData(ToIndex, UserIndex, 0, "||¡¡Estás muerto!! Sólo puedes usar objetos cuando estás vivo. " & FONTTYPE_INFO)
                Exit Sub
        End If
        
        If Not NivelPuedeUsarItem(UserIndex, ObjIndex) Then
            Call SendData(ToIndex, UserIndex, 0, "||Debes ser nivel " & ObjData(ObjIndex).Nivel & " al menos para usar este objeto. " & FONTTYPE_FIGHT)
            Exit Sub
        End If
        
        '[Leandro] Espada Dardo
        If UserList(UserIndex).Invent.WeaponEqpObjIndex = 617 Then
        
        Pillado = False
        
        If Criminal(UserIndex) Then
            For uO = 1 To LastUser 'uo = a todos los usuarios en el juego
                If UserList(uO).Pos.Map = UserList(UserIndex).Pos.Map And UserList(uO).GuildInfo.GuildName <> UserList(UserIndex).GuildInfo.GuildName Then
                    'este if dice si UO estan en el mapa del UI
                    Pillado = True
                End If
            Next uO
            
            If Pillado Then
                Call SendData(ToIndex, UserIndex, 0, "||¡¡Cuidado!!La espada está brillando." & FONTTYPE_INFO)
            Else
                Call SendData(ToIndex, UserIndex, 0, "||La espada no tiene reacción alguna." & FONTTYPE_INFO)
            End If
            
        ElseIf Not Criminal(UserIndex) Then
            For uO = 1 To LastUser
                If UserList(uO).Pos.Map = UserList(UserIndex).Pos.Map _
                And UserList(uO).GuildInfo.GuildName <> UserList(UserIndex).GuildInfo.GuildName _
                And Criminal(uO) Then
                    Pillado = True
                End If
            Next uO
            
            If Pillado Then
                Call SendData(ToIndex, UserIndex, 0, "||¡¡Cuidado!!La espada está brillando." & FONTTYPE_INFO)
            Else
                Call SendData(ToIndex, UserIndex, 0, "||La espada no tiene reacción alguna." & FONTTYPE_INFO)
            End If
            
        End If
        End If
    
        If ObjData(ObjIndex).proyectil = 1 Then
            
            
            Call SendData(ToIndex, UserIndex, 0, "T01" & Proyectiles)

           
        Else
        
            If UserList(UserIndex).flags.TargetObj = 0 Then Exit Sub
            
            TargObj = ObjData(UserList(UserIndex).flags.TargetObj)
            '¿El target-objeto es leña?
            If TargObj.ObjType = OBJTYPE_LEÑA Then
                    If UserList(UserIndex).Invent.Object(Slot).ObjIndex = DAGA Then
                        Call TratarDeHacerFogata(UserList(UserIndex).flags.TargetObjMap _
                             , UserList(UserIndex).flags.TargetObjX, UserList(UserIndex).flags.TargetObjY, UserIndex)
                    
                    Else
             
                    End If
            End If
            
        End If
    Case OBJTYPE_POCIONES
    
        If UserList(UserIndex).flags.PuedeAtacar = 0 Then
            Call SendData(ToIndex, UserIndex, 0, "||¡¡Debes esperar unos momentos para tomar otra poción!!" & FONTTYPE_INFO)
            Exit Sub
        End If
        
        If UserList(UserIndex).flags.Muerto = 1 And Not Obj.TipoPocion = 28 Then 'Orus ("And Not Obj.TipoPocion = 28") Para que deje usar el Telep SOS Estando muerto.
            Call SendData(ToIndex, UserIndex, 0, "||¡¡Estás muerto!! Sólo puedes usar objetos cuando estás vivo. " & FONTTYPE_INFO)
            Exit Sub
        End If
        
        UserList(UserIndex).flags.TomoPocion = True
        UserList(UserIndex).flags.TipoPocion = Obj.TipoPocion
        
        Select Case UserList(UserIndex).flags.TipoPocion
        
            Case 1 'Modif la agilidad
            
                If UserList(UserIndex).Invent.AnillosEqpObjIndex <> 0 Then
                    Call SendData(ToIndex, UserIndex, 0, "||No puedes usar pociones de agilidad o fuerza con anillos equipados." & FONTTYPE_FIGHT)
                    Exit Sub
                End If
            
                UserList(UserIndex).flags.DuracionEfecto = Obj.DuracionEfecto
        
                'Usa el item
                Call AddtoVar(UserList(UserIndex).Stats.UserAtributos(Agilidad), RandomNumber(Obj.MinModificador, Obj.MaxModificador), MAXATRIBUTOS)
                'Quitamos del inv el item
                Call QuitarUserInvItem(UserIndex, Slot, 1)
                Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "TW" & SND_BEBER)
        
            Case 2 'Modif la fuerza
            
                If UserList(UserIndex).Invent.AnillosEqpObjIndex <> 0 Then
                    Call SendData(ToIndex, UserIndex, 0, "||No puedes usar pociones de agilidad o fuerza con anillos equipados." & FONTTYPE_FIGHT)
                    Exit Sub
                End If
            
                UserList(UserIndex).flags.DuracionEfecto = Obj.DuracionEfecto
        
                'Usa el item
                Call AddtoVar(UserList(UserIndex).Stats.UserAtributos(Fuerza), RandomNumber(Obj.MinModificador, Obj.MaxModificador), MAXATRIBUTOS)
                
                'Quitamos del inv el item
                Call QuitarUserInvItem(UserIndex, Slot, 1)
                Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "TW" & SND_BEBER)
                
            Case 3 'Pocion roja, restaura HP
                'Usa el item
                AddtoVar UserList(UserIndex).Stats.MinHP, RandomNumber(Obj.MinModificador, Obj.MaxModificador), UserList(UserIndex).Stats.MaxHP
                If UserList(UserIndex).flags.Party = 1 Then ActualizarVidas (UserIndex)
                'Quitamos del inv el item
                Call QuitarUserInvItem(UserIndex, Slot, 1)
                Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "TW" & SND_BEBER)
            
            Case 4 'Pocion azul, restaura MANA
                'Usa el item
                Call AddtoVar(UserList(UserIndex).Stats.MinMAN, Porcentaje(UserList(UserIndex).Stats.MaxMAN, 5), UserList(UserIndex).Stats.MaxMAN)
                
                'Quitamos del inv el item
                Call QuitarUserInvItem(UserIndex, Slot, 1)
                Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "TW" & SND_BEBER)
                
            Case 5 ' Pocion violeta
                If UserList(UserIndex).flags.Envenenado = 1 Then
                    UserList(UserIndex).flags.Envenenado = 0
                    Call SendData(ToIndex, UserIndex, 0, "||Te has curado del envenenamiento." & FONTTYPE_INFO)
                End If
                'Quitamos del inv el item
                Call QuitarUserInvItem(UserIndex, Slot, 1)
                Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "TW" & SND_BEBER)
                
            Case 6 'Manzana envenenada
                If UserList(UserIndex).flags.Envenenado = 0 Then
                UserList(UserIndex).flags.Envenenado = 1
                Call SendData(ToIndex, UserIndex, 0, "||¡¡Te has comido una manzana envenenada!!." & FONTTYPE_FIGHT)
                Call SendData(ToIndex, UserIndex, 0, "||Ahora te encuentras envenenado." & FONTTYPE_FIGHT)
                End If
                'Quitamos del inv el item
                Call QuitarUserInvItem(UserIndex, Slot, 1)
                Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "TW" & SOUND_COMIDA)
                
            Case 7 'Bebida envenenada
                If UserList(UserIndex).flags.Envenenado = 0 Then
                UserList(UserIndex).flags.Envenenado = 1
                Call SendData(ToIndex, UserIndex, 0, "||¡¡Te has bebido una botella de agua envenenada!!." & FONTTYPE_FIGHT)
                Call SendData(ToIndex, UserIndex, 0, "||Ahora te encuentras envenenado." & FONTTYPE_FIGHT)
                End If
                'Quitamos del inv el item
                Call QuitarUserInvItem(UserIndex, Slot, 1)
                Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "TW" & SND_BEBER)
                
            Case 8 ' Capa élfica
                If UserList(UserIndex).flags.Invisible = 0 Then
                    UserList(UserIndex).flags.Invisible = 1
                    Call SendData(ToMap, 0, UserList(UserIndex).Pos.Map, "NOVER" & UserList(UserIndex).Char.CharIndex & ",1")
                    Call SendData(ToIndex, UserIndex, 0, "||Te has ocultado bajo la capa élfica." & FONTTYPE_FIGHT)
                End If
                'Quitamos del inv el item
                'Call QuitarUserInvItem(UserIndex, Slot, 1)
                'Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "TW" & SND_BEBER)
                   
            Case 9 ' Pocion blanca
                If UserList(UserIndex).flags.Paralizado = 1 Then
                    UserList(UserIndex).flags.Paralizado = 0
                    Call SendData(ToIndex, UserIndex, 0, "PARADOK")
                    Call SendData(ToIndex, UserIndex, 0, "||Has sido desparalizado." & FONTTYPE_INFO)
                End If
                'Quitamos del inv el item
                Call QuitarUserInvItem(UserIndex, Slot, 1)
                Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "TW" & SND_BEBER)
                
            Case 10 ' Pocion negra -- ceguera
                If UserList(UserIndex).flags.Ceguera = 1 Then
                    UserList(UserIndex).flags.Ceguera = 0
                    Call SendData(ToIndex, UserIndex, 0, "NSEGUE")
                    Call SendData(ToIndex, UserIndex, 0, "||Vuelves a ver todo con normalidad." & FONTTYPE_INFO)
                End If
                'Quitamos del inv el item
                Call QuitarUserInvItem(UserIndex, Slot, 1)
                Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "TW" & SND_BEBER)
                
            Case 11 ' Pocion rosa -- estupidez
                If UserList(UserIndex).flags.Estupidez = 1 Then
                    UserList(UserIndex).flags.Estupidez = 0
                    Call SendData(ToIndex, UserIndex, 0, "NESTUP")
                    Call SendData(ToIndex, UserIndex, 0, "||Los efectos de la estupidez desaparecen." & FONTTYPE_INFO)
                End If
                'Quitamos del inv el item
                Call QuitarUserInvItem(UserIndex, Slot, 1)
                Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "TW" & SND_BEBER)
            
            Case 12 'Corazones, restaura HP
                'Usa el item
                AddtoVar UserList(UserIndex).Stats.MinHP, RandomNumber(Obj.MinModificador, Obj.MaxModificador), UserList(UserIndex).Stats.MaxHP
                Call SendData(ToIndex, UserIndex, 0, "||Repones vida gracias al corazón de dragón." & FONTTYPE_INFO)
                
                'Quitamos del inv el item
                Call QuitarUserInvItem(UserIndex, Slot, 1)
                'Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "TW" & SND_BEBER)
                
            Case 13 'telep a mundo astral con anillo magico
                Call WarpUserChar(UserIndex, 103, 33, 28, True)
                Call QuitarUserInvItem(UserIndex, Slot, 1)
                Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "TW")
                
            Case 14 'Pipa hobbit
                If UCase$(UserList(UserIndex).Raza) = "HOBBIT" Then
                    Call AddtoVar(UserList(UserIndex).Stats.MinSta, Porcentaje(UserList(UserIndex).Stats.MaxSta, 5), UserList(UserIndex).Stats.MaxSta)
                    'Quitamos del inv el item
                    Call QuitarUserInvItem(UserIndex, Slot, 1)
                    Call SendData(ToIndex, UserIndex, 0, "||Te sientes con más energías después de fumar una buena hierba." & FONTTYPE_INFO)
                Else
                    Call SendData(ToIndex, UserIndex, 0, "||Las pipas solo son para Hobbits." & FONTTYPE_INFO)
                End If
            
            Case 15 'telep a Minas Tirith
                Call WarpUserChar(UserIndex, 55, 50, 50, True)
                Call QuitarUserInvItem(UserIndex, Slot, 1)
                Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "TW")
                
            Case 16 'telep a Hobbiton
                Call WarpUserChar(UserIndex, 5, 60, 60, True)
                Call QuitarUserInvItem(UserIndex, Slot, 1)
                Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "TW")
                
            Case 17 'telep a Lorien
                Call WarpUserChar(UserIndex, 28, 50, 50, True)
                Call QuitarUserInvItem(UserIndex, Slot, 1)
                Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "TW")
                
            Case 18 'telep a Harad
                Call WarpUserChar(UserIndex, 61, 60, 60, True)
                Call QuitarUserInvItem(UserIndex, Slot, 1)
                Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "TW")

            Case 19 'Vendas para curarte las heridas
                If UserList(UserIndex).flags.Desangrado > 0 Then
                    UserList(UserIndex).flags.Desangrado = 0
                    Call SendData(ToIndex, UserIndex, 0, "||Te has vendado las heridas. Has dejado de sangrar." & FONTTYPE_INFO)
                End If
                'Quitamos del inv el item
                Call QuitarUserInvItem(UserIndex, Slot, 1)
                'Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "TW" & SND_BEBER)
 'Orus
            Case 20 'Da puntos de hazaña
                UserList(UserIndex).Stats.PuntosH = UserList(UserIndex).Stats.PuntosH + 1
                Call SendData(ToIndex, UserIndex, 0, "||Te ha sido otorgado 1 punto de hazaña." & FONTTYPE_PUNTOSH)
                Call SendData(ToIndex, UserIndex, 0, "||Lo que suma un total de " & UserList(UserIndex).Stats.PuntosH & " puntos de hazaña." & FONTTYPE_PUNTOSH)
                Call SaveUser(UserIndex, CharPath & UCase$(UserList(UserIndex).Name) & ".chr")

                'Quitamos del inv el item y actualizamos el inventario
                Call QuitarUserInvItem(UserIndex, Slot, 1)
                Call UpdateUserInv(True, UserIndex, 0)
                'Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "TW" & SND_BEBER)
            
            Case 21 'telep a Rivendel
                Call WarpUserChar(UserIndex, 62, 50, 50, True)
                Call QuitarUserInvItem(UserIndex, Slot, 1)
                Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "TW")
                
            Case 22 'telep al Sagrario
                Call WarpUserChar(UserIndex, 77, 67, 57, True)
                Call QuitarUserInvItem(UserIndex, Slot, 1)
                Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "TW")
                
            Case 23 'telep a Minas Morgul
                Call WarpUserChar(UserIndex, 57, 50, 50, True)
                Call QuitarUserInvItem(UserIndex, Slot, 1)
                Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "TW")
                
            Case 24 'telep a Ciudad del lago
                Call WarpUserChar(UserIndex, 128, 60, 60, True)
                Call QuitarUserInvItem(UserIndex, Slot, 1)
                Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "TW")
                
            Case 25 'Da puntos de Sabiduria
                If UserList(UserIndex).Stats.PuntosS < 9 Then
                    UserList(UserIndex).Stats.PuntosS = UserList(UserIndex).Stats.PuntosS + 1
                    Call SendData(ToIndex, UserIndex, 0, "||¡¡Enhorabuena has ganado un punto de sabiduría!!" & FONTTYPE_INFO)
                    Call QuitarUserInvItem(UserIndex, Slot, 1)
                    Call UpdateUserInv(UserIndex, Slot, 0)
                Else
                    UserList(UserIndex).Stats.PuntosS = 0
                    UserList(UserIndex).Stats.PuntosH = UserList(UserIndex).Stats.PuntosH + 1
                    Call SendData(ToIndex, UserIndex, 0, "||¡¡Enhorabuena has ganado un punto de sabiduría!!" & FONTTYPE_INFO)
                    Call SendData(ToIndex, UserIndex, 0, "||Te ha sido otorgado 1 punto de hazaña." & FONTTYPE_PUNTOSH)
                    Call SendData(ToIndex, UserIndex, 0, "||Lo que suma un total de " & UserList(UserIndex).Stats.PuntosH & " puntos de hazaña." & FONTTYPE_PUNTOSH)
                    Call QuitarUserInvItem(UserIndex, Slot, 1)
                    Call SaveUser(UserIndex, CharPath & UCase$(UserList(UserIndex).Name) & ".chr")
                    Call UpdateUserInv(UserIndex, Slot, 0)
                End If
                
            Case 26 'Invocación Criatura Istar enajenado
                Call SpawnNpc(619, UserList(UserIndex).Pos, True, False)
                Call QuitarUserInvItem(UserIndex, Slot, 1)
                Call UpdateUserInv(True, UserIndex, 0)
                
            Case 27 ' Capa élfica Ladrón
                If UCase$(UserList(UserIndex).Clase) = "LADRÓN" Then
                      If UserList(UserIndex).flags.Invisible = 0 Then
                              UserList(UserIndex).flags.Invisible = 1
                                Call SendData(ToMap, 0, UserList(UserIndex).Pos.Map, "NOVER" & UserList(UserIndex).Char.CharIndex & ",1")
                                Call SendData(ToIndex, UserIndex, 0, "||Te has ocultado bajo la capa élfica del ladrón." & FONTTYPE_FIGHT)
                         End If
                  Else
                        Call SendData(ToIndex, UserIndex, 0, "||No te puedes ocultar bajo esta capa élfica." & FONTTYPE_FIGHT)
                End If
                
            Case 28 'telep SOS
                 If UserList(UserIndex).Pos.Map = Prision.Map Then
                           Call SendData(ToIndex, UserIndex, 0, "||Tienes que cumplir la pena para poder regresar." & FONTTYPE_INFO)
               
                    ElseIf UserList(UserIndex).flags.Muerto = 0 Then
                           Call SendData(ToIndex, UserIndex, 0, "||¡¡Estas Vivo!! Vuelve a intentarlo estando muerto ." & FONTTYPE_INFO)
                           
                     Else
                           Call WarpUserChar(UserIndex, 2, 34, 34, True)
                           Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "TW")
            End If
                
            Case 29 'Invocación Criatura Oso Pardo
                Call SpawnNpc(538, UserList(UserIndex).Pos, True, False)
                Call QuitarUserInvItem(UserIndex, Slot, 1)
                Call UpdateUserInv(True, UserIndex, 0)
                
            Case 30 'Invocación Criatura Lobo
                Call SpawnNpc(544, UserList(UserIndex).Pos, True, False)
                Call QuitarUserInvItem(UserIndex, Slot, 1)
                Call UpdateUserInv(True, UserIndex, 0)
                
            Case 31 'Invocación Criatura Tigre
                Call SpawnNpc(96, UserList(UserIndex).Pos, True, False)
                Call QuitarUserInvItem(UserIndex, Slot, 1)
                Call UpdateUserInv(True, UserIndex, 0)
                
            Case 32 'Invocación Criatura Lobo Polar
                Call SpawnNpc(594, UserList(UserIndex).Pos, True, False)
                Call QuitarUserInvItem(UserIndex, Slot, 1)
                Call UpdateUserInv(True, UserIndex, 0)
                
            Case 33 'Invocación Criatura Oso Polar
                Call SpawnNpc(592, UserList(UserIndex).Pos, True, False)
                Call QuitarUserInvItem(UserIndex, Slot, 1)
                Call UpdateUserInv(True, UserIndex, 0)
                
            Case 34 'Invocación Criatura Tortuga
                Call SpawnNpc(539, UserList(UserIndex).Pos, True, False)
                Call QuitarUserInvItem(UserIndex, Slot, 1)
                Call UpdateUserInv(True, UserIndex, 0)
                
            Case 35 'Da 5 puntos de hazaña
                UserList(UserIndex).Stats.PuntosH = UserList(UserIndex).Stats.PuntosH + 5
                Call SendData(ToIndex, UserIndex, 0, "||Te han sido otorgados 5 puntos de hazaña." & FONTTYPE_PUNTOSH)
                Call SendData(ToIndex, UserIndex, 0, "||Lo que suma un total de " & UserList(UserIndex).Stats.PuntosH & " puntos de hazaña." & FONTTYPE_PUNTOSH)
                Call QuitarUserInvItem(UserIndex, Slot, 1)
                Call SaveUser(UserIndex, CharPath & UCase$(UserList(UserIndex).Name) & ".chr")
                Call UpdateUserInv(UserIndex, Slot, 0)
                
            Case 36 'Da 10 puntos de hazaña
                UserList(UserIndex).Stats.PuntosH = UserList(UserIndex).Stats.PuntosH + 10
                Call SendData(ToIndex, UserIndex, 0, "||Te han sido otorgados 10 puntos de hazaña." & FONTTYPE_PUNTOSH)
                Call SendData(ToIndex, UserIndex, 0, "||Lo que suma un total de " & UserList(UserIndex).Stats.PuntosH & " puntos de hazaña." & FONTTYPE_PUNTOSH)
                Call QuitarUserInvItem(UserIndex, Slot, 1)
                Call SaveUser(UserIndex, CharPath & UCase$(UserList(UserIndex).Name) & ".chr")
                Call UpdateUserInv(UserIndex, Slot, 0)
                
            Case 37 'Da 15 puntos de hazaña
                UserList(UserIndex).Stats.PuntosH = UserList(UserIndex).Stats.PuntosH + 15
                Call SendData(ToIndex, UserIndex, 0, "||Te han sido otorgados 15 puntos de hazaña." & FONTTYPE_PUNTOSH)
                Call SendData(ToIndex, UserIndex, 0, "||Lo que suma un total de " & UserList(UserIndex).Stats.PuntosH & " puntos de hazaña." & FONTTYPE_PUNTOSH)
                Call QuitarUserInvItem(UserIndex, Slot, 1)
                Call SaveUser(UserIndex, CharPath & UCase$(UserList(UserIndex).Name) & ".chr")
                Call UpdateUserInv(UserIndex, Slot, 0)
                
            Case 38 'Da 20 puntos de hazaña
                UserList(UserIndex).Stats.PuntosH = UserList(UserIndex).Stats.PuntosH + 20
                Call SendData(ToIndex, UserIndex, 0, "||Te han sido otorgados 20 puntos de hazaña." & FONTTYPE_PUNTOSH)
                Call SendData(ToIndex, UserIndex, 0, "||Lo que suma un total de " & UserList(UserIndex).Stats.PuntosH & " puntos de hazaña." & FONTTYPE_PUNTOSH)
                Call QuitarUserInvItem(UserIndex, Slot, 1)
                Call SaveUser(UserIndex, CharPath & UCase$(UserList(UserIndex).Name) & ".chr")
                Call UpdateUserInv(UserIndex, Slot, 0)
                
            Case 39 'Da 25 puntos de hazaña
                UserList(UserIndex).Stats.PuntosH = UserList(UserIndex).Stats.PuntosH + 25
                Call SendData(ToIndex, UserIndex, 0, "||Te han sido otorgados 25 puntos de hazaña." & FONTTYPE_PUNTOSH)
                Call SendData(ToIndex, UserIndex, 0, "||Lo que suma un total de " & UserList(UserIndex).Stats.PuntosH & " puntos de hazaña." & FONTTYPE_PUNTOSH)
                Call QuitarUserInvItem(UserIndex, Slot, 1)
                Call SaveUser(UserIndex, CharPath & UCase$(UserList(UserIndex).Name) & ".chr")
                Call UpdateUserInv(UserIndex, Slot, 0)
                
            Case 40 'Añade +1 ciudadanos muertos
                Call AddtoVar(UserList(UserIndex).Stats.UsuariosMatados, 1, 31000)
                Call AddtoVar(UserList(UserIndex).Faccion.CiudadanosMatados, 1, 65000)
                    If UserList(UserIndex).Faccion.CiudadanosMatados > MAXUSERMATADOS Then
                       UserList(UserIndex).Faccion.CiudadanosMatados = 0
                       UserList(UserIndex).Faccion.RecompensasCaos = 0
                    End If
                Call SendData(ToIndex, UserIndex, 0, "||¡¡Enhorabuena has añadido 1 ciudadano más a tu lista de muertes!!" & FONTTYPE_INFO)
                Call QuitarUserInvItem(UserIndex, Slot, 1)
                Call UpdateUserInv(UserIndex, Slot, 0)
                Call VolverCriminal(UserIndex)
                Call AddtoVar(UserList(UserIndex).Reputacion.AsesinoRep, 20000, MAXREP)
                Call SaveUser(UserIndex, CharPath & UCase$(UserList(UserIndex).Name) & ".chr")
                
            Case 41 'Añade +3 ciudadanos muertos
                Call AddtoVar(UserList(UserIndex).Stats.UsuariosMatados, 3, 31000)
                Call AddtoVar(UserList(UserIndex).Faccion.CiudadanosMatados, 3, 65000)
                    If UserList(UserIndex).Faccion.CiudadanosMatados > MAXUSERMATADOS Then
                       UserList(UserIndex).Faccion.CiudadanosMatados = 0
                       UserList(UserIndex).Faccion.RecompensasCaos = 0
                    End If
                Call SendData(ToIndex, UserIndex, 0, "||¡¡Enhorabuena has añadido 3 ciudadanos más a tu lista de muertes!!" & FONTTYPE_INFO)
                Call QuitarUserInvItem(UserIndex, Slot, 1)
                Call UpdateUserInv(UserIndex, Slot, 0)
                Call VolverCriminal(UserIndex)
                Call AddtoVar(UserList(UserIndex).Reputacion.AsesinoRep, 60000, MAXREP)
                Call SaveUser(UserIndex, CharPath & UCase$(UserList(UserIndex).Name) & ".chr")
                               
            Case 42 'Añade +5 ciudadanos muertos
                Call AddtoVar(UserList(UserIndex).Stats.UsuariosMatados, 5, 31000)
                Call AddtoVar(UserList(UserIndex).Faccion.CiudadanosMatados, 5, 65000)
                    If UserList(UserIndex).Faccion.CiudadanosMatados > MAXUSERMATADOS Then
                       UserList(UserIndex).Faccion.CiudadanosMatados = 0
                       UserList(UserIndex).Faccion.RecompensasCaos = 0
                    End If
                Call SendData(ToIndex, UserIndex, 0, "||¡¡Enhorabuena has añadido 5 ciudadanos más a tu lista de muertes!!" & FONTTYPE_INFO)
                Call QuitarUserInvItem(UserIndex, Slot, 1)
                Call UpdateUserInv(UserIndex, Slot, 0)
                Call VolverCriminal(UserIndex)
                Call AddtoVar(UserList(UserIndex).Reputacion.AsesinoRep, 100000, MAXREP)
                Call SaveUser(UserIndex, CharPath & UCase$(UserList(UserIndex).Name) & ".chr")
                               
            Case 43 'Añade +1 criminales muertos
                 Call AddtoVar(UserList(UserIndex).Stats.UsuariosMatados, 1, 31000)
                 Call AddtoVar(UserList(UserIndex).Faccion.CriminalesMatados, 1, 65000)
                    If UserList(UserIndex).Faccion.CriminalesMatados > MAXUSERMATADOS Then
                       UserList(UserIndex).Faccion.CriminalesMatados = 0
                       UserList(UserIndex).Faccion.RecompensasReal = 0
                End If
                Call SendData(ToIndex, UserIndex, 0, "||¡¡Enhorabuena has añadido 1 criminal más a tu lista de muertes!!" & FONTTYPE_INFO)
                Call QuitarUserInvItem(UserIndex, Slot, 1)
                Call UpdateUserInv(UserIndex, Slot, 0)
                    If Criminal(UserIndex) Then
                        Call VolverCriminal(UserIndex)
                        Call AddtoVar(UserList(UserIndex).Reputacion.AsesinoRep, 20000, MAXREP)
                        Else
                        Call AddtoVar(UserList(UserIndex).Reputacion.NobleRep, 20000, MAXREP)
                    End If
                Call SaveUser(UserIndex, CharPath & UCase$(UserList(UserIndex).Name) & ".chr")
                
            Case 44 'Añade +3 criminales muertos
                Call AddtoVar(UserList(UserIndex).Stats.UsuariosMatados, 3, 31000)
                Call AddtoVar(UserList(UserIndex).Faccion.CriminalesMatados, 3, 65000)
                    If UserList(UserIndex).Faccion.CriminalesMatados > MAXUSERMATADOS Then
                       UserList(UserIndex).Faccion.CriminalesMatados = 0
                       UserList(UserIndex).Faccion.RecompensasReal = 0
                    End If
                Call SendData(ToIndex, UserIndex, 0, "||¡¡Enhorabuena has añadido 3 criminales más a tu lista de muertes!!" & FONTTYPE_INFO)
                Call QuitarUserInvItem(UserIndex, Slot, 1)
                Call UpdateUserInv(UserIndex, Slot, 0)
                    If Criminal(UserIndex) Then
                        Call VolverCriminal(UserIndex)
                        Call AddtoVar(UserList(UserIndex).Reputacion.AsesinoRep, 60000, MAXREP)
                        Else
                        Call AddtoVar(UserList(UserIndex).Reputacion.NobleRep, 60000, MAXREP)
                    End If
                Call SaveUser(UserIndex, CharPath & UCase$(UserList(UserIndex).Name) & ".chr")
                             
            Case 45 'Añade +5 criminales muertos
                Call AddtoVar(UserList(UserIndex).Stats.UsuariosMatados, 5, 31000)
                Call AddtoVar(UserList(UserIndex).Faccion.CriminalesMatados, 5, 65000)
                    If UserList(UserIndex).Faccion.CriminalesMatados > MAXUSERMATADOS Then
                       UserList(UserIndex).Faccion.CriminalesMatados = 0
                       UserList(UserIndex).Faccion.RecompensasReal = 0
                    End If
                Call SendData(ToIndex, UserIndex, 0, "||¡¡Enhorabuena has añadido 5 criminales más a tu lista de muertes!!" & FONTTYPE_INFO)
                Call QuitarUserInvItem(UserIndex, Slot, 1)
                Call UpdateUserInv(UserIndex, Slot, 0)
                    If Criminal(UserIndex) Then
                        Call VolverCriminal(UserIndex)
                        Call AddtoVar(UserList(UserIndex).Reputacion.AsesinoRep, 100000, MAXREP)
                        Else
                        Call AddtoVar(UserList(UserIndex).Reputacion.NobleRep, 100000, MAXREP)
                    End If
                Call SaveUser(UserIndex, CharPath & UCase$(UserList(UserIndex).Name) & ".chr")
                
            Case 46 'telep Intermundia
                     If UserList(UserIndex).Pos.Map = Prision.Map And UserList(UserIndex).flags.Privilegios < 1 Then
                           Call SendData(ToIndex, UserIndex, 0, "||Tienes que cumplir la pena para poder irte." & FONTTYPE_WARNING)
                           
                           ElseIf Not UserList(UserIndex).Stats.MinSue = 120 Then
                             Call SendData(ToIndex, UserIndex, 0, "||Necesitas dormir para poder usar este objeto." & FONTTYPE_WARNING)
               
                           ElseIf UserList(UserIndex).flags.Muerto = 1 And UserList(UserIndex).flags.Privilegios < 1 Then
                             Call SendData(ToIndex, UserIndex, 0, "||¡¡Estas Muerto!! Vuelve a intentarlo estando vivo ." & FONTTYPE_WARNING)
                             
                           ElseIf (UserList(UserIndex).flags.Dormido) And UserList(UserIndex).flags.Privilegios < 1 Then
                              Call SendData(ToIndex, UserIndex, 0, "||!!No puedes irte estando dormido!!." & FONTTYPE_WARNING)

                           ElseIf (UserList(UserIndex).flags.Paralizado) And UserList(UserIndex).flags.Privilegios < 1 Then
                             Call SendData(ToIndex, UserIndex, 0, "||!!No puedes irte estando paralizado!!." & FONTTYPE_WARNING)
        
                          ElseIf (UserList(UserIndex).flags.Ceguera) And UserList(UserIndex).flags.Privilegios < 1 Then
                            Call SendData(ToIndex, UserIndex, 0, "||!!No puedes irte estando cegado!!." & FONTTYPE_WARNING)
 
                         ElseIf (UserList(UserIndex).flags.Estupidez) And UserList(UserIndex).flags.Privilegios < 1 Then
                            Call SendData(ToIndex, UserIndex, 0, "||!!No puedes irte estando estupidizado!!." & FONTTYPE_WARNING)
                             
                         Else
                            Call WarpUserChar(UserIndex, 316, 47, 72, True)
                            Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "TW")
                            
                            If RandomNumber(1, 100) < 20 Then
                                Call SendData(ToIndex, UserIndex, 0, "||!!Miras tu mano y compruebas aliviado que aun conservas tu Gema Oscura!!." & FONTTYPE_WARNING)
                             Else
                                Call QuitarUserInvItem(UserIndex, Slot, 1)
                                Call SendData(ToIndex, UserIndex, 0, "||!!Has perdido la Gema Oscura!!." & FONTTYPE_FIGHT)
                            End If
                            
                            UserList(UserIndex).Stats.MinSta = 0
                            UserList(UserIndex).Stats.MinHam = 0
                            UserList(UserIndex).Stats.MinAGU = 0
                            UserList(UserIndex).flags.Hambre = 1
                            UserList(UserIndex).flags.Sed = 1
                            Call EnviarHambreYsed(UserIndex)
                            
                            
                      End If
 '/Orus
 
       End Select
        
     Case OBJTYPE_BEBIDA
    
        If UserList(UserIndex).flags.Muerto = 1 Then
            Call SendData(ToIndex, UserIndex, 0, "||¡¡Estás muerto!! Sólo puedes usar objetos cuando estás vivo. " & FONTTYPE_INFO)
            Exit Sub
        End If
        AddtoVar UserList(UserIndex).Stats.MinAGU, Obj.MinSed, UserList(UserIndex).Stats.MaxAGU
        UserList(UserIndex).flags.Sed = 0
        Call EnviarHambreYsed(UserIndex)
        
        'Quitamos del inv el item
        Call QuitarUserInvItem(UserIndex, Slot, 1)
        
        Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "TW" & SND_BEBER)
        
    
    Case OBJTYPE_LLAVES
        
        If UserList(UserIndex).flags.Muerto = 1 Then
            Call SendData(ToIndex, UserIndex, 0, "||¡¡Estás muerto!! Sólo puedes usar objetos cuando estás vivo. " & FONTTYPE_INFO)
            Exit Sub
        End If
        
        If UserList(UserIndex).flags.TargetObj = 0 Then Exit Sub
        TargObj = ObjData(UserList(UserIndex).flags.TargetObj)
        '¿El objeto clickeado es una puerta?
        If TargObj.ObjType = OBJTYPE_PUERTAS Then
            '¿Esta cerrada?
            If TargObj.Cerrada = 1 Then
                  '¿Cerrada con llave?
                  If TargObj.Llave > 0 Then
                     If TargObj.Clave = Obj.Clave Then
         
                        MapData(UserList(UserIndex).flags.TargetObjMap, UserList(UserIndex).flags.TargetObjX, UserList(UserIndex).flags.TargetObjY).OBJInfo.ObjIndex _
                        = ObjData(MapData(UserList(UserIndex).flags.TargetObjMap, UserList(UserIndex).flags.TargetObjX, UserList(UserIndex).flags.TargetObjY).OBJInfo.ObjIndex).IndexCerrada
                        UserList(UserIndex).flags.TargetObj = MapData(UserList(UserIndex).flags.TargetObjMap, UserList(UserIndex).flags.TargetObjX, UserList(UserIndex).flags.TargetObjY).OBJInfo.ObjIndex
                        Call SendData(ToIndex, UserIndex, 0, "||Has abierto la puerta." & FONTTYPE_INFO)
                        Exit Sub
                     Else
                        Call SendData(ToIndex, UserIndex, 0, "||La llave no sirve." & FONTTYPE_INFO)
                        Exit Sub
                     End If
                  Else
                     If TargObj.Clave = Obj.Clave Then
                        MapData(UserList(UserIndex).flags.TargetObjMap, UserList(UserIndex).flags.TargetObjX, UserList(UserIndex).flags.TargetObjY).OBJInfo.ObjIndex _
                        = ObjData(MapData(UserList(UserIndex).flags.TargetObjMap, UserList(UserIndex).flags.TargetObjX, UserList(UserIndex).flags.TargetObjY).OBJInfo.ObjIndex).IndexCerradaLlave
                        Call SendData(ToIndex, UserIndex, 0, "||Has cerrado con llave la puerta." & FONTTYPE_INFO)
                        UserList(UserIndex).flags.TargetObj = MapData(UserList(UserIndex).flags.TargetObjMap, UserList(UserIndex).flags.TargetObjX, UserList(UserIndex).flags.TargetObjY).OBJInfo.ObjIndex
                        Exit Sub
                     Else
                        Call SendData(ToIndex, UserIndex, 0, "||La llave no sirve." & FONTTYPE_INFO)
                        Exit Sub
                     End If
                  End If
            Else
                  Call SendData(ToIndex, UserIndex, 0, "||No esta cerrada." & FONTTYPE_INFO)
                  Exit Sub
            End If
            
        End If
    
        Case OBJTYPE_BOTELLAVACIA
            If UserList(UserIndex).flags.Muerto = 1 Then
                Call SendData(ToIndex, UserIndex, 0, "||¡¡Estás muerto!! Sólo puedes usar objetos cuando estás vivo. " & FONTTYPE_INFO)
                Exit Sub
            End If
            'volver paca
            If Not HayAgua(UserList(UserIndex).Pos.Map, UserList(UserIndex).flags.TargetX, UserList(UserIndex).flags.TargetY) Or _
            (UserList(UserIndex).flags.TargetObj <> OBJTYPE_FUENTE) Then
                Call SendData(ToIndex, UserIndex, 0, "||No hay agua allí." & FONTTYPE_INFO)
                Exit Sub
            End If
            MiObj.Amount = 1
            MiObj.ObjIndex = ObjData(UserList(UserIndex).Invent.Object(Slot).ObjIndex).IndexAbierta
            Call QuitarUserInvItem(UserIndex, Slot, 1)
            If Not MeterItemEnInventario(UserIndex, MiObj) Then
                Call TirarItemAlPiso(UserList(UserIndex).Pos, MiObj)
            End If
            
            
        Case OBJTYPE_BOTELLALLENA
            If UserList(UserIndex).flags.Muerto = 1 Then
                Call SendData(ToIndex, UserIndex, 0, "||¡¡Estás muerto!! Sólo puedes usar objetos cuando estás vivo. " & FONTTYPE_INFO)
                Exit Sub
            End If
            AddtoVar UserList(UserIndex).Stats.MinAGU, Obj.MinSed, UserList(UserIndex).Stats.MaxAGU
            UserList(UserIndex).flags.Sed = 0
            Call EnviarHambreYsed(UserIndex)
            MiObj.Amount = 1
            MiObj.ObjIndex = ObjData(UserList(UserIndex).Invent.Object(Slot).ObjIndex).IndexCerrada
            Call QuitarUserInvItem(UserIndex, Slot, 1)
            If Not MeterItemEnInventario(UserIndex, MiObj) Then
                Call TirarItemAlPiso(UserList(UserIndex).Pos, MiObj)
            End If
            
            
        Case OBJTYPE_HERRAMIENTAS
            
            If UserList(UserIndex).flags.Muerto = 1 Then
                Call SendData(ToIndex, UserIndex, 0, "||¡¡Estás muerto!! Sólo puedes usar objetos cuando estás vivo. " & FONTTYPE_INFO)
                Exit Sub
            End If
            If Not UserList(UserIndex).Stats.MinSta > 0 Then
                Call SendData(ToIndex, UserIndex, 0, "||Estás demasiado cansado" & FONTTYPE_INFO)
                Exit Sub
            End If
            
            If UserList(UserIndex).Invent.Object(Slot).Equipped = 0 Then
                Call SendData(ToIndex, UserIndex, 0, "||Antes de usar la herramienta deberías equipártela." & FONTTYPE_INFO)
                Exit Sub
            End If
            
            Call AddtoVar(UserList(UserIndex).Reputacion.PlebeRep, vlProleta, MAXREP)
            
            Select Case ObjIndex
                Case OBJTYPE_CAÑA
                    Call SendData(ToIndex, UserIndex, 0, "T01" & Pesca)
                Case HACHA_LEÑADOR
                    Call SendData(ToIndex, UserIndex, 0, "T01" & Talar)
                Case PIQUETE_MINERO
                    Call SendData(ToIndex, UserIndex, 0, "T01" & Mineria)
                Case MARTILLO_HERRERO
                    Call SendData(ToIndex, UserIndex, 0, "T01" & Herreria)
                Case SERRUCHO_CARPINTERO
                    Call EnivarObjConstruibles(UserIndex)
                    Call SendData(ToIndex, UserIndex, 0, "SFC")

            End Select
        
        Case OBJTYPE_PERGAMINOS
            If UserList(UserIndex).flags.Muerto = 1 Then
                Call SendData(ToIndex, UserIndex, 0, "||¡¡Estás muerto!! Sólo puedes usar objetos cuando estás vivo. " & FONTTYPE_INFO)
                Exit Sub
            End If
            
            If UserList(UserIndex).flags.Hambre = 0 And _
               UserList(UserIndex).flags.Sed = 0 Then
                Call AgregarHechizo(UserIndex, Slot)
                
            Else
               Call SendData(ToIndex, UserIndex, 0, "||Estás demasiado hambriento y sediento." & FONTTYPE_INFO)
            End If
       
       Case OBJTYPE_MINERALES
           If UserList(UserIndex).flags.Muerto = 1 Then
                Call SendData(ToIndex, UserIndex, 0, "||¡¡Estás muerto!! Sólo puedes usar objetos cuando estás vivo. " & FONTTYPE_INFO)
                Exit Sub
           End If
           Call SendData(ToIndex, UserIndex, 0, "T01" & FundirMetal)
       
       Case OBJTYPE_INSTRUMENTOS
            If UserList(UserIndex).flags.Muerto = 1 Then
                Call SendData(ToIndex, UserIndex, 0, "||¡¡Estás muerto!! Sólo puedes usar objetos cuando estás vivo. " & FONTTYPE_INFO)
                Exit Sub
            End If
            Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "TW" & Obj.Snd1)
            
            '<<<<<<<<<<<< Cuerno de Gondor >>>>>>>>>>>>>>
            'If Obj.Snd1 = 52 Then
            '    For i = 1 To LastUser
            '        Call SendData(ToIndex, i, 0, "||¡¡Atención!! " & UserList(UserIndex).Name & " está haciendo sonar el Cuerno de Gondor en el mapa " & UserList(UserIndex).Pos.Map & FONTTYPE_CUERNO)
            '    Next i
            'End If
            '<<<<<<<<<<<< Cuerno de Gondor >>>>>>>>>>>>>>
       
       Case OBJTYPE_BARCOS
       
        If Not NivelPuedeUsarItem(UserIndex, ObjIndex) Then
            Call SendData(ToIndex, UserIndex, 0, "||Debes ser nivel " & ObjData(ObjIndex).Nivel & " al menos para equipar este objeto. " & FONTTYPE_FIGHT)
            Exit Sub
        End If
       
        If ((LegalPos(UserList(UserIndex).Pos.Map, UserList(UserIndex).Pos.x - 1, UserList(UserIndex).Pos.y, True) Or _
            LegalPos(UserList(UserIndex).Pos.Map, UserList(UserIndex).Pos.x, UserList(UserIndex).Pos.y - 1, True) Or _
            LegalPos(UserList(UserIndex).Pos.Map, UserList(UserIndex).Pos.x + 1, UserList(UserIndex).Pos.y, True) Or _
            LegalPos(UserList(UserIndex).Pos.Map, UserList(UserIndex).Pos.x, UserList(UserIndex).Pos.y + 1, True)) And _
            UserList(UserIndex).flags.Navegando = 0) _
            Or UserList(UserIndex).flags.Navegando = 1 Then
           UserList(UserIndex).Invent.BarcoObjIndex = UserList(UserIndex).Invent.Object(Slot).ObjIndex
           UserList(UserIndex).Invent.BarcoSlot = Slot
           Call DoNavega(UserIndex, Obj)
        Else
            Call SendData(ToIndex, UserIndex, 0, "||¡Debes estar junto al agua para usar el barco!" & FONTTYPE_INFO)
        End If
        
        Case OBJTYPE_MONTURA
            If CheckRazaUsaRopa(UserIndex, UserList(UserIndex).Invent.Object(Slot).ObjIndex) Then
            
            If UserList(UserIndex).flags.Muerto = 1 Then
                Call SendData(ToIndex, UserIndex, 0, "||¡Los muertos no pueden montar!" & FONTTYPE_INFO)
                Exit Sub
            End If
            
            If Not NivelPuedeUsarItem(UserIndex, ObjIndex) Then
                Call SendData(ToIndex, UserIndex, 0, "||Debes ser nivel " & ObjData(ObjIndex).Nivel & " al menos para usar esta montura. " & FONTTYPE_FIGHT)
                Exit Sub
            End If
            
            UserList(UserIndex).Invent.MonturaObjIndex = UserList(UserIndex).Invent.Object(Slot).ObjIndex
            UserList(UserIndex).Invent.MonturaSlot = Slot
            Call DoMontar(UserIndex, Obj)
            
            End If
        
        'Case OBJTYPE_ARMOUR
        '<<<<<<<<<<<<<<<<<<<<< mirar
            'If ObjIndex = 576 Then
            
                'UserList(UserIndex).Char.Body = ObjData(UserList(UserIndex).Invent.ArmourEqpObjIndex).Ropaje
                'UserList(UserIndex).Char.Head = UserList(UserIndex).OrigChar.Head
                'UserList(UserIndex).Char.WeaponAnim = NingunArma
                'UserList(UserIndex).Char.ShieldAnim = NingunEscudo
                'If UserList(UserIndex).Invent.CascoEqpObjIndex > 0 Then _
                    'UserList(UserIndex).Char.CascoAnim = ObjData(UserList(UserIndex).Invent.CascoEqpObjIndex).CascoAnim
                
                'Call ChangeUserChar(ToMap, 0, UserList(UserIndex).Pos.Map, UserIndex, UserList(UserIndex).Char.Body, UserList(UserIndex).Char.Head, UserList(UserIndex).Char.Heading, UserList(UserIndex).Char.WeaponAnim, UserList(UserIndex).Char.ShieldAnim, UserList(UserIndex).Char.CascoAnim)

                
            'End If
'[Leandro]
  Case OBJTYPE_CUERNOS

        If UserList(UserIndex).flags.Muerto = 1 Then
            Call SendData(ToIndex, UserIndex, 0, "||Estas Muerto, solo puedes usar el cuerno cuando estas vivo." & FONTTYPE_INFO)
            Exit Sub
        End If

        UserList(UserIndex).flags.TipoCuerno = True
        UserList(UserIndex).flags.TipoCuerno = Obj.TipoCuerno
        
        Select Case UserList(UserIndex).flags.TipoCuerno
        
            Case 1 'Cuerno Gondor
                For i = 1 To LastUser
                    Call SendData(ToIndex, i, 0, "||¡¡Atención!! " & UserList(UserIndex).Name & " está haciendo sonar el Cuerno de Gondor en el mapa " & UserList(UserIndex).Pos.Map & FONTTYPE_CUERNO)
                    Call SendData(ToIndex, i, 0, "TW" & SND_CUERNO)
                Next i


            Case 2 'Cuerno Clan
                'Call SendData(ToIndex, ToGuildMembers, 0, "||¡¡Atención!! & Userlist(UserIndex).name & está haciendo sonar el cuerno en el mapa " & UserList(UserIndex).Pos.Map & FONTTYPE_CUERNO)
                For i = 1 To LastUser
                    If UserList(UserIndex).GuildInfo.GuildName <> " " And UserList(UserIndex).GuildInfo.GuildName = UserList(i).GuildInfo.GuildName Then
                        Call SendData(ToIndex, i, 0, "||¡¡Atención!! " & UserList(UserIndex).Name & " está haciendo sonar el cuerno en el mapa " & UserList(UserIndex).Pos.Map & FONTTYPE_CUERNO)
                        Call SendData(ToIndex, i, 0, "TW" & SND_CUERNO)
                    End If
                Next i
                
            Case 3 'cuerno de armada
                For i = 1 To LastUser
                    If UserList(UserIndex).Faccion.ArmadaReal = 1 And UserList(i).Faccion.ArmadaReal = 1 Then
                        Call SendData(ToIndex, i, 0, "||¡¡Atención!! " & UserList(UserIndex).Name & " está haciendo sonar el cuerno de Rohan en el mapa " & UserList(UserIndex).Pos.Map & FONTTYPE_CUERNO)
                        Call SendData(ToIndex, i, 0, "TW" & SND_CUERNO)
                    ElseIf UserList(UserIndex).Faccion.FuerzasCaos = 1 And UserList(i).Faccion.FuerzasCaos = 1 Then
                        Call SendData(ToIndex, i, 0, "||¡¡Atención!! " & UserList(UserIndex).Name & " está haciendo sonar el cuerno de Harad en el mapa " & UserList(UserIndex).Pos.Map & FONTTYPE_CUERNO)
                        Call SendData(ToIndex, i, 0, "TW" & SND_CUERNO)
                    End If
                Next i
                
        End Select
'[/Leandro]
           
    'CODIGO DE LOS ANILLOS
    
    Case OBJTYPE_ANILLOS
    
        'Probabilidad de perder el anillo
        If PerderAnillo(Obj.TipoAnillo) And UserList(UserIndex).flags.Nazgul = False And UserList(UserIndex).flags.AdminInvisible = 0 Then
            
             MiObj.ObjIndex = UserList(UserIndex).Invent.Object(Slot).ObjIndex
             MiObj.Amount = UserList(UserIndex).Invent.Object(Slot).Amount
             Call QuitarObjetos(UserList(UserIndex).Invent.Object(Slot).ObjIndex, UserList(UserIndex).Invent.Object(Slot).Amount, UserIndex)
             PosAnillo.Map = 106
             PosAnillo.x = 50
             PosAnillo.y = 50
             Call TirarItemAlPiso(PosAnillo, MiObj)
             Exit Sub
             
        End If

        If UserList(UserIndex).flags.Muerto = 1 Then
            Call SendData(ToIndex, UserIndex, 0, "||¡¡¡ESTAS MUERTO, NO PUEDES PONERTE ANILLOS!!!" & FONTTYPE_INFO)
            Exit Sub
        ElseIf UserList(UserIndex).Invent.Object(Slot).Equipped = 0 Then
            Call SendData(ToIndex, UserIndex, 0, "||Antes de usar el anillo deberías equipartelo." & FONTTYPE_INFO)
            Exit Sub
        Else
            UserList(UserIndex).flags.TipoAnillo = Obj.TipoAnillo
        End If
            
            Call UsarAnillos(UserList(UserIndex).flags.TipoAnillo, UserIndex)
            
            
End Select

'Actualiza
Call SendUserStatsBox(UserIndex)
Call UpdateUserInv(True, UserIndex, 0)

End Sub

Sub EnivarArmasConstruibles(ByVal UserIndex As Integer)

Dim i As Integer, cad$

For i = 1 To UBound(ArmasHerrero)
    If ObjData(ArmasHerrero(i)).SkHerreria <= UserList(UserIndex).Stats.UserSkills(Herreria) \ ModHerreriA(UserList(UserIndex).Clase) Then
        If ObjData(ArmasHerrero(i)).ObjType = OBJTYPE_WEAPON Then
            cad$ = cad$ & ObjData(ArmasHerrero(i)).Name & " (" & ObjData(ArmasHerrero(i)).MinHIT & "/" & ObjData(ArmasHerrero(i)).MaxHIT & ")" & "," & ArmasHerrero(i) & ","
        Else
            cad$ = cad$ & ObjData(ArmasHerrero(i)).Name & "," & ArmasHerrero(i) & ","
        End If
    End If
Next i

Call SendData(ToIndex, UserIndex, 0, "LAH" & cad$)

End Sub
 
Sub EnivarObjConstruibles(ByVal UserIndex As Integer)

Dim i As Integer, cad$

For i = 1 To UBound(ObjCarpintero)
    If ObjData(ObjCarpintero(i)).SkCarpinteria <= UserList(UserIndex).Stats.UserSkills(Carpinteria) / ModCarpinteria(UserList(UserIndex).Clase) Then _
        cad$ = cad$ & ObjData(ObjCarpintero(i)).Name & " (" & ObjData(ObjCarpintero(i)).Madera & ")" & "," & ObjCarpintero(i) & ","
Next i

Call SendData(ToIndex, UserIndex, 0, "OBR" & cad$)

End Sub

Sub EnivarArmadurasConstruibles(ByVal UserIndex As Integer)

Dim i As Integer, cad$

For i = 1 To UBound(ArmadurasHerrero)
    If ObjData(ArmadurasHerrero(i)).SkHerreria <= UserList(UserIndex).Stats.UserSkills(Herreria) / ModHerreriA(UserList(UserIndex).Clase) Then _
        cad$ = cad$ & ObjData(ArmadurasHerrero(i)).Name & " (" & ObjData(ArmadurasHerrero(i)).MinDef & "/" & ObjData(ArmadurasHerrero(i)).MaxDef & ")" & "," & ArmadurasHerrero(i) & ","
Next i

Call SendData(ToIndex, UserIndex, 0, "LAR" & cad$)

End Sub

                   

Sub TirarTodo(ByVal UserIndex As Integer)
On Error Resume Next

Call TirarTodosLosItems(UserIndex)
Call TirarOro(UserList(UserIndex).Stats.GLD, UserIndex)

End Sub

Public Function ItemSeCae(ByVal Index As Integer) As Boolean

ItemSeCae = ObjData(Index).Real <> 1 And _
            ObjData(Index).Caos <> 1 And _
            ObjData(Index).ObjType <> OBJTYPE_LLAVES And _
            ObjData(Index).ObjType <> OBJTYPE_BARCOS And _
            ObjData(Index).ObjType <> OBJTYPE_MONTURA And _
            ObjData(Index).GrhIndex <> 897 And _
            ObjData(Index).GrhIndex <> 874 And _
            ObjData(Index).GrhIndex <> 901 And _
            ObjData(Index).GrhIndex <> 952 And _
            ObjData(Index).NoCae <> 1


End Function

Sub TirarTodosLosItems(ByVal UserIndex As Integer)

'Call LogTarea("Sub TirarTodosLosItems")

Dim i As Byte
Dim NuevaPos As WorldPos
Dim MiObj As Obj
Dim ItemIndex As Integer

If UsoCarisma(UserIndex) Then
    'Call SendData(ToIndex, UserIndex, 0, "||Gracias a tu carisma no has perdido el inventario." & FONTTYPE_INFO)
    Exit Sub 'Perder los objetos o no
End If

For i = 1 To MAX_INVENTORY_SLOTS

  ItemIndex = UserList(UserIndex).Invent.Object(i).ObjIndex
  If ItemIndex > 0 Then
         If ItemSeCae(ItemIndex) Then
                NuevaPos.x = 0
                NuevaPos.y = 0
                Tilelibre UserList(UserIndex).Pos, NuevaPos
                If NuevaPos.x <> 0 And NuevaPos.y <> 0 Then
                    If MapData(NuevaPos.Map, NuevaPos.x, NuevaPos.y).OBJInfo.ObjIndex = 0 Then Call DropObj(UserIndex, i, MAX_INVENTORY_OBJS, NuevaPos.Map, NuevaPos.x, NuevaPos.y)
                End If
         End If
         
  End If
  
Next i

End Sub


Function ItemNewbie(ByVal ItemIndex As Integer) As Boolean

ItemNewbie = ObjData(ItemIndex).Newbie = 1

End Function

Sub TirarTodosLosItemsNoNewbies(ByVal UserIndex As Integer)
Dim i As Byte
Dim NuevaPos As WorldPos
Dim MiObj As Obj
Dim ItemIndex As Integer

For i = 1 To MAX_INVENTORY_SLOTS
  ItemIndex = UserList(UserIndex).Invent.Object(i).ObjIndex
  If ItemIndex > 0 Then
         If ItemSeCae(ItemIndex) And Not ItemNewbie(ItemIndex) Then
                NuevaPos.x = 0
                NuevaPos.y = 0
                Tilelibre UserList(UserIndex).Pos, NuevaPos
                If NuevaPos.x <> 0 And NuevaPos.y <> 0 Then
                    If MapData(NuevaPos.Map, NuevaPos.x, NuevaPos.y).OBJInfo.ObjIndex = 0 Then Call DropObj(UserIndex, i, MAX_INVENTORY_OBJS, NuevaPos.Map, NuevaPos.x, NuevaPos.y)
                End If
         End If
         
  End If
Next i

End Sub



