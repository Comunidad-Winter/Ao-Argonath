Attribute VB_Name = "ModBaul"
Option Explicit

'MODULO PROGRAMADO POR
'Manwe Sulimo

Sub IniciarDepositoBAUL(ByVal UserIndex As Integer)
On Error GoTo errhandler

'Hacemos un Update del inventario del usuario
Call UpdateUserInvBAUL(True, UserIndex, 0)
'Atcualizamos el dinero
Call SendUserStatsBox(UserIndex)
'Mostramos la ventana pa' comerciar y ver ladear la osamenta. jajaja
SendData ToIndex, UserIndex, 0, "INITBAUL"
UserList(UserIndex).flags.Comerciando = True

errhandler:

End Sub

Sub SendObjBAUL(UserIndex As Integer, Slot As Byte, Object As UserOBJ)

UserList(UserIndex).BaulInvent.Object(Slot) = Object

If Object.ObjIndex > 0 Then

    Call SendData(ToIndex, UserIndex, 0, "SBA" & Slot & "," & Object.ObjIndex & "," & ObjData(Object.ObjIndex).Name & "," & Object.Amount & "," & ObjData(Object.ObjIndex).GrhIndex & "," _
    & ObjData(Object.ObjIndex).ObjType & "," _
    & ObjData(Object.ObjIndex).MaxHIT & "," _
    & ObjData(Object.ObjIndex).MinHIT & "," _
    & ObjData(Object.ObjIndex).MaxDef)

Else

    Call SendData(ToIndex, UserIndex, 0, "SBA" & Slot & "," & "0" & "," & "(None)" & "," & "0" & "," & "0")

End If

End Sub

Sub UpdateUserInvBAUL(ByVal UpdateAll As Boolean, ByVal UserIndex As Integer, ByVal Slot As Byte)

Dim NullObj As UserOBJ
Dim LoopC As Byte

'Actualiza un solo slot
If Not UpdateAll Then

    'Actualiza el inventario
    If UserList(UserIndex).BaulInvent.Object(Slot).ObjIndex > 0 Then
        Call SendObjBAUL(UserIndex, Slot, UserList(UserIndex).BaulInvent.Object(Slot))
    Else
        Call SendObjBAUL(UserIndex, Slot, NullObj)
    End If

Else

'Actualiza todos los slots
    For LoopC = 1 To MAX_BAULINVENTORY_SLOTS

        'Actualiza el inventario
        If UserList(UserIndex).BaulInvent.Object(LoopC).ObjIndex > 0 Then
            Call SendObjBAUL(UserIndex, LoopC, UserList(UserIndex).BaulInvent.Object(LoopC))
        Else
            
            Call SendObjBAUL(UserIndex, LoopC, NullObj)
            
        End If

    Next LoopC

End If

End Sub

Sub UserRetiraItemBAUL(ByVal UserIndex As Integer, ByVal i As Integer, ByVal Cantidad As Integer)
On Error GoTo errhandler


If Cantidad < 1 Then Exit Sub


Call SendUserStatsBox(UserIndex)

   
       If UserList(UserIndex).BaulInvent.Object(i).Amount > 0 Then
            If Cantidad > UserList(UserIndex).BaulInvent.Object(i).Amount Then Cantidad = UserList(UserIndex).BaulInvent.Object(i).Amount
            'Agregamos el obj que compro al inventario
            Call UserReciveObjBAUL(UserIndex, CInt(i), Cantidad)
            'Actualizamos el inventario del usuario
            Call UpdateUserInv(True, UserIndex, 0)
            'Actualizamos el baul
            Call UpdateUserInvBAUL(True, UserIndex, 0)
            'Actualizamos la ventana de comercio
            Call UpdateVentanaBAUL(i, 0, UserIndex)
       End If



errhandler:

End Sub

Sub UserReciveObjBAUL(ByVal UserIndex As Integer, ByVal ObjIndex As Integer, ByVal Cantidad As Integer)

Dim Slot As Integer
Dim obji As Integer


If UserList(UserIndex).BaulInvent.Object(ObjIndex).Amount <= 0 Then Exit Sub

obji = UserList(UserIndex).BaulInvent.Object(ObjIndex).ObjIndex

'Puede llevarlo o ya carga demasiado peso?
If UserList(UserIndex).Stats.MaxPeso < UserList(UserIndex).Stats.MinPeso + (ObjData(obji).Peso * Cantidad) Then
    Call SendData(ToIndex, UserIndex, 0, "||No puedes cargar mas objetos." & FONTTYPE_FIGHT)
    Exit Sub
Else
    Call SendData(ToIndex, UserIndex, 0, "MINPESO" & UserList(UserIndex).Stats.MinPeso)
    UserList(UserIndex).Stats.MinPeso = UserList(UserIndex).Stats.MinPeso + (ObjData(obji).Peso * Cantidad)
    Call SendUserStatsBox(UserIndex)
End If

'¿Ya tiene un objeto de este tipo?
Slot = 1
Do Until UserList(UserIndex).Invent.Object(Slot).ObjIndex = obji And _
   UserList(UserIndex).Invent.Object(Slot).Amount + Cantidad <= MAX_INVENTORY_OBJS
    
    Slot = Slot + 1
    If Slot > MAX_INVENTORY_SLOTS Then
        Exit Do
    End If
Loop

'Sino se fija por un slot vacio
If Slot > MAX_INVENTORY_SLOTS Then
        Slot = 1
        Do Until UserList(UserIndex).Invent.Object(Slot).ObjIndex = 0
            Slot = Slot + 1

            If Slot > MAX_INVENTORY_SLOTS Then
                Call SendData(ToIndex, UserIndex, 0, "||No podés tener mas objetos." & FONTTYPE_INFO)
                Exit Sub
            End If
        Loop
        UserList(UserIndex).Invent.NroItems = UserList(UserIndex).Invent.NroItems + 1
End If



'Mete el obj en el slot
If UserList(UserIndex).Invent.Object(Slot).Amount + Cantidad <= MAX_INVENTORY_OBJS Then
    
    'Menor que MAX_INV_OBJS
    UserList(UserIndex).Invent.Object(Slot).ObjIndex = obji
    UserList(UserIndex).Invent.Object(Slot).Amount = UserList(UserIndex).Invent.Object(Slot).Amount + Cantidad
    
    Call QuitarInvItemBAUL(UserIndex, CByte(ObjIndex), Cantidad)
Else
    Call SendData(ToIndex, UserIndex, 0, "||No puedes llevar más objetos." & FONTTYPE_INFO)
End If


End Sub

Sub QuitarInvItemBAUL(ByVal UserIndex As Integer, ByVal Slot As Byte, ByVal Cantidad As Integer)

Dim ObjIndex As Integer
ObjIndex = UserList(UserIndex).BaulInvent.Object(Slot).ObjIndex

    'Quita un Obj

       UserList(UserIndex).BaulInvent.Object(Slot).Amount = UserList(UserIndex).BaulInvent.Object(Slot).Amount - Cantidad
        
        If UserList(UserIndex).BaulInvent.Object(Slot).Amount <= 0 Then
            UserList(UserIndex).BaulInvent.NroItems = UserList(UserIndex).BaulInvent.NroItems - 1
            UserList(UserIndex).BaulInvent.Object(Slot).ObjIndex = 0
            UserList(UserIndex).BaulInvent.Object(Slot).Amount = 0
        End If

End Sub

Sub UpdateVentanaBAUL(ByVal Slot As Integer, ByVal NpcInv As Byte, ByVal UserIndex As Integer)
 
 Call SendData(ToIndex, UserIndex, 0, "BAULOKI" & Slot)
 
End Sub

Sub UserDepositaItemBAUL(ByVal UserIndex As Integer, ByVal Item As Integer, ByVal Cantidad As Integer)

On Error GoTo errhandler

'El usuario deposita un item
Call SendUserStatsBox(UserIndex)
   
If UserList(UserIndex).Invent.Object(Item).Amount > 0 And UserList(UserIndex).Invent.Object(Item).Equipped = 0 Then
            
            If Cantidad > 0 And Cantidad > UserList(UserIndex).Invent.Object(Item).Amount Then Cantidad = UserList(UserIndex).Invent.Object(Item).Amount
            'Agregamos el obj que compro al inventario
            Call UserDejaObjBAUL(UserIndex, CInt(Item), Cantidad)
            'Actualizamos el inventario del usuario
            Call UpdateUserInv(True, UserIndex, 0)
            'Actualizamos el inventario del baul
            Call UpdateUserInvBAUL(True, UserIndex, 0)
            'Actualizamos la ventana del baul
            
            Call UpdateVentanaBAUL(Item, 1, UserIndex)
            
End If

errhandler:

End Sub

Sub UserDejaObjBAUL(ByVal UserIndex As Integer, ByVal ObjIndex As Integer, ByVal Cantidad As Integer)

Dim Slot As Integer
Dim obji As Integer

If Cantidad < 1 Then Exit Sub

obji = UserList(UserIndex).Invent.Object(ObjIndex).ObjIndex

'¿Ya tiene un objeto de este tipo?
Slot = 1
Do Until UserList(UserIndex).BaulInvent.Object(Slot).ObjIndex = obji And _
         UserList(UserIndex).BaulInvent.Object(Slot).Amount + Cantidad <= MAX_INVENTORY_OBJS
            Slot = Slot + 1
        
            If Slot > MAX_BAULINVENTORY_SLOTS Then
                Exit Do
            End If
Loop

'Sino se fija por un slot vacio antes del slot devuelto
If Slot > MAX_BAULINVENTORY_SLOTS Then
        Slot = 1
        Do Until UserList(UserIndex).BaulInvent.Object(Slot).ObjIndex = 0
            Slot = Slot + 1

            If Slot > MAX_BAULINVENTORY_SLOTS Then
                Call SendData(ToIndex, UserIndex, 0, "||No tienes mas espacio en el baul!!" & FONTTYPE_INFO)
                Exit Sub
                Exit Do
            End If
        Loop
        If Slot <= MAX_BAULINVENTORY_SLOTS Then UserList(UserIndex).BaulInvent.NroItems = UserList(UserIndex).BaulInvent.NroItems + 1
        
        
End If

If Slot <= MAX_BAULINVENTORY_SLOTS Then 'Slot valido
    'Mete el obj en el slot
    If UserList(UserIndex).BaulInvent.Object(Slot).Amount + Cantidad <= MAX_INVENTORY_OBJS Then
        
        'Menor que MAX_INV_OBJS
        UserList(UserIndex).BaulInvent.Object(Slot).ObjIndex = obji
        UserList(UserIndex).BaulInvent.Object(Slot).Amount = UserList(UserIndex).BaulInvent.Object(Slot).Amount + Cantidad
        
        Call QuitarUserInvItem(UserIndex, CByte(ObjIndex), Cantidad)

    Else
        Call SendData(ToIndex, UserIndex, 0, "||No caben más objetos en el baúl." & FONTTYPE_INFO)
    End If

Else
    Call QuitarUserInvItem(UserIndex, CByte(ObjIndex), Cantidad)
End If

End Sub




