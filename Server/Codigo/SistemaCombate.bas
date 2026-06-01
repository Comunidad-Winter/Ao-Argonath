Attribute VB_Name = "SistemaCombate"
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
'
'Diseño y corrección del modulo de combate por
'Gerardo Saiz, gerardosaiz@yahoo.com
'

Option Explicit

Public Const MAXDISTANCIAARCO = 12

Public Function GolpeFinalNPC(ByVal AtacanteIndex As Integer) As Boolean
    Dim Probable As Integer
    
    Probable = RandomNumber(1, 1500)
    
    Select Case Probable
    
        Case 66:    'El golpe final!!
            Call SendData(ToIndex, AtacanteIndex, 0, "||GOLPE FINAL: ¡¡Tu enemigo se tambalea peligrosamente, está punto de morir!!" & FONTTYPE_VENENO)
            GolpeFinalNPC = True
        
        Case Else:
            GolpeFinalNPC = False
            
    End Select
    
End Function

Public Function GolpeFinalUser(ByVal AtacanteIndex As Integer, ByVal VictimaIndex As Integer) As Boolean
    Dim Probable As Integer
    
    Probable = RandomNumber(1, 1000)
    
    Select Case Probable
    
        Case 66:    'El golpe final!!
            Call SendData(ToIndex, AtacanteIndex, 0, "||GOLPE FINAL: ¡¡Tu enemigo se tambalea peligrosamente, está punto de morir!!" & FONTTYPE_VENENO)
            Call SendData(ToIndex, VictimaIndex, 0, "||GOLPE FINAL: ¡¡Has sufrido un golpe brutal, estás a punto de morir!!" & FONTTYPE_VENENO)
            GolpeFinalUser = True
        
        Case Else:
            GolpeFinalUser = False
            
    End Select
    
End Function

Public Function CriticoNPC(ByVal AtacanteIndex As Integer) As Boolean
    Dim Probable As Integer
    
    Probable = RandomNumber(1, 900)
    
    Select Case Probable
    
        Case 1 To 3:    'Un crítico bien dado
            Call SendData(ToIndex, AtacanteIndex, 0, "||CRÍTICO: ¡¡Asestas un golpe certero sobre tu víctima!!" & FONTTYPE_VENENO)
            CriticoNPC = True
        
        Case Else:
            CriticoNPC = False
            
    End Select
    
End Function

Public Function CriticoUser(ByVal AtacanteIndex As Integer, ByVal VictimaIndex As Integer) As Boolean
    Dim Probable As Integer
    
    Probable = RandomNumber(1, 900)
    
    Select Case Probable
    
        Case 1 To 3:    'Un crítico bien dado
            Call SendData(ToIndex, AtacanteIndex, 0, "||CRÍTICO: ¡¡Asestas un golpe certero sobre tu víctima!!" & FONTTYPE_VENENO)
            Call SendData(ToIndex, VictimaIndex, 0, "||CRÍTICO: ¡¡Tu rival te ha dado un golpe certero!!" & FONTTYPE_VENENO)
            CriticoUser = True
        
        Case Else:
            CriticoUser = False
            
    End Select
    
End Function


'Public Sub PifiaUser(ByVal AtacanteIndex As Integer, ByVal VictimaIndex As Integer)
'    Dim Probable As Integer
'    Dim Slot As Integer
'
'    Slot = UserList(AtacanteIndex).Invent.WeaponEqpSlot
'    Probable = RandomNumber(1, 900)
'
'    Select Case Probable
'
'        Case 1:     'Se rompe el arma del pj atacante
'            Call SendData(ToIndex, AtacanteIndex, 0, "||PIFIA: ¡¡El arma ha chocado contra el suelo!! ¡¡La dura piedra la parte en dos!!" & FONTTYPE_VENENO)
'            Call QuitarUserInvItem(AtacanteIndex, Slot, 1)
'            Call UpdateUserInv(True, AtacanteIndex, Slot)
'            Call SendData(ToIndex, VictimaIndex, 0, "||Tu oponente ha perdido el arma que llevaba equipada." & FONTTYPE_VENENO)
'
'        Case 2:
'            Call SendData(ToIndex, AtacanteIndex, 0, "||PIFIA: ¡¡El arma se te escapa de las manos y se pierde a lo lejos!!" & FONTTYPE_VENENO)
'            Call QuitarUserInvItem(AtacanteIndex, Slot, 1)
'            Call UpdateUserInv(True, AtacanteIndex, Slot)
'            Call SendData(ToIndex, VictimaIndex, 0, "||Tu oponente ha perdido el arma que llevaba equipada." & FONTTYPE_VENENO)
'
'        Case 3:
'            Call SendData(ToIndex, AtacanteIndex, 0, "||PIFIA: ¡¡Con gran maestría destrozas tu arma con las entrañas de tu oponente y la pierdes!!" & FONTTYPE_VENENO)
'            Call QuitarUserInvItem(AtacanteIndex, Slot, 1)
'            Call UpdateUserInv(True, AtacanteIndex, Slot)
'            Call SendData(ToIndex, VictimaIndex, 0, "||Tu oponente ha perdido el arma que llevaba equipada." & FONTTYPE_VENENO)
'
'    End Select
'
'End Sub

'Public Sub PifiaNPC(ByVal AtacanteIndex As Integer)
'    Dim Probable As Integer
'    Dim Slot As Integer
'
'    Slot = UserList(AtacanteIndex).Invent.WeaponEqpSlot
'    Probable = RandomNumber(1, 900)
'
'    Select Case Probable
'
'        Case 1:     'Se rompe el arma del pj atacante
'            Call SendData(ToIndex, AtacanteIndex, 0, "||PIFIA: ¡¡El arma ha chocado contra el suelo!! ¡¡La dura piedra la parte en dos!!" & FONTTYPE_VENENO)
'            Call QuitarUserInvItem(AtacanteIndex, Slot, 1)
'            Call UpdateUserInv(True, AtacanteIndex, Slot)
'
'        Case 2:
'            Call SendData(ToIndex, AtacanteIndex, 0, "||PIFIA: ¡¡El arma se te escapa de las manos y se pierde a lo lejos!!" & FONTTYPE_VENENO)
'            Call QuitarUserInvItem(AtacanteIndex, Slot, 1)
'            Call UpdateUserInv(True, AtacanteIndex, Slot)
'
'        Case 3:
'            Call SendData(ToIndex, AtacanteIndex, 0, "||PIFIA: ¡¡Con gran maestría destrozas tu arma con las entrañas de tu oponente y la pierdes!!" & FONTTYPE_VENENO)
'            Call QuitarUserInvItem(AtacanteIndex, Slot, 1)
'            Call UpdateUserInv(True, AtacanteIndex, Slot)
'    End Select
'
'End Sub

Public Function UsoAgilidad(ByVal UserIndex As Integer) As Boolean
    Dim Porcentaje As Integer
    Dim Valor As Integer

    Select Case UserList(UserIndex).Stats.UserAtributos(Agilidad)
    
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
        UsoAgilidad = True
        Exit Function
    Else
        UsoAgilidad = False
        Exit Function
    End If

End Function



Function ModificadorEvasion(ByVal Clase As String) As Single

Select Case UCase$(Clase)
    Case "GUERRERO"
        ModificadorEvasion = 1
    Case "BARDO"
        ModificadorEvasion = 1.1
    Case "PALADÍN"
        ModificadorEvasion = 0.9
    Case "DRUIDA"
        ModificadorEvasion = 0.8
    Case "ASESINO"
        ModificadorEvasion = 1.1
    Case "MARINERO"
        ModificadorEvasion = 1.1
    Case "LADRÓN"
        If DeNoche Then
            ModificadorEvasion = 1.3
        Else
            ModificadorEvasion = 1.1
        End If
    Case "MONTARAZ"
        ModificadorEvasion = 0.9
    Case Else
        ModificadorEvasion = 0.8
End Select
End Function

Function ModificadorPoderAtaqueArmas(ByVal Clase As String) As Single
Select Case UCase$(Clase)
    Case "GUERRERO"
        ModificadorPoderAtaqueArmas = 1.1
    Case "BARDO"
        ModificadorPoderAtaqueArmas = 0.75
    Case "PALADÍN"
        ModificadorPoderAtaqueArmas = 0.95
    Case "ASESINO"
        ModificadorPoderAtaqueArmas = 0.85
    Case "DRUIDA"
        ModificadorPoderAtaqueArmas = 0.6
    Case "LADRÓN"
        If DeNoche Then
            ModificadorPoderAtaqueArmas = 1
        Else
            ModificadorPoderAtaqueArmas = 0.75
        End If
    Case "MARINERO"
        ModificadorPoderAtaqueArmas = 1
    Case "CLÉRIGO"
        ModificadorPoderAtaqueArmas = 0.7
    Case "MONTARAZ"
        ModificadorPoderAtaqueArmas = 0.9
    Case Else
        ModificadorPoderAtaqueArmas = 0.5
End Select
End Function

Function ModificadorPoderAtaqueLucha(ByVal Clase As String) As Single
Select Case UCase$(Clase)
    Case "GUERRERO"
        ModificadorPoderAtaqueLucha = 0.5
    Case "BARDO"
        ModificadorPoderAtaqueLucha = 0.3
    Case "PALADÍN"
        ModificadorPoderAtaqueLucha = 0.4
    Case "ASESINO"
        ModificadorPoderAtaqueLucha = 0.4
    Case "DRUIDA"
        ModificadorPoderAtaqueLucha = 0.3
    Case "LADRÓN"
        If DeNoche Then
            ModificadorPoderAtaqueLucha = 0.5
        Else
            ModificadorPoderAtaqueLucha = 0.3
        End If
    Case "MARINERO"
        ModificadorPoderAtaqueLucha = 0.5
    Case "CLÉRIGO"
        ModificadorPoderAtaqueLucha = 0.3
    Case "MONTARAZ"
        ModificadorPoderAtaqueLucha = 0.4
    Case Else
        ModificadorPoderAtaqueLucha = 0.2
End Select
End Function

Function ModificadorPoderAtaqueProyectiles(ByVal Clase As String) As Single
Select Case UCase$(Clase)
    Case "GUERRERO"
        ModificadorPoderAtaqueProyectiles = 0.95
    Case "BARDO"
        ModificadorPoderAtaqueProyectiles = 1
    Case "PALADÍN"
        ModificadorPoderAtaqueProyectiles = 0.8
    Case "ASESINO"
        ModificadorPoderAtaqueProyectiles = 0.75
    Case "DRUIDA"
        ModificadorPoderAtaqueProyectiles = 0.6
    Case "LADRÓN"
        If DeNoche Then
            ModificadorPoderAtaqueProyectiles = 1
        Else
            ModificadorPoderAtaqueProyectiles = 0.8
        End If
    Case "MARINERO"
        ModificadorPoderAtaqueProyectiles = 0.85
    Case "CLÉRIGO"
        ModificadorPoderAtaqueProyectiles = 0.65
    Case "MONTARAZ"
        ModificadorPoderAtaqueProyectiles = 0.9
    Case Else
        ModificadorPoderAtaqueProyectiles = 0.5
End Select
End Function

Function ModicadorDañoClaseArmas(ByVal Clase As String) As Single
Select Case UCase$(Clase)
    Case "GUERRERO"
        ModicadorDañoClaseArmas = 1.1
    Case "BARDO"
        ModicadorDañoClaseArmas = 0.85
    Case "PALADÍN"
        ModicadorDañoClaseArmas = 1
    Case "ASESINO"
        ModicadorDañoClaseArmas = 0.9
    Case "LADRÓN"
        If DeNoche Then
            ModicadorDañoClaseArmas = 1.1
        Else
            ModicadorDañoClaseArmas = 0.8
        End If
    Case "DRUIDA"
        ModicadorDañoClaseArmas = 0.7
    Case "MARINERO"
        ModicadorDañoClaseArmas = 1.05
    Case "CLÉRIGO"
        ModicadorDañoClaseArmas = 0.75
    Case "MONTARAZ"
        ModicadorDañoClaseArmas = 0.95
    Case Else
        ModicadorDañoClaseArmas = 0.5
End Select
End Function

Function ModicadorDañoClaseLucha(ByVal Clase As String) As Single
Select Case UCase$(Clase)
    Case "GUERRERO"
        ModicadorDañoClaseLucha = 0.6
    Case "BARDO"
        ModicadorDañoClaseLucha = 0.4
    Case "PALADÍN"
        ModicadorDañoClaseLucha = 0.5
    Case "ASESINO"
        ModicadorDañoClaseLucha = 0.4
    Case "LADRÓN"
        If DeNoche Then
            ModicadorDañoClaseLucha = 0.6
        Else
            ModicadorDañoClaseLucha = 0.4
        End If
    Case "DRUIDA"
        ModicadorDañoClaseLucha = 0.3
    Case "MARINERO"
        ModicadorDañoClaseLucha = 0.5
    Case "CLÉRIGO"
        ModicadorDañoClaseLucha = 0.3
    Case "MONTARAZ"
        ModicadorDañoClaseLucha = 0.4
    Case Else
        ModicadorDañoClaseLucha = 0.2
End Select
End Function

Function ModicadorDañoClaseProyectiles(ByVal Clase As String) As Single
Select Case UCase$(Clase)
    Case "GUERRERO"
        ModicadorDañoClaseProyectiles = 1
    Case "BARDO"
        ModicadorDañoClaseProyectiles = 1
    Case "PALADÍN"
        ModicadorDañoClaseProyectiles = 0.85
    Case "ASESINO"
        ModicadorDañoClaseProyectiles = 0.8
    Case "LADRÓN"
        If DeNoche Then
            ModicadorDañoClaseProyectiles = 1.1
        Else
            ModicadorDañoClaseProyectiles = 0.75
        End If
    Case "DRUIDA"
        ModicadorDañoClaseProyectiles = 0.65
    Case "MARINERO"
        ModicadorDañoClaseProyectiles = 0.95
    Case "CLÉRIGO"
        ModicadorDañoClaseProyectiles = 0.7
    Case "MONTARAZ"
        ModicadorDañoClaseProyectiles = 0.9
    Case Else
        ModicadorDañoClaseProyectiles = 0.5
End Select
End Function

Function ModEvasionDeEscudoClase(ByVal Clase As String) As Single

Select Case UCase$(Clase)
Case "GUERRERO"
        ModEvasionDeEscudoClase = 1
    Case "BARDO"
        ModEvasionDeEscudoClase = 0.75
    Case "PALADÍN"
        ModEvasionDeEscudoClase = 1
    Case "ASESINO"
        ModEvasionDeEscudoClase = 0.8
    Case "LADRÓN"
        If DeNoche Then
            ModEvasionDeEscudoClase = 1
        Else
            ModEvasionDeEscudoClase = 0.7
        End If
    Case "DRUIDA"
        ModEvasionDeEscudoClase = 0.7
    Case "MARINERO"
        ModEvasionDeEscudoClase = 0.9
    Case "CLÉRIGO"
        ModEvasionDeEscudoClase = 0.9
    Case "MONTARAZ"
        ModEvasionDeEscudoClase = 0.95
    Case Else
        ModEvasionDeEscudoClase = 0.6
End Select

End Function
Function Minimo(ByVal A As Single, ByVal b As Single) As Single
If A > b Then
    Minimo = b
    Else: Minimo = A
End If
End Function

Function Maximo(ByVal A As Single, ByVal b As Single) As Single
If A > b Then
    Maximo = A
    Else: Maximo = b
End If
End Function

Function PoderEvasionEscudo(ByVal UserIndex As Integer) As Long

PoderEvasionEscudo = (UserList(UserIndex).Stats.UserSkills(Defensa) * _
ModEvasionDeEscudoClase(UserList(UserIndex).Clase)) / 2

End Function

Function PoderEvasion(ByVal UserIndex As Integer) As Long
Dim PoderEvasionTemp As Long

If UserList(UserIndex).Stats.UserSkills(Tacticas) < 31 Then
    PoderEvasionTemp = (UserList(UserIndex).Stats.UserSkills(Tacticas) * _
    ModificadorEvasion(UserList(UserIndex).Clase))
ElseIf UserList(UserIndex).Stats.UserSkills(Tacticas) < 61 Then
        PoderEvasionTemp = ((UserList(UserIndex).Stats.UserSkills(Tacticas) + _
        UserList(UserIndex).Stats.UserAtributos(Agilidad)) * _
        ModificadorEvasion(UserList(UserIndex).Clase))
ElseIf UserList(UserIndex).Stats.UserSkills(Tacticas) < 91 Then
        PoderEvasionTemp = ((UserList(UserIndex).Stats.UserSkills(Tacticas) + _
        (2 * UserList(UserIndex).Stats.UserAtributos(Agilidad))) * _
        ModificadorEvasion(UserList(UserIndex).Clase))
Else
        PoderEvasionTemp = ((UserList(UserIndex).Stats.UserSkills(Tacticas) + _
        (3 * UserList(UserIndex).Stats.UserAtributos(Agilidad))) * _
        ModificadorEvasion(UserList(UserIndex).Clase))
End If

PoderEvasion = (PoderEvasionTemp + (2.5 * Maximo(UserList(UserIndex).Stats.ELV - 12, 0)))

End Function

Function PoderAtaqueArma(ByVal UserIndex As Integer) As Long
Dim PoderAtaqueTemp As Long

If UserList(UserIndex).Stats.UserSkills(Armas) < 31 Then
    PoderAtaqueTemp = (UserList(UserIndex).Stats.UserSkills(Armas) * _
    ModificadorPoderAtaqueArmas(UserList(UserIndex).Clase))
ElseIf UserList(UserIndex).Stats.UserSkills(Armas) < 61 Then
    PoderAtaqueTemp = ((UserList(UserIndex).Stats.UserSkills(Armas) + _
    UserList(UserIndex).Stats.UserAtributos(Agilidad)) * _
    ModificadorPoderAtaqueArmas(UserList(UserIndex).Clase))
ElseIf UserList(UserIndex).Stats.UserSkills(Armas) < 91 Then
    PoderAtaqueTemp = ((UserList(UserIndex).Stats.UserSkills(Armas) + _
    (2 * UserList(UserIndex).Stats.UserAtributos(Agilidad))) * _
    ModificadorPoderAtaqueArmas(UserList(UserIndex).Clase))
Else
   PoderAtaqueTemp = ((UserList(UserIndex).Stats.UserSkills(Armas) + _
   (3 * UserList(UserIndex).Stats.UserAtributos(Agilidad))) * _
   ModificadorPoderAtaqueArmas(UserList(UserIndex).Clase))
End If

PoderAtaqueArma = (PoderAtaqueTemp + (2.5 * Maximo(UserList(UserIndex).Stats.ELV - 12, 0)))
End Function

Function PoderAtaqueProyectil(ByVal UserIndex As Integer) As Long
Dim PoderAtaqueTemp As Long

If UserList(UserIndex).Stats.UserSkills(Proyectiles) < 31 Then
    PoderAtaqueTemp = (UserList(UserIndex).Stats.UserSkills(Proyectiles) * _
    ModificadorPoderAtaqueProyectiles(UserList(UserIndex).Clase))
ElseIf UserList(UserIndex).Stats.UserSkills(Proyectiles) < 61 Then
        PoderAtaqueTemp = ((UserList(UserIndex).Stats.UserSkills(Proyectiles) + _
        UserList(UserIndex).Stats.UserAtributos(Agilidad)) * _
        ModificadorPoderAtaqueProyectiles(UserList(UserIndex).Clase))
ElseIf UserList(UserIndex).Stats.UserSkills(Proyectiles) < 91 Then
        PoderAtaqueTemp = ((UserList(UserIndex).Stats.UserSkills(Proyectiles) + _
        (2 * UserList(UserIndex).Stats.UserAtributos(Agilidad))) * _
        ModificadorPoderAtaqueProyectiles(UserList(UserIndex).Clase))
Else
       PoderAtaqueTemp = ((UserList(UserIndex).Stats.UserSkills(Proyectiles) + _
      (3 * UserList(UserIndex).Stats.UserAtributos(Agilidad))) * _
      ModificadorPoderAtaqueProyectiles(UserList(UserIndex).Clase))
End If

PoderAtaqueProyectil = (PoderAtaqueTemp + (2.5 * Maximo(UserList(UserIndex).Stats.ELV - 12, 0)))

End Function

Function PoderAtaqueWresterling(ByVal UserIndex As Integer) As Variant
Dim PoderAtaqueTemp As Long

If UserList(UserIndex).Stats.UserSkills(Wresterling) < 31 Then
    PoderAtaqueTemp = (UserList(UserIndex).Stats.UserSkills(Wresterling) * _
    ModificadorPoderAtaqueLucha(UserList(UserIndex).Clase))
ElseIf UserList(UserIndex).Stats.UserSkills(Wresterling) < 61 Then
    PoderAtaqueTemp = ((UserList(UserIndex).Stats.UserSkills(Wresterling) + _
    UserList(UserIndex).Stats.UserAtributos(Agilidad)) * _
    ModificadorPoderAtaqueLucha(UserList(UserIndex).Clase))
ElseIf UserList(UserIndex).Stats.UserSkills(Wresterling) < 91 Then
    PoderAtaqueTemp = ((UserList(UserIndex).Stats.UserSkills(Wresterling) + _
    (2 * UserList(UserIndex).Stats.UserAtributos(Agilidad))) * _
    ModificadorPoderAtaqueLucha(UserList(UserIndex).Clase))
Else
   PoderAtaqueTemp = ((UserList(UserIndex).Stats.UserSkills(Wresterling) + _
   (3 * UserList(UserIndex).Stats.UserAtributos(Agilidad))) * _
   ModificadorPoderAtaqueLucha(UserList(UserIndex).Clase))
End If

PoderAtaqueWresterling = (PoderAtaqueTemp + (2.5 * Maximo(UserList(UserIndex).Stats.ELV - 12, 0)))
End Function


Public Function UserImpactoNpc(ByVal UserIndex As Integer, ByVal NpcIndex As Integer) As Boolean
Dim PoderAtaque As Variant
Dim Arma As Integer
Dim proyectil As Boolean
Dim ProbExito As Long

Arma = UserList(UserIndex).Invent.WeaponEqpObjIndex
If Arma = 0 Then proyectil = False Else proyectil = ObjData(Arma).proyectil = 1

If Arma > 0 Then 'Usando un arma
    If proyectil Then
        PoderAtaque = PoderAtaqueProyectil(UserIndex)
    Else
        PoderAtaque = PoderAtaqueArma(UserIndex)
    End If
Else 'Peleando con puños
    PoderAtaque = PoderAtaqueWresterling(UserIndex)
    PoderAtaque = Fix(PoderAtaque)
End If


ProbExito = Maximo(10, Minimo(90, 50 + ((PoderAtaque - Npclist(NpcIndex).PoderEvasion) * 0.4)))

UserImpactoNpc = (RandomNumber(1, 100) <= ProbExito)

If UserImpactoNpc Then
    If Arma <> 0 Then
       If proyectil Then
            Call SubirSkill(UserIndex, Proyectiles)
       Else
            Call SubirSkill(UserIndex, Armas)
       End If
    Else
        Call SubirSkill(UserIndex, Wresterling)
    End If
End If


End Function

Public Function NpcImpacto(ByVal NpcIndex As Integer, ByVal UserIndex As Integer) As Boolean
Dim Rechazo As Boolean
Dim ProbRechazo As Long
Dim ProbExito As Long
Dim UserEvasion As Long
Dim NpcPoderAtaque As Long
Dim PoderEvasioEscudo As Long
Dim SkillTacticas As Long
Dim SkillDefensa As Long

UserEvasion = PoderEvasion(UserIndex)
NpcPoderAtaque = Npclist(NpcIndex).PoderAtaque
PoderEvasioEscudo = PoderEvasionEscudo(UserIndex)

SkillTacticas = UserList(UserIndex).Stats.UserSkills(Tacticas)
SkillDefensa = UserList(UserIndex).Stats.UserSkills(Defensa)

'Esta usando un escudo ???

'Orus- Si no queremos que la daga escudo del asesino actúe como escudo sustituir esta linea por la primera.
'If UserList(UserIndex).Invent.EscudoEqpObjIndex > 0 And Not UserList(UserIndex).Invent.EscudoEqpObjIndex = DAGA_ESCUDO Then UserEvasion = UserEvasion + PoderEvasioEscudo
If UserList(UserIndex).Invent.EscudoEqpObjIndex > 0 Then UserEvasion = UserEvasion + PoderEvasioEscudo

ProbExito = Maximo(10, Minimo(90, 50 + ((NpcPoderAtaque - UserEvasion) * 0.4)))

NpcImpacto = (RandomNumber(1, 100) <= ProbExito)

' el usuario esta usando un escudo ???

'Orus- Si no queremos que la daga escudo del asesino actúe como escudo sustituir esta linea por la primera.
'If UserList(UserIndex).Invent.EscudoEqpObjIndex > 0 And Not UserList(UserIndex).Invent.EscudoEqpObjIndex = DAGA_ESCUDO Then
If UserList(UserIndex).Invent.EscudoEqpObjIndex > 0 Then
   If NpcImpacto = False Then
      ProbRechazo = Maximo(10, Minimo(90, 100 * (SkillDefensa / (SkillDefensa + SkillTacticas))))
      Rechazo = (RandomNumber(1, 100) <= ProbRechazo)
      If Rechazo = True Then
      'Se rechazo el ataque con el escudo
         Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "TW" & SND_ESCUDO)
         Call SendData(ToIndex, UserIndex, 0, "7")
         Call SubirSkill(UserIndex, Defensa)
      End If
   End If
End If

End Function


Public Function CalcularDaño(ByVal UserIndex As Integer, Optional ByVal NpcIndex As Integer = 0) As Long
Dim DañoArma As Long, DañoUsuario As Long, Arma As ObjData, ModifClase As Single
Dim proyectil As ObjData
Dim DañoMaxArma As Long
Dim UserMaxHIT As Integer
Dim UserMinHIT As Integer

If UserList(UserIndex).Invent.WeaponEqpObjIndex > 0 Then
    Arma = ObjData(UserList(UserIndex).Invent.WeaponEqpObjIndex)
    
    
    ' Ataca a un npc?
    If NpcIndex > 0 Then
        
        'Usa la mata dragones?
        If Arma.SubTipo = MATADRAGONES Then ' Usa la matadragones?
            ModifClase = ModicadorDañoClaseArmas(UserList(UserIndex).Clase)
                If Npclist(NpcIndex).NPCtype = DRAGON Then 'Ataca dragon?
                    DañoArma = RandomNumber(Arma.MinHIT, Arma.MaxHIT)
                DañoMaxArma = Arma.MaxHIT
            Else ' Sino es dragon daño es 1
                DañoArma = 1
                DañoMaxArma = 1
            End If
        Else ' daño comun
           If Arma.proyectil = 1 Then
                ModifClase = ModicadorDañoClaseProyectiles(UserList(UserIndex).Clase)
                    DañoArma = RandomNumber(Arma.MinHIT, Arma.MaxHIT)
                DañoMaxArma = Arma.MaxHIT
                If Arma.Municion = 1 Then
                    proyectil = ObjData(UserList(UserIndex).Invent.MunicionEqpObjIndex)
                    DañoArma = DañoArma + RandomNumber(proyectil.MinHIT, proyectil.MaxHIT)
                    DañoMaxArma = Arma.MaxHIT
                End If
           Else
                ModifClase = ModicadorDañoClaseArmas(UserList(UserIndex).Clase)
                    DañoArma = RandomNumber(Arma.MinHIT, Arma.MaxHIT)
                DañoMaxArma = Arma.MaxHIT
           End If
        End If
    
    Else ' Ataca usuario
        If Arma.SubTipo = MATADRAGONES Then
            ModifClase = ModicadorDañoClaseArmas(UserList(UserIndex).Clase)
                DañoArma = 1 ' Si usa la espada matadragones daño es 1
            DañoMaxArma = 1
        Else
           If Arma.proyectil = 1 Then
                ModifClase = ModicadorDañoClaseProyectiles(UserList(UserIndex).Clase)
                    DañoArma = RandomNumber(Arma.MinHIT, Arma.MaxHIT)
                DañoMaxArma = Arma.MaxHIT
                If Arma.Municion = 1 Then
                    proyectil = ObjData(UserList(UserIndex).Invent.MunicionEqpObjIndex)
                    DañoArma = DañoArma + RandomNumber(proyectil.MinHIT, proyectil.MaxHIT)
                    DañoMaxArma = Arma.MaxHIT
                End If
           Else
                ModifClase = ModicadorDañoClaseArmas(UserList(UserIndex).Clase)
                    DañoArma = RandomNumber(Arma.MinHIT, Arma.MaxHIT)
                DañoMaxArma = Arma.MaxHIT
           End If
        End If
    End If
    
Else

    ' Ataca a un npc?
    If NpcIndex > 0 Then
    
        ModifClase = ModicadorDañoClaseLucha(UserList(UserIndex).Clase)
        UserMaxHIT = 1.5 * (UserList(UserIndex).Stats.MaxHIT)
        UserMinHIT = 1.5 * (UserList(UserIndex).Stats.MinHIT)
        DañoArma = 1
        DañoMaxArma = 1
        
    Else ' Ataca usuario
       
        ModifClase = ModicadorDañoClaseLucha(UserList(UserIndex).Clase)
        UserMaxHIT = 1.5 * (UserList(UserIndex).Stats.MaxHIT)
        UserMinHIT = 1.5 * (UserList(UserIndex).Stats.MinHIT)
        DañoArma = 1
        DañoMaxArma = 1

    End If

End If

DañoUsuario = RandomNumber(UserList(UserIndex).Stats.MinHIT, UserList(UserIndex).Stats.MaxHIT)
CalcularDaño = (((3 * DañoArma) + ((DañoMaxArma / 5) * Maximo(0, (UserList(UserIndex).Stats.UserAtributos(Fuerza) - 15))) + DañoUsuario) * ModifClase)

End Function

Public Sub UserDañoNpc(ByVal UserIndex As Integer, ByVal NpcIndex As Integer)
Dim daño As Variant
Dim experienciaporgolpe As Long

daño = CalcularDaño(UserIndex, NpcIndex)

'esta navegando? si es asi le sumamos el daño del barco
If UserList(UserIndex).flags.Navegando = 1 Then _
daño = daño + RandomNumber(ObjData(UserList(UserIndex).Invent.BarcoObjIndex).MinHIT, ObjData(UserList(UserIndex).Invent.BarcoObjIndex).MaxHIT)

If UserList(UserIndex).flags.Montando = 1 Then _
daño = daño + RandomNumber(ObjData(UserList(UserIndex).Invent.MonturaObjIndex).MinHIT, ObjData(UserList(UserIndex).Invent.MonturaObjIndex).MaxHIT)

If UserList(UserIndex).Invent.EscudoEqpObjIndex = DAGA_ESCUDO Then _
daño = daño + (daño \ 4)

daño = daño - Npclist(NpcIndex).Stats.Def

If daño < 0 Then daño = 0

Npclist(NpcIndex).Stats.MinHP = Npclist(NpcIndex).Stats.MinHP - daño
daño = Fix(daño)
Call SendData(ToPCArea, UserIndex, Npclist(NpcIndex).Pos.Map, "||" & vbRed & "°" & daño & "°" & Npclist(NpcIndex).Char.CharIndex)

'Llamada al crítico o al éxito total ;)
If CriticoNPC(UserIndex) Then
    If Npclist(NpcIndex).Stats.MinHP > daño Then
        Npclist(NpcIndex).Stats.MinHP = Npclist(NpcIndex).Stats.MinHP - daño
        daño = daño * 2
        daño = Fix(daño)
        Call SendData(ToPCArea, UserIndex, Npclist(NpcIndex).Pos.Map, "||" & vbYellow & "°" & "Crítico: " & daño & "°" & Npclist(NpcIndex).Char.CharIndex)
    End If
End If

If Npclist(NpcIndex).Stats.MinHP <= (Npclist(NpcIndex).Stats.MaxHP / 3) Then
If GolpeFinalNPC(UserIndex) Then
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

'Call SendData(ToIndex, UserIndex, 0, "Estás atacando con el arma " & ObjData(UserList(UserIndex).Invent.WeaponEqpObjIndex).Name)
If Npclist(NpcIndex).Stats.MinHP < 0 Then
daño = Fix(daño)
    Call SendData(ToIndex, UserIndex, 0, "U2" & daño & "(0/" & Npclist(NpcIndex).Stats.MaxHP & ")")
Else
daño = Fix(daño)
    Call SendData(ToIndex, UserIndex, 0, "U2" & daño & "(" & Npclist(NpcIndex).Stats.MinHP & "/" & Npclist(NpcIndex).Stats.MaxHP & ")")
End If

'SendData ToIndex, UserIndex, 0, "||Has ganado " & experienciaporgolpe & " puntos de experiencia!" & FONTTYPE_FIGHT
'Call AddtoVar(UserList(UserIndex).Stats.Exp, experienciaporgolpe, MaxExp)

If Npclist(NpcIndex).Stats.MinHP > 0 Then
'Trata de apuñalar por la espalda al enemigo
    If PuedeApuñalar(UserIndex) Then
        Call DoApuñalar(UserIndex, NpcIndex, 0, daño)
        Call SubirSkill(UserIndex, Apuñalar)
    End If
End If

Call AddExp(UserIndex, PorcEXP(NpcIndex, daño))
Call CheckUserLevel(UserIndex)

If Npclist(NpcIndex).Stats.MinHP <= 0 Then

' Si era un Dragon perdemos la espada matadragones
If Npclist(NpcIndex).NPCtype = DRAGON Then Call QuitarObjetos(EspadaMataDragonesIndex, 1, UserIndex)

' Para que las mascotas no sigan intentando luchar y
' comiencen a seguir al amo

Dim j As Integer
For j = 1 To MAXMASCOTAS
If UserList(UserIndex).MascotasIndex(j) > 0 Then
If Npclist(UserList(UserIndex).MascotasIndex(j)).TargetNpc = NpcIndex Then Npclist(UserList(UserIndex).MascotasIndex(j)).TargetNpc = 0
Npclist(UserList(UserIndex).MascotasIndex(j)).Movement = SIGUE_AMO
End If
Next j

Call SendData(ToPCArea, UserIndex, Npclist(NpcIndex).Pos.Map, "||" & vbYellow & "°" & " " & "°" & Npclist(NpcIndex).Char.CharIndex)
Call MuereNpc(NpcIndex, UserIndex)
End If

End Sub



Public Sub UserDañoNpcb(ByVal UserIndex As Integer, ByVal NpcIndex As Integer)
Dim daño As Variant



daño = CalcularDaño(UserIndex, NpcIndex)

'esta navegando? si es asi le sumamos el daño del barco
If UserList(UserIndex).flags.Navegando = 1 Then _
        daño = daño + RandomNumber(ObjData(UserList(UserIndex).Invent.BarcoObjIndex).MinHIT, ObjData(UserList(UserIndex).Invent.BarcoObjIndex).MaxHIT)
        
If UserList(UserIndex).flags.Montando = 1 Then _
        daño = daño + RandomNumber(ObjData(UserList(UserIndex).Invent.MonturaObjIndex).MinHIT, ObjData(UserList(UserIndex).Invent.MonturaObjIndex).MaxHIT)


daño = daño - Npclist(NpcIndex).Stats.Def

If daño < 0 Then daño = 0

Npclist(NpcIndex).Stats.MinHP = Npclist(NpcIndex).Stats.MinHP - daño

'Llamada al crítico o al éxito total ;)
If CriticoNPC(UserIndex) Then
    If Npclist(NpcIndex).Stats.MinHP > daño Then
        Npclist(NpcIndex).Stats.MinHP = Npclist(NpcIndex).Stats.MinHP - daño
        daño = daño * 2
    End If
End If

If Npclist(NpcIndex).Stats.MinHP <= (Npclist(NpcIndex).Stats.MaxHP / 3) Then
If GolpeFinalNPC(UserIndex) Then
    If Npclist(NpcIndex).Stats.MinHP > 1 Then
        Npclist(NpcIndex).Stats.MinHP = 1
    End If
End If
End If

If Npclist(NpcIndex).Stats.MinHP < 0 Then
daño = Fix(daño)
    Call SendData(ToIndex, UserIndex, 0, "U2" & daño & "(0/" & Npclist(NpcIndex).Stats.MaxHP & ")")
Else
daño = Fix(daño)
    Call SendData(ToIndex, UserIndex, 0, "U2" & daño & "(" & Npclist(NpcIndex).Stats.MinHP & "/" & Npclist(NpcIndex).Stats.MaxHP & ")")
End If


If Npclist(NpcIndex).Stats.MinHP > 0 Then
    'Trata de apuñalar por la espalda al enemigo
    If PuedeApuñalar(UserIndex) Then
       Call DoApuñalar(UserIndex, NpcIndex, 0, daño)
       Call SubirSkill(UserIndex, Apuñalar)
    End If
End If

 
If Npclist(NpcIndex).Stats.MinHP <= 0 Then
          
          ' Si era un Dragon perdemos la espada matadragones
          If Npclist(NpcIndex).NPCtype = DRAGON Then Call QuitarObjetos(EspadaMataDragonesIndex, 1, UserIndex)
          
          ' Para que las mascotas no sigan intentando luchar y
          ' comiencen a seguir al amo
         
          Dim j As Integer
          For j = 1 To MAXMASCOTAS
                If UserList(UserIndex).MascotasIndex(j) > 0 Then
                    If Npclist(UserList(UserIndex).MascotasIndex(j)).TargetNpc = NpcIndex Then Npclist(UserList(UserIndex).MascotasIndex(j)).TargetNpc = 0
                    Npclist(UserList(UserIndex).MascotasIndex(j)).Movement = SIGUE_AMO
                End If
          Next j
  
          Call MuereNpc(NpcIndex, UserIndex)
End If

End Sub


Public Sub NpcDaño(ByVal NpcIndex As Integer, ByVal UserIndex As Integer)

Dim daño As Variant, Lugar As Integer, absorbido As Integer, npcfile As String
Dim antdaño As Integer, defbarco As Integer
Dim Obj As ObjData



daño = RandomNumber(Npclist(NpcIndex).Stats.MinHIT, Npclist(NpcIndex).Stats.MaxHIT)
antdaño = daño

If UserList(UserIndex).flags.Navegando = 1 Then
    Obj = ObjData(UserList(UserIndex).Invent.BarcoObjIndex)
    defbarco = RandomNumber(Obj.MinDef, Obj.MaxDef)
End If

If UserList(UserIndex).flags.Montando = 1 Then
    Obj = ObjData(UserList(UserIndex).Invent.MonturaObjIndex)
    defbarco = RandomNumber(Obj.MinDef, Obj.MaxDef)
End If


Lugar = RandomNumber(1, 6)

Select Case Lugar
  Case bCabeza
        'Si tiene casco absorbe el golpe
        If UserList(UserIndex).Invent.CascoEqpObjIndex > 0 Then
           Obj = ObjData(UserList(UserIndex).Invent.CascoEqpObjIndex)
           absorbido = RandomNumber(Obj.MinDef, Obj.MaxDef)
           absorbido = absorbido + defbarco
           daño = daño - absorbido
           If daño < 1 Then daño = 1
        End If
  Case Else
        'Si tiene armadura absorbe el golpe
        If UserList(UserIndex).Invent.ArmourEqpObjIndex > 0 Then
           Obj = ObjData(UserList(UserIndex).Invent.ArmourEqpObjIndex)
           absorbido = RandomNumber(Obj.MinDef, Obj.MaxDef)
           absorbido = absorbido + defbarco
           daño = daño - absorbido
           If daño < 1 Then daño = 1
        End If
End Select

Call SendData(ToIndex, UserIndex, 0, "N2" & Lugar & "," & daño)

If UserList(UserIndex).flags.Privilegios = 0 Then UserList(UserIndex).Stats.MinHP = UserList(UserIndex).Stats.MinHP - daño
daño = Fix(daño)
Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "||" & vbRed & "°" & daño & "°" & UserList(UserIndex).Char.CharIndex)

'Muere el usuario
If UserList(UserIndex).Stats.MinHP <= 0 Then

    Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "||" & vbRed & "°" & " " & "°" & UserList(UserIndex).Char.CharIndex)
    Call SendData(ToIndex, UserIndex, 0, "6") ' Le informamos que ha muerto ;)
    
    'Si lo mato un guardia
    If Criminal(UserIndex) And Npclist(NpcIndex).NPCtype = 2 Then
        If UserList(UserIndex).Reputacion.AsesinoRep > 0 Then
             UserList(UserIndex).Reputacion.AsesinoRep = UserList(UserIndex).Reputacion.AsesinoRep - vlASESINO / 4
             If UserList(UserIndex).Reputacion.AsesinoRep < 0 Then UserList(UserIndex).Reputacion.AsesinoRep = 0
        ElseIf UserList(UserIndex).Reputacion.BandidoRep > 0 Then
             UserList(UserIndex).Reputacion.BandidoRep = UserList(UserIndex).Reputacion.BandidoRep - vlASALTO / 4
             If UserList(UserIndex).Reputacion.BandidoRep < 0 Then UserList(UserIndex).Reputacion.BandidoRep = 0
        ElseIf UserList(UserIndex).Reputacion.LadronesRep > 0 Then
             UserList(UserIndex).Reputacion.LadronesRep = UserList(UserIndex).Reputacion.LadronesRep - vlCAZADOR / 3
             If UserList(UserIndex).Reputacion.LadronesRep < 0 Then UserList(UserIndex).Reputacion.LadronesRep = 0
        End If
        If Not Criminal(UserIndex) And UserList(UserIndex).Faccion.FuerzasCaos = 1 Then Call ExpulsarFaccionCaos(UserIndex)
    End If
    
    If Npclist(NpcIndex).MaestroUser > 0 Then
        Call AllFollowAmo(Npclist(NpcIndex).MaestroUser)
        
        If UserList(Npclist(NpcIndex).MaestroUser).Pos.Map = 228 Then
            Call SendData(ToIndex, Npclist(NpcIndex).MaestroUser, 0, "||Has salido de la sala de duelos." & FONTTYPE_INFO)
            Call SendData(ToAll, 0, 0, "||" & UserList(Npclist(NpcIndex).MaestroUser).Name & " ha ganado un duelo contra " & UserList(UserIndex).Name & "." & FONTTYPE_INFO)
            Call WarpUserChar(Npclist(NpcIndex).MaestroUser, UserList(Npclist(NpcIndex).MaestroUser).DueloPos.Map, UserList(Npclist(NpcIndex).MaestroUser).DueloPos.x, UserList(Npclist(NpcIndex).MaestroUser).DueloPos.y, True)
            
            UserList(UserIndex).Stats.Combatiendo = "0"
            
        'Orus
        'UserList(Npclist(NpcIndex).MaestroUser).Stats.Combatiendo = ""
        '/orus
        Exit Sub
    
End If
        
    Else
        'Al matarlo no lo sigue mas
        If Npclist(NpcIndex).Stats.Alineacion = 0 Then
                    Npclist(NpcIndex).Movement = Npclist(NpcIndex).flags.OldMovement
                    Npclist(NpcIndex).Hostile = Npclist(NpcIndex).flags.OldHostil
                    Npclist(NpcIndex).flags.AttackedBy = ""
        End If
    End If
    
    Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "||" & vbYellow & "°" & " " & "°" & UserList(UserIndex).Char.CharIndex)
    Call UserDie(UserIndex)

End If

End Sub
Public Sub CheckPets(ByVal NpcIndex As Integer, ByVal UserIndex As Integer)

Dim j As Integer
For j = 1 To MAXMASCOTAS
    If UserList(UserIndex).MascotasIndex(j) > 0 Then
       If UserList(UserIndex).MascotasIndex(j) <> NpcIndex Then
        If Npclist(UserList(UserIndex).MascotasIndex(j)).TargetNpc = 0 Then Npclist(UserList(UserIndex).MascotasIndex(j)).TargetNpc = NpcIndex
        'Npclist(UserList(UserIndex).MascotasIndex(j)).Flags.OldMovement = Npclist(UserList(UserIndex).MascotasIndex(j)).Movement
        Npclist(UserList(UserIndex).MascotasIndex(j)).Movement = NPC_ATACA_NPC
       End If
    End If
Next j

End Sub
Public Sub AllFollowAmo(ByVal UserIndex As Integer)
Dim j As Integer
For j = 1 To MAXMASCOTAS
    If UserList(UserIndex).MascotasIndex(j) > 0 Then
        Call FollowAmo(UserList(UserIndex).MascotasIndex(j))
    End If
Next j
End Sub

Public Sub NpcAtacaUser(ByVal NpcIndex As Integer, ByVal UserIndex As Integer)
' El npc puede atacar ???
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

If Npclist(NpcIndex).CanAttack = 1 Then
    Call CheckPets(NpcIndex, UserIndex)
    
    If Npclist(NpcIndex).Target = 0 Then Npclist(NpcIndex).Target = UserIndex
    
    If UserList(UserIndex).flags.AtacadoPorNpc = 0 And _
       UserList(UserIndex).flags.AtacadoPorUser = 0 Then UserList(UserIndex).flags.AtacadoPorNpc = NpcIndex
Else
    Exit Sub
End If

Npclist(NpcIndex).CanAttack = 0
    
    
   
If Npclist(NpcIndex).flags.Snd1 > 0 Then Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "TW" & Npclist(NpcIndex).flags.Snd1)
        
     
    
If NpcImpacto(NpcIndex, UserIndex) Then
    Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "TW" & SND_IMPACTO)
    
     
    If UserList(UserIndex).flags.Navegando = 0 Then
        'Si ataca con espada de hielo
        If UserList(UserIndex).Invent.WeaponEqpObjIndex = 937 Then
            Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "CFX" & UserList(UserIndex).Char.CharIndex & "," & FXHIELO & "," & 0)
        'si ataca con espada de fuego
        ElseIf UserList(UserIndex).Invent.WeaponEqpObjIndex = 848 Then
            Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "CFX" & UserList(UserIndex).Char.CharIndex & "," & FXFUEGO & "," & 0)
        'si ataca con cualquier otra arma
        Else
            Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "CFX" & UserList(UserIndex).Char.CharIndex & "," & FXSANGRE & "," & 0)
        End If
    End If

    Call NpcDaño(NpcIndex, UserIndex)
    '¿Puede envenenar?
    If Npclist(NpcIndex).Veneno = 1 Then Call NpcEnvenenarUser(UserIndex)
Else
    Call SendData(ToIndex, UserIndex, 0, "N1")
End If

'-----Tal vez suba los skills------
Call SubirSkill(UserIndex, Tacticas)

Call SendUserStatsBox(val(UserIndex))
'Controla el nivel del usuario
Call CheckUserLevel(UserIndex)

End Sub

Function NpcImpactoNpc(ByVal atacante As Integer, ByVal Victima As Integer) As Boolean
Dim PoderAtt As Long, PoderEva As Long, dif As Long
Dim ProbExito As Long

PoderAtt = Npclist(atacante).PoderAtaque
PoderEva = Npclist(Victima).PoderEvasion
ProbExito = Maximo(10, Minimo(90, 50 + _
            ((PoderAtt - PoderEva) * 0.4)))
NpcImpactoNpc = (RandomNumber(1, 100) <= ProbExito)

End Function

Public Sub NpcDañoNpc(ByVal atacante As Integer, ByVal Victima As Integer)
Dim daño As Variant
Dim ANpc As npc, DNpc As npc
ANpc = Npclist(atacante)

daño = RandomNumber(ANpc.Stats.MinHIT, ANpc.Stats.MaxHIT)
Npclist(Victima).Stats.MinHP = Npclist(Victima).Stats.MinHP - daño
Call AddExp(Npclist(atacante).MaestroUser, PorcEXP(Victima, daño))
    If Npclist(Victima).Stats.MinHP < 1 Then Npclist(Victima).Stats.MinHP = 0
    'Call SendData(ToIndex, Npclist(atacante).MaestroUser, 0, "||" & Npclist(Victima).Name & " le queda " & Npclist(Victima).Stats.MinHP & "/" & Npclist(Victima).Stats.MaxHP & " de vida." & FONTTYPE_FIGHT)

Npclist(Victima).Stats.MinHP = Npclist(Victima).Stats.MinHP - daño

If Npclist(atacante).MaestroUser > 0 Then
    Call AddExp(Npclist(atacante).MaestroUser, PorcEXP(Victima, daño))
    Call CheckUserLevel(Npclist(atacante).MaestroUser)
End If

If Npclist(Victima).Stats.MinHP < 1 Then
        
        If Npclist(atacante).flags.AttackedBy <> "" Then
            Npclist(atacante).Movement = Npclist(atacante).flags.OldMovement
            Npclist(atacante).Hostile = Npclist(atacante).flags.OldHostil
        Else
            Npclist(atacante).Movement = Npclist(atacante).flags.OldMovement
        End If
        
        Call FollowAmo(atacante)
        
        Call MuereNpc(Victima, Npclist(atacante).MaestroUser)
End If

End Sub

Public Sub NpcAtacaNpc(ByVal atacante As Integer, ByVal Victima As Integer)

' El npc puede atacar ???
If Npclist(atacante).CanAttack = 1 Then
       Npclist(atacante).CanAttack = 0
       Npclist(Victima).TargetNpc = atacante
       Npclist(Victima).Movement = NPC_ATACA_NPC
Else
    Exit Sub
End If

If Npclist(atacante).flags.Snd1 > 0 Then Call SendData(ToNPCArea, atacante, Npclist(atacante).Pos.Map, "TW" & Npclist(atacante).flags.Snd1)


If NpcImpactoNpc(atacante, Victima) Then
    
    If Npclist(Victima).flags.Snd2 > 0 Then
        Call SendData(ToNPCArea, Victima, Npclist(Victima).Pos.Map, "TW" & Npclist(Victima).flags.Snd2)
    Else
        Call SendData(ToNPCArea, Victima, Npclist(Victima).Pos.Map, "TW" & SND_IMPACTO2)
    End If

    If Npclist(atacante).MaestroUser > 0 Then
        Call SendData(ToNPCArea, atacante, Npclist(atacante).Pos.Map, "TW" & SND_IMPACTO)
    Else
        Call SendData(ToNPCArea, Victima, Npclist(Victima).Pos.Map, "TW" & SND_IMPACTO)
    End If
    Call NpcDañoNpc(atacante, Victima)
    
Else
    If Npclist(atacante).MaestroUser > 0 Then
        Call SendData(ToNPCArea, atacante, Npclist(atacante).Pos.Map, "TW" & SOUND_SWING)
    Else
        Call SendData(ToNPCArea, Victima, Npclist(Victima).Pos.Map, "TW" & SOUND_SWING)
    End If
End If

End Sub

Public Sub UsuarioAtacaNpc(ByVal UserIndex As Integer, ByVal NpcIndex As Integer)

If Distancia(UserList(UserIndex).Pos, Npclist(NpcIndex).Pos) > MAXDISTANCIAARCO Then
   Call SendData(ToIndex, UserIndex, 0, "||Estás muy lejos para disparar." & FONTTYPE_FIGHT)
   Exit Sub
End If

If UserList(UserIndex).Faccion.ArmadaReal = 1 And Npclist(NpcIndex).MaestroUser <> 0 Then
    If Not Criminal(Npclist(NpcIndex).MaestroUser) Then
        Call SendData(ToIndex, UserIndex, 0, "||Los soldados del Ejército Rohirrim tienen prohibido atacar ciudadanos y sus mascotas." & FONTTYPE_WARNING)
        Exit Sub
    End If
End If





If Not Criminal(UserIndex) And Npclist(NpcIndex).MaestroUser <> 0 Then
    If Not Criminal(Npclist(NpcIndex).MaestroUser) Then
     If UserList(UserIndex).flags.Seguro = True Then
        Call SendData(ToIndex, UserIndex, 0, "||No puedes atacar a las mascotas con el seguro activado." & FONTTYPE_WARNING)
        Exit Sub
  End If
  End If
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

'Prueba Orus atacar Mascotas
   If Npclist(NpcIndex).MaestroUser > 0 And _
        UserList(UserIndex).flags.Seguro = True Then
        Call SendData(ToIndex, UserIndex, 0, "||No puedes atacar mascotas con el seguro activado" & FONTTYPE_FIGHT)
        Exit Sub
    End If
    
'Hasta aqui

Call NpcAtacado(NpcIndex, UserIndex)

If UserImpactoNpc(UserIndex, NpcIndex) Then
    
    If Npclist(NpcIndex).flags.Snd2 > 0 Then
        Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "TW" & Npclist(NpcIndex).flags.Snd2)
    Else
        Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "TW" & SND_IMPACTO2)
    End If
    
    'Arma que paraliza
    If (UserList(UserIndex).Invent.WeaponEqpObjIndex = 587 Or UserList(UserIndex).Invent.WeaponEqpObjIndex = 1330) And UsoAgilidad(UserIndex) Then
            Npclist(NpcIndex).flags.Paralizado = 1
            Npclist(NpcIndex).Contadores.Paralisis = IntervaloParalizado
            Call SendData(ToIndex, UserIndex, 0, "||Has paralizado a tu enemigo" & FONTTYPE_FIGHT)
            'Npclist(NpcIndex).Counters.Paralisis = IntervaloParalizado
            'Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "TW" & Hechizos(Spell).WAV)
            'Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "CFX" & UserList(UserIndex).Char.CharIndex & "," & Hechizos(Spell).FXgrh & "," & Hechizos(Spell).loops)
            'Call SendData(ToIndex, UserIndex, 0, "PARADOK")
    End If
    
    Call UserDañoNpc(UserIndex, NpcIndex)
   
Else
    Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "TW" & SOUND_SWING)
    Call SendData(ToIndex, UserIndex, 0, "U1")
End If

If UserList(UserIndex).Invent.WeaponEqpObjIndex > 0 Then
    If ObjData(UserList(UserIndex).Invent.WeaponEqpObjIndex).NoCae = 1 Or _
    EsNewbie(UserIndex) Then Exit Sub
End If

'If UserList(UserIndex).flags.Privilegios < 1 Then
'    Call PifiaNPC(UserIndex)
'End If

End Sub

Public Sub UsuarioAtaca(ByVal UserIndex As Integer)

If UserList(UserIndex).flags.PuedeAtacar = 1 Then
    
    'Quitamos stamina
    If UserList(UserIndex).Stats.MinSta >= 10 Then
        Call QuitarSta(UserIndex, RandomNumber(1, 10))
    Else
        Call SendData(ToIndex, UserIndex, 0, "||Estas muy cansado para luchar." & FONTTYPE_INFO)
        Exit Sub
    End If
    
    UserList(UserIndex).flags.PuedeAtacar = 0
    
    Dim AttackPos As WorldPos
    AttackPos = UserList(UserIndex).Pos
    Call HeadtoPos(UserList(UserIndex).Char.Heading, AttackPos)
    
    'Exit if not legal
    If AttackPos.x < XMinMapSize Or AttackPos.x > XMaxMapSize Or AttackPos.y <= YMinMapSize Or AttackPos.y > YMaxMapSize Then
        Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "TW" & SOUND_SWING)
        Exit Sub
    End If
    
    Dim Index As Integer
    Index = MapData(AttackPos.Map, AttackPos.x, AttackPos.y).UserIndex
    
    'Look for user
    If Index > 0 Then
        Call UsuarioAtacaUsuario(UserIndex, MapData(AttackPos.Map, AttackPos.x, AttackPos.y).UserIndex)
        Call SendUserStatsBox(UserIndex)
        If MapData(AttackPos.Map, AttackPos.x, AttackPos.y).UserIndex <> 0 Then
            Call SendUserStatsBox(MapData(AttackPos.Map, AttackPos.x, AttackPos.y).UserIndex)
        End If
        Exit Sub
    End If
    
    'Look for NPC
    If MapData(AttackPos.Map, AttackPos.x, AttackPos.y).NpcIndex > 0 Then
    
        If Npclist(MapData(AttackPos.Map, AttackPos.x, AttackPos.y).NpcIndex).Attackable Then
            
            If Npclist(MapData(AttackPos.Map, AttackPos.x, AttackPos.y).NpcIndex).MaestroUser > 0 And _
               MapInfo(Npclist(MapData(AttackPos.Map, AttackPos.x, AttackPos.y).NpcIndex).Pos.Map).Pk = False Then
                    Call SendData(ToIndex, UserIndex, 0, "||No puedes atacar mascotas en zonas seguras" & FONTTYPE_FIGHT)
                    Exit Sub
            End If
               
            Call UsuarioAtacaNpc(UserIndex, MapData(AttackPos.Map, AttackPos.x, AttackPos.y).NpcIndex)
            
        Else
            Call SendData(ToIndex, UserIndex, 0, "||No puedes atacar a este NPC" & FONTTYPE_FIGHT)
        End If
        
        Call SendUserStatsBox(UserIndex)
        
        Exit Sub
    End If
    

    
    Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "TW" & SOUND_SWING)
    Call SendUserStatsBox(UserIndex)
End If


End Sub

Public Function UsuarioImpacto(ByVal AtacanteIndex As Integer, ByVal VictimaIndex As Integer) As Boolean

Dim ProbRechazo As Long
Dim Rechazo As Boolean
Dim ProbExito As Long
Dim PoderAtaque As Long
Dim UserPoderEvasion As Long
Dim UserPoderEvasionEscudo As Long
Dim Arma As Integer
Dim proyectil As Boolean
Dim SkillTacticas As Long
Dim SkillDefensa As Long

SkillTacticas = UserList(VictimaIndex).Stats.UserSkills(Tacticas)
SkillDefensa = UserList(VictimaIndex).Stats.UserSkills(Defensa)

Arma = UserList(AtacanteIndex).Invent.WeaponEqpObjIndex

If Arma > 0 Then
    proyectil = ObjData(Arma).proyectil = 1
End If

'Calculamos el poder de evasion...
UserPoderEvasion = PoderEvasion(VictimaIndex)

'Orus- Si no queremos que la daga escudo del asesino actúe como escudo sustituir esta linea por la primera.
'If UserList(VictimaIndex).Invent.EscudoEqpObjIndex > 0 And Not UserList(VictimaIndex).Invent.EscudoEqpObjIndex = DAGA_ESCUDO Then
If UserList(VictimaIndex).Invent.EscudoEqpObjIndex > 0 Then
   UserPoderEvasionEscudo = PoderEvasionEscudo(VictimaIndex)
   UserPoderEvasion = UserPoderEvasion + UserPoderEvasionEscudo
Else
    UserPoderEvasionEscudo = 0
End If

'Esta usando un arma ???
If UserList(AtacanteIndex).Invent.WeaponEqpObjIndex > 0 Then
    
    If proyectil Then
        PoderAtaque = PoderAtaqueProyectil(AtacanteIndex)
    Else
        PoderAtaque = PoderAtaqueArma(AtacanteIndex)
    End If
    ProbExito = Maximo(10, Minimo(90, 50 + _
                ((PoderAtaque - UserPoderEvasion) * 0.4)))
   
Else
    PoderAtaque = PoderAtaqueWresterling(AtacanteIndex)
    PoderAtaque = Fix(PoderAtaque)
    ProbExito = Maximo(10, Minimo(90, 50 + _
                ((PoderAtaque - UserPoderEvasion) * 0.4)))
    
End If
UsuarioImpacto = (RandomNumber(1, 100) <= ProbExito)

' el usuario esta usando un escudo ???

'Orus- Si no queremos que la daga escudo del asesino actúe como escudo sustituir esta linea por la primera.
'If UserList(VictimaIndex).Invent.EscudoEqpObjIndex > 0 And Not UserList(VictimaIndex).Invent.EscudoEqpObjIndex = DAGA_ESCUDO Then
If UserList(VictimaIndex).Invent.EscudoEqpObjIndex > 0 Then
    
    'Fallo ???
    If UsuarioImpacto = False Then
      ProbRechazo = Maximo(10, Minimo(90, 100 * (SkillDefensa / (SkillDefensa + SkillTacticas))))
      Rechazo = (RandomNumber(1, 100) <= ProbRechazo)
      If Rechazo = True Then
      'Se rechazo el ataque con el escudo
              Call SendData(ToPCArea, AtacanteIndex, UserList(AtacanteIndex).Pos.Map, "TW" & SND_ESCUDO)
              Call SendData(ToIndex, AtacanteIndex, 0, "8")
              Call SendData(ToIndex, VictimaIndex, 0, "7")
              Call SubirSkill(VictimaIndex, Defensa)
      End If
    End If
End If
    
If UsuarioImpacto Then
   If Arma > 0 Then
           If Not proyectil Then
                  Call SubirSkill(AtacanteIndex, Armas)
           Else
                  Call SubirSkill(AtacanteIndex, Proyectiles)
           End If
   Else
        Call SubirSkill(AtacanteIndex, Wresterling)
   End If
End If

End Function

Public Sub UsuarioAtacaUsuario(ByVal AtacanteIndex As Integer, ByVal VictimaIndex As Integer)

If Not PuedeAtacar(AtacanteIndex, VictimaIndex) Then Exit Sub

If Distancia(UserList(AtacanteIndex).Pos, UserList(VictimaIndex).Pos) > MAXDISTANCIAARCO Then
   Call SendData(ToIndex, AtacanteIndex, 0, "||Estás muy lejos para disparar." & FONTTYPE_FIGHT)
   Exit Sub
End If

If UserList(VictimaIndex).flags.Dormido Then
    Call SendData(ToIndex, VictimaIndex, 0, "SOK")
    UserList(VictimaIndex).flags.Paralizado = 0
    Call SendData(ToIndex, VictimaIndex, 0, "PARADOK")
    UserList(VictimaIndex).flags.Ceguera = 0
    Call SendData(ToIndex, VictimaIndex, 0, "NSEGUE")
    Call SendData(ToIndex, VictimaIndex, 0, "||Te despiertas!!" & FONTTYPE_INFO)
    UserList(VictimaIndex).flags.Dormido = False
    UserList(VictimaIndex).flags.Dormir = 0
End If

Call UsuarioAtacadoPorUsuario(AtacanteIndex, VictimaIndex)

If UsuarioImpacto(AtacanteIndex, VictimaIndex) Then
    Call SendData(ToPCArea, AtacanteIndex, UserList(AtacanteIndex).Pos.Map, "TW" & SND_IMPACTO)
    
    'Arma que paraliza
    If (UserList(AtacanteIndex).Invent.WeaponEqpObjIndex = 587 Or UserList(AtacanteIndex).Invent.WeaponEqpObjIndex = 1330) And UsoAgilidad(AtacanteIndex) Then
        If UserList(VictimaIndex).flags.Paralizado = 0 Then
            UserList(VictimaIndex).flags.Paralizado = 1
            UserList(VictimaIndex).Counters.Paralisis = IntervaloParalizado
            Call SendData(ToIndex, AtacanteIndex, 0, "||Has paralizado a tu enemigo" & FONTTYPE_FIGHT)
            'Npclist(NpcIndex).Counters.Paralisis = IntervaloParalizado
            'Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "TW" & Hechizos(Spell).WAV)
            'Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "CFX" & UserList(UserIndex).Char.CharIndex & "," & Hechizos(Spell).FXgrh & "," & Hechizos(Spell).loops)
            Call SendData(ToIndex, VictimaIndex, 0, "PARADOK")
        End If
    End If
    
    If UserList(VictimaIndex).flags.Navegando = 0 Then
        'Si ataca con espada de hielo
        If UserList(AtacanteIndex).Invent.WeaponEqpObjIndex = 937 Then
            Call SendData(ToPCArea, VictimaIndex, UserList(VictimaIndex).Pos.Map, "CFX" & UserList(VictimaIndex).Char.CharIndex & "," & FXHIELO & "," & 0)
        'si ataca con espada de fuego
        ElseIf UserList(AtacanteIndex).Invent.WeaponEqpObjIndex = 848 Then
            Call SendData(ToPCArea, VictimaIndex, UserList(VictimaIndex).Pos.Map, "CFX" & UserList(VictimaIndex).Char.CharIndex & "," & FXFUEGO & "," & 0)
        'si ataca con cualquier otra arma
        Else
            Call SendData(ToPCArea, VictimaIndex, UserList(VictimaIndex).Pos.Map, "CFX" & UserList(VictimaIndex).Char.CharIndex & "," & FXSANGRE & "," & 0)
        End If
    End If
    
    Call UserDañoUser(AtacanteIndex, VictimaIndex)
    
    If UserList(AtacanteIndex).Invent.WeaponEqpObjIndex > 0 Then
        If ObjData(UserList(AtacanteIndex).Invent.WeaponEqpObjIndex).Desangrado > 0 Then
    
        'desangrarlo
        If RandomNumber(1, 100) < 60 Then
            UserList(VictimaIndex).flags.Desangrado = ObjData(UserList(AtacanteIndex).Invent.WeaponEqpObjIndex).Desangrado
            Call SendData(ToIndex, VictimaIndex, 0, "||¡¡Has recibido un corte profundo y te estás desangrando!!" & FONTTYPE_FIGHT)
        End If

        End If
    End If
    
Else
    Call SendData(ToPCArea, AtacanteIndex, UserList(AtacanteIndex).Pos.Map, "TW" & SOUND_SWING)
    Call SendData(ToIndex, AtacanteIndex, 0, "U1")
    Call SendData(ToIndex, VictimaIndex, 0, "U3" & UserList(AtacanteIndex).Name)
End If

If UserList(AtacanteIndex).Invent.WeaponEqpObjIndex > 0 Then
    If ObjData(UserList(AtacanteIndex).Invent.WeaponEqpObjIndex).NoCae = 1 Or _
    EsNewbie(AtacanteIndex) Then Exit Sub
End If

'If UserList(AtacanteIndex).flags.Privilegios < 1 Then
'    Call PifiaUser(AtacanteIndex, VictimaIndex)
'End If

End Sub

Public Sub UserDañoUser(ByVal AtacanteIndex As Integer, ByVal VictimaIndex As Integer)
Dim daño As Variant, antdaño As Integer
Dim Lugar As Integer, absorbido As Long
Dim defbarco As Integer
Dim PierdeExp

Dim Obj As ObjData

daño = CalcularDaño(AtacanteIndex)
antdaño = daño

If UserList(AtacanteIndex).flags.Navegando = 1 Then
     Obj = ObjData(UserList(AtacanteIndex).Invent.BarcoObjIndex)
     daño = daño + RandomNumber(Obj.MinHIT, Obj.MaxHIT)
End If

If UserList(VictimaIndex).flags.Navegando = 1 Then
     Obj = ObjData(UserList(VictimaIndex).Invent.BarcoObjIndex)
     defbarco = RandomNumber(Obj.MinDef, Obj.MaxDef)
End If

'------------- monta
If UserList(AtacanteIndex).flags.Montando = 1 Then
     Obj = ObjData(UserList(AtacanteIndex).Invent.MonturaObjIndex)
     daño = daño + RandomNumber(Obj.MinHIT, Obj.MaxHIT)
End If

If UserList(VictimaIndex).flags.Montando = 1 Then
     Obj = ObjData(UserList(VictimaIndex).Invent.MonturaObjIndex)
     defbarco = RandomNumber(Obj.MinDef, Obj.MaxDef)
End If

If UserList(AtacanteIndex).Invent.EscudoEqpObjIndex = DAGA_ESCUDO Then _
daño = daño + (daño \ 3)


Lugar = RandomNumber(1, 6)

Select Case Lugar
  
  Case bCabeza
        'Si tiene casco absorbe el golpe
        If UserList(VictimaIndex).Invent.CascoEqpObjIndex > 0 Then
           Obj = ObjData(UserList(VictimaIndex).Invent.CascoEqpObjIndex)
           absorbido = RandomNumber(Obj.MinDef, Obj.MaxDef)
           absorbido = absorbido + defbarco
           daño = daño - absorbido
           If daño < 0 Then daño = 1
        End If
  Case Else
        'Si tiene armadura absorbe el golpe
        If UserList(VictimaIndex).Invent.ArmourEqpObjIndex > 0 Then
           Obj = ObjData(UserList(VictimaIndex).Invent.ArmourEqpObjIndex)
           absorbido = RandomNumber(Obj.MinDef, Obj.MaxDef)
           absorbido = absorbido + defbarco
           daño = daño - absorbido
           If daño < 0 Then daño = 1
        End If
End Select
daño = Fix(daño)
Call SendData(ToIndex, AtacanteIndex, 0, "N5" & Lugar & "," & daño & "," & UserList(VictimaIndex).Name)
Call SendData(ToIndex, VictimaIndex, 0, "N4" & Lugar & "," & daño & "," & UserList(AtacanteIndex).Name)

UserList(VictimaIndex).Stats.MinHP = UserList(VictimaIndex).Stats.MinHP - daño
daño = Fix(daño)
Call SendData(ToPCArea, VictimaIndex, UserList(VictimaIndex).Pos.Map, "||" & vbRed & "°" & daño & "°" & UserList(VictimaIndex).Char.CharIndex)


'Llamada al crítico o al éxito total ;)
If CriticoUser(AtacanteIndex, VictimaIndex) Then
    If UserList(VictimaIndex).Stats.MinHP > daño Then
        UserList(VictimaIndex).Stats.MinHP = UserList(VictimaIndex).Stats.MinHP - daño
        daño = daño * 2
        daño = Fix(daño)
        Call SendData(ToPCArea, VictimaIndex, UserList(VictimaIndex).Pos.Map, "||" & vbYellow & "°" & "Crítico: " & daño & "°" & UserList(VictimaIndex).Char.CharIndex)
    End If
End If

    If GolpeFinalUser(AtacanteIndex, VictimaIndex) Then
        If UserList(VictimaIndex).Stats.MinHP > 1 Then
            UserList(VictimaIndex).Stats.MinHP = 1
            Call SendData(ToPCArea, VictimaIndex, UserList(VictimaIndex).Pos.Map, "||" & vbYellow & "°" & "Golpe Final" & "°" & UserList(VictimaIndex).Char.CharIndex)
        End If
    End If

If UserList(AtacanteIndex).flags.Hambre = 0 And UserList(AtacanteIndex).flags.Sed = 0 And UserList(AtacanteIndex).flags.Dormir = 0 Then
        'Si usa un arma quizas suba "Combate con armas"
        If UserList(AtacanteIndex).Invent.WeaponEqpObjIndex > 0 Then
                Call SubirSkill(AtacanteIndex, Armas)
        Else
        'sino tal vez lucha libre
                Call SubirSkill(AtacanteIndex, Wresterling)
        End If
        
        Call SubirSkill(AtacanteIndex, Tacticas)
        
        'Trata de apuñalar por la espalda al enemigo
        If PuedeApuñalar(AtacanteIndex) Then
                Call DoApuñalar(AtacanteIndex, 0, VictimaIndex, daño)
                Call SubirSkill(AtacanteIndex, Apuñalar)
        End If
End If


If UserList(VictimaIndex).Stats.MinHP <= 0 Then
     
     Call ContarMuerte(VictimaIndex, AtacanteIndex)
     
     '<<<<<<<<<< Modulo para ganar experiencia por matar otro user >>>>>>>>>
        
     '   If Not EsNewbie(AtacanteIndex) And Not EsNewbie(VictimaIndex) Then
     '   If UserList(AtacanteIndex).Stats.ELV < (UserList(VictimaIndex).Stats.ELV + 5) Then
     '       'Comprobamos si tiene menos del 10% de exp q necesita pa subir
     '       If UserList(VictimaIndex).Stats.Exp > UserList(VictimaIndex).Stats.ELU * 0.1 Then
     '           PierdeExp = UserList(VictimaIndex).Stats.ELU * 0.01
     '           PierdeExp = Round(PierdeExp, 0)
     '           If PierdeExp = 0 Then PierdeExp = 1
     '           Call AddtoVar(UserList(AtacanteIndex).Stats.Exp, PierdeExp, MAXEXP)
     '           Call CheckUserLevel(AtacanteIndex)
     '           Call SendData(ToIndex, AtacanteIndex, 0, "||Has ganado " & PierdeExp & " puntos de experiencia" & FONTTYPE_FIGHT)
     '       Else
     '           PierdeExp = UserList(VictimaIndex).Stats.Exp
     '           Call AddtoVar(UserList(AtacanteIndex).Stats.Exp, PierdeExp, MAXEXP)
     '           Call CheckUserLevel(AtacanteIndex)
     '           Call SendData(ToIndex, AtacanteIndex, 0, "||Has ganado " & PierdeExp & " puntos de experiencia" & FONTTYPE_FIGHT)
     '       End If
     '       'Restamos la exp del derrotado
     '       If UserList(VictimaIndex).Stats.Exp <= PierdeExp Then
     '               UserList(VictimaIndex).Stats.Exp = 0
     '               Call SendData(ToIndex, VictimaIndex, 0, "||Has perdido todos tus puntos de experiencia" & FONTTYPE_FIGHT)
     '           Else
     '               UserList(VictimaIndex).Stats.Exp = UserList(VictimaIndex).Stats.Exp - PierdeExp
     '               Call SendData(ToIndex, VictimaIndex, 0, "||Has perdido " & PierdeExp & " puntos de experiencia" & FONTTYPE_FIGHT)
     '       End If
     '   End If
     '   End If
     '
    '<<<<<<<<<< Fin del modulo para ganar experiencia por matar otro user >>>>>>>>>
     
     ' Para que las mascotas no sigan intentando luchar y
     ' comiencen a seguir al amo
     Dim j As Integer
     For j = 1 To MAXMASCOTAS
        If UserList(AtacanteIndex).MascotasIndex(j) > 0 Then
            If Npclist(UserList(AtacanteIndex).MascotasIndex(j)).Target = VictimaIndex Then Npclist(UserList(AtacanteIndex).MascotasIndex(j)).Target = 0
            Call FollowAmo(UserList(AtacanteIndex).MascotasIndex(j))
        End If
     Next j

     Call ActStats(VictimaIndex, AtacanteIndex)
End If
        

'Controla el nivel del usuario
Call CheckUserLevel(AtacanteIndex)


End Sub

Sub UsuarioAtacadoPorUsuario(ByVal AttackerIndex As Integer, ByVal VictimIndex As Integer)

If UserList(AttackerIndex).GuildInfo.GuildName = "" Or UserList(VictimIndex).GuildInfo.GuildName = "" Then

    If Not Criminal(AttackerIndex) And Not Criminal(VictimIndex) Then
        If UserList(AttackerIndex).Pos.Map <> 106 And UserList(VictimIndex).Pos.Map <> 106 And _
         UserList(AttackerIndex).Pos.Map <> 228 And UserList(VictimIndex).Pos.Map <> 228 Then
            Call VolverCriminal(AttackerIndex)
        End If
    End If
'Orus (Ponemos lo mismo que arriba ya que aunque no llamaba a volverse criminal al darle reputacion se volvia)
    If Not Criminal(AttackerIndex) And Not Criminal(VictimIndex) Then
        If UserList(AttackerIndex).Pos.Map <> 106 And UserList(VictimIndex).Pos.Map <> 106 And _
         UserList(AttackerIndex).Pos.Map <> 228 And UserList(VictimIndex).Pos.Map <> 228 Then
          Call AddtoVar(UserList(AttackerIndex).Reputacion.BandidoRep, vlASALTO, MAXREP)
    Else
          Call AddtoVar(UserList(AttackerIndex).Reputacion.NobleRep, vlNoble, MAXREP)
    End If
    End If
    
Else 'Tiene clan

    If Not UserList(AttackerIndex).GuildRef.IsEnemy(UserList(VictimIndex).GuildInfo.GuildName) Then
        
            If Not Criminal(AttackerIndex) And Not Criminal(VictimIndex) Then
                    If UserList(AttackerIndex).Pos.Map <> 106 And UserList(VictimIndex).Pos.Map <> 106 And _
                        UserList(AttackerIndex).Pos.Map <> 228 And UserList(VictimIndex).Pos.Map <> 228 Then
                        Call VolverCriminal(AttackerIndex)
                    End If
            End If
            
            If Not Criminal(VictimIndex) Then
                  Call AddtoVar(UserList(AttackerIndex).Reputacion.BandidoRep, vlASALTO, MAXREP)
            Else
                  Call AddtoVar(UserList(AttackerIndex).Reputacion.NobleRep, vlNoble, MAXREP)
            End If
            
    Else
            
            If Not Criminal(VictimIndex) Then
                  Call AddtoVar(UserList(AttackerIndex).Reputacion.BandidoRep, vlASALTO, MAXREP)
            Else
                  Call AddtoVar(UserList(AttackerIndex).Reputacion.NobleRep, vlNoble, MAXREP)
            End If
            
            'Call GiveGuildPoints(1, AttackerIndex, False)
    
    End If
    

End If

Call AllMascotasAtacanUser(AttackerIndex, VictimIndex)
Call AllMascotasAtacanUser(VictimIndex, AttackerIndex)


End Sub

Sub AllMascotasAtacanUser(ByVal Victim As Integer, ByVal Maestro As Integer)
'Reaccion de las mascotas
Dim iCount As Integer

For iCount = 1 To MAXMASCOTAS
    If UserList(Maestro).MascotasIndex(iCount) > 0 Then
            Npclist(UserList(Maestro).MascotasIndex(iCount)).flags.AttackedBy = UserList(Victim).Name
            Npclist(UserList(Maestro).MascotasIndex(iCount)).Movement = NPCDEFENSA
            Npclist(UserList(Maestro).MascotasIndex(iCount)).Hostile = 1
    End If
Next iCount

End Sub

Public Function PuedeAtacar(ByVal AttackerIndex As Integer, ByVal VictimIndex As Integer) As Boolean

If MapData(UserList(VictimIndex).Pos.Map, UserList(VictimIndex).Pos.x, UserList(VictimIndex).Pos.y).trigger = 4 Then
    Call SendData(ToIndex, AttackerIndex, 0, "||No puedes pelear aquí." & FONTTYPE_WARNING)
    PuedeAtacar = False
    Exit Function
End If


If Not Criminal(VictimIndex) And UserList(AttackerIndex).Faccion.ArmadaReal = 1 And UserList(AttackerIndex).Pos.Map <> 228 Then
    Call SendData(ToIndex, AttackerIndex, 0, "||Los soldados del Ejercito Rohirrim tienen prohibido atacar ciudadanos." & FONTTYPE_WARNING)
    PuedeAtacar = False
    Exit Function
End If

'Se asegura que la victima no es un GM
If UserList(VictimIndex).flags.Privilegios >= 1 Then
    'SendData ToIndex, AttackerIndex, 0, "||¡¡No puedes atacar a los Valar!! " & FONTTYPE_WARNING
    PuedeAtacar = False
    Exit Function
End If

If UserList(VictimIndex).flags.Muerto = 1 Then
    SendData ToIndex, AttackerIndex, 0, "||No puedes atacar a un espíritu" & FONTTYPE_WARNING
    PuedeAtacar = False
    Exit Function
End If

If UserList(AttackerIndex).flags.Muerto = 1 Then
    SendData ToIndex, AttackerIndex, 0, "||No puedes atacar porque estás muerto" & FONTTYPE_WARNING
    PuedeAtacar = False
    Exit Function
End If
'Orus (quitar los userlist y en vez de and poner then)
If UserList(AttackerIndex).flags.Seguro Then
        If Not Criminal(VictimIndex) And _
        UserList(VictimIndex).Pos.Map <> 106 And _
        UserList(VictimIndex).Pos.Map <> 228 Then
                Call SendData(ToIndex, AttackerIndex, 0, "||No puedes atacar ciudadanos, para hacerlo debes desactivar el seguro apretando la tecla F10" & FONTTYPE_WARNING)
                Exit Function
        End If
 


'/Orus

End If

    If UserList(AttackerIndex).flags.Party = 1 Then
        If (UserList(AttackerIndex).flags.PartyNum = UserList(VictimIndex).flags.PartyNum) And _
        UserList(VictimIndex).Pos.Map <> 106 And _
        UserList(VictimIndex).Pos.Map <> 228 Then
            Call SendData(ToIndex, AttackerIndex, 0, "||No puedes atacar a los miembros de tu misma party." & FONTTYPE_WARNING)
            PuedeAtacar = False
            Exit Function
        End If
    End If

    

If Not (UserList(AttackerIndex).ECivil = "Soltero") And Not (UserList(AttackerIndex).ECivil = "Soltera") Then
If ((UCase$(Right$(UserList(AttackerIndex).ECivil, Len(UserList(AttackerIndex).ECivil) - 10)) = UCase$(UserList(VictimIndex).Name)) _
    Or (UCase$(Right$(UserList(AttackerIndex).ECivil, Len(UserList(AttackerIndex).ECivil) - 13)) = UCase$(UserList(VictimIndex).Name))) _
    And UserList(VictimIndex).Pos.Map <> 106 And _
    UserList(VictimIndex).Pos.Map <> 228 Then
    SendData ToIndex, AttackerIndex, 0, "||¡No puedes atacar a la persona que amas!" & FONTTYPE_WARNING
    PuedeAtacar = False
    Exit Function
End If
End If

If UserList(AttackerIndex).GuildInfo.GuildName = UserList(VictimIndex).GuildInfo.GuildName And UserList(VictimIndex).Pos.Map <> 106 And _
UserList(AttackerIndex).GuildInfo.GuildName <> "" And UserList(VictimIndex).Pos.Map <> 228 Then
    SendData ToIndex, AttackerIndex, 0, "||¡No puedes atacar a personas de tu clan!" & FONTTYPE_WARNING
    PuedeAtacar = False
    Exit Function
End If

If MapInfo(UserList(VictimIndex).Pos.Map).Pk = False Then

    If UserList(VictimIndex).Stats.ELV < 15 Then
        Call SendData(ToIndex, AttackerIndex, 0, "||Los personajes menores a nivel 15 no pueden ser atacados en las ciudades." & FONTTYPE_WARNING)
        PuedeAtacar = False
        Exit Function
    End If

    'Si es armada real y esta en una ciudad criminal, no ataca
    If UserList(AttackerIndex).Faccion.ArmadaReal = 1 And MapInfo(UserList(VictimIndex).Pos.Map).Criminal = 1 Then
        Call SendData(ToIndex, AttackerIndex, 0, "||En las ciudades pertenecientes a Sauron no puedes atacar." & FONTTYPE_WARNING)
        PuedeAtacar = False
        Exit Function
    'Si es armada del caos y esta en una ciudad buena, no ataca
    ElseIf UserList(AttackerIndex).Faccion.FuerzasCaos = 1 And MapInfo(UserList(VictimIndex).Pos.Map).Criminal = 2 Then
        Call SendData(ToIndex, AttackerIndex, 0, "||En las ciudades de los Rohirrim no puedes atacar." & FONTTYPE_WARNING)
        PuedeAtacar = False
        Exit Function
    'Si es armada real y esta en una ciudad buena, ataca
    ElseIf UserList(AttackerIndex).Faccion.ArmadaReal = 1 And MapInfo(UserList(VictimIndex).Pos.Map).Criminal = 2 Then
        PuedeAtacar = True
        Exit Function
    'Si es armada del caos y esta en una ciudad criminal, ataca
    ElseIf UserList(AttackerIndex).Faccion.FuerzasCaos = 1 And MapInfo(UserList(VictimIndex).Pos.Map).Criminal = 1 Then
        If UserList(VictimIndex).Faccion.FuerzasCaos = 1 Then
            Call SendData(ToIndex, AttackerIndex, 0, "||El código haradrim no permite atacarse entre compañeros en ciudades de Sauron." & FONTTYPE_WARNING)
            PuedeAtacar = False
            Exit Function
        Else
            PuedeAtacar = True
            Exit Function
        End If
    End If

    Call SendData(ToIndex, AttackerIndex, 0, "||Esta es una zona segura, aquí no puedes atacar a otros usuarios." & FONTTYPE_WARNING)
    PuedeAtacar = False
    Exit Function
End If

PuedeAtacar = True

End Function


