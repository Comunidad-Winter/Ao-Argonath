Attribute VB_Name = "UsUaRiOs"
'Argentum Online 0.9.0.2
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

'Function TienePalantir(ByVal UserIndex As Integer) As Boolean
'Dim i As Integer
    
    'For i = 1 To MAX_INVENTORY_SLOTS
        'If UserList(UserIndex).Invent.Object(i).ObjIndex = 599 Then
            'TienePalantir = True
            'Call QuitarUserInvItem(UserIndex, i, 1)
            'Exit Function
        'End If
    'Next i
    
'End Function

'?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿
'?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿
'?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿
'                        Modulo Usuarios
'?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿
'?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿
'?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿
'Rutinas de los usuarios
'?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿
'?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿
'?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿

Sub ActStats(ByVal VictimIndex As Integer, ByVal AttackerIndex As Integer)

Dim DaExp As Integer
Dim tit As String, auxcad As String
Dim N As Integer
Dim f As String
Dim i As Integer
        
DaExp = CInt(UserList(VictimIndex).Stats.ELV * 2)

Call AddtoVar(UserList(AttackerIndex).Stats.Exp, DaExp, MaxExp)
     
'Lo mata
Call SendData(ToIndex, AttackerIndex, 0, "||Has matado a " & UserList(VictimIndex).Name & "!" & FONTTYPE_FIGHT)
Call SendData(ToIndex, AttackerIndex, 0, "||Has ganado " & DaExp & " puntos de experiencia." & FONTTYPE_FIGHT)
      
Call SendData(ToIndex, VictimIndex, 0, "||" & UserList(AttackerIndex).Name & " te ha matado!" & FONTTYPE_FIGHT)

If UCase$(UserList(AttackerIndex).Stats.Cazando) = UCase$(UserList(VictimIndex).Name) Then

    f = App.Path & "\foros\" & UCase$(UserList(VictimIndex).Name) & ".czp"

    If FileExist(f, vbNormal) Then

        N = FreeFile
        Open f For Input Shared As #N
            Input #N, tit
            Input #N, auxcad
        Close #N
            
        auxcad = Right$(auxcad, Len(auxcad) - 21)
            
        Call SendData(ToAll, 0, 0, "||" & auxcad & " ha sido cazado por " & UserList(AttackerIndex).Name & FONTTYPE_FIGHT)
        Call SendData(ToAll, 0, 0, "||Su recompensa será de " & tit & " monedas de oro." & FONTTYPE_FIGHT)
        
        UserList(AttackerIndex).Stats.Banco = UserList(AttackerIndex).Stats.Banco + val(tit)
        
        For i = 1 To LastUser
        
            If UCase$(UserList(i).Stats.Cazando) = UCase$(UserList(VictimIndex).Name) Then
                Call SendData(ToIndex, i, 0, "||No sigas buscando, la caza por ese personaje ha terminado." & FONTTYPE_FIGHT)
                UserList(i).Stats.Cazando = ""
            End If
            
        Next i
        
        Kill f

    End If
            
End If
'Orus (Añadimos las lineas de los mapas 106 y 228)
If Not Criminal(VictimIndex) Then
    If UserList(AttackerIndex).Pos.Map <> 106 And UserList(VictimIndex).Pos.Map <> 106 And _
         UserList(AttackerIndex).Pos.Map <> 228 And UserList(VictimIndex).Pos.Map <> 228 Then
     Call AddtoVar(UserList(AttackerIndex).Reputacion.AsesinoRep, vlASESINO * 2, MAXREP)
     UserList(AttackerIndex).Reputacion.BurguesRep = 0
     UserList(AttackerIndex).Reputacion.NobleRep = 0
     UserList(AttackerIndex).Reputacion.PlebeRep = 0
Else
     Call AddtoVar(UserList(AttackerIndex).Reputacion.NobleRep, vlNoble, MAXREP)
End If
End If

If UserList(VictimIndex).Stats.MinHP < 1 Then
    UserList(VictimIndex).Stats.MinHP = 0
    Call SendData(ToPCArea, VictimIndex, UserList(VictimIndex).Pos.Map, "||" & vbYellow & "°" & " " & "°" & UserList(VictimIndex).Char.CharIndex)
    Call UserDie(VictimIndex)
End If

Call AddtoVar(UserList(AttackerIndex).Stats.UsuariosMatados, 1, 31000)

If UserList(AttackerIndex).Pos.Map = 228 Then
    Call SendData(ToIndex, AttackerIndex, 0, "||Has salido de la sala de duelos." & FONTTYPE_INFO)
    Call SendData(ToAll, 0, 0, "||" & UserList(AttackerIndex).Name & " ha ganado un duelo contra " & UserList(VictimIndex).Name & "." & FONTTYPE_INFO)
    Call WarpUserChar(AttackerIndex, UserList(AttackerIndex).DueloPos.Map, UserList(AttackerIndex).DueloPos.x, UserList(AttackerIndex).DueloPos.y, True)
    UserList(AttackerIndex).Stats.Combatiendo = "0"
    'Exit Sub
End If

'Log
'Call LogAsesinato(UserList(AttackerIndex).Name & " asesinó a " & UserList(VictimIndex).Name)
 Call SendData(ToAll, 0, 0, UserList(AttackerIndex).Name & " asesinó a " & UserList(VictimIndex).Name & FONTTYPE_INFO)
End Sub


Sub RevivirUsuario(ByVal UserIndex As Integer)

UserList(UserIndex).flags.Muerto = 0
UserList(UserIndex).Stats.MinHP = 10

If UserList(UserIndex).flags.Montando = 0 Then
    Call DarCuerpoDesnudo(UserIndex)
Else
    UserList(UserIndex).Char.Body = ObjData(UserList(UserIndex).Invent.MonturaObjIndex).Ropaje
End If
    
Call ChangeUserChar(ToMap, 0, UserList(UserIndex).Pos.Map, UserIndex, UserList(UserIndex).Char.Body, UserList(UserIndex).OrigChar.Head, UserList(UserIndex).Char.Heading, UserList(UserIndex).Char.WeaponAnim, UserList(UserIndex).Char.ShieldAnim, UserList(UserIndex).Char.CascoAnim)
Call SendUserStatsBox(UserIndex)
If UserList(UserIndex).flags.Party = 1 Then ActualizarVidas (UserIndex)
End Sub


Sub ChangeUserChar(ByVal sndRoute As Byte, ByVal sndIndex As Integer, ByVal sndMap As Integer, ByVal UserIndex As Integer, _
ByVal Body As Integer, ByVal Head As Integer, ByVal Heading As Byte, _
ByVal Arma As Integer, ByVal Escudo As Integer, ByVal Casco As Integer)

On Error Resume Next

UserList(UserIndex).Char.Body = Body
UserList(UserIndex).Char.Head = Head
UserList(UserIndex).Char.Heading = Heading
UserList(UserIndex).Char.WeaponAnim = Arma
UserList(UserIndex).Char.ShieldAnim = Escudo
UserList(UserIndex).Char.CascoAnim = Casco

Call SendData(sndRoute, sndIndex, sndMap, "CP" & UserList(UserIndex).Char.CharIndex & "," & Body & "," & Head & "," & Heading & "," & Arma & "," & Escudo & "," & UserList(UserIndex).Char.FX & "," & UserList(UserIndex).Char.loops & "," & Casco & "," & UserList(UserIndex).flags.macreando)

End Sub


Sub EnviarSubirNivel(ByVal UserIndex As Integer, ByVal Puntos As Integer)
Call SendData(ToIndex, UserIndex, 0, "SUNI" & Puntos)
End Sub

Sub EnviarSkills(ByVal UserIndex As Integer)

Dim i As Integer
Dim cad$
For i = 1 To NUMSKILLS
   cad$ = cad$ & UserList(UserIndex).Stats.UserSkills(i) & ","
Next
SendData ToIndex, UserIndex, 0, "SKILLS" & cad$
End Sub

Sub EnviarFama(ByVal UserIndex As Integer)
Dim cad$
cad$ = cad$ & UserList(UserIndex).Reputacion.AsesinoRep & ","
cad$ = cad$ & UserList(UserIndex).Reputacion.BandidoRep & ","
cad$ = cad$ & UserList(UserIndex).Reputacion.BurguesRep & ","
cad$ = cad$ & UserList(UserIndex).Reputacion.LadronesRep & ","
cad$ = cad$ & UserList(UserIndex).Reputacion.NobleRep & ","
cad$ = cad$ & UserList(UserIndex).Reputacion.PlebeRep & ","

Dim L As Long
L = (-UserList(UserIndex).Reputacion.AsesinoRep) + _
    (-UserList(UserIndex).Reputacion.BandidoRep) + _
    UserList(UserIndex).Reputacion.BurguesRep + _
    (-UserList(UserIndex).Reputacion.LadronesRep) + _
    UserList(UserIndex).Reputacion.NobleRep + _
    UserList(UserIndex).Reputacion.PlebeRep
L = L / 6

UserList(UserIndex).Reputacion.Promedio = L

cad$ = cad$ & UserList(UserIndex).Reputacion.Promedio

SendData ToIndex, UserIndex, 0, "FAMA" & cad$

End Sub

Sub EnviarAtrib(ByVal UserIndex As Integer)
Dim i As Integer
Dim cad$
For i = 1 To NUMATRIBUTOS
  cad$ = cad$ & UserList(UserIndex).Stats.UserAtributos(i) & ","
Next
Call SendData(ToIndex, UserIndex, 0, "ATR" & cad$)
End Sub

Sub EraseUserChar(sndRoute As Byte, sndIndex As Integer, sndMap As Integer, UserIndex As Integer)

On Error GoTo errorhandler
   
    CharList(UserList(UserIndex).Char.CharIndex) = 0
    
    If UserList(UserIndex).Char.CharIndex = LastChar Then
        Do Until CharList(LastChar) > 0
            LastChar = LastChar - 1
            If LastChar = 0 Then Exit Do
        Loop
    End If
    
    MapData(UserList(UserIndex).Pos.Map, UserList(UserIndex).Pos.x, UserList(UserIndex).Pos.y).UserIndex = 0
    
    'Le mandamos el mensaje para que borre el personaje a los clientes que este en el mismo mapa
    Call SendData(ToMap, UserIndex, UserList(UserIndex).Pos.Map, "BP" & UserList(UserIndex).Char.CharIndex)
    
    UserList(UserIndex).Char.CharIndex = 0
    
    NumChars = NumChars - 1
    
    Exit Sub
    
errorhandler:
        Call LogError("Error en EraseUserchar")

End Sub

Sub MakeUserChar(sndRoute As Byte, sndIndex As Integer, sndMap As Integer, UserIndex As Integer, ByVal Map As Integer, ByVal x As Integer, ByVal y As Integer)
On Error Resume Next

Dim CharIndex As Integer

If InMapBounds(Map, x, y) Then

       'If needed make a new character in list
       If UserList(UserIndex).Char.CharIndex = 0 Then
           CharIndex = NextOpenCharIndex
           UserList(UserIndex).Char.CharIndex = CharIndex
           CharList(CharIndex) = UserIndex
       End If
       
       'Place character on map
       MapData(Map, x, y).UserIndex = UserIndex
       
       'Send make character command to clients
       Dim klan$
       klan$ = UserList(UserIndex).GuildInfo.GuildName
       Dim bCr As Byte
       bCr = Criminal(UserIndex)
       If klan$ <> "" Then
            Call SendData(sndRoute, sndIndex, sndMap, "CC" & UserList(UserIndex).Char.Body & "," & UserList(UserIndex).Char.Head & "," & UserList(UserIndex).Char.Heading & "," & UserList(UserIndex).Char.CharIndex & "," & x & "," & y & "," & UserList(UserIndex).Char.WeaponAnim & "," & UserList(UserIndex).Char.ShieldAnim & "," & UserList(UserIndex).Char.FX & "," & 999 & "," & UserList(UserIndex).Char.CascoAnim & "," & UserList(UserIndex).Name & " <" & klan$ & ">" & "," & bCr & "," & UserList(UserIndex).flags.Privilegios & "," & UserList(UserIndex).Clase & "," & UserList(UserIndex).flags.macreando)
       Else
            Call SendData(sndRoute, sndIndex, sndMap, "CC" & UserList(UserIndex).Char.Body & "," & UserList(UserIndex).Char.Head & "," & UserList(UserIndex).Char.Heading & "," & UserList(UserIndex).Char.CharIndex & "," & x & "," & y & "," & UserList(UserIndex).Char.WeaponAnim & "," & UserList(UserIndex).Char.ShieldAnim & "," & UserList(UserIndex).Char.FX & "," & 999 & "," & UserList(UserIndex).Char.CascoAnim & "," & UserList(UserIndex).Name & "," & bCr & "," & UserList(UserIndex).flags.Privilegios & "," & UserList(UserIndex).Clase & "," & UserList(UserIndex).flags.macreando)
       End If
End If

End Sub

Sub CheckUserLevel(ByVal UserIndex As Integer)

On Error GoTo errhandler

Dim Pts As Integer
Dim AumentoHIT As Integer
Dim AumentoST As Integer
Dim AumentoMANA As Integer
Dim WasNewbie As Boolean

'¿Alcanzo el maximo nivel?
If UserList(UserIndex).Stats.ELV = STAT_MAXELV Then
    UserList(UserIndex).Stats.Exp = 0
    UserList(UserIndex).Stats.ELU = 0
    Exit Sub
End If

WasNewbie = EsNewbie(UserIndex)

'Si exp >= then Exp para subir de nivel entonce subimos el nivel
If UserList(UserIndex).Stats.Exp >= UserList(UserIndex).Stats.ELU Then
    
    
    Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "TW" & SOUND_NIVEL)
    Call SendData(ToIndex, UserIndex, 0, "||¡Has subido de nivel!" & FONTTYPE_INFO)
    
    'If TienePalantir(UserIndex) Then
        'Call SendData(ToIndex, UserIndex, 0, "||¡Has perdido el palantir!" & FONTTYPE_INFO)
    'End If
    
    
    If UserList(UserIndex).Stats.ELV = 1 Then
      Pts = 10
      
    Else
      Pts = 5
    End If
    
    UserList(UserIndex).Stats.SkillPts = UserList(UserIndex).Stats.SkillPts + Pts
    
    Call SendData(ToIndex, UserIndex, 0, "||Has ganado " & Pts & " skillpoints." & FONTTYPE_INFO)
       
    UserList(UserIndex).Stats.ELV = UserList(UserIndex).Stats.ELV + 1
    
    UserList(UserIndex).Stats.Exp = 0
    
    If Not EsNewbie(UserIndex) And WasNewbie Then Call QuitarNewbieObj(UserIndex)
    
    If UserList(UserIndex).Stats.ELV < 11 Then
        UserList(UserIndex).Stats.ELU = UserList(UserIndex).Stats.ELU * 1.5
    ElseIf UserList(UserIndex).Stats.ELV < 25 Then
        UserList(UserIndex).Stats.ELU = UserList(UserIndex).Stats.ELU * 1.3
    Else
        UserList(UserIndex).Stats.ELU = UserList(UserIndex).Stats.ELU * 1.2
    End If
    
  ' Orus
  
  If UserList(UserIndex).Stats.ELV < 10 Then
        UserList(UserIndex).Stats.GLD = UserList(UserIndex).Stats.GLD + 3000

  End If
  
    If UserList(UserIndex).Stats.ELV < 10 Then
        UserList(UserIndex).Stats.PuntosH = UserList(UserIndex).Stats.PuntosH + 5
        Call SendData(ToIndex, UserIndex, 0, "|Te ha sido otorgado 5 puntos de hazaña." & FONTTYPE_PUNTOSH)
        Call SaveUser(UserIndex, CharPath & UCase$(UserList(UserIndex).Name) & ".chr")
    End If
    
  ' /Orus
 
    
    Dim AumentoHP As Integer
    
    Select Case UCase$(UserList(UserIndex).Raza)
        Case "ELFO"
            If UserList(UserIndex).Stats.UserAtributos(Constitucion) < 16 Then
                AumentoHP = 6
            Else
                AumentoHP = RandomNumber(8, UserList(UserIndex).Stats.UserAtributos(Constitucion) / 2) - 2
            End If
            
            '¿?¿?¿?¿?¿?¿?¿ HitPoints ¿?¿?¿?¿?¿?¿?¿
            'Call AddtoVar(UserList(UserIndex).Stats.MaxHP, AumentoHP, STAT_MAXHP)
        Case "ENANO"
            If UserList(UserIndex).Stats.UserAtributos(Constitucion) < 16 Then
                AumentoHP = 7
            Else
                AumentoHP = RandomNumber(8, UserList(UserIndex).Stats.UserAtributos(Constitucion) / 2) - 1
            End If
            
            '¿?¿?¿?¿?¿?¿?¿ HitPoints ¿?¿?¿?¿?¿?¿?¿
            'Call AddtoVar(UserList(UserIndex).Stats.MaxHP, AumentoHP, STAT_MAXHP)

        Case "HUMANO"
            If UserList(UserIndex).Stats.UserAtributos(Constitucion) < 12 Then
                AumentoHP = 5
            Else
                AumentoHP = RandomNumber(6, UserList(UserIndex).Stats.UserAtributos(Constitucion) / 2) - 1
            End If
            
            '¿?¿?¿?¿?¿?¿?¿ HitPoints ¿?¿?¿?¿?¿?¿?¿
            'Call AddtoVar(UserList(UserIndex).Stats.MaxHP, AumentoHP, STAT_MAXHP)

        Case "HOBBIT"
            If UserList(UserIndex).Stats.UserAtributos(Constitucion) < 12 Then
                AumentoHP = 3
            Else
                AumentoHP = RandomNumber(6, UserList(UserIndex).Stats.UserAtributos(Constitucion) / 2) - 3
            End If
            
            '¿?¿?¿?¿?¿?¿?¿ HitPoints ¿?¿?¿?¿?¿?¿?¿
            'Call AddtoVar(UserList(UserIndex).Stats.MaxHP, AumentoHP, STAT_MAXHP)
            
        Case "URUK"
            If UserList(UserIndex).Stats.UserAtributos(Constitucion) < 14 Then
                AumentoHP = 7
            Else
                AumentoHP = RandomNumber(7, UserList(UserIndex).Stats.UserAtributos(Constitucion) / 2)
            End If
            
            '¿?¿?¿?¿?¿?¿?¿ HitPoints ¿?¿?¿?¿?¿?¿?¿
            'Call AddtoVar(UserList(UserIndex).Stats.MaxHP, AumentoHP, STAT_MAXHP)
            
        Case "MEDIO ELFO" 'Subirá como un humano y un elfo
            If UserList(UserIndex).Stats.UserAtributos(Constitucion) < 12 Then
                AumentoHP = 5
            Else
                AumentoHP = RandomNumber(6, UserList(UserIndex).Stats.UserAtributos(Constitucion) / 2) - 1
            End If
        
        Case "ELFO OSCURO" 'Subirá como un elfo y un orco
            If UserList(UserIndex).Stats.UserAtributos(Constitucion) < 16 Then
                AumentoHP = 7
            Else
                AumentoHP = RandomNumber(7, UserList(UserIndex).Stats.UserAtributos(Constitucion) / 2) - 1
            End If
        
        Case "DUNEDAIN"
            If UserList(UserIndex).Stats.UserAtributos(Constitucion) < 8 Then
                AumentoHP = 4
            Else
                AumentoHP = RandomNumber(4, UserList(UserIndex).Stats.UserAtributos(Constitucion) / 2)
            End If
            
            '¿?¿?¿?¿?¿?¿?¿ HitPoints ¿?¿?¿?¿?¿?¿?¿
            'Call AddtoVar(UserList(UserIndex).Stats.MaxHP, AumentoHP, STAT_MAXHP)

        Case "ORCO"
            If UserList(UserIndex).Stats.UserAtributos(Constitucion) < 16 Then
                AumentoHP = 8
            Else
                AumentoHP = RandomNumber(8, UserList(UserIndex).Stats.UserAtributos(Constitucion) / 2)
            End If
            
            '¿?¿?¿?¿?¿?¿?¿ HitPoints ¿?¿?¿?¿?¿?¿?¿
            'Call AddtoVar(UserList(UserIndex).Stats.MaxHP, AumentoHP, STAT_MAXHP)

    End Select
    
    'AumentoHP = 0 Dejamos a cero la variable para pasar a las clases
    
    Select Case UserList(UserIndex).Clase
        Case "Guerrero"
            
            If UserList(UserIndex).Stats.UserAtributos(Constitucion) < 16 Then
                AumentoHP = 11
            Else
                AumentoHP = AumentoHP + RandomNumber(8, UserList(UserIndex).Stats.UserAtributos(Constitucion) \ 2) + 3
            End If
            AumentoST = 15
            AumentoHIT = 3
            
            Call AddtoVar(UserList(UserIndex).Stats.MaxHP, AumentoHP, STAT_MAXHP)
            '¿?¿?¿?¿?¿?¿?¿ Stamina ¿?¿?¿?¿?¿?¿?¿
            Call AddtoVar(UserList(UserIndex).Stats.MaxSta, AumentoST, STAT_MAXSTA)
            
            '¿?¿?¿?¿?¿?¿?¿ Golpe ¿?¿?¿?¿?¿?¿?¿
            Call AddtoVar(UserList(UserIndex).Stats.MaxHIT, AumentoHIT, STAT_MAXHIT)
            Call AddtoVar(UserList(UserIndex).Stats.MinHIT, AumentoHIT, STAT_MAXHIT)
        
        Case "Bardo" 'Subirá como el ladrón
        
            If UserList(UserIndex).Stats.UserAtributos(Constitucion) < 10 Then
                AumentoHP = 5
            Else
                AumentoHP = AumentoHP + RandomNumber(5, (UserList(UserIndex).Stats.UserAtributos(Constitucion) \ 2) - 1)
            End If
            AumentoST = 15 + AdicionalSTLadron
            AumentoHIT = 2
            AumentoMANA = 1.7 * UserList(UserIndex).Stats.UserAtributos(Inteligencia)
            
            'HP
            AddtoVar UserList(UserIndex).Stats.MaxHP, AumentoHP, STAT_MAXHP
            'STA
            AddtoVar UserList(UserIndex).Stats.MaxSta, AumentoST, STAT_MAXSTA
            'Mana
            AddtoVar UserList(UserIndex).Stats.MaxMAN, AumentoMANA, STAT_MAXMAN
            'Golpe
            AddtoVar UserList(UserIndex).Stats.MaxHIT, AumentoHIT, STAT_MAXHIT
            AddtoVar UserList(UserIndex).Stats.MinHIT, AumentoHIT, STAT_MAXHIT
            
        Case "Druida" 'Subirá como el clérigo
            
            If UserList(UserIndex).Stats.UserAtributos(Constitucion) < 10 Then
                AumentoHP = 4
            Else
                AumentoHP = AumentoHP + RandomNumber(5, (UserList(UserIndex).Stats.UserAtributos(Constitucion) \ 2)) - 2
            End If
            
            AumentoST = 15
            AumentoHIT = 2
            AumentoMANA = 2.3 * UserList(UserIndex).Stats.UserAtributos(Inteligencia)
            
            'HP
            AddtoVar UserList(UserIndex).Stats.MaxHP, AumentoHP, STAT_MAXHP
            'STA
            AddtoVar UserList(UserIndex).Stats.MaxSta, AumentoST, STAT_MAXSTA
            'Mana
            AddtoVar UserList(UserIndex).Stats.MaxMAN, AumentoMANA, STAT_MAXMAN
            'Golpe
            AddtoVar UserList(UserIndex).Stats.MaxHIT, AumentoHIT, STAT_MAXHIT
            AddtoVar UserList(UserIndex).Stats.MinHIT, AumentoHIT, STAT_MAXHIT
            
        Case "Marinero" 'Subirá como el asesino
        
            If UserList(UserIndex).Stats.UserAtributos(Constitucion) < 10 Then
                AumentoHP = 7
            Else
                AumentoHP = AumentoHP + RandomNumber(5, (UserList(UserIndex).Stats.UserAtributos(Constitucion) \ 2)) + 2
            End If
            
            AumentoST = 15
            AumentoHIT = 3
            
            'HP
            AddtoVar UserList(UserIndex).Stats.MaxHP, AumentoHP, STAT_MAXHP
            'STA
            AddtoVar UserList(UserIndex).Stats.MaxSta, AumentoST, STAT_MAXSTA
            'Golpe
            AddtoVar UserList(UserIndex).Stats.MaxHIT, AumentoHIT, STAT_MAXHIT
            AddtoVar UserList(UserIndex).Stats.MinHIT, AumentoHIT, STAT_MAXHIT
            
        Case "Montaraz" 'Subirá como el paladín
                 
            If UserList(UserIndex).Stats.UserAtributos(Constitucion) < 10 Then
                AumentoHP = 7
            Else
                AumentoHP = AumentoHP + RandomNumber(5, UserList(UserIndex).Stats.UserAtributos(Constitucion) \ 2) + 1
            End If
            AumentoST = 15
            AumentoHIT = 3
            AumentoMANA = 1.2 * UserList(UserIndex).Stats.UserAtributos(Inteligencia)
            
            Call AddtoVar(UserList(UserIndex).Stats.MaxHP, AumentoHP, STAT_MAXHP)
            'Mana
            Call AddtoVar(UserList(UserIndex).Stats.MaxMAN, AumentoMANA, STAT_MAXMAN)
            
            'STA
            Call AddtoVar(UserList(UserIndex).Stats.MaxSta, AumentoST, STAT_MAXSTA)
            
            'Golpe
            Call AddtoVar(UserList(UserIndex).Stats.MaxHIT, AumentoHIT, STAT_MAXHIT)
            Call AddtoVar(UserList(UserIndex).Stats.MinHIT, AumentoHIT, STAT_MAXHIT)
                        
        Case "Paladín"
            
            If UserList(UserIndex).Stats.UserAtributos(Constitucion) < 10 Then
                AumentoHP = 7
            Else
                AumentoHP = AumentoHP + RandomNumber(5, UserList(UserIndex).Stats.UserAtributos(Constitucion) \ 2) + 2
            End If
            AumentoST = 15
            AumentoHIT = 3
            AumentoMANA = UserList(UserIndex).Stats.UserAtributos(Inteligencia)
            
            Call AddtoVar(UserList(UserIndex).Stats.MaxHP, AumentoHP, STAT_MAXHP)
            'Mana
            Call AddtoVar(UserList(UserIndex).Stats.MaxMAN, AumentoMANA, STAT_MAXMAN)
            
            'STA
            Call AddtoVar(UserList(UserIndex).Stats.MaxSta, AumentoST, STAT_MAXSTA)
            
            'Golpe
            Call AddtoVar(UserList(UserIndex).Stats.MaxHIT, AumentoHIT, STAT_MAXHIT)
            Call AddtoVar(UserList(UserIndex).Stats.MinHIT, AumentoHIT, STAT_MAXHIT)
                        
        Case "Ladrón"
        
            If UserList(UserIndex).Stats.UserAtributos(Constitucion) < 10 Then
                AumentoHP = 5
            Else
                AumentoHP = AumentoHP + RandomNumber(4, (UserList(UserIndex).Stats.UserAtributos(Constitucion) \ 2) - 1) + 1
            End If
            AumentoST = 15 + AdicionalSTLadron
            AumentoHIT = 2
            
            'HP
            AddtoVar UserList(UserIndex).Stats.MaxHP, AumentoHP, STAT_MAXHP
            'STA
            AddtoVar UserList(UserIndex).Stats.MaxSta, AumentoST, STAT_MAXSTA
            'Golpe
            AddtoVar UserList(UserIndex).Stats.MaxHIT, AumentoHIT, STAT_MAXHIT
            AddtoVar UserList(UserIndex).Stats.MinHIT, AumentoHIT, STAT_MAXHIT
            
        Case "Mago"
        
            If UserList(UserIndex).Stats.UserAtributos(Constitucion) < 8 Then
                AumentoHP = 2
            Else
                AumentoHP = AumentoHP + RandomNumber(4, UserList(UserIndex).Stats.UserAtributos(Constitucion) \ 2) - 2
            End If
            
            If AumentoHP < 1 Then AumentoHP = 4
            AumentoST = 15 - AdicionalSTLadron / 2
            If AumentoST < 1 Then AumentoST = 5
            AumentoHIT = 1
            AumentoMANA = 3 * UserList(UserIndex).Stats.UserAtributos(Inteligencia)
            
            'HP
            AddtoVar UserList(UserIndex).Stats.MaxHP, AumentoHP, STAT_MAXHP
            'STA
            AddtoVar UserList(UserIndex).Stats.MaxSta, AumentoST, STAT_MAXSTA
            'Mana
            AddtoVar UserList(UserIndex).Stats.MaxMAN, AumentoMANA, STAT_MAXMAN
            'Golpe
            AddtoVar UserList(UserIndex).Stats.MaxHIT, AumentoHIT, STAT_MAXHIT
            AddtoVar UserList(UserIndex).Stats.MinHIT, AumentoHIT, STAT_MAXHIT
                   
        Case "Clérigo"
        
            If UserList(UserIndex).Stats.UserAtributos(Constitucion) < 10 Then
                AumentoHP = 4
            Else
                AumentoHP = AumentoHP + RandomNumber(4, (UserList(UserIndex).Stats.UserAtributos(Constitucion) \ 2) - 1)
            End If
            
            AumentoST = 15
            AumentoHIT = 2
            AumentoMANA = 2 * UserList(UserIndex).Stats.UserAtributos(Inteligencia)
            
            'HP
            AddtoVar UserList(UserIndex).Stats.MaxHP, AumentoHP, STAT_MAXHP
            'STA
            AddtoVar UserList(UserIndex).Stats.MaxSta, AumentoST, STAT_MAXSTA
            'Mana
            AddtoVar UserList(UserIndex).Stats.MaxMAN, AumentoMANA, STAT_MAXMAN
            'Golpe
            AddtoVar UserList(UserIndex).Stats.MaxHIT, AumentoHIT, STAT_MAXHIT
            AddtoVar UserList(UserIndex).Stats.MinHIT, AumentoHIT, STAT_MAXHIT
            
        Case "Asesino"
        
            If UserList(UserIndex).Stats.UserAtributos(Constitucion) < 10 Then
                AumentoHP = 5
            Else
                AumentoHP = AumentoHP + RandomNumber(4, (UserList(UserIndex).Stats.UserAtributos(Constitucion) \ 2) - 1) + 1
            End If
            
            AumentoST = 15
            AumentoHIT = 3
            AumentoMANA = 1.4 * UserList(UserIndex).Stats.UserAtributos(Inteligencia)
            
            'HP
            AddtoVar UserList(UserIndex).Stats.MaxHP, AumentoHP, STAT_MAXHP
            'STA
            AddtoVar UserList(UserIndex).Stats.MaxSta, AumentoST, STAT_MAXSTA
            'Mana
            AddtoVar UserList(UserIndex).Stats.MaxMAN, AumentoMANA, STAT_MAXMAN
            'Golpe
            AddtoVar UserList(UserIndex).Stats.MaxHIT, AumentoHIT, STAT_MAXHIT
            AddtoVar UserList(UserIndex).Stats.MinHIT, AumentoHIT, STAT_MAXHIT
            
        Case Else
            AumentoHP = AumentoHP + RandomNumber(4, UserList(UserIndex).Stats.UserAtributos(Constitucion) \ 2)
            AumentoST = 15
            AumentoHIT = 2
            'HP
            AddtoVar UserList(UserIndex).Stats.MaxHP, AumentoHP, STAT_MAXHP
            'STA
            AddtoVar UserList(UserIndex).Stats.MaxSta, AumentoST, STAT_MAXSTA
            'Golpe
            AddtoVar UserList(UserIndex).Stats.MaxHIT, AumentoHIT, STAT_MAXHIT
            AddtoVar UserList(UserIndex).Stats.MinHIT, AumentoHIT, STAT_MAXHIT
    End Select
    
    'AddtoVar UserList(UserIndex).Stats.MaxHIT, 2, STAT_MAXHIT
    'AddtoVar UserList(UserIndex).Stats.MinHIT, 2, STAT_MAXHIT
    'AddtoVar UserList(UserIndex).Stats.Def, 2, STAT_MAXDEF
    
    If AumentoHP > 0 Then SendData ToIndex, UserIndex, 0, "||Has ganado " & AumentoHP & " puntos de vida." & FONTTYPE_INFO
    If AumentoST > 0 Then SendData ToIndex, UserIndex, 0, "||Has ganado " & AumentoST & " puntos de vitalidad." & FONTTYPE_INFO
    If AumentoMANA > 0 Then SendData ToIndex, UserIndex, 0, "||Has ganado " & AumentoMANA & " puntos de magia." & FONTTYPE_INFO
    If AumentoHIT > 0 Then
        SendData ToIndex, UserIndex, 0, "||Tu golpe máximo ha aumentado " & AumentoHIT & " puntos." & FONTTYPE_INFO
        SendData ToIndex, UserIndex, 0, "||Tu golpe mínimo ha aumentado " & AumentoHIT & " puntos." & FONTTYPE_INFO
    End If
    
    UserList(UserIndex).Stats.MinHP = UserList(UserIndex).Stats.MaxHP
    If UserList(UserIndex).flags.Party = 1 Then ActualizarVidas (UserIndex)
    Call EnviarSkills(UserIndex)
    Call EnviarSubirNivel(UserIndex, Pts)
   
    SendUserStatsBox UserIndex
    
    
End If


Exit Sub

errhandler:
    LogError ("Error en la subrutina CheckUserLevel")
End Sub




Function PuedeAtravesarAgua(ByVal UserIndex As Integer) As Boolean

PuedeAtravesarAgua = _
  UserList(UserIndex).flags.Navegando = 1 Or _
  UserList(UserIndex).flags.Vuela = 1

End Function

Private Sub EnviaNuevaPosUsuarioPj(ByVal UserIndex As Integer, ByVal Quien As Integer, ByVal Heading As Integer)
'       Dim klan$
'       klan$ = UserList(UserIndex).GuildInfo.GuildName
'       Dim bCr As Byte
'       bCr = Criminal(UserIndex)
'
'       'Call SendData(ToIndex, UserIndex, 0, "BP" & UserList(Quien).Char.CharIndex)
'
'       If klan$ <> "" Then
'            Call SendData(ToIndex, UserIndex, 0, "CC" & UserList(Quien).Char.Body & "," & UserList(Quien).Char.Head & "," & UserList(Quien).Char.Heading & "," & UserList(Quien).Char.CharIndex & "," & UserList(Quien).Pos.X & "," & UserList(Quien).Pos.Y & "," & UserList(Quien).Char.WeaponAnim & "," & UserList(Quien).Char.ShieldAnim & "," & UserList(Quien).Char.FX & "," & 999 & "," & UserList(Quien).Char.CascoAnim & "," & UserList(Quien).Name & " <" & klan$ & ">" & "," & bCr)
'       Else
'            Call SendData(ToIndex, UserIndex, 0, "CC" & UserList(Quien).Char.Body & "," & UserList(Quien).Char.Head & "," & UserList(Quien).Char.Heading & "," & UserList(Quien).Char.CharIndex & "," & UserList(Quien).Pos.X & "," & UserList(Quien).Pos.Y & "," & UserList(Quien).Char.WeaponAnim & "," & UserList(Quien).Char.ShieldAnim & "," & UserList(Quien).Char.FX & "," & 999 & "," & UserList(Quien).Char.CascoAnim & "," & UserList(Quien).Name & "," & bCr)
'       End If

'Call SendData(ToIndex, UserIndex, 0, "MP" & UserList(Quien).Char.CharIndex  & "," & UserList(Quien).Pos.X & "," & UserList(Quien).Pos.Y)
Call SendData(ToIndex, UserIndex, 0, "MP" & UserList(Quien).Char.CharIndex & "," & UserList(Quien).Pos.x & "," & UserList(Quien).Pos.y)

End Sub

Private Sub EnviaNuevaPosNPC(ByVal UserIndex As Integer, ByVal NpcIndex As Integer, ByVal Heading As Integer)
'Dim cX As Integer, cY As Integer
'
'Select Case Heading
'Case NORTH: cX = 0: cY = -1
'Case SOUTH: cX = 0: cY = 1
'Case WEST:  cX = -1: cY = 0
'Case EAST:  cX = 1: cY = 0
'End Select
'
''Call SendData(ToIndex, UserIndex, 0, "BP" & Npclist(NpcIndex).Char.CharIndex)
''Call SendData(ToIndex, UserIndex, 0, "CC" & Npclist(NpcIndex).Char.Body & "," & Npclist(NpcIndex).Char.Head & "," & Npclist(NpcIndex).Char.Heading & "," & Npclist(NpcIndex).Char.CharIndex & "," & Npclist(NpcIndex).Pos.X & "," & Npclist(NpcIndex).Pos.Y)
'Call SendData(ToIndex, UserIndex, 0, "MP" & Npclist(NpcIndex).Char.CharIndex & "," & Npclist(NpcIndex).Pos.X + cX & "," & Npclist(NpcIndex).Pos.Y + cY)
Call SendData(ToIndex, UserIndex, 0, "MP" & Npclist(NpcIndex).Char.CharIndex & "," & Npclist(NpcIndex).Pos.x & "," & Npclist(NpcIndex).Pos.y)
'Call SendData(ToIndex, UserIndex, 0, "CP" & Npclist(NpcIndex).Char.CharIndex & "," & Npclist(NpcIndex).Char.Body & "," & Npclist(NpcIndex).Char.Head & "," & Npclist(NpcIndex).Char.Heading)

End Sub

Private Sub EnviaGenteEnnuevoRango(ByVal UserIndex As Integer, ByVal nHeading As Byte)
Dim x As Integer, y As Integer
Dim M As Integer

M = UserList(UserIndex).Pos.Map

Select Case nHeading
Case NORTH, SOUTH
    '***** GENTE NUEVA *****
    If nHeading = NORTH Then
        y = UserList(UserIndex).Pos.y - MinYBorder
    Else 'SOUTH
        y = UserList(UserIndex).Pos.y + MinYBorder
    End If
    For x = UserList(UserIndex).Pos.x - MinXBorder + 1 To UserList(UserIndex).Pos.x + MinXBorder - 1
        If MapData(M, x, y).UserIndex > 0 Then
            Call EnviaNuevaPosUsuarioPj(UserIndex, MapData(M, x, y).UserIndex, nHeading)
        ElseIf MapData(M, x, y).NpcIndex > 0 Then
            Call EnviaNuevaPosNPC(UserIndex, MapData(M, x, y).NpcIndex, nHeading)
        End If
    Next x
'    '***** GENTE VIEJA *****
'    If nHeading = NORTH Then
'        Y = UserList(UserIndex).Pos.Y + MinYBorder
'    Else 'SOUTH
'        Y = UserList(UserIndex).Pos.Y - MinYBorder
'    End If
'    For X = UserList(UserIndex).Pos.X - MinXBorder + 1 To UserList(UserIndex).Pos.X + MinXBorder - 1
'        If MapData(M, X, Y).UserIndex > 0 Then
'            Call SendData(ToIndex, UserIndex, 0, "BP" & UserList(MapData(M, X, Y).UserIndex).Char.CharIndex)
'        ElseIf MapData(M, X, Y).NpcIndex > 0 Then
'            Call SendData(ToIndex, UserIndex, 0, "BP" & Npclist(MapData(M, X, Y).NpcIndex).Char.CharIndex)
'        End If
'    Next X
Case EAST, WEST
    '***** GENTE NUEVA *****
    If nHeading = EAST Then
        x = UserList(UserIndex).Pos.x + MinXBorder
    Else 'SOUTH
        x = UserList(UserIndex).Pos.x - MinXBorder
    End If
    For y = UserList(UserIndex).Pos.y - MinYBorder + 1 To UserList(UserIndex).Pos.y + MinYBorder - 1
        If MapData(M, x, y).UserIndex > 0 Then
            Call EnviaNuevaPosUsuarioPj(UserIndex, MapData(M, x, y).UserIndex, nHeading)
        ElseIf MapData(M, x, y).NpcIndex > 0 Then
            Call EnviaNuevaPosNPC(UserIndex, MapData(M, x, y).NpcIndex, nHeading)
        End If
    Next y
'    '****** GENTE VIEJA *****
'    If nHeading = EAST Then
'        X = UserList(UserIndex).Pos.X - MinXBorder
'    Else 'SOUTH
'        X = UserList(UserIndex).Pos.X + MinXBorder
'    End If
'    For Y = UserList(UserIndex).Pos.Y - MinYBorder + 1 To UserList(UserIndex).Pos.Y + MinYBorder - 1
'        If MapData(M, X, Y).UserIndex > 0 Then
'            Call SendData(ToIndex, UserIndex, 0, "BP" & UserList(MapData(M, X, Y).UserIndex).Char.CharIndex)
'        ElseIf MapData(M, X, Y).NpcIndex > 0 Then
'            Call SendData(ToIndex, UserIndex, 0, "BP" & Npclist(MapData(M, X, Y).NpcIndex).Char.CharIndex)
'        End If
'    Next Y
End Select

End Sub

Sub MoveUserChar(ByVal UserIndex As Integer, ByVal nHeading As Byte)

On Error Resume Next

Dim nPos As WorldPos

'Move
nPos = UserList(UserIndex).Pos
Call HeadtoPos(nHeading, nPos)



If LegalPos(UserList(UserIndex).Pos.Map, nPos.x, nPos.y, PuedeAtravesarAgua(UserIndex)) Then
    
    '[Alejo-18-5]
    Call SendData(ToMapButIndex, UserIndex, UserList(UserIndex).Pos.Map, "MP" & UserList(UserIndex).Char.CharIndex & "," & nPos.x & "," & nPos.y & "," & "1")
    'Call SendData(ToMapButIndex, UserIndex, UserList(UserIndex).Pos.Map, "MP" & UserList(UserIndex).Char.CharIndex & "," & nPos.x & "," & nPos.y & "," & "1")
    'Call SendData(ToPCAreaButIndex, UserIndex, UserList(UserIndex).Pos.Map, "MP" & UserList(UserIndex).Char.CharIndex & "," & nPos.X & "," & nPos.Y & "," & "1")

    'Call EnviaGenteEnnuevoRango(UserIndex, nHeading)
    
    'Update map and user pos
    MapData(UserList(UserIndex).Pos.Map, UserList(UserIndex).Pos.x, UserList(UserIndex).Pos.y).UserIndex = 0
    UserList(UserIndex).Pos = nPos
    UserList(UserIndex).Char.Heading = nHeading
    MapData(UserList(UserIndex).Pos.Map, UserList(UserIndex).Pos.x, UserList(UserIndex).Pos.y).UserIndex = UserIndex
    'Orus
    If ZonaCura(UserIndex) Then Call AutoCuraUser(UserIndex)
    '/Orus
Else
    'else correct user's pos
    Call SendData(ToIndex, UserIndex, 0, "PU" & UserList(UserIndex).Pos.x & "," & UserList(UserIndex).Pos.y)
End If

End Sub
'Orus
'Sanadora Resucita y cura automaticamente
Sub AutoCuraUser(ByVal UserIndex As Integer)
        If UserList(UserIndex).flags.Muerto = 1 Then
        Call RevivirUsuario(UserIndex)
        UserList(UserIndex).Stats.MinHP = UserList(UserIndex).Stats.MaxHP
        Call SendData(ToIndex, UserIndex, 0, "||La Sanadora te ha resucitado y curado." & FONTTYPE_INFO)
        Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "CFX" & UserList(UserIndex).Char.CharIndex & "," & 64 & "," & 2) ' esta es la animacion de cuando resucita o cura al personaje.
        Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "TW" & SND_AUTORESU) ' este es el sonido cuando cura o resucita al personaje
        Call SendUserStatsBox(UserIndex)
        End If
 
        If UserList(UserIndex).Stats.MinHP < UserList(UserIndex).Stats.MaxHP Then
        UserList(UserIndex).Stats.MinHP = UserList(UserIndex).Stats.MaxHP
        Call SendData(ToIndex, UserIndex, 0, "||La Sanadora te ha curado." & FONTTYPE_INFO)
        Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "CFX" & UserList(UserIndex).Char.CharIndex & "," & 64 & "," & 2) ' esta es la animacion de cuando resucita o cura al personaje
        Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "TW" & SND_AUTORESU) ' este es el sonido de cuando resucita o cura al personaje.
        Call SendUserStatsBox(UserIndex)
        End If
        
        If UserList(UserIndex).flags.Desangrado > 0 Then
        UserList(UserIndex).flags.Desangrado = 0
        Call SendData(ToIndex, UserIndex, 0, "||La Sanadora te ha vendado las heridas. Has dejado de sangrar." & FONTTYPE_INFO)
        End If
        
        If UserList(UserIndex).flags.Envenenado = 1 Then UserList(UserIndex).flags.Envenenado = 0

End Sub
'/Orus

Sub ChangeUserInv(UserIndex As Integer, Slot As Byte, Object As UserOBJ)


UserList(UserIndex).Invent.Object(Slot) = Object

If Object.ObjIndex > 0 Then
'Cambie un detalle aqui, lo vi en AODrag, efectivo :D [Aitortxu]
    Call SendData(ToIndex, UserIndex, 0, "ASI" & Slot & "," & Object.ObjIndex & "," & ObjData(Object.ObjIndex).Name & "," & Object.Amount & "," & Object.Equipped & "," & ObjData(Object.ObjIndex).GrhIndex & "," _
    & ObjData(Object.ObjIndex).ObjType & "," _
    & ObjData(Object.ObjIndex).MaxHIT & "," _
    & ObjData(Object.ObjIndex).MinHIT & "," _
    & ObjData(Object.ObjIndex).MaxDef & "," _
    & ObjData(Object.ObjIndex).Valor \ 3)

Else
'Cambie un detalle aqui, lo vi en AODrag, efectivo :D [Aitortxu]
    Call SendData(ToIndex, UserIndex, 0, "ASI" & Slot & "," & "0" & "," & "(None)" & "," & "0" & "," & "0")

End If


End Sub

Function NextOpenCharIndex() As Integer

Dim LoopC As Integer

For LoopC = 1 To LastChar + 1
    If CharList(LoopC) = 0 Then
        NextOpenCharIndex = LoopC
        NumChars = NumChars + 1
        If LoopC > LastChar Then LastChar = LoopC
        Exit Function
    End If
Next LoopC

End Function

Function NextOpenUser() As Integer

Dim LoopC As Integer
  
For LoopC = 1 To MaxUsers + 1
  If LoopC > MaxUsers Then Exit For
  If (UserList(LoopC).ConnID = -1) Then Exit For
Next LoopC
  
NextOpenUser = LoopC

End Function

Sub SendUserStatsBox(ByVal UserIndex As Integer)
Call SendData(ToIndex, UserIndex, 0, "EST" & UserList(UserIndex).Stats.MaxHP & "," & UserList(UserIndex).Stats.MinHP & "," & UserList(UserIndex).Stats.MaxMAN & "," & UserList(UserIndex).Stats.MinMAN & "," & UserList(UserIndex).Stats.MaxSta & "," & UserList(UserIndex).Stats.MinSta & "," & UserList(UserIndex).Stats.GLD & "," & UserList(UserIndex).Stats.ELV & "," & UserList(UserIndex).Stats.ELU & "," & UserList(UserIndex).Stats.Exp & "," & UserList(UserIndex).Stats.MaxSue & "," & UserList(UserIndex).Stats.MinSue & "," & UserList(UserIndex).Stats.MinPeso & "," & UserList(UserIndex).Stats.MaxPeso)
End Sub

Sub EnviarHambreYsed(ByVal UserIndex As Integer)
Call SendData(ToIndex, UserIndex, 0, "EHYS" & UserList(UserIndex).Stats.MaxAGU & "," & UserList(UserIndex).Stats.MinAGU & "," & UserList(UserIndex).Stats.MaxHam & "," & UserList(UserIndex).Stats.MinHam)
End Sub

'Sueño
Sub EnviarSleepPJ(ByVal UserIndex As Integer)
Call SendData(ToIndex, UserIndex, 0, "ESPJ" & UserList(UserIndex).Stats.MaxSue & "," & UserList(UserIndex).Stats.MinSue)
End Sub

Sub SendUserStatsTxt(ByVal sendIndex As Integer, ByVal UserIndex As Integer)

Call SendData(ToIndex, sendIndex, 0, "||Estadisticas de: " & UserList(UserIndex).Name & FONTTYPE_INFO)
Call SendData(ToIndex, sendIndex, 0, "||Nivel: " & UserList(UserIndex).Stats.ELV & "  EXP: " & UserList(UserIndex).Stats.Exp & "/" & UserList(UserIndex).Stats.ELU & FONTTYPE_INFO)
Call SendData(ToIndex, sendIndex, 0, "||Vitalidad: " & UserList(UserIndex).Stats.FIT & FONTTYPE_INFO)
Call SendData(ToIndex, sendIndex, 0, "||Salud: " & UserList(UserIndex).Stats.MinHP & "/" & UserList(UserIndex).Stats.MaxHP & "  Mana: " & UserList(UserIndex).Stats.MinMAN & "/" & UserList(UserIndex).Stats.MaxMAN & "  Vitalidad: " & UserList(UserIndex).Stats.MinSta & "/" & UserList(UserIndex).Stats.MaxSta & FONTTYPE_INFO)

If UserList(UserIndex).Invent.WeaponEqpObjIndex > 0 Then
    Call SendData(ToIndex, sendIndex, 0, "||Menor Golpe/Mayor Golpe: " & UserList(UserIndex).Stats.MinHIT & "/" & UserList(UserIndex).Stats.MaxHIT & " (" & ObjData(UserList(UserIndex).Invent.WeaponEqpObjIndex).MinHIT & "/" & ObjData(UserList(UserIndex).Invent.WeaponEqpObjIndex).MaxHIT & ")" & FONTTYPE_INFO)
Else
    Call SendData(ToIndex, sendIndex, 0, "||Menor Golpe/Mayor Golpe: " & UserList(UserIndex).Stats.MinHIT & "/" & UserList(UserIndex).Stats.MaxHIT & FONTTYPE_INFO)
End If

If UserList(UserIndex).Invent.ArmourEqpObjIndex > 0 Then
    Call SendData(ToIndex, sendIndex, 0, "||(CUERPO) Min Def/Max Def: " & ObjData(UserList(UserIndex).Invent.ArmourEqpObjIndex).MinDef & "/" & ObjData(UserList(UserIndex).Invent.ArmourEqpObjIndex).MaxDef & FONTTYPE_INFO)
Else
    Call SendData(ToIndex, sendIndex, 0, "||(CUERPO) Min Def/Max Def: 0" & FONTTYPE_INFO)
End If

If UserList(UserIndex).Invent.CascoEqpObjIndex > 0 Then
    Call SendData(ToIndex, sendIndex, 0, "||(CABEZA) Min Def/Max Def: " & ObjData(UserList(UserIndex).Invent.CascoEqpObjIndex).MinDef & "/" & ObjData(UserList(UserIndex).Invent.CascoEqpObjIndex).MaxDef & FONTTYPE_INFO)
Else
    Call SendData(ToIndex, sendIndex, 0, "||(CABEZA) Min Def/Max Def: 0" & FONTTYPE_INFO)
End If


'If UserList(UserIndex).GuildInfo.GuildName <> "" Then
    'Call SendData(ToIndex, sendIndex, 0, "||Clan: " & UserList(UserIndex).GuildInfo.GuildName & FONTTYPE_INFO)
    'If UserList(UserIndex).GuildInfo.EsGuildLeader = 1 Then
       'If UserList(UserIndex).GuildInfo.ClanFundado = UserList(UserIndex).GuildInfo.GuildName Then
            'Call SendData(ToIndex, sendIndex, 0, "||Status:" & "Fundador/Lider" & FONTTYPE_INFO)
       'Else
            'Call SendData(ToIndex, sendIndex, 0, "||Status:" & "Lider" & FONTTYPE_INFO)
       'End If
    'Else
        'Call SendData(ToIndex, sendIndex, 0, "||Status:" & UserList(UserIndex).GuildInfo.GuildPoints & FONTTYPE_INFO)
    'End If
    'Call SendData(ToIndex, sendIndex, 0, "||User GuildPoints: " & UserList(UserIndex).GuildInfo.GuildPoints & FONTTYPE_INFO)
'End If


Call SendData(ToIndex, sendIndex, 0, "||Oro: " & UserList(UserIndex).Stats.GLD & "  Posicion: " & UserList(UserIndex).Pos.x & "," & UserList(UserIndex).Pos.y & " en mapa " & UserList(UserIndex).Pos.Map & FONTTYPE_INFO)
Call SendData(ToIndex, sendIndex, 0, "||Puntos de Hazaña: " & UserList(UserIndex).Stats.PuntosH & FONTTYPE_INFO)
Call SendData(ToIndex, sendIndex, 0, "||Puntos de Sabiduria: " & UserList(UserIndex).Stats.PuntosS & FONTTYPE_INFO)
Call SendData(ToIndex, sendIndex, 0, "||Senda: " & UserList(UserIndex).Senda & FONTTYPE_INFO)
Call SendData(ToIndex, sendIndex, 0, "||Peso (en gramos): " & UserList(UserIndex).Stats.MaxPeso & "/" & UserList(UserIndex).Stats.MinPeso & FONTTYPE_INFO)


End Sub

Sub SendUserInvTxt(ByVal sendIndex As Integer, ByVal UserIndex As Integer)
On Error Resume Next
Dim j As Integer
Call SendData(ToIndex, sendIndex, 0, "||" & UserList(UserIndex).Name & FONTTYPE_INFO)
Call SendData(ToIndex, sendIndex, 0, "|| Tiene " & UserList(UserIndex).Invent.NroItems & " objetos." & FONTTYPE_INFO)
For j = 1 To MAX_INVENTORY_SLOTS
    If UserList(UserIndex).Invent.Object(j).ObjIndex > 0 Then
        Call SendData(ToIndex, sendIndex, 0, "|| Objeto " & j & " " & ObjData(UserList(UserIndex).Invent.Object(j).ObjIndex).Name & " Cantidad:" & UserList(UserIndex).Invent.Object(j).Amount & FONTTYPE_INFO)
    End If
Next
End Sub

Sub SendUserSkillsTxt(ByVal sendIndex As Integer, ByVal UserIndex As Integer)
On Error Resume Next
Dim j As Integer
Call SendData(ToIndex, sendIndex, 0, "||" & UserList(UserIndex).Name & FONTTYPE_INFO)
For j = 1 To NUMSKILLS
    Call SendData(ToIndex, sendIndex, 0, "|| " & SkillsNames(j) & " = " & UserList(UserIndex).Stats.UserSkills(j) & FONTTYPE_INFO)
Next
End Sub


Sub UpdateUserMap(ByVal UserIndex As Integer)

Dim Map As Integer
Dim x As Integer
Dim y As Integer

Map = UserList(UserIndex).Pos.Map

For y = YMinMapSize To YMaxMapSize
    For x = XMinMapSize To XMaxMapSize

        If MapData(Map, x, y).UserIndex > 0 And UserIndex <> MapData(Map, x, y).UserIndex Then
            Call MakeUserChar(ToIndex, UserIndex, 0, MapData(Map, x, y).UserIndex, Map, x, y)
            If UserList(MapData(Map, x, y).UserIndex).flags.Invisible = 1 Then Call SendData(ToIndex, UserIndex, 0, "NOVER" & UserList(MapData(Map, x, y).UserIndex).Char.CharIndex & ",1")
        End If

        If MapData(Map, x, y).NpcIndex > 0 Then
            Call MakeNPCChar(ToIndex, UserIndex, 0, MapData(Map, x, y).NpcIndex, Map, x, y)
        End If

        If MapData(Map, x, y).OBJInfo.ObjIndex > 0 Then
            Call MakeObj(ToIndex, UserIndex, 0, MapData(Map, x, y).OBJInfo, Map, x, y)
            
            If ObjData(MapData(Map, x, y).OBJInfo.ObjIndex).ObjType = OBJTYPE_PUERTAS Then
                      Call Bloquear(ToIndex, UserIndex, 0, Map, x, y, MapData(Map, x, y).Blocked)
                      Call Bloquear(ToIndex, UserIndex, 0, Map, x - 1, y, MapData(Map, x - 1, y).Blocked)
            End If
        End If
        
    Next x
Next y

End Sub

Function DameUserindex(SocketId As Integer) As Integer

Dim LoopC As Integer
  
LoopC = 1
  
Do Until UserList(LoopC).ConnID = SocketId

    LoopC = LoopC + 1
    
    If LoopC > MaxUsers Then
        DameUserindex = 0
        Exit Function
    End If
    
Loop
  
DameUserindex = LoopC

End Function

Function DameUserIndexConNombre(ByVal Name As String) As Integer
Dim LoopC As Integer

'¿Nombre valido?
If Name = "" Then
    DameUserIndexConNombre = 0
    Exit Function
End If

LoopC = 1
Do While Not (UCase$(UserList(LoopC).Name) Like UCase$(Name))
    
    LoopC = LoopC + 1
    
    If LoopC > MaxUsers Then
        LoopC = 0
        Exit Do
    End If
    
Loop
DameUserIndexConNombre = LoopC

End Function


Function EsMascotaCiudadano(ByVal NpcIndex As Integer, ByVal UserIndex As Integer) As Boolean

If Npclist(NpcIndex).MaestroUser > 0 Then
        EsMascotaCiudadano = Not Criminal(Npclist(NpcIndex).MaestroUser)
        If EsMascotaCiudadano Then Call SendData(ToIndex, Npclist(NpcIndex).MaestroUser, 0, "||¡¡" & UserList(UserIndex).Name & " esta atacando tu mascota!!" & FONTTYPE_FIGHT)
End If

End Function

Sub NpcAtacado(ByVal NpcIndex As Integer, ByVal UserIndex As Integer)


'Guardamos el usuario que ataco el npc
Npclist(NpcIndex).flags.AttackedBy = UserList(UserIndex).Name

If Npclist(NpcIndex).MaestroUser > 0 Then Call AllMascotasAtacanUser(UserIndex, Npclist(NpcIndex).MaestroUser)

If EsMascotaCiudadano(NpcIndex, UserIndex) Then
    
    If Npclist(NpcIndex).NPCtype <> NPCTYPE_CONQUISTA Then
            Call VolverCriminal(UserIndex)
    End If
            Npclist(NpcIndex).Movement = NPCDEFENSA
            Npclist(NpcIndex).Hostile = 1
Else
    'Reputacion
    If Npclist(NpcIndex).Stats.Alineacion = 0 Then
       If Npclist(NpcIndex).NPCtype = NPCTYPE_GUARDIAS Then
        If Npclist(NpcIndex).NPCtype <> NPCTYPE_CONQUISTA Then
                Call VolverCriminal(UserIndex)
        End If
       Else
            If Npclist(NpcIndex).NPCtype <> NPCTYPE_CONQUISTA Then
                Call AddtoVar(UserList(UserIndex).Reputacion.BandidoRep, vlASALTO, MAXREP)
            End If
       End If
    ElseIf Npclist(NpcIndex).Stats.Alineacion = 1 Then
       Call AddtoVar(UserList(UserIndex).Reputacion.PlebeRep, vlCAZADOR / 2, MAXREP)
    End If
    
    'hacemos que el npc se defienda si no es de conquista
        If Npclist(NpcIndex).NPCtype <> NPCTYPE_CONQUISTA Then
           Npclist(NpcIndex).Movement = NPCDEFENSA
           Npclist(NpcIndex).Hostile = 1
        End If
    
End If


End Sub

Function PuedeApuñalar(ByVal UserIndex As Integer) As Boolean

If UserList(UserIndex).Invent.WeaponEqpObjIndex > 0 Then
 PuedeApuñalar = _
 ((UserList(UserIndex).Stats.UserSkills(Apuñalar) >= MIN_APUÑALAR) _
 And (ObjData(UserList(UserIndex).Invent.WeaponEqpObjIndex).Apuñala = 1)) _
 Or _
  ((UserList(UserIndex).Clase = "Asesino") And _
  (ObjData(UserList(UserIndex).Invent.WeaponEqpObjIndex).Apuñala = 1))
Else
 PuedeApuñalar = False
End If
End Function
Sub SubirSkill(ByVal UserIndex As Integer, ByVal Skill As Integer)

If UserList(UserIndex).flags.Hambre = 0 And _
   UserList(UserIndex).flags.Sed = 0 And _
   UserList(UserIndex).flags.Dormir = 0 Then
    Dim Aumenta As Integer
    Dim Prob As Integer
    
    If UserList(UserIndex).Stats.ELV <= 3 Then
        Prob = 50 '25
    ElseIf UserList(UserIndex).Stats.ELV > 3 _
        And UserList(UserIndex).Stats.ELV < 6 Then
        Prob = 50 '35
    ElseIf UserList(UserIndex).Stats.ELV >= 6 _
        And UserList(UserIndex).Stats.ELV < 10 Then
        Prob = 50 '40
    ElseIf UserList(UserIndex).Stats.ELV >= 10 _
        And UserList(UserIndex).Stats.ELV < 20 Then
        Prob = 50 '45
    Else
        Prob = 50
    End If
    
    Aumenta = Int(RandomNumber(1, Prob))
    
    Dim lvl As Integer
    lvl = UserList(UserIndex).Stats.ELV
    
    If lvl >= UBound(LevelSkill) Then Exit Sub
    If UserList(UserIndex).Stats.UserSkills(Skill) = MAXSKILLPOINTS Then Exit Sub
    
    If Aumenta = 7 And UserList(UserIndex).Stats.UserSkills(Skill) < LevelSkill(lvl).LevelValue Then
            Call AddtoVar(UserList(UserIndex).Stats.UserSkills(Skill), 1, MAXSKILLPOINTS)
            Call SendData(ToIndex, UserIndex, 0, "||¡Has mejorado tu skill " & SkillsNames(Skill) & " en un punto!. Ahora tienes " & UserList(UserIndex).Stats.UserSkills(Skill) & " pts." & FONTTYPE_INFO)
            Call AddtoVar(UserList(UserIndex).Stats.Exp, 50, MaxExp)
            Call SendData(ToIndex, UserIndex, 0, "||¡Has ganado 50 puntos de experiencia!" & FONTTYPE_FIGHT)
            Call CheckUserLevel(UserIndex)
    End If

End If

End Sub

Sub UserDie(ByVal UserIndex As Integer)
'Call LogTarea("Sub UserDie")
On Error GoTo errorhandler

'Sonido
Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "TW" & SND_USERMUERTE)

'Quitar el dialogo del user muerto
Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "QDL" & UserList(UserIndex).Char.CharIndex)

UserList(UserIndex).Stats.MinHP = 0
If UserList(UserIndex).flags.Party = 1 Then ActualizarVidas (UserIndex)
UserList(UserIndex).flags.AtacadoPorNpc = 0
UserList(UserIndex).flags.AtacadoPorUser = 0
UserList(UserIndex).flags.Envenenado = 0
UserList(UserIndex).flags.Desangrado = 0
UserList(UserIndex).flags.Muerto = 1

Call SendData(ToAdmins, 0, 0, "||" & UserList(UserIndex).Name & " ha muerto." & FONTTYPE_FIGHT)

Dim aN As Integer

aN = UserList(UserIndex).flags.AtacadoPorNpc

If aN > 0 Then
      Npclist(aN).Movement = Npclist(aN).flags.OldMovement
      Npclist(aN).Hostile = Npclist(aN).flags.OldHostil
      Npclist(aN).flags.AttackedBy = ""
End If

'If UserList(UserIndex).Pos.Map = 160 Then
'    Call SendData(ToIndex, UserIndex, 0, "||Has salido del laberinto." & FONTTYPE_INFO)
'    Call WarpUserChar(UserIndex, 41, 50, 50, True)
'    Exit Sub
'End If

'<<<< Desangrado >>>>
If UserList(UserIndex).flags.Desangrado > 0 Then
    UserList(UserIndex).flags.Desangrado = 0
    Call SendData(ToIndex, UserIndex, 0, "||Has dejado de sangrar." & FONTTYPE_INFO)
End If

'<<<< Envenenado >>>>
If UserList(UserIndex).flags.Envenenado > 0 Then
    UserList(UserIndex).flags.Envenenado = 0
    Call SendData(ToIndex, UserIndex, 0, "||Ya no estás envenenado." & FONTTYPE_INFO)
End If

'<<<< Paralisis >>>>
If UserList(UserIndex).flags.Paralizado = 1 Then
    UserList(UserIndex).flags.Paralizado = 0
    Call SendData(ToIndex, UserIndex, 0, "PARADOK")
End If

'<<<< Descansando >>>>
If UserList(UserIndex).flags.Descansar Then
    UserList(UserIndex).flags.Descansar = False
    Call SendData(ToIndex, UserIndex, 0, "DOK")
End If

'<<<< Durmiendo >>>>
If UserList(UserIndex).flags.Dormido Then
    UserList(UserIndex).flags.Dormido = False
    Call SendData(ToIndex, UserIndex, 0, "SOK")
    UserList(UserIndex).flags.Paralizado = 0
    Call SendData(ToIndex, UserIndex, 0, "PARADOK")
    UserList(UserIndex).flags.Ceguera = 0
    Call SendData(ToIndex, UserIndex, 0, "NSEGUE")
    UserList(UserIndex).flags.Dormido = False
    UserList(UserIndex).flags.Dormir = 0
End If

'<<<< Meditando >>>>
If UserList(UserIndex).flags.Meditando Then
    UserList(UserIndex).flags.Meditando = False
    Call SendData(ToIndex, UserIndex, 0, "MEDOK")
End If

'<<<< Estupidez >>>>
If UserList(UserIndex).flags.Estupidez = 1 Then
    UserList(UserIndex).flags.Estupidez = 0
    Call SendData(ToIndex, UserIndex, 0, "NESTUP")
End If

'<<<< Ceguera >>>>
If UserList(UserIndex).flags.Ceguera = 1 Then
    UserList(UserIndex).flags.Ceguera = 0
    Call SendData(ToIndex, UserIndex, 0, "NSEGUE")
End If

'<<<< Invisibilidad >>>>
If UserList(UserIndex).flags.Invisible = 1 Then
    UserList(UserIndex).flags.Invisible = 0
    Call SendData(ToMap, 0, UserList(UserIndex).Pos.Map, "NOVER" & UserList(UserIndex).Char.CharIndex & ",0")
End If

' << Si es newbie no pierde el inventario >>
If Not EsNewbie(UserIndex) Or Criminal(UserIndex) Then
    If UserList(UserIndex).Pos.Map <> 228 Then
        Call TirarTodo(UserIndex)
    End If
Else
    If EsNewbie(UserIndex) Then Call TirarTodosLosItemsNoNewbies(UserIndex)
End If

' DESEQUIPA TODOS LOS OBJETOS
'desequipar armadura
If UserList(UserIndex).Invent.ArmourEqpObjIndex > 0 Then
    Call Desequipar(UserIndex, UserList(UserIndex).Invent.ArmourEqpSlot)
End If
'desequipar arma
If UserList(UserIndex).Invent.WeaponEqpObjIndex > 0 Then
    Call Desequipar(UserIndex, UserList(UserIndex).Invent.WeaponEqpSlot)
End If
'desequipar casco
If UserList(UserIndex).Invent.CascoEqpObjIndex > 0 Then
    Call Desequipar(UserIndex, UserList(UserIndex).Invent.CascoEqpSlot)
End If
'desequipar herramienta
If UserList(UserIndex).Invent.HerramientaEqpObjIndex > 0 Then
    Call Desequipar(UserIndex, UserList(UserIndex).Invent.HerramientaEqpSlot)
End If
'[Leandro]
'desequipar escudo
If UserList(UserIndex).Invent.EscudoEqpObjIndex > 0 Then
    Call Desequipar(UserIndex, UserList(UserIndex).Invent.EscudoEqpSlot)
End If
'[/Leandro]
'desequipar municiones
If UserList(UserIndex).Invent.MunicionEqpObjIndex > 0 Then
    Call Desequipar(UserIndex, UserList(UserIndex).Invent.MunicionEqpSlot)
End If

'desequipamos el anillo
If UserList(UserIndex).Invent.AnillosEqpObjIndex > 0 Then
    Call Desequipar(UserIndex, UserList(UserIndex).Invent.AnillosEqpSlot)
End If

'desequipamos la cama
If UserList(UserIndex).Invent.CamaEqpObjIndex > 0 Then
    Call Desequipar(UserIndex, UserList(UserIndex).Invent.CamaEqpSlot)
End If

' << Reseteamos los posibles FX sobre el personaje >>
If UserList(UserIndex).Char.loops = LoopAdEternum Then
    UserList(UserIndex).Char.FX = 0
    UserList(UserIndex).Char.loops = 0
End If

If UserList(UserIndex).flags.Montando = 1 Then
    
    'UserList(UserIndex).flags.Montando = 0
    UserList(UserIndex).Char.Body = iCuerpoMuerto
    UserList(UserIndex).Char.Head = iCabezaMuerto
    UserList(UserIndex).Char.ShieldAnim = NingunEscudo
    UserList(UserIndex).Char.WeaponAnim = NingunArma
    UserList(UserIndex).Char.CascoAnim = NingunCasco
    
End If


'<< Cambiamos la apariencia del char >>
If UserList(UserIndex).flags.Navegando = 0 Then
    UserList(UserIndex).Char.Body = iCuerpoMuerto
    UserList(UserIndex).Char.Head = iCabezaMuerto
    UserList(UserIndex).Char.ShieldAnim = NingunEscudo
    UserList(UserIndex).Char.WeaponAnim = NingunArma
    UserList(UserIndex).Char.CascoAnim = NingunCasco
Else
    UserList(UserIndex).Char.Body = iFragataFantasmal ';)
End If

Dim i As Integer
For i = 1 To MAXMASCOTAS
    
    If UserList(UserIndex).MascotasIndex(i) > 0 Then
           If Npclist(UserList(UserIndex).MascotasIndex(i)).Contadores.TiempoExistencia > 0 Then
                Call MuereNpc(UserList(UserIndex).MascotasIndex(i), 0)
           Else
                Npclist(UserList(UserIndex).MascotasIndex(i)).MaestroUser = 0
                Npclist(UserList(UserIndex).MascotasIndex(i)).Movement = Npclist(UserList(UserIndex).MascotasIndex(i)).flags.OldMovement
                Npclist(UserList(UserIndex).MascotasIndex(i)).Hostile = Npclist(UserList(UserIndex).MascotasIndex(i)).flags.OldHostil
                UserList(UserIndex).MascotasIndex(i) = 0
                UserList(UserIndex).MascotasType(i) = 0
           End If
    End If
    
Next i

UserList(UserIndex).NroMacotas = 0


'If MapInfo(UserList(UserIndex).Pos.Map).Pk Then
'        Dim MiObj As Obj
'        Dim nPos As WorldPos
'        MiObj.ObjIndex = RandomNumber(554, 555)
'        MiObj.Amount = 1
'        nPos = TirarItemAlPiso(UserList(UserIndex).Pos, MiObj)
'        Dim ManchaSangre As New cGarbage
'        ManchaSangre.Map = nPos.Map
'        ManchaSangre.X = nPos.X
'        ManchaSangre.Y = nPos.Y
'        Call TrashCollector.Add(ManchaSangre)
'End If

'<< Actualizamos clientes >>
Call ChangeUserChar(ToMap, 0, UserList(UserIndex).Pos.Map, val(UserIndex), UserList(UserIndex).Char.Body, UserList(UserIndex).Char.Head, UserList(UserIndex).Char.Heading, NingunArma, NingunEscudo, NingunCasco)
Call SendUserStatsBox(UserIndex)

If UserList(UserIndex).Pos.Map = 228 Then
    Call SendData(ToIndex, UserIndex, 0, "||Has salido de la sala de duelos." & FONTTYPE_INFO)
    'Call SendData(ToAll, 0, 0, "||" & UserList(UserIndex).Name & " ha perdido un duelo." & FONTTYPE_INFO)
    Call WarpUserChar(UserIndex, UserList(UserIndex).DueloPos.Map, UserList(UserIndex).DueloPos.x, UserList(UserIndex).DueloPos.y, True)
    UserList(UserIndex).Stats.Combatiendo = "0"
    Exit Sub
End If

Exit Sub

errorhandler:
    Call LogError("Error en SUB USERDIE")

End Sub


Sub ContarMuerte(ByVal Muerto As Integer, ByVal atacante As Integer)

If EsNewbie(Muerto) Then Exit Sub
'En el mapa 106 no se cuentan los usuarios matados
If UserList(atacante).Pos.Map = 106 And UserList(Muerto).Pos.Map = 106 Then Exit Sub
If UserList(atacante).Pos.Map = 228 And UserList(Muerto).Pos.Map = 228 Then Exit Sub

If Criminal(Muerto) Then
        If UserList(atacante).flags.LastCrimMatado <> UserList(Muerto).Name Then
            UserList(atacante).flags.LastCrimMatado = UserList(Muerto).Name
            Call AddtoVar(UserList(atacante).Faccion.CriminalesMatados, 1, 65000)
        End If
        
        If UserList(atacante).Faccion.CriminalesMatados > MAXUSERMATADOS Then
            UserList(atacante).Faccion.CriminalesMatados = 0
            UserList(atacante).Faccion.RecompensasReal = 0
        End If
Else
        If UserList(atacante).flags.LastCiudMatado <> UserList(Muerto).Name Then
            UserList(atacante).flags.LastCiudMatado = UserList(Muerto).Name
            Call AddtoVar(UserList(atacante).Faccion.CiudadanosMatados, 1, 65000)
        End If
        
        If UserList(atacante).Faccion.CiudadanosMatados > MAXUSERMATADOS Then
            UserList(atacante).Faccion.CiudadanosMatados = 0
            UserList(atacante).Faccion.RecompensasCaos = 0
        End If
End If


End Sub

Sub Tilelibre(Pos As WorldPos, nPos As WorldPos)
'Call LogTarea("Sub Tilelibre")

Dim Notfound As Boolean
Dim LoopC As Integer
Dim tX As Integer
Dim tY As Integer
Dim hayobj As Boolean
hayobj = False
nPos.Map = Pos.Map

Do While Not LegalPos(Pos.Map, nPos.x, nPos.y) Or hayobj
    
    If LoopC > 15 Then
        Notfound = True
        Exit Do
    End If
    
    For tY = Pos.y - LoopC To Pos.y + LoopC
        For tX = Pos.x - LoopC To Pos.x + LoopC
        
            If LegalPos(nPos.Map, tX, tY) = True Then
               hayobj = (MapData(nPos.Map, tX, tY).OBJInfo.ObjIndex > 0)
               If Not hayobj And MapData(nPos.Map, tX, tY).TileExit.Map = 0 Then
                     nPos.x = tX
                     nPos.y = tY
                     tX = Pos.x + LoopC
                     tY = Pos.y + LoopC
                End If
            End If
        
        Next tX
    Next tY
    
    LoopC = LoopC + 1
    
Loop

If Notfound = True Then
    nPos.x = 0
    nPos.y = 0
End If

End Sub

Sub WarpUserChar(ByVal UserIndex As Integer, ByVal Map As Integer, ByVal x As Integer, ByVal y As Integer, Optional ByVal FX As Boolean = False)

'Quitar el dialogo
Call SendData(ToMap, 0, UserList(UserIndex).Pos.Map, "QDL" & UserList(UserIndex).Char.CharIndex)

Call SendData(ToIndex, UserIndex, UserList(UserIndex).Pos.Map, "QTDL")

Dim OldMap As Integer
Dim OldX As Integer
Dim OldY As Integer

OldMap = UserList(UserIndex).Pos.Map
OldX = UserList(UserIndex).Pos.x
OldY = UserList(UserIndex).Pos.y

Call EraseUserChar(ToMap, 0, OldMap, UserIndex)

UserList(UserIndex).Pos.x = x
UserList(UserIndex).Pos.y = y
UserList(UserIndex).Pos.Map = Map

If OldMap <> Map Then
    Call SendData(ToIndex, UserIndex, 0, "CM" & Map & "," & MapInfo(UserList(UserIndex).Pos.Map).MapVersion & "," & MapInfo(UserList(UserIndex).Pos.Map).Zona)
    Call SendData(ToIndex, UserIndex, 0, "TM" & MapInfo(Map).Music)

    Call MakeUserChar(ToMap, 0, UserList(UserIndex).Pos.Map, UserIndex, UserList(UserIndex).Pos.Map, UserList(UserIndex).Pos.x, UserList(UserIndex).Pos.y)
    
    Call SendData(ToIndex, UserIndex, 0, "IP" & UserList(UserIndex).Char.CharIndex)

    'Update new Map Users
    MapInfo(Map).NumUsers = MapInfo(Map).NumUsers + 1

    'Update old Map Users
    MapInfo(OldMap).NumUsers = MapInfo(OldMap).NumUsers - 1
    If MapInfo(OldMap).NumUsers < 0 Then
        MapInfo(OldMap).NumUsers = 0
    End If
  
Else
    
    Call MakeUserChar(ToMap, 0, UserList(UserIndex).Pos.Map, UserIndex, UserList(UserIndex).Pos.Map, UserList(UserIndex).Pos.x, UserList(UserIndex).Pos.y)
    Call SendData(ToIndex, UserIndex, 0, "IP" & UserList(UserIndex).Char.CharIndex)

End If


Call UpdateUserMap(UserIndex)

        'Seguis invisible al pasar de mapa
        If (UserList(UserIndex).flags.Invisible = 1 Or UserList(UserIndex).flags.Oculto = 1) And (Not UserList(UserIndex).flags.AdminInvisible = 1) Then
            Call SendData(ToMap, 0, UserList(UserIndex).Pos.Map, "NOVER" & UserList(UserIndex).Char.CharIndex & ",1")
        End If

If FX And UserList(UserIndex).flags.AdminInvisible = 0 Then 'FX
    Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "TW" & SND_WARP)
    Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "CFX" & UserList(UserIndex).Char.CharIndex & "," & FXWARP & "," & 0)
End If


Call WarpMascotas(UserIndex)

End Sub

Sub WarpMascotas(ByVal UserIndex As Integer)
Dim i As Integer

Dim UMascRespawn  As Boolean
Dim miflag As Byte, MascotasReales As Integer
Dim prevMacotaType As Integer

Dim PetTypes(1 To MAXMASCOTAS) As Integer
Dim PetRespawn(1 To MAXMASCOTAS) As Boolean
Dim PetTiempoDeVida(1 To MAXMASCOTAS) As Integer

Dim NroPets As Integer

NroPets = UserList(UserIndex).NroMacotas

For i = 1 To MAXMASCOTAS
    If UserList(UserIndex).MascotasIndex(i) > 0 Then
        PetRespawn(i) = Npclist(UserList(UserIndex).MascotasIndex(i)).flags.Respawn = 0
        PetTypes(i) = UserList(UserIndex).MascotasType(i)
        PetTiempoDeVida(i) = Npclist(UserList(UserIndex).MascotasIndex(i)).Contadores.TiempoExistencia
        Call QuitarNPC(UserList(UserIndex).MascotasIndex(i))
    End If
Next i

For i = 1 To MAXMASCOTAS
    If PetTypes(i) > 0 Then
        UserList(UserIndex).MascotasIndex(i) = SpawnNpc(PetTypes(i), UserList(UserIndex).Pos, False, PetRespawn(i))
        UserList(UserIndex).MascotasType(i) = PetTypes(i)
        'Controlamos que se sumoneo OK
        If UserList(UserIndex).MascotasIndex(i) = MAXNPCS Then
                UserList(UserIndex).MascotasIndex(i) = 0
                UserList(UserIndex).MascotasType(i) = 0
                If UserList(UserIndex).NroMacotas > 0 Then UserList(UserIndex).NroMacotas = UserList(UserIndex).NroMacotas - 1
                Exit Sub
        End If
        Npclist(UserList(UserIndex).MascotasIndex(i)).MaestroUser = UserIndex
        Npclist(UserList(UserIndex).MascotasIndex(i)).Movement = SIGUE_AMO
        Npclist(UserList(UserIndex).MascotasIndex(i)).Target = 0
        Npclist(UserList(UserIndex).MascotasIndex(i)).TargetNpc = 0
        Npclist(UserList(UserIndex).MascotasIndex(i)).Contadores.TiempoExistencia = PetTiempoDeVida(i)
        Call FollowAmo(UserList(UserIndex).MascotasIndex(i))
    End If
Next i

UserList(UserIndex).NroMacotas = NroPets

End Sub


Sub RepararMascotas(ByVal UserIndex As Integer)
Dim i As Integer
Dim MascotasReales As Integer

For i = 1 To MAXMASCOTAS
  If UserList(UserIndex).MascotasType(i) > 0 Then MascotasReales = MascotasReales + 1
Next i

If MascotasReales <> UserList(UserIndex).NroMacotas Then UserList(UserIndex).NroMacotas = 0


End Sub

Sub Cerrar_Usuario(UserIndex As Integer)
    
    If UserList(UserIndex).flags.UserLogged And Not UserList(UserIndex).Counters.Saliendo Then
        UserList(UserIndex).Counters.Saliendo = True
        UserList(UserIndex).Counters.Salir = IntervaloCerrarConexion
        
        Call SendData(ToIndex, UserIndex, 0, "||Cerrando...Se cerrará el juego en " & IntervaloCerrarConexion & " segundos..." & FONTTYPE_INFO)
    'ElseIf Not UserList(UserIndex).Counters.Saliendo Then
    '    If NumUsers <> 0 Then NumUsers = NumUsers - 1
    '    Call SendData(ToIndex, UserIndex, 0, "||Gracias por jugar Argentum Online" & FONTTYPE_INFO)
    '    Call SendData(ToIndex, UserIndex, 0, "FINOK")
    '
    '    Call CloseUser(UserIndex)
    '    UserList(UserIndex).ConnID = -1: UserList(UserIndex).NumeroPaquetesPorMiliSec = 0
    '    frmMain.Socket2(UserIndex).Cleanup
    '    Unload frmMain.Socket2(UserIndex)
    '    Call ResetUserSlot(UserIndex)
    
    '<<<< dejamos de cazar >>>>
    
    UserList(UserIndex).Stats.Cazando = ""

   ' If UserList(UserIndex).Pos.Map = 55 Then
    '    'Bug de tirith
   '     Call SendData(ToIndex, UserIndex, 0, "||Tu personaje se ha transportado a este mapa para evitar la sobrecarga de Minas Tirith." & FONTTYPE_INFO)
    '    Call WarpUserChar(UserIndex, 80, 50, 50, True)
   ' End If
    
   ' If UserList(UserIndex).Pos.Map = 28 Then
    '    'Bug de lorien
    '    Call SendData(ToIndex, UserIndex, 0, "||Tu personaje se ha transportado a este mapa para evitar la sobrecarga de Lorien." & FONTTYPE_INFO)
    '    Call WarpUserChar(UserIndex, 27, 50, 50, True)
  '  End If
    
    If UserList(UserIndex).Pos.Map = 228 Then
        Call SendData(ToIndex, UserIndex, 0, "||Has salido de la sala de duelos." & FONTTYPE_INFO)
        If UserList(UserIndex).DueloPos.Map <> 0 Then
            Call WarpUserChar(UserIndex, UserList(UserIndex).DueloPos.Map, UserList(UserIndex).DueloPos.x, UserList(UserIndex).DueloPos.y, True)
        End If
    End If
    
    'Orus
    
        If (UserList(UserIndex).flags.Dormido) And UserList(UserIndex).flags.Privilegios < 1 Then
            Call SendData(ToIndex, UserIndex, 0, "||!!No puedes salirte!!." & FONTTYPE_WARNING)
                UserList(UserIndex).Counters.Saliendo = False
                UserList(UserIndex).Counters.Salir = 0
        End If
        
        If (UserList(UserIndex).flags.Paralizado) And UserList(UserIndex).flags.Privilegios < 1 Then
            Call SendData(ToIndex, UserIndex, 0, "||!!No puedes salirte!!." & FONTTYPE_WARNING)
                UserList(UserIndex).Counters.Saliendo = False
                UserList(UserIndex).Counters.Salir = 0
        End If
        
        If (UserList(UserIndex).flags.Ceguera) And UserList(UserIndex).flags.Privilegios < 1 Then
            Call SendData(ToIndex, UserIndex, 0, "||!!No puedes salirte!!." & FONTTYPE_WARNING)
                UserList(UserIndex).Counters.Saliendo = False
                UserList(UserIndex).Counters.Salir = 0
        End If
        
        If (UserList(UserIndex).flags.Estupidez) And UserList(UserIndex).flags.Privilegios < 1 Then
            Call SendData(ToIndex, UserIndex, 0, "||!!No puedes salirte!!." & FONTTYPE_WARNING)
                UserList(UserIndex).Counters.Saliendo = False
                UserList(UserIndex).Counters.Salir = 0
        End If
            
           
    '/Orus

    UserList(UserIndex).Stats.Combatiendo = "0"
    
    'If UserList(UserIndex).flags.Montando = 1 Then
    '    UserList(UserIndex).flags.Montando = 0
    '    UserList(UserIndex).Invent.Object(UserList(UserIndex).Invent.MonturaSlot).Equipped = 0
    '
    '    UserList(UserIndex).Stats.MaxPeso = UserList(UserIndex).Stats.OrigMaxPeso
    '    UserList(UserIndex).Char.Head = UserList(UserIndex).OrigChar.Head
    '
    '    If UserList(UserIndex).Invent.ArmourEqpObjIndex > 0 Then
    '        UserList(UserIndex).Char.Body = ObjData(UserList(UserIndex).Invent.ArmourEqpObjIndex).Ropaje
    '    Else
    '        Call DarCuerpoDesnudo(UserIndex)
    '    End If
    '
    '    If UserList(UserIndex).Invent.EscudoEqpObjIndex > 0 Then _
    '        UserList(UserIndex).Char.ShieldAnim = ObjData(UserList(UserIndex).Invent.EscudoEqpObjIndex).ShieldAnim
    '    If UserList(UserIndex).Invent.WeaponEqpObjIndex > 0 Then _
    '        UserList(UserIndex).Char.WeaponAnim = ObjData(UserList(UserIndex).Invent.WeaponEqpObjIndex).WeaponAnim
    '    If UserList(UserIndex).Invent.CascoEqpObjIndex > 0 Then _
    '        UserList(UserIndex).Char.CascoAnim = ObjData(UserList(UserIndex).Invent.CascoEqpObjIndex).CascoAnim
    '
    '    Call ChangeUserChar(ToMap, 0, UserList(UserIndex).Pos.Map, UserIndex, UserList(UserIndex).Char.Body, UserList(UserIndex).Char.Head, UserList(UserIndex).Char.Heading, UserList(UserIndex).Char.WeaponAnim, UserList(UserIndex).Char.ShieldAnim, UserList(UserIndex).Char.CascoAnim)
    'End If
    
    UserList(UserIndex).Stats.Voto = ""
        
    'BUG de subirte cosas con el anillo
    Call Desequipar(UserIndex, UserList(UserIndex).Invent.AnillosEqpSlot)
    
    'If (UserList(UserIndex).flags.Paralizado Or UserList(UserIndex).flags.Ceguera Or UserList(UserIndex).flags.Estupidez) And _
    'UserList(UserIndex).flags.Privilegios < 1 Then
    
     '   Call UserDie(UserIndex)
        
    'End If
    
    End If
End Sub
