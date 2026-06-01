Attribute VB_Name = "modparty"
Public Type Party
    Activa As Boolean
    Members As Integer
    MembersNick(1 To 10) As Integer
End Type
Public Party(1 To 300) As Party
Public Sub CrearParty(UserIndex As Integer)
On Error GoTo ErrParty:
UserList(UserIndex).flags.EsLiderParty = 1
UserList(UserIndex).flags.LiderParty = UserIndex
UserList(UserIndex).flags.Party = 1
For LoopC = 1 To 300
    If Party(LoopC).Activa = False Then
        UserList(UserIndex).flags.PartyNum = LoopC
        Exit For
    End If
Next LoopC
Party(UserList(UserIndex).flags.PartyNum).Activa = True
Party(UserList(UserIndex).flags.PartyNum).Members = 1
Party(UserList(UserIndex).flags.PartyNum).MembersNick(1) = UserIndex
Exit Sub
ErrParty:
LogError ("Error en party:CrearParty")
End Sub
Public Sub AñadirtoParty(UserIndex As Integer, NumI As Integer)
On Error GoTo ErrParty:
Dim Num As Integer
Dim LoopC As Integer
Dim MemAsig As Integer
Num = NumI
UserList(UserIndex).flags.PeticionParty = 0
UserList(UserIndex).flags.Party = 1
UserList(UserIndex).flags.PartyNum = Num
MemAsig = 0
For LoopC = 1 To Party(Num).Members
    If Party(Num).Members <= 0 Then
        MemAsig = LoopC
        Exit For
    End If
Next LoopC
If MemAsig = 0 Then
    Party(Num).Members = Party(Num).Members + 1
    MemAsig = Party(Num).Members
End If
Party(Num).MembersNick(MemAsig) = UserIndex
Call SendToPartyMembers(UserList(UserIndex).Name & " se ha unido a la party.", Num)
For LoopC = 1 To 10
    If Party(Num).MembersNick(LoopC) > 0 Then
        Call SendToPartyMembers("PARN" & UserList(Party(Num).MembersNick(LoopC)).Char.CharIndex & "-" & Num & "-" & UserList(Party(Num).MembersNick(LoopC)).Stats.MinHP & "-" & UserList(Party(Num).MembersNick(LoopC)).Stats.MaxHP, Num, True)
    End If
Next LoopC
Exit Sub
ErrParty:
LogError ("Error en party:Añadirtoparty")
End Sub
Public Sub ActualizarVidas(UserIndex As Integer)
Call SendToPartyMembers("PARN" & UserList(UserIndex).Char.CharIndex & "-" & UserList(UserIndex).flags.PartyNum & "-" & UserList(UserIndex).Stats.MinHP & "-" & UserList(UserIndex).Stats.MaxHP, UserList(UserIndex).flags.PartyNum, True)
End Sub
Public Sub SalirtoParty(UserIndex As Integer, NumI As Integer)
On Error GoTo ErrParty:
Dim Num As Integer
Num = NumI
If UserList(UserIndex).flags.EsLiderParty = 1 Then
    Call CerrarParty(Num)
    Exit Sub
End If
Dim PreParty(1 To 10) As Integer
Dim LoopC As Integer
Dim Cont As Integer
Call SendToPartyMembers(UserList(UserIndex).Name & " ha salido de la party.", Num)
Call SendToPartyMembers("PARO" & UserList(UserIndex).Char.CharIndex, Num, True)
For LoopC = 1 To 10
    If Party(Num).MembersNick(LoopC) > 0 And Party(Num).MembersNick(LoopC) <> UserIndex Then
        Cont = Cont + 1
        PreParty(Cont) = Party(Num).MembersNick(LoopC)
    End If
Next LoopC
Call ResetPartyInfo(UserIndex)
Party(Num).Members = Party(Num).Members - 1
If Party(Num).Members < 2 Then
    Call CerrarParty(Num)
Else
    For LoopC = 1 To 10
        Party(Num).MembersNick(LoopC) = 0
        If PreParty(LoopC) > 0 Then Party(Num).MembersNick(LoopC) = PreParty(LoopC)
    Next LoopC
End If
Exit Sub
ErrParty:
LogError ("Error en party:Salirtoparty")
End Sub
Public Sub SendToPartyMembers(msg As String, NumI As Integer, Optional NOTEXT As Boolean = False)
On Error GoTo ErrParty:
Dim Num As Integer
Num = NumI
Dim LoopC As Integer
For LoopC = 1 To 10
    If Party(Num).MembersNick(LoopC) > 0 Then
        Call SendData(ToIndex, Party(Num).MembersNick(LoopC), 0, IIf(Not NOTEXT, "||", "") & msg & IIf(Not NOTEXT, FONTTYPE_GUILD, ""))
    End If
Next LoopC
Exit Sub
ErrParty:
LogError ("Error en party:SendToMemb....")
End Sub
Public Sub CerrarParty(NumI As Integer)
On Error GoTo ErrParty:
Dim Num As Integer
Num = NumI
Call SendToPartyMembers("La party ha sido cerrada.", Num)
Dim LoopC As Integer
For LoopC = 1 To 10
    If Party(Num).MembersNick(LoopC) > 0 Then
        Call SendToPartyMembers("PARO" & UserList(Party(Num).MembersNick(LoopC)).Char.CharIndex, Num, True)
    End If
Next LoopC
For LoopC = 1 To 10
    If Party(Num).MembersNick(LoopC) > 0 Then Call ResetPartyInfo(Party(Num).MembersNick(LoopC))
Next LoopC
Party(Num).Activa = False
Party(Num).Members = 0
For LoopC = 1 To 10
    Party(Num).MembersNick(LoopC) = 0
Next LoopC
Exit Sub
ErrParty:
LogError ("Error en party:CerrarParty")
End Sub
Public Sub ResetPartyInfo(UserIndex As Integer)
UserList(UserIndex).flags.Party = 0
UserList(UserIndex).flags.PartyNum = 0
UserList(UserIndex).flags.PeticionParty = 0
UserList(UserIndex).flags.LiderParty = 0
UserList(UserIndex).flags.EsLiderParty = 0
UserList(UserIndex).flags.Ofrecio = 0
UserList(UserIndex).flags.QuienOfrecio = 0
End Sub
Public Sub AddExp(UserIndex As Integer, Exp As Long)
On Error GoTo ErrParty:
Dim EndExp As Long
Dim EditExp As Long
Dim AllExp(1 To 10) As Long
Dim Diferencia(1 To 10) As Integer
Dim MembersCerca As Integer
Dim LoopC As Integer
Dim LoopX As Integer
Dim Num As Integer
Dim Mayor As Integer
If UserList(UserIndex).flags.Party = 0 And UserList(UserIndex).flags.PartyNum = 0 Then
    EndExp = Exp
    Call AddtoVar(UserList(UserIndex).Stats.Exp, EndExp, MaxExp)
    'Call SendData(ToIndex, UserIndex, 0, "||¡Has ganado " & EndExp & " puntos de experiencia!" & FONTTYPE_FIGHT)
    Call CheckUserLevel(UserIndex)
    Exit Sub
Else
    If Distancia(UserList(UserIndex).Pos, UserList(UserList(UserIndex).flags.LiderParty).Pos) > 20 Then
        EndExp = Exp
        Call AddtoVar(UserList(UserIndex).Stats.Exp, EndExp, MaxExp)
   '     Call SendData(ToIndex, UserIndex, 0, "||¡Has ganado " & EndExp & " puntos de experiencia!" & FONTTYPE_FIGHT)
        Call CheckUserLevel(UserIndex)
        Exit Sub
    Else
        MembersCerca = NumPartyMembersCerca(UserList(UserIndex).flags.PartyNum)
        EditExp = Exp * (1 + (MembersCerca / 10))
        Num = UserList(UserIndex).flags.PartyNum
        MenorNiv = 200
        For LoopC = 1 To 10
            For LoopX = 1 To 10
                If Party(Num).MembersNick(LoopC) > 0 Then
                    If Party(Num).MembersNick(LoopX) > 0 Then
                        If UserList(Party(Num).MembersNick(LoopC)).Stats.ELV > UserList(Party(Num).MembersNick(LoopX)).Stats.ELV Then Diferencia(LoopC) = Diferencia(LoopC) + (UserList(Party(Num).MembersNick(LoopC)).Stats.ELV - UserList(Party(Num).MembersNick(LoopX)).Stats.ELV)
                    End If
                End If
            Next LoopX
            If Diferencia(LoopC) > Mayor Then Mayor = Diferencia(LoopC)
        Next LoopC
        For LoopC = 1 To 10
            If Party(Num).MembersNick(LoopC) > 0 Then
                If UserList(Party(Num).MembersNick(LoopC)).flags.Party = 1 Then
                    If Distancia(UserList(Party(Num).MembersNick(LoopC)).Pos, UserList(Party(Num).MembersNick(1)).Pos) < 20 Then
                        If UserList(Party(Num).MembersNick(LoopC)).flags.Muerto = 0 Then
                            AllExp(LoopC) = Round(EditExp / (MembersCerca + 1)) + Porcentaje(Round(EditExp / (MembersCerca + 1)), Diferencia(LoopC) - Mayor / 2)
                            Call AddtoVar(UserList(Party(Num).MembersNick(LoopC)).Stats.Exp, AllExp(LoopC), MaxExp)
      '                      Call SendData(ToIndex, Party(Num).MembersNick(LoopC), 0, "||¡Has ganado " & AllExp(LoopC) & " puntos de experiencia!" & FONTTYPE_FIGHT)
                            Call CheckUserLevel(Party(Num).MembersNick(LoopC))
                        End If
                    End If
                End If
            End If
        Next LoopC
        Exit Sub
    End If
End If
Exit Sub
ErrParty:
Call AddtoVar(UserList(UserIndex).Stats.Exp, EndExp, MaxExp)
'Call SendData(ToIndex, UserIndex, 0, "||¡Has ganado " & EndExp & " puntos de experiencia!" & FONTTYPE_FIGHT)
Call CheckUserLevel(UserIndex)
LogError ("Error en party: AddExp")
End Sub
Public Function NumPartyMembersCerca(NumI As Integer) As Integer
On Error GoTo ErrParty:
Dim Num As Integer
Num = NumI
Dim LoopC As Integer
Dim Cont As Integer
For LoopC = 2 To 10
    If Party(Num).MembersNick(LoopC) > 0 Then If UserList(Party(Num).MembersNick(LoopC)).flags.Party = 1 Then If Distancia(UserList(Party(Num).MembersNick(LoopC)).Pos, UserList(Party(Num).MembersNick(1)).Pos) < 20 And UserList(Party(Num).MembersNick(LoopC)).flags.Muerto = 0 Then Cont = Cont + 1
Next LoopC
NumPartyMembersCerca = Cont
Exit Function
ErrParty:
LogError ("Error en party: NumPartyMembersCerca")
End Function

