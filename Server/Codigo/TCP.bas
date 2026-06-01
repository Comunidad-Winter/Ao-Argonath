Attribute VB_Name = "TCP"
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

Public NombreMes As String

'Buffer en bytes de cada socket
Public Const SOCKET_BUFFER_SIZE = 2048

'Cuantos comandos de cada cliente guarda el server
Public Const COMMAND_BUFFER_SIZE = 1000

Public Const NingunArma = 2

'RUTAS DE ENVIO DE DATOS
Public Const ToIndex = 0 'Envia a un solo User
Public Const ToAll = 1 'A todos los Users
Public Const ToMap = 2 'Todos los Usuarios en el mapa
Public Const ToPCArea = 3 'Todos los Users en el area de un user determinado
Public Const ToNone = 4 'Ninguno
Public Const ToAllButIndex = 5 'Todos menos el index
Public Const ToMapButIndex = 6 'Todos en el mapa menos el indice
Public Const ToGM = 7
Public Const ToNPCArea = 8 'Todos los Users en el area de un user determinado
Public Const ToGuildMembers = 9
Public Const ToAdmins = 10
Public Const ToPCAreaButIndex = 11
Public Const ToPCAreaMuerto = 12

#If Not (UsarAPI = 1) Then
' General constants used with most of the controls
Public Const INVALID_HANDLE = -1
Public Const CONTROL_ERRIGNORE = 0
Public Const CONTROL_ERRDISPLAY = 1


' SocietWrench Control Actions
Public Const SOCKET_OPEN = 1
Public Const SOCKET_CONNECT = 2
Public Const SOCKET_LISTEN = 3
Public Const SOCKET_ACCEPT = 4
Public Const SOCKET_CANCEL = 5
Public Const SOCKET_FLUSH = 6
Public Const SOCKET_CLOSE = 7
Public Const SOCKET_DISCONNECT = 7
Public Const SOCKET_ABORT = 8

' SocketWrench Control States
Public Const SOCKET_NONE = 0
Public Const SOCKET_IDLE = 1
Public Const SOCKET_LISTENING = 2
Public Const SOCKET_CONNECTING = 3
Public Const SOCKET_ACCEPTING = 4
Public Const SOCKET_RECEIVING = 5
Public Const SOCKET_SENDING = 6
Public Const SOCKET_CLOSING = 7

' Societ Address Families
Public Const AF_UNSPEC = 0
Public Const AF_UNIX = 1
Public Const AF_INET = 2

' Societ Types
Public Const SOCK_STREAM = 1
Public Const SOCK_DGRAM = 2
Public Const SOCK_RAW = 3
Public Const SOCK_RDM = 4
Public Const SOCK_SEQPACKET = 5

' Protocol Types
Public Const IPPROTO_IP = 0
Public Const IPPROTO_ICMP = 1
Public Const IPPROTO_GGP = 2
Public Const IPPROTO_TCP = 6
Public Const IPPROTO_PUP = 12
Public Const IPPROTO_UDP = 17
Public Const IPPROTO_IDP = 22
Public Const IPPROTO_ND = 77
Public Const IPPROTO_RAW = 255
Public Const IPPROTO_MAX = 256


' Network Addpesses
Public Const INADDR_ANY = "0.0.0.0"
Public Const INADDR_LOOPBACK = "127.0.0.1"
Public Const INADDR_NONE = "255.055.255.255"

' Shutdown Values
Public Const SOCKET_READ = 0
Public Const SOCKET_WRITE = 1
Public Const SOCKET_READWRITE = 2

' SocketWrench Error Pesponse
Public Const SOCKET_ERRIGNORE = 0
Public Const SOCKET_ERRDISPLAY = 1

' SocketWrench Error Aodes
Public Const WSABASEERR = 24000
Public Const WSAEINTR = 24004
Public Const WSAEBADF = 24009
Public Const WSAEACCES = 24013
Public Const WSAEFAULT = 24014
Public Const WSAEINVAL = 24022
Public Const WSAEMFILE = 24024
Public Const WSAEWOULDBLOCK = 24035
Public Const WSAEINPROGRESS = 24036
Public Const WSAEALREADY = 24037
Public Const WSAENOTSOCK = 24038
Public Const WSAEDESTADDRREQ = 24039
Public Const WSAEMSGSIZE = 24040
Public Const WSAEPROTOTYPE = 24041
Public Const WSAENOPROTOOPT = 24042
Public Const WSAEPROTONOSUPPORT = 24043
Public Const WSAESOCKTNOSUPPORT = 24044
Public Const WSAEOPNOTSUPP = 24045
Public Const WSAEPFNOSUPPORT = 24046
Public Const WSAEAFNOSUPPORT = 24047
Public Const WSAEADDRINUSE = 24048
Public Const WSAEADDRNOTAVAIL = 24049
Public Const WSAENETDOWN = 24050
Public Const WSAENETUNREACH = 24051
Public Const WSAENETRESET = 24052
Public Const WSAECONNABORTED = 24053
Public Const WSAECONNRESET = 24054
Public Const WSAENOBUFS = 24055
Public Const WSAEISCONN = 24056
Public Const WSAENOTCONN = 24057
Public Const WSAESHUTDOWN = 24058
Public Const WSAETOOMANYREFS = 24059
Public Const WSAETIMEDOUT = 24060
Public Const WSAECONNREFUSED = 24061
Public Const WSAELOOP = 24062
Public Const WSAENAMETOOLONG = 24063
Public Const WSAEHOSTDOWN = 24064
Public Const WSAEHOSTUNREACH = 24065
Public Const WSAENOTEMPTY = 24066
Public Const WSAEPROCLIM = 24067
Public Const WSAEUSERS = 24068
Public Const WSAEDQUOT = 24069
Public Const WSAESTALE = 24070
Public Const WSAEREMOTE = 24071
Public Const WSASYSNOTREADY = 24091
Public Const WSAVERNOTSUPPORTED = 24092
Public Const WSANOTINITIALISED = 24093
Public Const WSAHOST_NOT_FOUND = 25001
Public Const WSATRY_AGAIN = 25002
Public Const WSANO_RECOVERY = 25003
Public Const WSANO_DATA = 25004
Public Const WSANO_ADDRESS = 2500
#End If


Public Sub ObjetosPecado(ByVal UserIndex As Integer, rdata As String)
Dim aleatorioAzar As Integer
Dim MiObj As Obj
    

            
        If UCase$(Left$(rdata, 5)) = "FUEGO" Then
            
                If Not TieneObjetos(848, 1, UserIndex) Then
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "¡Traeme una espada de fuego y te perdonaré 5 muertes!" & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                  Else
                   Call QuitarObjetos(848, 1, UserIndex)
                   Call AddtoVar(UserList(UserIndex).Stats.UsuariosMatados, -5, 31000)
                   Call AddtoVar(UserList(UserIndex).Faccion.CiudadanosMatados, -5, 65000)
                       If UserList(UserIndex).Faccion.CiudadanosMatados < 0 Then
                          UserList(UserIndex).Faccion.CiudadanosMatados = 0
                          UserList(UserIndex).Faccion.RecompensasCaos = 0
                       End If
                Call SendData(ToIndex, UserIndex, 0, "||¡¡Enhorabuena has restado 5 ciudadanos de tu lista de muertes!!" & FONTTYPE_INFO)
                Call AddtoVar(UserList(UserIndex).Reputacion.AsesinoRep, -100000, MAXREP)
                Call SaveUser(UserIndex, CharPath & UCase$(UserList(UserIndex).Name) & ".chr")
                
                
               End If
            
        ElseIf UCase$(Left$(rdata, 5)) = "HIELO" Then
            
            If Not TieneObjetos(937, 1, UserIndex) Then
                Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "¡Traeme una espada de hielo y te perdonaré 10 muertes!" & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
             Else
                Call QuitarObjetos(937, 1, UserIndex)
                Call AddtoVar(UserList(UserIndex).Stats.UsuariosMatados, -10, 31000)
                Call AddtoVar(UserList(UserIndex).Faccion.CiudadanosMatados, -10, 65000)
                    If UserList(UserIndex).Faccion.CiudadanosMatados < 0 Then
                       UserList(UserIndex).Faccion.CiudadanosMatados = 0
                       UserList(UserIndex).Faccion.RecompensasCaos = 0
                    End If
                Call SendData(ToIndex, UserIndex, 0, "||¡¡Enhorabuena has restado 10 ciudadanos de tu lista de muertes!!" & FONTTYPE_INFO)
                Call AddtoVar(UserList(UserIndex).Reputacion.AsesinoRep, -100000, MAXREP)
                Call SaveUser(UserIndex, CharPath & UCase$(UserList(UserIndex).Name) & ".chr")
                
                
            End If
            
        ElseIf UCase$(Left$(rdata, 7)) = "GANDALF" Then
            
            If Not TieneObjetos(1458, 1, UserIndex) Then
                Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "¡Traeme un báculo de Gandalf y te perdonaré 2 muertes!" & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
             Else
                Call QuitarObjetos(1458, 1, UserIndex)
                Call AddtoVar(UserList(UserIndex).Stats.UsuariosMatados, -2, 31000)
                Call AddtoVar(UserList(UserIndex).Faccion.CiudadanosMatados, -2, 65000)
                    If UserList(UserIndex).Faccion.CiudadanosMatados < 0 Then
                       UserList(UserIndex).Faccion.CiudadanosMatados = 0
                       UserList(UserIndex).Faccion.RecompensasCaos = 0
                    End If
                Call SendData(ToIndex, UserIndex, 0, "||¡¡Enhorabuena has restado 2 ciudadanos de tu lista de muertes!!" & FONTTYPE_INFO)
                Call AddtoVar(UserList(UserIndex).Reputacion.AsesinoRep, -100000, MAXREP)
                Call SaveUser(UserIndex, CharPath & UCase$(UserList(UserIndex).Name) & ".chr")
                
                
            End If
        End If
    
End Sub




Public Sub ObjetosPedir(ByVal UserIndex As Integer, rdata As String)
Dim aleatorioAzar As Integer
Dim MiObj As Obj
    
    If UCase$(Left$(rdata, 6)) = "TUNICA" Then
            
            If Not TieneObjetos(1537, 1, UserIndex) Then
                Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "No tienes la gema sagrada, lo siento, traémela y veré que puedo darte." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
            Else
                Call QuitarObjetos(1537, 1, UserIndex)
                MiObj.Amount = 1
                MiObj.ObjIndex = 1533 'Túnica sagrada
                If Not MeterItemEnInventario(UserIndex, MiObj) Then
                    Call TirarItemAlPiso(UserList(UserIndex).Pos, MiObj)
                End If
            End If
                
        ElseIf UCase$(Left$(rdata, 6)) = "HOMBRE" Then
            
            If Not TieneObjetos(1537, 1, UserIndex) Then
                Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "No tienes la gema sagrada, lo siento, traémela y veré que puedo darte." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
            Else
                Call QuitarObjetos(1537, 1, UserIndex)
                MiObj.Amount = 1
                MiObj.ObjIndex = 1534 'Armadura sagrada (Hombres)
                If Not MeterItemEnInventario(UserIndex, MiObj) Then
                    Call TirarItemAlPiso(UserList(UserIndex).Pos, MiObj)
                End If
            End If
            
        
        ElseIf UCase$(Left$(rdata, 5)) = "MUJER" Then
            
            If Not TieneObjetos(1537, 1, UserIndex) Then
                Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "No tienes la gema sagrada, lo siento, traémela y veré que puedo darte." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
            Else
                Call QuitarObjetos(1537, 1, UserIndex)
                MiObj.Amount = 1
                MiObj.ObjIndex = 1535 'Armadura sagrada (Mujer)
                If Not MeterItemEnInventario(UserIndex, MiObj) Then
                    Call TirarItemAlPiso(UserList(UserIndex).Pos, MiObj)
                End If
            End If
            
        
        ElseIf UCase$(Left$(rdata, 5)) = "ENANO" Then
            
            If Not TieneObjetos(1537, 1, UserIndex) Then
                Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "No tienes la gema sagrada, lo siento, traémela y veré que puedo darte." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
            Else
                Call QuitarObjetos(1537, 1, UserIndex)
                MiObj.Amount = 1
                MiObj.ObjIndex = 1536 'Armadura sagrada enanos
                If Not MeterItemEnInventario(UserIndex, MiObj) Then
                    Call TirarItemAlPiso(UserList(UserIndex).Pos, MiObj)
                End If
            End If
            
        ElseIf UCase$(Left$(rdata, 5)) = "TIARA" Then
            
            If Not TieneObjetos(1539, 1, UserIndex) Then
                Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "No tienes la gema de Varda, lo siento, traémela y veré que puedo darte." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
            Else
                Call QuitarObjetos(1539, 1, UserIndex)
                MiObj.Amount = 1
                MiObj.ObjIndex = 1541 'Tiara Sagrada
                If Not MeterItemEnInventario(UserIndex, MiObj) Then
                    Call TirarItemAlPiso(UserList(UserIndex).Pos, MiObj)
                End If
             End If
        
        ElseIf UCase$(Left$(rdata, 5)) = "CASCO" Then
            
            If Not TieneObjetos(1539, 1, UserIndex) Then
                Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "No tienes la gema de Varda, lo siento, traémela y veré que puedo darte." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
            Else
                Call QuitarObjetos(1539, 1, UserIndex)
                MiObj.Amount = 1
                MiObj.ObjIndex = 1542 'Casco Supremo
                If Not MeterItemEnInventario(UserIndex, MiObj) Then
                    Call TirarItemAlPiso(UserList(UserIndex).Pos, MiObj)
                End If
            End If
            
        ElseIf UCase$(Left$(rdata, 6)) = "ESCUDO" Then
            
            If Not TieneObjetos(1540, 1, UserIndex) Then
                Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "No tienes la gema de Tulkas, lo siento, traémela y veré que puedo darte." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
            Else
                Call QuitarObjetos(1540, 1, UserIndex)
                MiObj.Amount = 1
                MiObj.ObjIndex = 1543 'Escudo Sagrado
                If Not MeterItemEnInventario(UserIndex, MiObj) Then
                    Call TirarItemAlPiso(UserList(UserIndex).Pos, MiObj)
                End If
            End If
            
        ElseIf UCase$(Left$(rdata, 9)) = "BRAZALETE" Then
            
            If Not TieneObjetos(1540, 1, UserIndex) Then
                Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "No tienes la gema de Tulkas, lo siento, traémela y veré que puedo darte." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
            Else
                Call QuitarObjetos(1540, 1, UserIndex)
                MiObj.Amount = 1
                MiObj.ObjIndex = 1544 'Brazalete Supremo
                If Not MeterItemEnInventario(UserIndex, MiObj) Then
                    Call TirarItemAlPiso(UserList(UserIndex).Pos, MiObj)
                End If
            End If
            
        ElseIf UCase$(Left$(rdata, 4)) = "DAGA" Then
            
            If Not TieneObjetos(1540, 1, UserIndex) Then
                Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "No tienes la gema de Tulkas, lo siento, traémela y veré que puedo darte." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
            Else
                Call QuitarObjetos(1540, 1, UserIndex)
                MiObj.Amount = 1
                MiObj.ObjIndex = 1545 'Daga Escudo Suprema
                If Not MeterItemEnInventario(UserIndex, MiObj) Then
                    Call TirarItemAlPiso(UserList(UserIndex).Pos, MiObj)
                End If
            End If
                 

            
        End If
    
End Sub







Public Sub ObjetosBilbo(ByVal UserIndex As Integer, rdata As String)
Dim aleatorioAzar As Integer
Dim MiObj As Obj
    
    If UCase$(Left$(rdata, 12)) = "MATADRAGONES" Then
            
                'Tiene pelas para apostar?
                If UserList(UserIndex).Stats.GLD < 250000 Then
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "No tienes dinero suficiente, no te enseñaré mis espada a menos que tengas 250.000" & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                    Exit Sub
                End If
            
                aleatorioAzar = RandomNumber(1, 4)
                                
                If aleatorioAzar = 1 Or aleatorioAzar = 2 Or aleatorioAzar = 3 Then
                    MiObj.Amount = 1
                    MiObj.ObjIndex = 402
                ElseIf aleatorioAzar = 4 Then
                    MiObj.Amount = 0
                    MiObj.ObjIndex = 0
                End If
                
                If MiObj.ObjIndex = 0 Then
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Muchachito, tu cara no me inspira confianza en este momento. Volverás a ver mis tesoros en otra ocasión." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                    UserList(UserIndex).Stats.GLD = UserList(UserIndex).Stats.GLD - 250000
                    Call SendUserStatsBox(val(UserIndex))
                    Exit Sub
                Else
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Adelante, llevate este tesoro, ahora será para ti." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                    If Not MeterItemEnInventario(UserIndex, MiObj) Then
                        Call TirarItemAlPiso(UserList(UserIndex).Pos, MiObj)
                    End If
                    UserList(UserIndex).Stats.GLD = UserList(UserIndex).Stats.GLD - 250000
                    Call SendUserStatsBox(val(UserIndex))
                    Call UpdateUserInv(True, UserIndex, 0)
                End If
                
        ElseIf UCase$(Left$(rdata, 6)) = "TUNICA" Then
            
            If Not TieneObjetos(721, 1, UserIndex) Then
                Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "No tienes la túnica de Rey Brujo de talla normal." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
            Else
                Call QuitarObjetos(721, 1, UserIndex)
                MiObj.Amount = 1
                MiObj.ObjIndex = 1368 'tunica de dunedain brujo
                If Not MeterItemEnInventario(UserIndex, MiObj) Then
                    Call TirarItemAlPiso(UserList(UserIndex).Pos, MiObj)
                End If
            End If
            
        'El báculo de Gandalf
        ElseIf UCase$(Left$(rdata, 6)) = "BACULO" Then
            
            If Not TieneObjetos(619, 10, UserIndex) Then
                Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "No tienes 10 báculos de Saruman, traemelos y la vara de Gandalf será tuya." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
            Else
                Call QuitarObjetos(619, 19, UserIndex)
                MiObj.Amount = 1
                MiObj.ObjIndex = 1458 'vara de gandalf
                If Not MeterItemEnInventario(UserIndex, MiObj) Then
                    Call TirarItemAlPiso(UserList(UserIndex).Pos, MiObj)
                End If
            End If
            
        'La capa élfica
        ElseIf UCase$(Left$(rdata, 4)) = "CAPA" Then
            
            If Not TieneObjetos(848, 5, UserIndex) Then
                Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "No tienes 5 espadas de fuego, traemelas y una capa élfica será tuya." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
            Else
                Call QuitarObjetos(848, 5, UserIndex)
                MiObj.Amount = 1
                MiObj.ObjIndex = 586 'capa élfica
                If Not MeterItemEnInventario(UserIndex, MiObj) Then
                    Call TirarItemAlPiso(UserList(UserIndex).Pos, MiObj)
                End If
            End If
            
        ElseIf UCase$(Left$(rdata, 4)) = "ARCO" Then
            
            If Not TieneObjetos(1500, 1, UserIndex) Then
                Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "No tienes el Manual de Maestro de batalla para entregarme, lo siento." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
            Else
                Call QuitarObjetos(1500, 1, UserIndex)
                MiObj.Amount = 1
                MiObj.ObjIndex = 1498 'Arco de Sauron
                If Not MeterItemEnInventario(UserIndex, MiObj) Then
                    Call TirarItemAlPiso(UserList(UserIndex).Pos, MiObj)
                End If
            End If
            
         ElseIf UCase$(Left$(rdata, 4)) = "DAGA" Then
            
            If Not TieneObjetos(1500, 1, UserIndex) Then
                Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "No tienes el Manual de Maestro de batalla para entregarme, lo siento." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
            Else
                Call QuitarObjetos(1500, 1, UserIndex)
                MiObj.Amount = 1
                MiObj.ObjIndex = 1497 'Daga Hostigadora De Melkor
                If Not MeterItemEnInventario(UserIndex, MiObj) Then
                    Call TirarItemAlPiso(UserList(UserIndex).Pos, MiObj)
                End If
            End If
                        
         ElseIf UCase$(Left$(rdata, 5)) = "FUEGO" Then
            
            If (Not TieneObjetos(1507, 1, UserIndex)) Or (Not TieneObjetos(1508, 1, UserIndex)) Or (Not TieneObjetos(1505, 1, UserIndex)) Then
                Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "No tienes Los objetos necesarios para forjar este objeto amigo" & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
             Else
                Call QuitarObjetos(1507, 1, UserIndex)
                Call QuitarObjetos(1508, 1, UserIndex)
                Call QuitarObjetos(1505, 1, UserIndex)
                MiObj.Amount = 1
                MiObj.ObjIndex = 848 'Espada de Fuego
                If Not MeterItemEnInventario(UserIndex, MiObj) Then
                    Call TirarItemAlPiso(UserList(UserIndex).Pos, MiObj)
                End If
            End If
                
         ElseIf UCase$(Left$(rdata, 5)) = "HIELO" Then
            
            If (Not TieneObjetos(1507, 1, UserIndex)) Or (Not TieneObjetos(1508, 1, UserIndex)) Or (Not TieneObjetos(1506, 1, UserIndex)) Then
                Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "No tienes Los objetos necesarios para forjar este objeto amigo" & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
             Else
                Call QuitarObjetos(1507, 1, UserIndex)
                Call QuitarObjetos(1508, 1, UserIndex)
                Call QuitarObjetos(1506, 1, UserIndex)
                MiObj.Amount = 1
                MiObj.ObjIndex = 937 'Espada de Hielo
                If Not MeterItemEnInventario(UserIndex, MiObj) Then
                    Call TirarItemAlPiso(UserList(UserIndex).Pos, MiObj)
                End If
            End If
            
            ElseIf UCase$(Left$(rdata, 6)) = "MEJORA" Then
            
            If (Not TieneObjetos(937, 1, UserIndex)) Or (Not TieneObjetos(1501, 1, UserIndex)) Then
                Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "No tienes Los objetos necesarios para forjar este objeto amigo" & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
             Else
                Call QuitarObjetos(937, 1, UserIndex)
                Call QuitarObjetos(1501, 1, UserIndex)
                MiObj.Amount = 1
                MiObj.ObjIndex = 1503 'Espada de hielo mejorada
                If Not MeterItemEnInventario(UserIndex, MiObj) Then
                    Call TirarItemAlPiso(UserList(UserIndex).Pos, MiObj)
                End If
            End If
            
            ElseIf UCase$(Left$(rdata, 8)) = "ILUVATAR" Then
            
            If (Not TieneObjetos(1458, 1, UserIndex)) Or (Not TieneObjetos(1501, 1, UserIndex)) Then
                Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "No tienes Los objetos necesarios para forjar este objeto amigo" & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
             Else
                Call QuitarObjetos(1458, 1, UserIndex)
                Call QuitarObjetos(1501, 1, UserIndex)
                MiObj.Amount = 1
                MiObj.ObjIndex = 1504 'Báculo de Iluvatar
                If Not MeterItemEnInventario(UserIndex, MiObj) Then
                    Call TirarItemAlPiso(UserList(UserIndex).Pos, MiObj)
                End If
            End If
            
            ElseIf UCase$(Left$(rdata, 7)) = "PUÑO" Then
            
            If (Not TieneObjetos(623, 1, UserIndex)) Or (Not TieneObjetos(1508, 1, UserIndex)) Or (Not TieneObjetos(1512, 1, UserIndex)) Then
                Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "No tienes Los objetos necesarios para forjar este objeto amigo" & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
             Else
                Call QuitarObjetos(623, 1, UserIndex)
                Call QuitarObjetos(1508, 1, UserIndex)
                Call QuitarObjetos(1512, 1, UserIndex)
                MiObj.Amount = 1
                MiObj.ObjIndex = 1511 'Puño de Platino
                If Not MeterItemEnInventario(UserIndex, MiObj) Then
                    Call TirarItemAlPiso(UserList(UserIndex).Pos, MiObj)
                End If
            End If
            
                        ElseIf UCase$(Left$(rdata, 4)) = "GEMA" Then
            
            If (Not TieneObjetos(1507, 20, UserIndex)) Then
                Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "No tienes Los objetos necesarios para forjar este objeto amigo" & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
             Else
                Call QuitarObjetos(1507, 20, UserIndex)
                MiObj.Amount = 1
                MiObj.ObjIndex = 1513 'Gema de Valinor
                If Not MeterItemEnInventario(UserIndex, MiObj) Then
                    Call TirarItemAlPiso(UserList(UserIndex).Pos, MiObj)
                End If
            End If
            

            
        End If
    
End Sub

Public Sub Ciudades_Conquista(ByVal UserIndex As Integer)
Dim texto As String

    texto = "El estado actual de Arda es el siguiente: " & vbCrLf & vbCrLf

    Select Case C_Hobbiton
        Case 0
            'Call SendData(ToIndex, UserIndex, 0, "||Hobbiton es una región neutral." & FONTTYPE_INFO)
            texto = texto & "Hobbiton es una región neutral. " & vbCrLf
        Case 1
            'Call SendData(ToIndex, UserIndex, 0, "||Hobbiton es un estercolero de Sauron." & FONTTYPE_INFO)
            texto = texto & "Hobbiton es un estercolero de Sauron. " & vbCrLf
        Case 2
            'Call SendData(ToIndex, UserIndex, 0, "||Hobbiton está bajo custodia de los Rohirrim." & FONTTYPE_INFO)
            texto = texto & "Hobbiton está bajo custodia de los Rohirrim. " & vbCrLf
    End Select
    
    Select Case C_Bree
        Case 0
            'Call SendData(ToIndex, UserIndex, 0, "||Bree es una región neutral." & FONTTYPE_INFO)
            texto = texto & "Bree es una región neutral. " & vbCrLf
        Case 1
            'Call SendData(ToIndex, UserIndex, 0, "||Bree es un estercolero de Sauron." & FONTTYPE_INFO)
            texto = texto & "Bree es un estercolero de Sauron. " & vbCrLf
        Case 2
            'Call SendData(ToIndex, UserIndex, 0, "||Bree está bajo custodia de los Rohirrim." & FONTTYPE_INFO)
            texto = texto & "Bree está bajo custodia de los Rohirrim. " & vbCrLf
    End Select
    
    Select Case C_Rivendel
        Case 0
            'Call SendData(ToIndex, UserIndex, 0, "||Rivendel es una región neutral." & FONTTYPE_INFO)
            texto = texto & "Rivendel es una región neutral. " & vbCrLf
        Case 1
            'Call SendData(ToIndex, UserIndex, 0, "||Rivendel es un estercolero de Sauron." & FONTTYPE_INFO)
            texto = texto & "Rivendel es un estercolero de Sauron. " & vbCrLf
        Case 2
            'Call SendData(ToIndex, UserIndex, 0, "||Rivendel está bajo custodia de los Rohirrim." & FONTTYPE_INFO)
            texto = texto & "Rivendel está bajo custodia de los Rohirrim. " & vbCrLf
    End Select
    
    Select Case C_Mirkwood
        Case 0
            'Call SendData(ToIndex, UserIndex, 0, "||Mirkwood es una región neutral." & FONTTYPE_INFO)
            texto = texto & "Mirkwood es una región neutral. " & vbCrLf
        Case 1
            'Call SendData(ToIndex, UserIndex, 0, "||Mirkwood es un estercolero de Sauron." & FONTTYPE_INFO)
            texto = texto & "Mirkwood es un estercolero de Sauron. " & vbCrLf
        Case 2
            'Call SendData(ToIndex, UserIndex, 0, "||Mirkwood está bajo custodia de los Rohirrim." & FONTTYPE_INFO)
            texto = texto & "Mirkwood está bajo custodia de los Rohirrim. " & vbCrLf
    End Select
    
    Select Case C_Solitaria
        Case 0
            'Call SendData(ToIndex, UserIndex, 0, "||La Montaña Solitaria es una región neutral." & FONTTYPE_INFO)
            texto = texto & "La Montaña Solitaria es una región neutral. " & vbCrLf
        Case 1
            'Call SendData(ToIndex, UserIndex, 0, "||La Montaña Solitaria es un estercolero de Sauron." & FONTTYPE_INFO)
            texto = texto & "La Montaña Solitaria es un estercolero de Sauron. " & vbCrLf
        Case 2
            'Call SendData(ToIndex, UserIndex, 0, "||La Montaña Solitaria está bajo custodia de los Rohirrim." & FONTTYPE_INFO)
            texto = texto & "La Montaña Solitaria está bajo custodia de los Rohirrim. " & vbCrLf
    End Select
    
    Select Case C_Lago
        Case 0
            'Call SendData(ToIndex, UserIndex, 0, "||La Ciudad del Lago es una región neutral." & FONTTYPE_INFO)
            texto = texto & "La Ciudad del Lago es una región neutral. " & vbCrLf
        Case 1
            'Call SendData(ToIndex, UserIndex, 0, "||La Ciudad del Lago es un estercolero de Sauron." & FONTTYPE_INFO)
            texto = texto & "La Ciudad del Lago es un estercolero de Sauron. " & vbCrLf
        Case 2
            'Call SendData(ToIndex, UserIndex, 0, "||La Ciudad del Lago está bajo custodia de los Rohirrim." & FONTTYPE_INFO)
            texto = texto & "La Ciudad del Lago está bajo custodia de los Rohirrim. " & vbCrLf
    End Select
    
    Select Case C_Lorien
        Case 0
            'Call SendData(ToIndex, UserIndex, 0, "||Lorien es una región neutral." & FONTTYPE_INFO)
            texto = texto & "Lorien es una región neutral. " & vbCrLf
        Case 1
            'Call SendData(ToIndex, UserIndex, 0, "||Lorien es un estercolero de Sauron." & FONTTYPE_INFO)
            texto = texto & "Lorien es un estercolero de Sauron. " & vbCrLf
        Case 2
            'Call SendData(ToIndex, UserIndex, 0, "||Lorien está bajo custodia de los Rohirrim." & FONTTYPE_INFO)
            texto = texto & "Lorien está bajo custodia de los Rohirrim. " & vbCrLf
    End Select
    
    Select Case C_Sagrario
        Case 0
            'Call SendData(ToIndex, UserIndex, 0, "||El Sagrario es una región neutral." & FONTTYPE_INFO)
            texto = texto & "El Sagrario es una región neutral. " & vbCrLf
        Case 1
            'Call SendData(ToIndex, UserIndex, 0, "||El Sagrario es un estercolero de Sauron." & FONTTYPE_INFO)
            texto = texto & "El Sagrario es un estercolero de Sauron. " & vbCrLf
        Case 2
            'Call SendData(ToIndex, UserIndex, 0, "||El Sagrario está bajo custodia de los Rohirrim." & FONTTYPE_INFO)
            texto = texto & "El Sagrario está bajo custodia de los Rohirrim. " & vbCrLf
    End Select
    
    Select Case C_Helm
        Case 0
            'Call SendData(ToIndex, UserIndex, 0, "||El Abismo de Helm es una región neutral." & FONTTYPE_INFO)
            texto = texto & "El Abismo de Helm es una región neutral. " & vbCrLf
        Case 1
            'Call SendData(ToIndex, UserIndex, 0, "||El Abismo de Helm es un estercolero de Sauron." & FONTTYPE_INFO)
            texto = texto & "El Abismo de Helm es un estercolero de Sauron. " & vbCrLf
        Case 2
            'Call SendData(ToIndex, UserIndex, 0, "||El Abismo de Helm está bajo custodia de los Rohirrim." & FONTTYPE_INFO)
            texto = texto & "El Abismo de Helm está bajo custodia de los Rohirrim. " & vbCrLf
    End Select
    
    Select Case C_Edoras
        Case 0
            'Call SendData(ToIndex, UserIndex, 0, "||Édoras es una región neutral." & FONTTYPE_INFO)
            texto = texto & "Édoras es una región neutral. " & vbCrLf
        Case 1
            'Call SendData(ToIndex, UserIndex, 0, "||Édoras es un estercolero de Sauron." & FONTTYPE_INFO)
            texto = texto & "Édoras es un estercolero de Sauron. " & vbCrLf
        Case 2
            'Call SendData(ToIndex, UserIndex, 0, "||Édoras está bajo custodia de los Rohirrim." & FONTTYPE_INFO)
            texto = texto & "Édoras está bajo custodia de los Rohirrim. " & vbCrLf
    End Select
    
    Select Case C_Tirith
        Case 0
            'Call SendData(ToIndex, UserIndex, 0, "||Minas Tirith es una región neutral." & FONTTYPE_INFO)
            texto = texto & "Minas Tirith es una región neutral. " & vbCrLf
        Case 1
            'Call SendData(ToIndex, UserIndex, 0, "||Minas Tirith es un estercolero de Sauron." & FONTTYPE_INFO)
            texto = texto & "Minas Tirith es un estercolero de Sauron. " & vbCrLf
        Case 2
            'Call SendData(ToIndex, UserIndex, 0, "||Minas Tirith está bajo custodia de los Rohirrim." & FONTTYPE_INFO)
            texto = texto & "Minas Tirith está bajo custodia de los Rohirrim. " & vbCrLf
    End Select
    
    Select Case C_Osgiliath
        Case 0
            'Call SendData(ToIndex, UserIndex, 0, "||Osgiliath es una región neutral." & FONTTYPE_INFO)
            texto = texto & "Osgiliath es una región neutral. " & vbCrLf
        Case 1
            'Call SendData(ToIndex, UserIndex, 0, "||Osgiliath es un estercolero de Sauron." & FONTTYPE_INFO)
            texto = texto & "Osgiliath es un estercolero de Sauron. " & vbCrLf
        Case 2
            'Call SendData(ToIndex, UserIndex, 0, "||Osgiliath está bajo custodia de los Rohirrim." & FONTTYPE_INFO)
            texto = texto & "Osgiliath está bajo custodia de los Rohirrim. " & vbCrLf
    End Select
    
    Select Case C_Harad
        Case 0
            'Call SendData(ToIndex, UserIndex, 0, "||Harad y Umbar pertenecen a una región neutral." & FONTTYPE_INFO)
            texto = texto & "Harad y Umbar pertenecen a una región neutral. " & vbCrLf
        Case 1
            'Call SendData(ToIndex, UserIndex, 0, "||Harad y Umbar son un estercolero de Sauron." & FONTTYPE_INFO)
            texto = texto & "Harad y Umbar son un estercolero de Sauron. " & vbCrLf
        Case 2
            'Call SendData(ToIndex, UserIndex, 0, "||Harad y Umbar están bajo custodia de los Rohirrim." & FONTTYPE_INFO)
            texto = texto & "Harad y Umbar están bajo custodia de los Rohirrim. " & vbCrLf
    End Select
    
    Select Case C_Morgul
        Case 0
            'Call SendData(ToIndex, UserIndex, 0, "||Minas Morgul es una región neutral." & FONTTYPE_INFO)
            texto = texto & "Minas Morgul es una región neutral. " & vbCrLf
        Case 1
            'Call SendData(ToIndex, UserIndex, 0, "||Minas Morgul es un estercolero de Sauron." & FONTTYPE_INFO)
            texto = texto & "Minas Morgul es un estercolero de Sauron. " & vbCrLf
        Case 2
            'Call SendData(ToIndex, UserIndex, 0, "||Minas Morgul está bajo custodia de los Rohirrim." & FONTTYPE_INFO)
            texto = texto & "Minas Morgul está bajo custodia de los Rohirrim. " & vbCrLf
    End Select
    
    Select Case C_Morannon
        Case 0
            'Call SendData(ToIndex, UserIndex, 0, "||El Morannon es una región neutral." & FONTTYPE_INFO)
            texto = texto & "El Morannon es una región neutral. " & vbCrLf
        Case 1
            'Call SendData(ToIndex, UserIndex, 0, "||El Morannon es un estercolero de Sauron." & FONTTYPE_INFO)
            texto = texto & "El Morannon es un estercolero de Sauron. " & vbCrLf
        Case 2
            'Call SendData(ToIndex, UserIndex, 0, "||El Morannon está bajo custodia de los Rohirrim." & FONTTYPE_INFO)
            texto = texto & "El Morannon está bajo custodia de los Rohirrim. " & vbCrLf
    End Select
    
    Call SendData(ToIndex, UserIndex, 0, "INFOMSG1" & texto)

End Sub

Public Sub GirarRuleta(ByVal UserIndex As Integer, ByRef MiObj As Obj)
Dim AzSuerte As Integer

             AzSuerte = RandomNumber(1, 500)
            
            Select Case AzSuerte
            
                Case 1 To 10
                    MiObj.Amount = 1
                    MiObj.ObjIndex = 679
                Case 25 To 29
                    MiObj.Amount = 1
                    MiObj.ObjIndex = 668
                Case 40 To 45
                    MiObj.Amount = 1
                    MiObj.ObjIndex = 655
                Case 60 To 65
                    MiObj.Amount = 1
                    MiObj.ObjIndex = 629
                Case 88
                    MiObj.Amount = 1
                    MiObj.ObjIndex = 588
                Case 90 To 98
                    MiObj.Amount = 1
                    MiObj.ObjIndex = 659
                Case 100 To 115
                    MiObj.Amount = 20
                    MiObj.ObjIndex = 42
                Case 140 To 145
                    MiObj.Amount = 1
                    MiObj.ObjIndex = 205
                Case 180 To 183
                    MiObj.Amount = 1
                    MiObj.ObjIndex = 390
                Case 200 To 205
                    MiObj.Amount = 1
                    MiObj.ObjIndex = 130
                Case 206 To 210
                    MiObj.Amount = 1
                    MiObj.ObjIndex = 131
                Case 230 To 240
                    MiObj.Amount = 1
                    MiObj.ObjIndex = 870
                Case 250 To 285
                    MiObj.Amount = 1
                    MiObj.ObjIndex = 1
                Case 286 To 300
                    MiObj.Amount = 1
                    MiObj.ObjIndex = 15
                Case 305 To 315
                    MiObj.Amount = 1
                    MiObj.ObjIndex = 25
                Case 330 To 340
                    MiObj.Amount = 1
                    MiObj.ObjIndex = 36
                Case 406
                    MiObj.Amount = 1
                    MiObj.ObjIndex = AzSuerte
                Case 407
                    MiObj.Amount = 1
                    MiObj.ObjIndex = AzSuerte
                Case 411
                    MiObj.Amount = 1
                    MiObj.ObjIndex = AzSuerte
                Case 412
                    MiObj.Amount = 1
                    MiObj.ObjIndex = 360
                Case 444
                    MiObj.Amount = 100000
                    MiObj.ObjIndex = 12
                Case 466
                    MiObj.Amount = 50000
                    MiObj.ObjIndex = 12
                Case Else
                    MiObj.Amount = 0
                    MiObj.ObjIndex = 0
            End Select
            
            If MiObj.ObjIndex = 0 Then
                Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Lo siento, no has ganado nada" & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                UserList(UserIndex).Stats.GLD = UserList(UserIndex).Stats.GLD - 500
                Call SendUserStatsBox(val(UserIndex))
                Exit Sub
            Else
                Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Hoy estás de suerte. ¡¡Has conseguido un premio!!" & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                If Not MeterItemEnInventario(UserIndex, MiObj) Then
                    Call TirarItemAlPiso(UserList(UserIndex).Pos, MiObj)
                End If
                UserList(UserIndex).Stats.GLD = UserList(UserIndex).Stats.GLD - 500
                Call SendUserStatsBox(val(UserIndex))
                Call UpdateUserInv(True, UserIndex, 0)
            End If

End Sub

Public Sub ProbarSuerte(ByVal datos As String, ByVal Azar As Integer, ByVal UserIndex As Integer)
    
    Select Case UCase$(datos)
            Case "IZQUIERDA"
                If Azar = 1 Then
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "¡Si señor! Ahí estaba escondida la bolita, 100 monedas de oro para usted." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                    UserList(UserIndex).Stats.GLD = UserList(UserIndex).Stats.GLD + 100
                Else
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Lo siento, pero se ha equivocado de cubilete, vuelva a intentarlo si lo desea." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                    UserList(UserIndex).Stats.GLD = UserList(UserIndex).Stats.GLD - 50
                End If
                
            Case "CENTRO"
                If Azar = 2 Then
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "¡Si señor! Ahí estaba escondida la bolita, 100 monedas de oro para usted." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                    UserList(UserIndex).Stats.GLD = UserList(UserIndex).Stats.GLD + 100
                Else
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Lo siento, pero se ha equivocado de cubilete, vuelva a intentarlo si lo desea." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                    UserList(UserIndex).Stats.GLD = UserList(UserIndex).Stats.GLD - 50
                End If
                
            Case "DERECHA"
                If Azar = 3 Then
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "¡Si señor! Ahí estaba escondida la bolita, 100 monedas de oro para usted." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                    UserList(UserIndex).Stats.GLD = UserList(UserIndex).Stats.GLD + 100
                Else
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Lo siento, pero se ha equivocado de cubilete, vuelva a intentarlo si lo desea." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                    UserList(UserIndex).Stats.GLD = UserList(UserIndex).Stats.GLD - 50
                End If
                
            Case Else
                Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Debes indicar CENTRO, DERECHA o IZQUIERDA" & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                Exit Sub
         End Select
    
End Sub

Public Sub DarDonativo(ByVal tindex As Integer, ByVal cant As Double, ByVal UserIndex As Integer)
    
    'Para dar donativos de dinero a otro usuario ;)
    UserList(UserIndex).Stats.GLD = UserList(UserIndex).Stats.GLD - cant
    Call SendData(ToIndex, UserIndex, 0, "||¡¡Has donado " & cant & " monedas de oro a " & UserList(tindex).Name & "!!" & FONTTYPE_INFO)
    UserList(tindex).Stats.GLD = UserList(tindex).Stats.GLD + cant
    Call SendData(ToIndex, tindex, 0, "||¡¡" & UserList(UserIndex).Name & " te ha donado " & cant & " monedas de oro!!" & FONTTYPE_INFO)
    
End Sub

Public Sub CobrarOro(ByVal tindex As Integer, ByVal cant As Double, ByVal UserIndex As Integer)
    
    'Para cobrar a otro usuario ;)
    UserList(tindex).Stats.Banco = UserList(tindex).Stats.Banco - cant
    Call SendData(ToIndex, UserIndex, 0, "||¡¡Le has cobrado " & cant & " monedas de oro a " & UserList(tindex).Name & "!!" & FONTTYPE_INFO)
    UserList(UserIndex).Stats.GLD = UserList(UserIndex).Stats.GLD + cant
    Call SendData(ToIndex, tindex, 0, "||¡¡" & UserList(UserIndex).Name & " se ha cobrado de tu cuenta corriente " & cant & " monedas de oro!!" & FONTTYPE_INFO)
    
End Sub

Public Function CumpleRequisitos(ByVal indexS As Integer) As Boolean

    Select Case UCase$(UserList(indexS).Clase)
        
        Case "MAGO"
        
            Select Case UserList(indexS).flags.GradoSenda
                Case 0
                    'comprobamos el lvl 15
                    If UserList(indexS).Stats.ELV < 15 Then
                        Call SendData(ToIndex, indexS, 0, "||Necesitas ser nivel 15 para subir la senda." & FONTTYPE_INFO)
                        CumpleRequisitos = False
                        Exit Function
                    End If
                    
                    'comprobamos a que lado de la senda pertenece
                    If Criminal(indexS) Then
                        'hechizo de resucitar
                        If Not TieneHechizo(11, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes el hechizo de Resucitar." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'Vara de mago
                        If Not TieneObjetos(400, 1, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes una vara de mago en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        
                        'puntos de hazaña
                        If UserList(indexS).Stats.PuntosH < 50 Then
                            Call SendData(ToIndex, indexS, 0, "||Tienes menos de 50 puntos de hazaña." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'si ha pasado todo, entonces vale :)
                        Call QuitarObjetos(400, 1, indexS)
                        CumpleRequisitos = True
                        Exit Function
                    Else
                        'ciudadanos matados debe ser 0
                        If UserList(indexS).Faccion.CiudadanosMatados > 10 Then
                            Call SendData(ToIndex, indexS, 0, "||Has matado demasiados ciudadanos, no puedes subir la senda." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'hechizo invisibilidad
                        If Not TieneHechizo(14, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes el hechizo de Invisibilidad." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'Vara de mago
                        If Not TieneObjetos(400, 1, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes una vara de mago en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'puntos de hazaña
                        If UserList(indexS).Stats.PuntosH < 50 Then
                            Call SendData(ToIndex, indexS, 0, "||Tienes menos de 50 puntos de hazaña." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'Otro que pasó la prueba
                        Call QuitarObjetos(400, 1, indexS)
                        CumpleRequisitos = True
                        Exit Function
                    End If
                Case 1
                    'miramos el nivel 25
                    If UserList(indexS).Stats.ELV < 30 Then
                        CumpleRequisitos = False
                        Exit Function
                    End If
                    
                    'Es crimi o no
                    If Criminal(indexS) Then
                        'tiene palantir
                        If Not TieneObjetos(627, 5, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes 5 corazones de dragón rojo." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                    
                        'implorar ayuda
                        If Not TieneHechizo(29, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes el hechizo de Implorar Ayuda." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'Báculo de Saruman
                        If Not TieneObjetos(619, 1, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes un báculo de Saruman." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'puntos de hazaña
                        If UserList(indexS).Stats.PuntosH < 400 Then
                            Call SendData(ToIndex, indexS, 0, "||Tienes menos de 400 puntos de hazaña." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'Otro que pasó la prueba
                        Call QuitarObjetos(627, 5, indexS)
                        Call QuitarObjetos(619, 1, indexS)
                        CumpleRequisitos = True
                        Exit Function
                    Else
                        'los ciudas matados deben ser 0
                        If UserList(indexS).Faccion.CiudadanosMatados > 10 Then
                            Call SendData(ToIndex, indexS, 0, "||Has matado demasiados ciudadanos, no puedes subir la senda." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'Báculo de Saruman
                        If Not TieneObjetos(619, 1, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes un báculo de Saruman." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'Palantir
                        If Not TieneObjetos(600, 1, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes un palantir en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'puntos de hazaña
                        If UserList(indexS).Stats.PuntosH < 400 Then
                            Call SendData(ToIndex, indexS, 0, "||Tienes menos de 400 puntos de hazaña." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'Otro que pasó la prueba
                        Call QuitarObjetos(600, 1, indexS)
                        Call QuitarObjetos(619, 1, indexS)
                        CumpleRequisitos = True
                        Exit Function
                    End If
                Case 2
                    If UserList(indexS).Stats.ELV < 45 Then
                        CumpleRequisitos = False
                        Exit Function
                    End If
                    
                    If Criminal(indexS) Then
                        'Báculo de Saruman
                        If Not TieneObjetos(619, 1, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes un báculo de Saruman." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'Luz de earendil
                        If Not TieneObjetos(939, 1, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes una luz de Eärendil en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                    
                        'tiene túnica de rey brujo
                        If Not TieneObjetos(721, 1, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes una túnica del Rey Brujo en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'puntos de hazaña
                        If UserList(indexS).Stats.PuntosH < 1000 Then
                            Call SendData(ToIndex, indexS, 0, "||Tienes menos de 1000 puntos de hazaña." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'Otro que pasó la prueba
                        Call QuitarObjetos(619, 1, indexS)
                        Call QuitarObjetos(939, 1, indexS)
                        Call QuitarObjetos(721, 1, indexS)
                        CumpleRequisitos = True
                        Exit Function
                    Else
                        If UserList(indexS).Faccion.CiudadanosMatados > 10 Then
                            Call SendData(ToIndex, indexS, 0, "||Has matado demasiados ciudadanos, no puedes subir la senda." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'Luz de earendil
                        If Not TieneObjetos(939, 1, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes una luz de Eärendil en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                    
                        'tiene túnica de rey brujo
                        If Not TieneObjetos(721, 1, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes una túnica del Rey Brujo en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'puntos de hazaña
                        If UserList(indexS).Stats.PuntosH < 1000 Then
                            Call SendData(ToIndex, indexS, 0, "||Tienes menos de 1000 puntos de hazaña." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'Otro que pasó la prueba
                        Call QuitarObjetos(939, 1, indexS)
                        Call QuitarObjetos(721, 1, indexS)
                        CumpleRequisitos = True
                        Exit Function
                    End If
            End Select
            
        Case "CLÉRIGO"
        
            Select Case UserList(indexS).flags.GradoSenda
                Case 0
                    If UserList(indexS).Stats.ELV < 15 Then
                        CumpleRequisitos = False
                        Exit Function
                    End If
                    
                    If Criminal(indexS) Then
                    
                        'Túnica de monje
                        If Not TieneObjetos(381, 1, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes una túnica de monje en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        
                        'paralizar
                        If Not TieneHechizo(9, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes el hechizo de Paralizar." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'puntos de hazaña
                        If UserList(indexS).Stats.PuntosH < 50 Then
                            Call SendData(ToIndex, indexS, 0, "||Tienes menos de 50 puntos de hazaña." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'Otro que pasó la prueba
                        Call QuitarObjetos(381, 1, indexS)
                        CumpleRequisitos = True
                        Exit Function
                    Else
                        If UserList(indexS).Faccion.CiudadanosMatados > 10 Then
                            Call SendData(ToIndex, indexS, 0, "||Has matado demasiados ciudadanos, no puedes subir la senda." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'Túnica de monje
                        If Not TieneObjetos(381, 1, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes una túnica de monje en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'curar heridas graves
                        If Not TieneHechizo(5, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes el hechizo de Curar heridas graves." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'puntos de hazaña
                        If UserList(indexS).Stats.PuntosH < 50 Then
                            Call SendData(ToIndex, indexS, 0, "||Tienes menos de 50 puntos de hazaña." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'Otro que pasó la prueba
                        Call QuitarObjetos(381, 1, indexS)
                        CumpleRequisitos = True
                        Exit Function
                    End If
                Case 1
                    If UserList(indexS).Stats.ELV < 30 Then
                        CumpleRequisitos = False
                        Exit Function
                    End If
                    
                    If Criminal(indexS) Then
                    
                        '1 Manual de Supervivencia
                        If Not TieneObjetos(850, 1, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes un Manual de Supervivencia en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        '1 Palantir
                        If Not TieneObjetos(600, 1, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes un Palantir en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        '3 Anillos mágicos
                        If Not TieneObjetos(624, 3, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes tres Anillos Mágicos en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'puntos de hazaña
                        If UserList(indexS).Stats.PuntosH < 400 Then
                            Call SendData(ToIndex, indexS, 0, "||Tienes menos de 400 puntos de hazaña." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'Otro que pasó la prueba
                        Call QuitarObjetos(850, 1, indexS)
                        Call QuitarObjetos(600, 1, indexS)
                        Call QuitarObjetos(624, 3, indexS)
                        CumpleRequisitos = True
                        Exit Function
                    Else
                        If UserList(indexS).Faccion.CiudadanosMatados > 10 Then
                            Call SendData(ToIndex, indexS, 0, "||Has matado demasiados ciudadanos, no puedes subir la senda." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'tiene corazones de draco gris?
                        If Not TieneObjetos(626, 2, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes 2 corazones de dragón gris en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        '5 Anillo mágico
                        If Not TieneObjetos(624, 5, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes 5 Anillos Mágicos en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'puntos de hazaña
                        If UserList(indexS).Stats.PuntosH < 400 Then
                            Call SendData(ToIndex, indexS, 0, "||Tienes menos de 400 puntos de hazaña." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'Otro que pasó la prueba
                        Call QuitarObjetos(624, 5, indexS)
                        Call QuitarObjetos(626, 2, indexS)
                        CumpleRequisitos = True
                        Exit Function
                    End If
                Case 2
                    If UserList(indexS).Stats.ELV < 45 Then
                        CumpleRequisitos = False
                        Exit Function
                    End If
                    
                    If Criminal(indexS) Then
                        '5 gemas de mithril
                        If Not TieneObjetos(406, 5, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes 5 gemas de Mithril en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'tiene báculo de saruman
                        If Not TieneObjetos(619, 1, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes un Báculo de Saruman en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                    
                        'tiene tunica de rey brujo
                        If Not TieneObjetos(721, 1, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes una túnica de Rey Brujo en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                    
                        'puntos de hazaña
                        If UserList(indexS).Stats.PuntosH < 1000 Then
                            Call SendData(ToIndex, indexS, 0, "||Tienes menos de 1000 puntos de hazaña." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'Otro que pasó la prueba
                        Call QuitarObjetos(721, 1, indexS)
                        Call QuitarObjetos(619, 1, indexS)
                        Call QuitarObjetos(406, 5, indexS)
                        CumpleRequisitos = True
                        Exit Function
                    Else
                        If UserList(indexS).Faccion.CiudadanosMatados > 10 Then
                            Call SendData(ToIndex, indexS, 0, "||Has matado demasiados ciudadanos, no puedes subir la senda." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        '5 puños de nazgul
                        If Not TieneObjetos(623, 5, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes 5 Puños de Nâzgul en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'tiene báculo de saruman
                        If Not TieneObjetos(619, 1, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes un Báculo de Saruman en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'puntos de hazaña
                        If UserList(indexS).Stats.PuntosH < 1000 Then
                            Call SendData(ToIndex, indexS, 0, "||Tienes menos de 1000 puntos de hazaña." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'Otro que pasó la prueba
                        Call QuitarObjetos(623, 5, indexS)
                        Call QuitarObjetos(619, 1, indexS)
                        CumpleRequisitos = True
                        Exit Function
                    End If
            End Select
            
        Case "PALADÍN"
        
            Select Case UserList(indexS).flags.GradoSenda
                Case 0
                    If UserList(indexS).Stats.ELV < 15 Then
                        CumpleRequisitos = False
                        Exit Function
                    End If
                    
                    If Criminal(indexS) Then
                        'hechizo Furia de Khrom
                        If Not TieneHechizo(23, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes el hechizo de Furia de Khrom." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'Hechizo Fuerza
                        If Not TieneHechizo(20, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes el hechizo fuerza suprema." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                    
                        'puntos de hazaña
                        If UserList(indexS).Stats.PuntosH < 50 Then
                            Call SendData(ToIndex, indexS, 0, "||Tienes menos de 50 puntos de hazaña." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'Otro que pasó la prueba
                        CumpleRequisitos = True
                        Exit Function
                    Else
                        If UserList(indexS).Faccion.CiudadanosMatados > 10 Then
                            Call SendData(ToIndex, indexS, 0, "||Has matado demasiados ciudadanos, no puedes subir la senda." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'hechizo paralizar
                        If Not TieneHechizo(9, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes el hechizo de Paralizar." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If

                        'hechizo celeridad
                        If Not TieneHechizo(18, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes el hechizo de Celeridad." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If

                        'puntos de hazaña
                        If UserList(indexS).Stats.PuntosH < 50 Then
                            Call SendData(ToIndex, indexS, 0, "||Tienes menos de 50 puntos de hazaña." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'Otro que pasó la prueba
                        CumpleRequisitos = True
                        Exit Function
                    End If
                Case 1
                    If UserList(indexS).Stats.ELV < 30 Then
                        CumpleRequisitos = False
                        Exit Function
                    End If
                    
                    If Criminal(indexS) Then
                    
                        'Manual de defensa
                        If Not TieneObjetos(851, 1, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes un Manual de Defensa en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'Puño de Nazgul
                        If Not TieneObjetos(623, 1, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes un Puño de Nazgûl en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If

                        'tiene palantir
                        If Not TieneObjetos(600, 1, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes un palantir en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If

                        'puntos de hazaña
                        If UserList(indexS).Stats.PuntosH < 400 Then
                            Call SendData(ToIndex, indexS, 0, "||Tienes menos de 400 puntos de hazaña." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'Otro que pasó la prueba
                        Call QuitarObjetos(600, 1, indexS)
                        Call QuitarObjetos(623, 1, indexS)
                        Call QuitarObjetos(851, 1, indexS)
                        CumpleRequisitos = True
                        Exit Function
                    Else
                        If UserList(indexS).Faccion.CiudadanosMatados > 10 Then
                            Call SendData(ToIndex, indexS, 0, "||Has matado demasiados ciudadanos, no puedes subir la senda." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        '5 Anillos mágico
                        If Not TieneObjetos(624, 5, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes cinco Anillos Mágicos en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If

                        '1 Espada de Nazgul
                        If Not TieneObjetos(587, 1, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes una espada de Nazgûl en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If

                        'puntos de hazaña
                        If UserList(indexS).Stats.PuntosH < 400 Then
                            Call SendData(ToIndex, indexS, 0, "||Tienes menos de 400 puntos de hazaña." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'Otro que pasó la prueba
                        Call QuitarObjetos(587, 1, indexS)
                        Call QuitarObjetos(624, 5, indexS)
                        CumpleRequisitos = True
                        Exit Function
                    End If
                Case 2
                    If UserList(indexS).Stats.ELV < 45 Then
                        CumpleRequisitos = False
                        Exit Function
                    End If
                    
                    If Criminal(indexS) Then
                    
                        'tiene báculo de saruman
                        If Not TieneObjetos(619, 1, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes un Báculo de Saruman en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If

                        '1 Espada de Nazgul
                        If Not TieneObjetos(587, 1, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes una espada de Nazgûl en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If

                        'tiene Espada de Balrog
                        If Not TieneObjetos(848, 1, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes una espada de Balrog en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If

                        'puntos de hazaña
                        If UserList(indexS).Stats.PuntosH < 1000 Then
                            Call SendData(ToIndex, indexS, 0, "||Tienes menos de 1000 puntos de hazaña." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'Otro que pasó la prueba
                        Call QuitarObjetos(848, 1, indexS)
                        Call QuitarObjetos(587, 1, indexS)
                        Call QuitarObjetos(619, 1, indexS)
                        CumpleRequisitos = True
                        Exit Function
                    Else
                        If UserList(indexS).Faccion.CiudadanosMatados > 10 Then
                            Call SendData(ToIndex, indexS, 0, "||Has matado demasiados ciudadanos, no puedes subir la senda." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'tiene tunica de rey brujo
                        If Not TieneObjetos(721, 1, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes una túnica de Rey Brujo en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If

                        'tiene Espada de Balrog
                        If Not TieneObjetos(848, 1, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes una espada de Balrog en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If

                        'puntos de hazaña
                        If UserList(indexS).Stats.PuntosH < 1000 Then
                            Call SendData(ToIndex, indexS, 0, "||Tienes menos de 1000 puntos de hazaña." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'Otro que pasó la prueba
                        Call QuitarObjetos(848, 1, indexS)
                        Call QuitarObjetos(721, 1, indexS)
                        CumpleRequisitos = True
                        Exit Function
                    End If
            End Select
                    
        Case "LADRÓN"
        
            Select Case UserList(indexS).flags.GradoSenda
                Case 0
                    If UserList(indexS).Stats.ELV < 15 Then
                        CumpleRequisitos = False
                        Exit Function
                    End If
                    
                    If Criminal(indexS) Then
                        'Guantes de ladrón
                        If Not TieneObjetos(1328, 1, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes guantes de ladrón en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        
                        'Túnica roja
                        If Not TieneObjetos(135, 1, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes una túnica roja en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                    
                        'puntos de hazaña
                        If UserList(indexS).Stats.PuntosH < 50 Then
                            Call SendData(ToIndex, indexS, 0, "||Tienes menos de 50 puntos de hazaña." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'Otro que pasó la prueba
                        Call QuitarObjetos(1328, 1, indexS)
                        Call QuitarObjetos(135, 1, indexS)
                        CumpleRequisitos = True
                        Exit Function
                    Else
                        CumpleRequisitos = False
                        Exit Function
                    End If
                Case 1
                    If UserList(indexS).Stats.ELV < 30 Then
                        CumpleRequisitos = False
                        Exit Function
                    End If
                    
                    If Criminal(indexS) Then
                        '3 gemas de mithril
                        If Not TieneObjetos(406, 3, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes 3 gemas de Mithril en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        '3 Manual de robar
                        If Not TieneObjetos(852, 3, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes 3 Manuales del Arte de Robar en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        '1 Espada de Nazgul
                        If Not TieneObjetos(587, 1, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes una espada de Nazgûl en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                    
                        'puntos de hazaña
                        If UserList(indexS).Stats.PuntosH < 400 Then
                            Call SendData(ToIndex, indexS, 0, "||Tienes menos de 400 puntos de hazaña." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'Otro que pasó la prueba
                        Call QuitarObjetos(587, 1, indexS)
                        Call QuitarObjetos(852, 3, indexS)
                        Call QuitarObjetos(406, 3, indexS)
                        CumpleRequisitos = True
                        Exit Function
                    Else
                        CumpleRequisitos = False
                        Exit Function
                    End If
                Case 2
                    If UserList(indexS).Stats.ELV < 45 Then
                        CumpleRequisitos = False
                        Exit Function
                    End If
                    
                    If Criminal(indexS) Then
                    
                        '2 gema de mithril
                        If Not TieneObjetos(406, 2, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes dos gemas de Mithril en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        '2 rubí
                        If Not TieneObjetos(411, 2, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes dos rubíes en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        '2 zafiro
                        If Not TieneObjetos(407, 2, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes dos zafiros en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'tiene 5 corazones de draco rojo?
                        If Not TieneObjetos(627, 5, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes 5 corazones de dragón rojo en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                    
                        '5 Manual de robar
                        If Not TieneObjetos(852, 5, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes 5 Manuales del Arte de Robar en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                    
                        'puntos de hazaña
                        If UserList(indexS).Stats.PuntosH < 1000 Then
                            Call SendData(ToIndex, indexS, 0, "||Tienes menos de 1000 puntos de hazaña." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'Otro que pasó la prueba
                        Call QuitarObjetos(852, 5, indexS)
                        Call QuitarObjetos(627, 5, indexS)
                        Call QuitarObjetos(407, 2, indexS)
                        Call QuitarObjetos(411, 2, indexS)
                        Call QuitarObjetos(406, 2, indexS)
                        CumpleRequisitos = True
                        Exit Function
                    Else
                        CumpleRequisitos = False
                        Exit Function
                    End If
            End Select
                    
        Case "GUERRERO"
        
            Select Case UserList(indexS).flags.GradoSenda
                Case 0
                    If UserList(indexS).Stats.ELV < 15 Then
                        CumpleRequisitos = False
                        Exit Function
                    End If
                    
                    If Criminal(indexS) Then
                    
                        'espada de plata
                        If Not TieneObjetos(403, 1, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes una espada de plata en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'escudo de tortuga
                        If Not TieneObjetos(404, 1, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes un escudo de tortuga en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If


                        'puntos de hazaña
                        If UserList(indexS).Stats.PuntosH < 50 Then
                            Call SendData(ToIndex, indexS, 0, "||Tienes menos de 50 puntos de hazaña." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'Otro que pasó la prueba
                        Call QuitarObjetos(404, 1, indexS)
                        Call QuitarObjetos(403, 1, indexS)
                        CumpleRequisitos = True
                        Exit Function
                    Else
                        If UserList(indexS).Faccion.CiudadanosMatados > 10 Then
                            Call SendData(ToIndex, indexS, 0, "||Has matado demasiados ciudadanos, no puedes subir la senda." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'espada de plata
                        If Not TieneObjetos(403, 1, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes una espada de plata en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If

                        'escudo de tortuga
                        If Not TieneObjetos(404, 1, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes un escudo de tortuga en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If

                        'puntos de hazaña
                        If UserList(indexS).Stats.PuntosH < 50 Then
                            Call SendData(ToIndex, indexS, 0, "||Tienes menos de 50 puntos de hazaña." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'Otro que pasó la prueba
                        Call QuitarObjetos(404, 1, indexS)
                        Call QuitarObjetos(403, 1, indexS)
                        CumpleRequisitos = True
                        Exit Function
                    End If
                Case 1
                    If UserList(indexS).Stats.ELV < 30 Then
                        CumpleRequisitos = False
                        Exit Function
                    End If
                    
                    If Criminal(indexS) Then
                    
                        'tiene corazones de draco azul?
                        If Not TieneObjetos(625, 5, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes 5 corazones de dragón azul en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If

                        'Puño de Nazgul
                        If Not TieneObjetos(623, 1, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes un Puño de Nazgûl en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        '3 Anillo mágico
                        If Not TieneObjetos(624, 3, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes 3 Anillos Mágicos en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If

                        'puntos de hazaña
                        If UserList(indexS).Stats.PuntosH < 400 Then
                            Call SendData(ToIndex, indexS, 0, "||Tienes menos de 400 puntos de hazaña." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'Otro que pasó la prueba
                        Call QuitarObjetos(624, 3, indexS)
                        Call QuitarObjetos(623, 1, indexS)
                        Call QuitarObjetos(625, 5, indexS)
                        CumpleRequisitos = True
                        Exit Function
                    Else
                        If UserList(indexS).Faccion.CiudadanosMatados > 10 Then
                            Call SendData(ToIndex, indexS, 0, "||Has matado demasiados ciudadanos, no puedes subir la senda." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'Puño de Nazgul
                        If Not TieneObjetos(623, 1, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes un Puño de Nazgûl en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If

                        '1 Espada de Nazgul
                        If Not TieneObjetos(587, 1, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes una espada de Nazgûl en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If

                        'puntos de hazaña
                        If UserList(indexS).Stats.PuntosH < 400 Then
                            Call SendData(ToIndex, indexS, 0, "||Tienes menos de 400 puntos de hazaña." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'Otro que pasó la prueba
                        Call QuitarObjetos(587, 1, indexS)
                        Call QuitarObjetos(623, 1, indexS)
                        CumpleRequisitos = True
                        Exit Function
                    End If
                Case 2
                    If UserList(indexS).Stats.ELV < 45 Then
                        CumpleRequisitos = False
                        Exit Function
                    End If
                    
                    If Criminal(indexS) Then
                    
                        'Ha matado 50 personas?
                        If UserList(indexS).Stats.UsuariosMatados < 50 Then
                            Call SendData(ToIndex, indexS, 0, "||No has matado a 50 personas." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'tiene tunica de rey brujo
                        If Not TieneObjetos(721, 1, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes una túnica de Rey Brujo en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If

                        'tiene Espada de Balrog
                        If Not TieneObjetos(848, 1, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes una espada de Balrog en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If

                        'puntos de hazaña
                        If UserList(indexS).Stats.PuntosH < 1000 Then
                            Call SendData(ToIndex, indexS, 0, "||Tienes menos de 1000 puntos de hazaña." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'Otro que pasó la prueba
                        Call QuitarObjetos(848, 1, indexS)
                        Call QuitarObjetos(721, 1, indexS)
                        CumpleRequisitos = True
                        Exit Function
                    Else
                        If UserList(indexS).Faccion.CiudadanosMatados > 10 Then
                            Call SendData(ToIndex, indexS, 0, "||Has matado demasiados ciudadanos, no puedes subir la senda." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'tiene tunica de rey brujo
                        If Not TieneObjetos(721, 1, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes una túnica de Rey Brujo en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If

                        'tiene Espada de Balrog
                        If Not TieneObjetos(848, 1, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes una espada de Balrog en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'puntos de hazaña
                        If UserList(indexS).Stats.PuntosH < 1000 Then
                            Call SendData(ToIndex, indexS, 0, "||Tienes menos de 1000 puntos de hazaña." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'Otro que pasó la prueba
                        Call QuitarObjetos(848, 1, indexS)
                        Call QuitarObjetos(721, 1, indexS)
                        CumpleRequisitos = True
                        Exit Function
                    End If
            End Select
                    
        Case "ASESINO"
        
            Select Case UserList(indexS).flags.GradoSenda
                Case 0
                    If UserList(indexS).Stats.ELV < 15 Then
                        CumpleRequisitos = False
                        Exit Function
                    End If
                    
                    If Criminal(indexS) Then
                        'armadura klox
                        If Not TieneObjetos(849, 1, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes una armadura klox en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'daga de bandido
                        If Not TieneObjetos(654, 1, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes una daga de bandido en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                    
                        'puntos de hazaña
                        If UserList(indexS).Stats.PuntosH < 50 Then
                            Call SendData(ToIndex, indexS, 0, "||Tienes menos de 50 puntos de hazaña." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'Otro que pasó la prueba
                        Call QuitarObjetos(654, 1, indexS)
                        Call QuitarObjetos(849, 1, indexS)
                        CumpleRequisitos = True
                        Exit Function
                    Else
                        If UserList(indexS).Faccion.CiudadanosMatados > 10 Then
                            Call SendData(ToIndex, indexS, 0, "||Has matado demasiados ciudadanos, no puedes subir la senda." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'daga de bandido
                        If Not TieneObjetos(654, 1, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes una daga de bandido en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If

                        'armadura klox
                        If Not TieneObjetos(849, 1, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes una armadura klox en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'puntos de hazaña
                        If UserList(indexS).Stats.PuntosH < 50 Then
                            Call SendData(ToIndex, indexS, 0, "||Tienes menos de 50 puntos de hazaña." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'Otro que pasó la prueba
                        Call QuitarObjetos(654, 1, indexS)
                        Call QuitarObjetos(849, 1, indexS)
                        CumpleRequisitos = True
                        Exit Function
                    End If
                Case 1
                    If UserList(indexS).Stats.ELV < 30 Then
                        CumpleRequisitos = False
                        Exit Function
                    End If
                    
                    If Criminal(indexS) Then
                        '1 espada de nazgul
                        If Not TieneObjetos(587, 1, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes una espada de Nazgûl en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        '3 manuales de apuñalar
                        If Not TieneObjetos(854, 3, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes 3 Manuales de Apuñalar en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        '3 cabezas de golem
                        If Not TieneObjetos(620, 3, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes 3 cabezas de Golem en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'puntos de hazaña
                        If UserList(indexS).Stats.PuntosH < 400 Then
                            Call SendData(ToIndex, indexS, 0, "||Tienes menos de 400 puntos de hazaña." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'Otro que pasó la prueba
                        Call QuitarObjetos(620, 3, indexS)
                        Call QuitarObjetos(854, 3, indexS)
                        Call QuitarObjetos(587, 1, indexS)
                        CumpleRequisitos = True
                        Exit Function
                    Else
                        If UserList(indexS).Faccion.CiudadanosMatados > 10 Then
                            Call SendData(ToIndex, indexS, 0, "||Has matado demasiados ciudadanos, no puedes subir la senda." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        '1 espada de nazgul
                        If Not TieneObjetos(587, 1, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes una espada de Nazgûl en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        '3 manuales de apuñalar
                        If Not TieneObjetos(854, 3, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes 3 Manuales de Apuñalar en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'puntos de hazaña
                        If UserList(indexS).Stats.PuntosH < 400 Then
                            Call SendData(ToIndex, indexS, 0, "||Tienes menos de 400 puntos de hazaña." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'Otro que pasó la prueba
                        Call QuitarObjetos(587, 1, indexS)
                        Call QuitarObjetos(854, 3, indexS)
                        CumpleRequisitos = True
                        Exit Function
                    End If
                Case 2
                    If UserList(indexS).Stats.ELV < 45 Then
                        CumpleRequisitos = False
                        Exit Function
                    End If
                    
                    If Criminal(indexS) Then
                        'tiene 5 corazones de draco rojo?
                        If Not TieneObjetos(627, 5, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes 5 corazones de dragón rojo en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'tiene 2 báculos de saruman
                        If Not TieneObjetos(619, 2, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes dos Báculos de Saruman en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'tiene Espada de Balrog
                        If Not TieneObjetos(848, 1, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes una espada de Balrog en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'puntos de hazaña
                        If UserList(indexS).Stats.PuntosH < 1000 Then
                            Call SendData(ToIndex, indexS, 0, "||Tienes menos de 1000 puntos de hazaña." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'Otro que pasó la prueba
                        Call QuitarObjetos(848, 1, indexS)
                        Call QuitarObjetos(619, 2, indexS)
                        Call QuitarObjetos(627, 5, indexS)
                        CumpleRequisitos = True
                        Exit Function
                    Else
                        
                        If UserList(indexS).Faccion.CiudadanosMatados > 10 Then
                            Call SendData(ToIndex, indexS, 0, "||Has matado demasiados ciudadanos, no puedes subir la senda." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'tiene 2 tunicas de rey brujo
                        If Not TieneObjetos(721, 2, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes dos túnicas de Rey Brujo en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'tiene 2 báculos de saruman
                        If Not TieneObjetos(619, 2, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes dos Báculos de Saruman en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                    
                        'puntos de hazaña
                        If UserList(indexS).Stats.PuntosH < 1000 Then
                            Call SendData(ToIndex, indexS, 0, "||Tienes menos de 1000 puntos de hazaña." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'Otro que pasó la prueba
                        Call QuitarObjetos(619, 2, indexS)
                        Call QuitarObjetos(721, 2, indexS)
                        CumpleRequisitos = True
                        Exit Function
                    End If
            End Select
            
    Case "MONTARAZ"
        
            Select Case UserList(indexS).flags.GradoSenda
                Case 0
                    If UserList(indexS).Stats.ELV < 15 Then
                        CumpleRequisitos = False
                        Exit Function
                    End If
                    
                    If Criminal(indexS) Then
                        If Not TieneHechizo(15, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes el hechizo de Tormenta de Fuego." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'Garrote
                        If Not TieneObjetos(398, 1, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes un garrote en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                    
                        'puntos de hazaña
                        If UserList(indexS).Stats.PuntosH < 50 Then
                            Call SendData(ToIndex, indexS, 0, "||Tienes menos de 50 puntos de hazaña." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'Otro que pasó la prueba
                        Call QuitarObjetos(398, 2, indexS)
                        CumpleRequisitos = True
                        Exit Function
                    Else
                        If UserList(indexS).Faccion.CiudadanosMatados > 10 Then
                            Call SendData(ToIndex, indexS, 0, "||Has matado demasiados ciudadanos, no puedes subir la senda." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        
                        If Not TieneHechizo(14, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes el hechizo de Invisibilidad." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'Garrote
                        If Not TieneObjetos(398, 1, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes un garrote en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'puntos de hazaña
                        If UserList(indexS).Stats.PuntosH < 50 Then
                            Call SendData(ToIndex, indexS, 0, "||Tienes menos de 50 puntos de hazaña." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'Otro que pasó la prueba
                        Call QuitarObjetos(398, 1, indexS)
                        CumpleRequisitos = True
                        Exit Function
                    End If
                Case 1
                    If UserList(indexS).Stats.ELV < 30 Then
                        CumpleRequisitos = False
                        Exit Function
                    End If
                    
                    If Criminal(indexS) Then
                    
                        'puño de nazgul
                        If Not TieneObjetos(623, 1, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes un puño de Nâzgul en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'dragon rojo
                        If Not TieneObjetos(627, 3, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes 3 corazones de dragón rojo en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'manual supervivencia
                        If Not TieneObjetos(850, 1, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes un manual de supervivencia en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'puntos de hazaña
                        If UserList(indexS).Stats.PuntosH < 400 Then
                            Call SendData(ToIndex, indexS, 0, "||Tienes menos de 400 puntos de hazaña." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'Otro que pasó la prueba
                        Call QuitarObjetos(623, 1, indexS)
                        Call QuitarObjetos(850, 1, indexS)
                        Call QuitarObjetos(627, 3, indexS)
                        CumpleRequisitos = True
                        Exit Function
                    Else
                        If UserList(indexS).Faccion.CiudadanosMatados > 10 Then
                            Call SendData(ToIndex, indexS, 0, "||Has matado demasiados ciudadanos, no puedes subir la senda." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'manual supervivencia
                        If Not TieneObjetos(850, 1, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes un manual de supervivencia en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        '5 dragon verde
                        If Not TieneObjetos(628, 5, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes 5 corazones de dragón verde en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'puntos de hazaña
                        If UserList(indexS).Stats.PuntosH < 400 Then
                            Call SendData(ToIndex, indexS, 0, "||Tienes menos de 400 puntos de hazaña." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'Otro que pasó la prueba
                        Call QuitarObjetos(628, 5, indexS)
                        Call QuitarObjetos(850, 1, indexS)
                        CumpleRequisitos = True
                        Exit Function
                    End If
                Case 2
                    If UserList(indexS).Stats.ELV < 45 Then
                        CumpleRequisitos = False
                        Exit Function
                    End If
                    
                    If Criminal(indexS) Then
                        
                        'luz earendil
                        If Not TieneObjetos(939, 1, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes una luz de Eärendil en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'puño de nazgul
                        If Not TieneObjetos(623, 1, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes un puño de Nazgûl en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'palantir
                        If Not TieneObjetos(600, 2, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes dos palantir en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'puntos de hazaña
                        If UserList(indexS).Stats.PuntosH < 1000 Then
                            Call SendData(ToIndex, indexS, 0, "||Tienes menos de 1000 puntos de hazaña." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'Otro que pasó la prueba
                        Call QuitarObjetos(939, 1, indexS)
                        Call QuitarObjetos(623, 1, indexS)
                        Call QuitarObjetos(600, 2, indexS)
                        CumpleRequisitos = True
                        Exit Function
                    Else
                        
                        If UserList(indexS).Faccion.CiudadanosMatados > 10 Then
                            Call SendData(ToIndex, indexS, 0, "||Has matado demasiados ciudadanos, no puedes subir la senda." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'Espada de balrog
                        If Not TieneObjetos(848, 1, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes una espada de Fuego en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'Baculo de saruman
                        If Not TieneObjetos(619, 1, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes un báculo de Saruman en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                    
                        'puntos de hazaña
                        If UserList(indexS).Stats.PuntosH < 1000 Then
                            Call SendData(ToIndex, indexS, 0, "||Tienes menos de 1000 puntos de hazaña." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'Otro que pasó la prueba
                        Call QuitarObjetos(848, 1, indexS)
                        Call QuitarObjetos(619, 1, indexS)
                        CumpleRequisitos = True
                        Exit Function
                    End If
            End Select
            
    Case "MARINERO"
        
            Select Case UserList(indexS).flags.GradoSenda
                Case 0
                    If UserList(indexS).Stats.ELV < 15 Then
                        CumpleRequisitos = False
                        Exit Function
                    End If
                    
                    If Criminal(indexS) Then
                        
                        'Hacha larga de guerra
                        If Not TieneObjetos(126, 1, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes un hacha larga de guerra en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        '20 de leña
                        If Not TieneObjetos(58, 20, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes 20 de leña en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                    
                        'puntos de hazaña
                        If UserList(indexS).Stats.PuntosH < 50 Then
                            Call SendData(ToIndex, indexS, 0, "||Tienes menos de 50 puntos de hazaña." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'Otro que pasó la prueba
                        Call QuitarObjetos(126, 1, indexS)
                        Call QuitarObjetos(58, 20, indexS)
                        CumpleRequisitos = True
                        Exit Function
                    Else
                        If UserList(indexS).Faccion.CiudadanosMatados > 10 Then
                            Call SendData(ToIndex, indexS, 0, "||Has matado demasiados ciudadanos, no puedes subir la senda." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'Hacha larga de guerra
                        If Not TieneObjetos(126, 1, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes un hacha larga de guerra en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        '20 de leña
                        If Not TieneObjetos(58, 20, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes 20 de leña en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'puntos de hazaña
                        If UserList(indexS).Stats.PuntosH < 50 Then
                            Call SendData(ToIndex, indexS, 0, "||Tienes menos de 50 puntos de hazaña." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'Otro que pasó la prueba
                        Call QuitarObjetos(126, 1, indexS)
                        Call QuitarObjetos(58, 20, indexS)
                        CumpleRequisitos = True
                        Exit Function
                    End If
                Case 1
                    If UserList(indexS).Stats.ELV < 30 Then
                        CumpleRequisitos = False
                        Exit Function
                    End If
                    
                    If Criminal(indexS) Then
                       
                        'galeon
                        If Not TieneObjetos(476, 1, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes un Galeón en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'draco gris
                        If Not TieneObjetos(626, 3, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes tres corazones plateados en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'espada de nazgul
                        If Not TieneObjetos(587, 1, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes una espada de Nazgûl en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                       
                        'puntos de hazaña
                        If UserList(indexS).Stats.PuntosH < 400 Then
                            Call SendData(ToIndex, indexS, 0, "||Tienes menos de 400 puntos de hazaña." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'Otro que pasó la prueba
                        Call QuitarObjetos(476, 1, indexS)
                        Call QuitarObjetos(626, 3, indexS)
                        Call QuitarObjetos(587, 1, indexS)
                        CumpleRequisitos = True
                        Exit Function
                    Else
                        If UserList(indexS).Faccion.CiudadanosMatados > 10 Then
                            Call SendData(ToIndex, indexS, 0, "||Has matado demasiados ciudadanos, no puedes subir la senda." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'galeon
                        If Not TieneObjetos(476, 1, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes un Galeón en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'corazón de dragón rojo
                        If Not TieneObjetos(627, 3, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes tres corazones rojos en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'puntos de hazaña
                        If UserList(indexS).Stats.PuntosH < 400 Then
                            Call SendData(ToIndex, indexS, 0, "||Tienes menos de 400 puntos de hazaña." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'Otro que pasó la prueba
                        Call QuitarObjetos(476, 1, indexS)
                        Call QuitarObjetos(627, 3, indexS)
                        CumpleRequisitos = True
                        Exit Function
                    End If
                Case 2
                    If UserList(indexS).Stats.ELV < 45 Then
                        CumpleRequisitos = False
                        Exit Function
                    End If
                    
                    If Criminal(indexS) Then
                        
                        'baculo saruman
                        If Not TieneObjetos(619, 2, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes dos báculos de Saruman en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'Puño de Nazgûl
                        If Not TieneObjetos(623, 1, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes un puño de Nazgûl en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        '100 en navegar
                        If UserList(indexS).Stats.UserSkills(Navegacion) < 100 Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes 100 skills en navegar." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'puntos de hazaña
                        If UserList(indexS).Stats.PuntosH < 1000 Then
                            Call SendData(ToIndex, indexS, 0, "||Tienes menos de 1000 puntos de hazaña." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'Otro que pasó la prueba
                        Call QuitarObjetos(619, 2, indexS)
                        Call QuitarObjetos(623, 1, indexS)
                        CumpleRequisitos = True
                        Exit Function
                    Else
                        
                        If UserList(indexS).Faccion.CiudadanosMatados > 10 Then
                            Call SendData(ToIndex, indexS, 0, "||Has matado demasiados ciudadanos, no puedes subir la senda." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        '100 en navegar
                        If UserList(indexS).Stats.UserSkills(Navegacion) < 100 Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes 100 skills en navegar." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'Luz de earendil
                        If Not TieneObjetos(939, 1, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes una luz de Eärendil en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                    
                        'puntos de hazaña
                        If UserList(indexS).Stats.PuntosH < 1000 Then
                            Call SendData(ToIndex, indexS, 0, "||Tienes menos de 1000 puntos de hazaña." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'Otro que pasó la prueba
                        Call QuitarObjetos(939, 1, indexS)
                        CumpleRequisitos = True
                        Exit Function
                    End If
            End Select
            
    Case "BARDO"
        
            Select Case UserList(indexS).flags.GradoSenda
                Case 0
                    If UserList(indexS).Stats.ELV < 15 Then
                        CumpleRequisitos = False
                        Exit Function
                    End If
                    
                    If Criminal(indexS) Then
                    
                        'Debilidad
                        If Not TieneHechizo(21, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes el hechizo de Debilidad." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'Torpeza
                        If Not TieneHechizo(19, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes el hechizo de Torpeza." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                    
                        'puntos de hazaña
                        If UserList(indexS).Stats.PuntosH < 50 Then
                            Call SendData(ToIndex, indexS, 0, "||Tienes menos de 50 puntos de hazaña." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'Otro que pasó la prueba
                        CumpleRequisitos = True
                        Exit Function
                    Else
                        If UserList(indexS).Faccion.CiudadanosMatados > 10 Then
                            Call SendData(ToIndex, indexS, 0, "||Has matado demasiados ciudadanos, no puedes subir la senda." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'Curar Veneno
                        If Not TieneHechizo(1, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes el hechizo de Curar veneno." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'curar heridas graves
                        If Not TieneHechizo(5, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes el hechizo de Curar heridas graves." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'puntos de hazaña
                        If UserList(indexS).Stats.PuntosH < 50 Then
                            Call SendData(ToIndex, indexS, 0, "||Tienes menos de 50 puntos de hazaña." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'Otro que pasó la prueba
                        CumpleRequisitos = True
                        Exit Function
                    End If
                Case 1
                    If UserList(indexS).Stats.ELV < 30 Then
                        CumpleRequisitos = False
                        Exit Function
                    End If
                    
                    If Criminal(indexS) Then
                       
                       'mithril
                        If Not TieneObjetos(406, 3, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes tres gemas de mithril en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'anillo magico
                        If Not TieneObjetos(624, 5, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes cinco anillos mágicos en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'espada nazgul
                        If Not TieneObjetos(587, 1, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes una espada Nazgûl en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'puntos de hazaña
                        If UserList(indexS).Stats.PuntosH < 400 Then
                            Call SendData(ToIndex, indexS, 0, "||Tienes menos de 400 puntos de hazaña." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'Otro que pasó la prueba
                        Call QuitarObjetos(406, 3, indexS)
                        Call QuitarObjetos(624, 5, indexS)
                        Call QuitarObjetos(587, 1, indexS)
                        CumpleRequisitos = True
                        Exit Function
                    Else
                        If UserList(indexS).Faccion.CiudadanosMatados > 10 Then
                            Call SendData(ToIndex, indexS, 0, "||Has matado demasiados ciudadanos, no puedes subir la senda." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'anillo magico
                        If Not TieneObjetos(624, 5, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes cinco anillos mágicos en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'puño de nazgul
                        If Not TieneObjetos(623, 1, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes un puño de Nazgûl en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'puntos de hazaña
                        If UserList(indexS).Stats.PuntosH < 400 Then
                            Call SendData(ToIndex, indexS, 0, "||Tienes menos de 400 puntos de hazaña." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'Otro que pasó la prueba
                        Call QuitarObjetos(624, 5, indexS)
                        Call QuitarObjetos(623, 1, indexS)
                        CumpleRequisitos = True
                        Exit Function
                    End If
                Case 2
                    If UserList(indexS).Stats.ELV < 45 Then
                        CumpleRequisitos = False
                        Exit Function
                    End If
                    
                    If Criminal(indexS) Then
                       
                       'tunica rey brujo
                        If Not TieneObjetos(721, 1, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes una túnica de Rey Brujo en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'puño de nazgul
                        If Not TieneObjetos(623, 2, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes un puño de Nazgûl en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'rubí
                        If Not TieneObjetos(411, 1, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes un rubí en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'zafiro
                        If Not TieneObjetos(407, 1, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes un zafiro en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'mithril
                        If Not TieneObjetos(406, 1, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes una gema de mithril en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                       
                        'puntos de hazaña
                        If UserList(indexS).Stats.PuntosH < 1000 Then
                            Call SendData(ToIndex, indexS, 0, "||Tienes menos de 1000 puntos de hazaña." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'Otro que pasó la prueba
                        Call QuitarObjetos(721, 1, indexS)
                        Call QuitarObjetos(623, 2, indexS)
                        Call QuitarObjetos(407, 1, indexS)
                        Call QuitarObjetos(411, 1, indexS)
                        Call QuitarObjetos(406, 1, indexS)
                        CumpleRequisitos = True
                        Exit Function
                    Else
                        
                        If UserList(indexS).Faccion.CiudadanosMatados > 10 Then
                            Call SendData(ToIndex, indexS, 0, "||Has matado demasiados ciudadanos, no puedes subir la senda." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'tunica rey brujo
                        If Not TieneObjetos(721, 1, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes una túnica de Rey Brujo en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'baculo saruman
                        If Not TieneObjetos(619, 1, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes un báculo de Saruman en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                    
                        'puntos de hazaña
                        If UserList(indexS).Stats.PuntosH < 1000 Then
                            Call SendData(ToIndex, indexS, 0, "||Tienes menos de 1000 puntos de hazaña." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'Otro que pasó la prueba
                        Call QuitarObjetos(721, 1, indexS)
                        Call QuitarObjetos(619, 1, indexS)
                        CumpleRequisitos = True
                        Exit Function
                    End If
            End Select
            
    Case "DRUIDA"
        
            Select Case UserList(indexS).flags.GradoSenda
                Case 0
                    If UserList(indexS).Stats.ELV < 15 Then
                        CumpleRequisitos = False
                        Exit Function
                    End If
                    
                    If Criminal(indexS) Then
                    
                        'llamada a la naturaleza
                        If Not TieneHechizo(16, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes el hechizo de Llamada a la naturaleza." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If

                        'curar heridas graves
                        If Not TieneHechizo(5, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes el hechizo de Curar heridas graves." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                    
                        'puntos de hazaña
                        If UserList(indexS).Stats.PuntosH < 50 Then
                            Call SendData(ToIndex, indexS, 0, "||Tienes menos de 50 puntos de hazaña." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'Otro que pasó la prueba
                        CumpleRequisitos = True
                        Exit Function
                    Else
                        If UserList(indexS).Faccion.CiudadanosMatados > 10 Then
                            Call SendData(ToIndex, indexS, 0, "||Has matado demasiados ciudadanos, no puedes subir la senda." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'llamada a la naturaleza
                        If Not TieneHechizo(16, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes el hechizo de Llamada a la naturaleza." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
              
                        'curar heridas graves
                        If Not TieneHechizo(5, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes el hechizo de Curar heridas graves." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'puntos de hazaña
                        If UserList(indexS).Stats.PuntosH < 50 Then
                            Call SendData(ToIndex, indexS, 0, "||Tienes menos de 50 puntos de hazaña." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'Otro que pasó la prueba
                        CumpleRequisitos = True
                        Exit Function
                    End If
                Case 1
                    If UserList(indexS).Stats.ELV < 30 Then
                        CumpleRequisitos = False
                        Exit Function
                    End If
                    
                    If Criminal(indexS) Then
                       
                       'palantir
                        If Not TieneObjetos(600, 3, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes tres palantir en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'espada nazgul
                        If Not TieneObjetos(587, 1, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes una espada Nazgûl en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'manual de supervivencia
                        If Not TieneObjetos(850, 1, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes un manual de supervivencia en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                       
                        'puntos de hazaña
                        If UserList(indexS).Stats.PuntosH < 400 Then
                            Call SendData(ToIndex, indexS, 0, "||Tienes menos de 400 puntos de hazaña." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'Otro que pasó la prueba
                        Call QuitarObjetos(624, 3, indexS)
                        Call QuitarObjetos(587, 1, indexS)
                        Call QuitarObjetos(850, 1, indexS)
                        CumpleRequisitos = True
                        Exit Function
                    Else
                        If UserList(indexS).Faccion.CiudadanosMatados > 10 Then
                            Call SendData(ToIndex, indexS, 0, "||Has matado demasiados ciudadanos, no puedes subir la senda." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'palantir
                        If Not TieneObjetos(600, 5, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes cinco palantir en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'puño de nazgul
                        If Not TieneObjetos(623, 1, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes un puño de Nazgûl en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'puntos de hazaña
                        If UserList(indexS).Stats.PuntosH < 400 Then
                            Call SendData(ToIndex, indexS, 0, "||Tienes menos de 400 puntos de hazaña." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'Otro que pasó la prueba
                        Call QuitarObjetos(624, 5, indexS)
                        Call QuitarObjetos(623, 1, indexS)
                        CumpleRequisitos = True
                        Exit Function
                    End If
                Case 2
                    If UserList(indexS).Stats.ELV < 45 Then
                        CumpleRequisitos = False
                        Exit Function
                    End If
                    
                    If Criminal(indexS) Then
                       
                       'tunica rey brujo
                        If Not TieneObjetos(721, 1, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes una túnica del Rey Brujo en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'baculo saruman
                        If Not TieneObjetos(619, 1, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes un báculo de Saruman en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'draco rojo
                        If Not TieneObjetos(627, 5, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes cinco corazones rojos en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'puntos de hazaña
                        If UserList(indexS).Stats.PuntosH < 1000 Then
                            Call SendData(ToIndex, indexS, 0, "||Tienes menos de 1000 puntos de hazaña." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'Otro que pasó la prueba
                        Call QuitarObjetos(721, 1, indexS)
                        Call QuitarObjetos(619, 1, indexS)
                        Call QuitarObjetos(627, 5, indexS)
                        CumpleRequisitos = True
                        Exit Function
                    Else
                        
                        If UserList(indexS).Faccion.CiudadanosMatados > 10 Then
                            Call SendData(ToIndex, indexS, 0, "||Has matado demasiados ciudadanos, no puedes subir la senda." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'baculo saruman
                        If Not TieneObjetos(619, 2, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes dos báculos de Saruman en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'draco rojo
                        If Not TieneObjetos(627, 5, indexS) Then
                            Call SendData(ToIndex, indexS, 0, "||No tienes cinco corazones rojos en tu inventario." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                    
                        'puntos de hazaña
                        If UserList(indexS).Stats.PuntosH < 1000 Then
                            Call SendData(ToIndex, indexS, 0, "||Tienes menos de 1000 puntos de hazaña." & FONTTYPE_INFO)
                            CumpleRequisitos = False
                            Exit Function
                        End If
                        
                        'Otro que pasó la prueba
                        Call QuitarObjetos(619, 2, indexS)
                        Call QuitarObjetos(627, 5, indexS)
                        CumpleRequisitos = True
                        Exit Function
                    End If
            End Select
                    
    End Select

End Function

Public Sub SubirSenda(ByVal indexS As Integer)
Dim MiObj As Obj

    Select Case UCase$(UserList(indexS).Clase)
        
        Case "MAGO"
            Select Case UserList(indexS).flags.GradoSenda
                Case 0
                    If Criminal(indexS) Then
                        UserList(indexS).Stats.UserAtributos(Constitucion) = UserList(indexS).Stats.UserAtributos(Constitucion) + 1
                        UserList(indexS).Stats.UserAtributosBackUP(Constitucion) = UserList(indexS).Stats.UserAtributosBackUP(Constitucion) + 1
                        'Call AddtoVar(UserList(indexS).Stats.UserAtributos(Constitucion), 1, 35)
                        
                        Call PonerHechizo(indexS, 35)
                        Call PonerHechizo(indexS, 36)
                        UserList(indexS).Senda = "Médium"
                        UserList(indexS).flags.GradoSenda = 1
                        Call SaveUser(indexS, CharPath & UCase$(UserList(indexS).Name) & ".chr")
                        Exit Sub
                    Else
                        UserList(indexS).Stats.UserAtributos(Constitucion) = UserList(indexS).Stats.UserAtributos(Constitucion) + 1
                        UserList(indexS).Stats.UserAtributosBackUP(Constitucion) = UserList(indexS).Stats.UserAtributosBackUP(Constitucion) + 1
                        'Call AddtoVar(UserList(indexS).Stats.UserAtributos(Constitucion), 1, 35)
                        Call PonerHechizo(indexS, 34)
            
                        MiObj.Amount = 2
                        MiObj.ObjIndex = 588
                        If Not MeterItemEnInventario(indexS, MiObj) Then
                            Call TirarItemAlPiso(UserList(indexS).Pos, MiObj)
                        End If
                        
                        UserList(indexS).Senda = "Ilusionista"
                        UserList(indexS).flags.GradoSenda = 1
                        Call SaveUser(indexS, CharPath & UCase$(UserList(indexS).Name) & ".chr")
                        Exit Sub
                    End If
                Case 1
                    If Criminal(indexS) Then
                        UserList(indexS).Stats.UserAtributos(Carisma) = UserList(indexS).Stats.UserAtributos(Carisma) + 1
                        UserList(indexS).Stats.UserAtributosBackUP(Carisma) = UserList(indexS).Stats.UserAtributosBackUP(Carisma) + 1
                        'Call AddtoVar(UserList(indexS).Stats.UserAtributos(Carisma), 1, 35)
                        Call PonerHechizo(indexS, 39)
            
                        MiObj.Amount = 2
                        MiObj.ObjIndex = 588
                        If Not MeterItemEnInventario(indexS, MiObj) Then
                            Call TirarItemAlPiso(UserList(indexS).Pos, MiObj)
                        End If
                        
                        UserList(indexS).Senda = "Brujo"
                        UserList(indexS).flags.GradoSenda = 2
                        Call SaveUser(indexS, CharPath & UCase$(UserList(indexS).Name) & ".chr")
                        Exit Sub
                    Else
                        UserList(indexS).Stats.UserAtributos(Carisma) = UserList(indexS).Stats.UserAtributos(Carisma) + 1
                        UserList(indexS).Stats.UserAtributosBackUP(Carisma) = UserList(indexS).Stats.UserAtributosBackUP(Carisma) + 1
                        'Call AddtoVar(UserList(indexS).Stats.UserAtributos(Carisma), 1, 35)
                        Call PonerHechizo(indexS, 39)
                        UserList(indexS).Stats.MaxSta = UserList(indexS).Stats.MaxSta + (UserList(indexS).Stats.MaxSta * 0.3)
                        
                        UserList(indexS).Senda = "Hechicero"
                        UserList(indexS).flags.GradoSenda = 2
                        Call SaveUser(indexS, CharPath & UCase$(UserList(indexS).Name) & ".chr")
                        Exit Sub
                    End If
                Case 2
                    If Criminal(indexS) Then
                        UserList(indexS).Stats.MaxHam = UserList(indexS).Stats.MaxHam + (UserList(indexS).Stats.MaxHam * 0.5)
                        Call PonerHechizo(indexS, 43)
                        
                        MiObj.Amount = 2
                        MiObj.ObjIndex = 619
                        If Not MeterItemEnInventario(indexS, MiObj) Then
                            Call TirarItemAlPiso(UserList(indexS).Pos, MiObj)
                        End If
                        
                        UserList(indexS).Senda = "Nigromante"
                        UserList(indexS).flags.GradoSenda = 3
                        Call SaveUser(indexS, CharPath & UCase$(UserList(indexS).Name) & ".chr")
                        Exit Sub
                    Else
                        UserList(indexS).Stats.MaxAGU = UserList(indexS).Stats.MaxAGU + (UserList(indexS).Stats.MaxAGU * 0.5)
                        Call PonerHechizo(indexS, 43)
                        
                        MiObj.Amount = 2
                        MiObj.ObjIndex = 619
                        If Not MeterItemEnInventario(indexS, MiObj) Then
                            Call TirarItemAlPiso(UserList(indexS).Pos, MiObj)
                        End If
                        
                        UserList(indexS).Senda = "Semidios"
                        UserList(indexS).flags.GradoSenda = 3
                        Call SaveUser(indexS, CharPath & UCase$(UserList(indexS).Name) & ".chr")
                        Exit Sub
                    End If
            End Select
        Case "CLÉRIGO"
            Select Case UserList(indexS).flags.GradoSenda
                Case 0
                    If Criminal(indexS) Then
                        UserList(indexS).Stats.UserAtributos(Fuerza) = UserList(indexS).Stats.UserAtributos(Fuerza) + 1
                        UserList(indexS).Stats.UserAtributosBackUP(Fuerza) = UserList(indexS).Stats.UserAtributosBackUP(Fuerza) + 1
                        'Call AddtoVar(UserList(indexS).Stats.UserAtributos(Fuerza), 1, 35)
                        Call PonerHechizo(indexS, 44)
                        Call PonerHechizo(indexS, 37)
                        
                        
                        UserList(indexS).Senda = "Ermitaño"
                        UserList(indexS).flags.GradoSenda = 1
                        Call SaveUser(indexS, CharPath & UCase$(UserList(indexS).Name) & ".chr")
                        Exit Sub
                    Else
                        UserList(indexS).Stats.UserAtributos(Agilidad) = UserList(indexS).Stats.UserAtributos(Agilidad) + 1
                        UserList(indexS).Stats.UserAtributosBackUP(Agilidad) = UserList(indexS).Stats.UserAtributosBackUP(Agilidad) + 1
                        'Call AddtoVar(UserList(indexS).Stats.UserAtributos(Agilidad), 1, 35)
                        Call PonerHechizo(indexS, 41)
                        Call PonerHechizo(indexS, 37)
                        
                        UserList(indexS).Senda = "Sanador"
                        UserList(indexS).flags.GradoSenda = 1
                        Call SaveUser(indexS, CharPath & UCase$(UserList(indexS).Name) & ".chr")
                        Exit Sub
                    End If
                Case 1
                    If Criminal(indexS) Then
                        
                        MiObj.Amount = 1
                        MiObj.ObjIndex = 1073 'daga de clérigo
                        If Not MeterItemEnInventario(indexS, MiObj) Then
                            Call TirarItemAlPiso(UserList(indexS).Pos, MiObj)
                        End If
                        
                        Call PonerHechizo(indexS, 49)
                        Call PonerHechizo(indexS, 38)
                        
                        UserList(indexS).Senda = "Anacoreta"
                        UserList(indexS).flags.GradoSenda = 2
                        Call SaveUser(indexS, CharPath & UCase$(UserList(indexS).Name) & ".chr")
                        Exit Sub
                    Else
                        UserList(indexS).Stats.UserAtributos(Fuerza) = UserList(indexS).Stats.UserAtributos(Fuerza) + 1
                        UserList(indexS).Stats.UserAtributosBackUP(Fuerza) = UserList(indexS).Stats.UserAtributosBackUP(Fuerza) + 1
                        'Call AddtoVar(UserList(indexS).Stats.UserAtributos(Fuerza), 1, 35)
                        Call PonerHechizo(indexS, 49)
                        
                        MiObj.Amount = 1
                        MiObj.ObjIndex = 1073 'daga de clérigo
                        If Not MeterItemEnInventario(indexS, MiObj) Then
                            Call TirarItemAlPiso(UserList(indexS).Pos, MiObj)
                        End If
                        
                        UserList(indexS).Senda = "Prior"
                        UserList(indexS).flags.GradoSenda = 2
                        Call SaveUser(indexS, CharPath & UCase$(UserList(indexS).Name) & ".chr")
                        Exit Sub
                    End If
                Case 2
                    If Criminal(indexS) Then
                        UserList(indexS).Stats.UserAtributos(Carisma) = UserList(indexS).Stats.UserAtributos(Carisma) + 1
                        UserList(indexS).Stats.UserAtributosBackUP(Carisma) = UserList(indexS).Stats.UserAtributosBackUP(Carisma) + 1
                        'Call AddtoVar(UserList(indexS).Stats.UserAtributos(Carisma), 1, 35)
                        Call PonerHechizo(indexS, 42)
                        Call PonerHechizo(indexS, 50)
                        
                        UserList(indexS).Senda = "Espectro"
                        UserList(indexS).flags.GradoSenda = 3
                        Call SaveUser(indexS, CharPath & UCase$(UserList(indexS).Name) & ".chr")
                        Exit Sub
                    Else
                        Call PonerHechizo(indexS, 38)
                        Call PonerHechizo(indexS, 42)
                        Call PonerHechizo(indexS, 50)
                        
                        UserList(indexS).Senda = "Abad"
                        UserList(indexS).flags.GradoSenda = 3
                        Call SaveUser(indexS, CharPath & UCase$(UserList(indexS).Name) & ".chr")
                        Exit Sub
                    End If
            End Select
        Case "PALADÍN"
            Select Case UserList(indexS).flags.GradoSenda
                Case 0
                    If Criminal(indexS) Then
                        UserList(indexS).Stats.UserAtributos(Carisma) = UserList(indexS).Stats.UserAtributos(Carisma) + 1
                        UserList(indexS).Stats.UserAtributosBackUP(Carisma) = UserList(indexS).Stats.UserAtributosBackUP(Carisma) + 1
                        'Call AddtoVar(UserList(indexS).Stats.UserAtributos(Carisma), 1, 35)
                        Call PonerHechizo(indexS, 38)
                        Call PonerHechizo(indexS, 44)
                        
                        UserList(indexS).Senda = "Osado"
                        UserList(indexS).flags.GradoSenda = 1
                        Call SaveUser(indexS, CharPath & UCase$(UserList(indexS).Name) & ".chr")
                        Exit Sub
                    Else
                        UserList(indexS).Stats.UserAtributos(Inteligencia) = UserList(indexS).Stats.UserAtributos(Inteligencia) + 1
                        UserList(indexS).Stats.UserAtributosBackUP(Inteligencia) = UserList(indexS).Stats.UserAtributosBackUP(Inteligencia) + 1
                        'Call AddtoVar(UserList(indexS).Stats.UserAtributos(Inteligencia), 1, 35)
                        Call PonerHechizo(indexS, 34)
                        Call PonerHechizo(indexS, 38)
                        
                        UserList(indexS).Senda = "Ídolo"
                        UserList(indexS).flags.GradoSenda = 1
                        Call SaveUser(indexS, CharPath & UCase$(UserList(indexS).Name) & ".chr")
                        Exit Sub
                    End If
                Case 1
                    If Criminal(indexS) Then
                        UserList(indexS).Stats.UserAtributos(Inteligencia) = UserList(indexS).Stats.UserAtributos(Inteligencia) + 1
                        UserList(indexS).Stats.UserAtributosBackUP(Inteligencia) = UserList(indexS).Stats.UserAtributosBackUP(Inteligencia) + 1
                        'Call AddtoVar(UserList(indexS).Stats.UserAtributos(Inteligencia), 1, 35)
                        Call PonerHechizo(indexS, 45)
                        
                        MiObj.Amount = 1
                        MiObj.ObjIndex = 1075 'hacha malefica
                        If Not MeterItemEnInventario(indexS, MiObj) Then
                            Call TirarItemAlPiso(UserList(indexS).Pos, MiObj)
                        End If
                        
                        UserList(indexS).Senda = "Temerario"
                        UserList(indexS).flags.GradoSenda = 2
                        Call SaveUser(indexS, CharPath & UCase$(UserList(indexS).Name) & ".chr")
                        Exit Sub
                    Else
                        UserList(indexS).Stats.UserAtributos(Carisma) = UserList(indexS).Stats.UserAtributos(Carisma) + 1
                        UserList(indexS).Stats.UserAtributosBackUP(Carisma) = UserList(indexS).Stats.UserAtributosBackUP(Carisma) + 1
                        'Call AddtoVar(UserList(indexS).Stats.UserAtributos(Carisma), 1, 35)
                        Call PonerHechizo(indexS, 44)
                        
                        MiObj.Amount = 1
                        MiObj.ObjIndex = 1074 'hacha sagrada
                        If Not MeterItemEnInventario(indexS, MiObj) Then
                            Call TirarItemAlPiso(UserList(indexS).Pos, MiObj)
                        End If
                        
                        UserList(indexS).Senda = "Héroe"
                        UserList(indexS).flags.GradoSenda = 2
                        Call SaveUser(indexS, CharPath & UCase$(UserList(indexS).Name) & ".chr")
                        Exit Sub
                    End If
                Case 2
                    If Criminal(indexS) Then
                        UserList(indexS).Stats.UserAtributos(Inteligencia) = UserList(indexS).Stats.UserAtributos(Inteligencia) + 1
                        UserList(indexS).Stats.UserAtributosBackUP(Inteligencia) = UserList(indexS).Stats.UserAtributosBackUP(Inteligencia) + 1
                        'Call AddtoVar(UserList(indexS).Stats.UserAtributos(Inteligencia), 1, 35)
                        Call PonerHechizo(indexS, 34)
                        
                        MiObj.Amount = 1
                        MiObj.ObjIndex = 1072 'espada malefica
                        If Not MeterItemEnInventario(indexS, MiObj) Then
                            Call TirarItemAlPiso(UserList(indexS).Pos, MiObj)
                        End If
                        
                        UserList(indexS).Senda = "Capitán Oscuro"
                        UserList(indexS).flags.GradoSenda = 3
                        Call SaveUser(indexS, CharPath & UCase$(UserList(indexS).Name) & ".chr")
                        Exit Sub
                    Else
                        UserList(indexS).Stats.UserAtributos(Carisma) = UserList(indexS).Stats.UserAtributos(Carisma) + 1
                        UserList(indexS).Stats.UserAtributosBackUP(Carisma) = UserList(indexS).Stats.UserAtributosBackUP(Carisma) + 1
                        'Call AddtoVar(UserList(indexS).Stats.UserAtributos(Carisma), 1, 35)
                        Call PonerHechizo(indexS, 46)
                        
                        MiObj.Amount = 1
                        MiObj.ObjIndex = 1071 'espada justiciera
                        If Not MeterItemEnInventario(indexS, MiObj) Then
                            Call TirarItemAlPiso(UserList(indexS).Pos, MiObj)
                        End If
                        
                        UserList(indexS).Senda = "Capitán de la Luz"
                        UserList(indexS).flags.GradoSenda = 3
                        Call SaveUser(indexS, CharPath & UCase$(UserList(indexS).Name) & ".chr")
                        Exit Sub
                    End If
            End Select
        Case "LADRÓN"
            Select Case UserList(indexS).flags.GradoSenda
                Case 0
                    If Criminal(indexS) Then
                        UserList(indexS).Stats.UserAtributos(Carisma) = UserList(indexS).Stats.UserAtributos(Carisma) + 1
                        UserList(indexS).Stats.UserAtributosBackUP(Carisma) = UserList(indexS).Stats.UserAtributosBackUP(Carisma) + 1
                        'Call AddtoVar(UserList(indexS).Stats.UserAtributos(Carisma), 1, 35)
                        
                        MiObj.Amount = 1
                        MiObj.ObjIndex = 474
                        If Not MeterItemEnInventario(indexS, MiObj) Then
                            Call TirarItemAlPiso(UserList(indexS).Pos, MiObj)
                        End If
                        
                        MiObj.Amount = 5
                        MiObj.ObjIndex = 852
                        If Not MeterItemEnInventario(indexS, MiObj) Then
                            Call TirarItemAlPiso(UserList(indexS).Pos, MiObj)
                        End If
                        
                        UserList(indexS).Senda = "Salteador"
                        UserList(indexS).flags.GradoSenda = 1
                        Call SaveUser(indexS, CharPath & UCase$(UserList(indexS).Name) & ".chr")
                        Exit Sub
                    Else
                        Exit Sub
                    End If
                Case 1
                    If Criminal(indexS) Then
                        UserList(indexS).Stats.UserAtributos(Carisma) = UserList(indexS).Stats.UserAtributos(Carisma) + 1
                        UserList(indexS).Stats.UserAtributosBackUP(Carisma) = UserList(indexS).Stats.UserAtributosBackUP(Carisma) + 1
                        'Call AddtoVar(UserList(indexS).Stats.UserAtributos(Carisma), 1, 35)
                        
                        MiObj.Amount = 1
                        MiObj.ObjIndex = 1331
                        If Not MeterItemEnInventario(indexS, MiObj) Then
                            Call TirarItemAlPiso(UserList(indexS).Pos, MiObj)
                        End If
                        
                        MiObj.Amount = 5
                        MiObj.ObjIndex = 852
                        If Not MeterItemEnInventario(indexS, MiObj) Then
                            Call TirarItemAlPiso(UserList(indexS).Pos, MiObj)
                        End If
                        
                        UserList(indexS).Senda = "Bandido"
                        UserList(indexS).flags.GradoSenda = 2
                        Call SaveUser(indexS, CharPath & UCase$(UserList(indexS).Name) & ".chr")
                        Exit Sub
                    Else
                        Exit Sub
                    End If
                Case 2
                    If Criminal(indexS) Then
                        UserList(indexS).Stats.UserAtributos(Agilidad) = UserList(indexS).Stats.UserAtributos(Agilidad) + 2
                        UserList(indexS).Stats.UserAtributosBackUP(Agilidad) = UserList(indexS).Stats.UserAtributosBackUP(Agilidad) + 2
                        'Call AddtoVar(UserList(indexS).Stats.UserAtributos(Agilidad), 2, 35)
                        UserList(indexS).Stats.MaxSta = UserList(indexS).Stats.MaxSta + (UserList(indexS).Stats.MaxSta * 0.5)
                        
                        MiObj.Amount = 1
                        MiObj.ObjIndex = 1330
                        If Not MeterItemEnInventario(indexS, MiObj) Then
                            Call TirarItemAlPiso(UserList(indexS).Pos, MiObj)
                        End If
                        
                        UserList(indexS).Senda = "Embaucador"
                        UserList(indexS).flags.GradoSenda = 3
                        Call SaveUser(indexS, CharPath & UCase$(UserList(indexS).Name) & ".chr")
                        Exit Sub
                    Else
                        Exit Sub
                    End If
            End Select
        Case "GUERRERO"
            Select Case UserList(indexS).flags.GradoSenda
                Case 0
                    If Criminal(indexS) Then
                        UserList(indexS).Stats.UserAtributos(Carisma) = UserList(indexS).Stats.UserAtributos(Carisma) + 1
                        UserList(indexS).Stats.UserAtributosBackUP(Carisma) = UserList(indexS).Stats.UserAtributosBackUP(Carisma) + 1
                        'Call AddtoVar(UserList(indexS).Stats.UserAtributos(Carisma), 1, 35)
                        UserList(indexS).Stats.MaxAGU = UserList(indexS).Stats.MaxAGU + (UserList(indexS).Stats.MaxAGU * 0.2)
                        
                        MiObj.Amount = 1
                        MiObj.ObjIndex = 1068 'daga maléfica
                        If Not MeterItemEnInventario(indexS, MiObj) Then
                            Call TirarItemAlPiso(UserList(indexS).Pos, MiObj)
                        End If
                        
                        UserList(indexS).Senda = "Guerrillero"
                        UserList(indexS).flags.GradoSenda = 1
                        Call SaveUser(indexS, CharPath & UCase$(UserList(indexS).Name) & ".chr")
                        Exit Sub
                    Else
                        UserList(indexS).Stats.UserAtributos(Carisma) = UserList(indexS).Stats.UserAtributos(Carisma) + 1
                        UserList(indexS).Stats.UserAtributosBackUP(Carisma) = UserList(indexS).Stats.UserAtributosBackUP(Carisma) + 1
                        'Call AddtoVar(UserList(indexS).Stats.UserAtributos(Carisma), 1, 35)
                        UserList(indexS).Stats.MaxHam = UserList(indexS).Stats.MaxHam + (UserList(indexS).Stats.MaxHam * 0.2)
                        
                        MiObj.Amount = 1
                        MiObj.ObjIndex = 1067 'daga sagrada
                        If Not MeterItemEnInventario(indexS, MiObj) Then
                            Call TirarItemAlPiso(UserList(indexS).Pos, MiObj)
                        End If
                        
                        UserList(indexS).Senda = "Luchador"
                        UserList(indexS).flags.GradoSenda = 1
                        Call SaveUser(indexS, CharPath & UCase$(UserList(indexS).Name) & ".chr")
                        Exit Sub
                    End If
                Case 1
                    If Criminal(indexS) Then
                        UserList(indexS).Stats.UserAtributos(Agilidad) = UserList(indexS).Stats.UserAtributos(Agilidad) + 1
                        UserList(indexS).Stats.UserAtributosBackUP(Agilidad) = UserList(indexS).Stats.UserAtributosBackUP(Agilidad) + 1
                        'Call AddtoVar(UserList(indexS).Stats.UserAtributos(Agilidad), 1, 35)
                        
                        MiObj.Amount = 1
                        MiObj.ObjIndex = 586
                        If Not MeterItemEnInventario(indexS, MiObj) Then
                            Call TirarItemAlPiso(UserList(indexS).Pos, MiObj)
                        End If
                        
                        MiObj.Amount = 1
                        MiObj.ObjIndex = 1070 'casco de mordor
                        If Not MeterItemEnInventario(indexS, MiObj) Then
                            Call TirarItemAlPiso(UserList(indexS).Pos, MiObj)
                        End If
                        
                        UserList(indexS).Senda = "Bárbaro"
                        UserList(indexS).flags.GradoSenda = 2
                        Call SaveUser(indexS, CharPath & UCase$(UserList(indexS).Name) & ".chr")
                        Exit Sub
                    Else
                        UserList(indexS).Stats.UserAtributos(Carisma) = UserList(indexS).Stats.UserAtributos(Carisma) + 1
                        UserList(indexS).Stats.UserAtributosBackUP(Carisma) = UserList(indexS).Stats.UserAtributosBackUP(Carisma) + 1
                        'Call AddtoVar(UserList(indexS).Stats.UserAtributos(Carisma), 1, 35)
                        
                        MiObj.Amount = 1
                        MiObj.ObjIndex = 586
                        If Not MeterItemEnInventario(indexS, MiObj) Then
                            Call TirarItemAlPiso(UserList(indexS).Pos, MiObj)
                        End If
                        
                        MiObj.Amount = 1
                        MiObj.ObjIndex = 1069 'casco de Gondor
                        If Not MeterItemEnInventario(indexS, MiObj) Then
                            Call TirarItemAlPiso(UserList(indexS).Pos, MiObj)
                        End If
                        
                        UserList(indexS).Senda = "Terrateniente"
                        UserList(indexS).flags.GradoSenda = 2
                        Call SaveUser(indexS, CharPath & UCase$(UserList(indexS).Name) & ".chr")
                        Exit Sub
                    End If
                Case 2
                    If Criminal(indexS) Then
                        UserList(indexS).Stats.UserAtributos(Agilidad) = UserList(indexS).Stats.UserAtributos(Agilidad) + 2
                        UserList(indexS).Stats.UserAtributosBackUP(Agilidad) = UserList(indexS).Stats.UserAtributosBackUP(Agilidad) + 2
                        'Call AddtoVar(UserList(indexS).Stats.UserAtributos(Agilidad), 2, 35)
                        
                        MiObj.Amount = 1
                        MiObj.ObjIndex = 1072 'espada maléfica
                        If Not MeterItemEnInventario(indexS, MiObj) Then
                            Call TirarItemAlPiso(UserList(indexS).Pos, MiObj)
                        End If
                        
                        MiObj.Amount = 1
                        MiObj.ObjIndex = 1077 'arco de Melkor
                        If Not MeterItemEnInventario(indexS, MiObj) Then
                            Call TirarItemAlPiso(UserList(indexS).Pos, MiObj)
                        End If
                        
                        UserList(indexS).Senda = "Verdugo"
                        UserList(indexS).flags.GradoSenda = 3
                        Call SaveUser(indexS, CharPath & UCase$(UserList(indexS).Name) & ".chr")
                        Exit Sub
                    Else
                        UserList(indexS).Stats.UserAtributos(Agilidad) = UserList(indexS).Stats.UserAtributos(Agilidad) + 2
                        UserList(indexS).Stats.UserAtributosBackUP(Agilidad) = UserList(indexS).Stats.UserAtributosBackUP(Agilidad) + 2
                        'Call AddtoVar(UserList(indexS).Stats.UserAtributos(Agilidad), 2, 35)
                        
                        MiObj.Amount = 1
                        MiObj.ObjIndex = 1071 'espada justiciera
                        If Not MeterItemEnInventario(indexS, MiObj) Then
                            Call TirarItemAlPiso(UserList(indexS).Pos, MiObj)
                        End If
                        
                        MiObj.Amount = 1
                        MiObj.ObjIndex = 1076 'arco de Tulkas
                        If Not MeterItemEnInventario(indexS, MiObj) Then
                            Call TirarItemAlPiso(UserList(indexS).Pos, MiObj)
                        End If
                        
                        UserList(indexS).Senda = "Superhombre"
                        UserList(indexS).flags.GradoSenda = 3
                        Call SaveUser(indexS, CharPath & UCase$(UserList(indexS).Name) & ".chr")
                        Exit Sub
                    End If
            End Select
        Case "ASESINO"
            Select Case UserList(indexS).flags.GradoSenda
                Case 0
                    If Criminal(indexS) Then
                        Call PonerHechizo(indexS, 37)
                        Call PonerHechizo(indexS, 34)
                        UserList(indexS).Stats.MaxHam = UserList(indexS).Stats.MaxHam + (UserList(indexS).Stats.MaxHam * 0.2)
                        
                        UserList(indexS).Senda = "Cobarde"
                        UserList(indexS).flags.GradoSenda = 1
                        Call SaveUser(indexS, CharPath & UCase$(UserList(indexS).Name) & ".chr")
                        Exit Sub
                     Else
                        Call PonerHechizo(indexS, 38)
                        Call PonerHechizo(indexS, 34)
                        UserList(indexS).Stats.MaxAGU = UserList(indexS).Stats.MaxAGU + (UserList(indexS).Stats.MaxAGU * 0.2)
                        
                        UserList(indexS).Senda = "Temible"
                        UserList(indexS).flags.GradoSenda = 1
                        Call SaveUser(indexS, CharPath & UCase$(UserList(indexS).Name) & ".chr")
                        Exit Sub
                     End If
                Case 1
                    If Criminal(indexS) Then
                        UserList(indexS).Stats.UserAtributos(Fuerza) = UserList(indexS).Stats.UserAtributos(Fuerza) + 1
                        UserList(indexS).Stats.UserAtributosBackUP(Fuerza) = UserList(indexS).Stats.UserAtributosBackUP(Fuerza) + 1
                        Call PonerHechizo(indexS, 38)
                        
                        MiObj.Amount = 1
                        MiObj.ObjIndex = 1078 'daga de asesino
                        If Not MeterItemEnInventario(indexS, MiObj) Then
                            Call TirarItemAlPiso(UserList(indexS).Pos, MiObj)
                        End If
                        
                        UserList(indexS).Senda = "Mercenario"
                        UserList(indexS).flags.GradoSenda = 2
                        Call SaveUser(indexS, CharPath & UCase$(UserList(indexS).Name) & ".chr")
                        Exit Sub
                     Else
                        UserList(indexS).Stats.UserAtributos(Agilidad) = UserList(indexS).Stats.UserAtributos(Agilidad) + 1
                        UserList(indexS).Stats.UserAtributosBackUP(Agilidad) = UserList(indexS).Stats.UserAtributosBackUP(Agilidad) + 1
                        Call PonerHechizo(indexS, 37)
                        
                        MiObj.Amount = 1
                        MiObj.ObjIndex = 1078 'daga de asesino
                        If Not MeterItemEnInventario(indexS, MiObj) Then
                            Call TirarItemAlPiso(UserList(indexS).Pos, MiObj)
                        End If
                        
                        UserList(indexS).Senda = "Arconte"
                        UserList(indexS).flags.GradoSenda = 2
                        Call SaveUser(indexS, CharPath & UCase$(UserList(indexS).Name) & ".chr")
                        Exit Sub
                     End If
                Case 2
                    If Criminal(indexS) Then
                        UserList(indexS).Stats.UserAtributos(Agilidad) = UserList(indexS).Stats.UserAtributos(Agilidad) + 2
                        UserList(indexS).Stats.UserAtributosBackUP(Agilidad) = UserList(indexS).Stats.UserAtributosBackUP(Agilidad) + 2
                        'Call AddtoVar(UserList(indexS).Stats.UserAtributos(Agilidad), 2, 35)
                        Call PonerHechizo(indexS, 45)
                        
                        MiObj.Amount = 1
                        MiObj.ObjIndex = 1080 'daga de Morgul
                        If Not MeterItemEnInventario(indexS, MiObj) Then
                            Call TirarItemAlPiso(UserList(indexS).Pos, MiObj)
                        End If
                        
                        UserList(indexS).Senda = "Sádico"
                        UserList(indexS).flags.GradoSenda = 3
                        Call SaveUser(indexS, CharPath & UCase$(UserList(indexS).Name) & ".chr")
                        Exit Sub
                    Else
                        UserList(indexS).Stats.UserAtributos(Agilidad) = UserList(indexS).Stats.UserAtributos(Agilidad) + 2
                        UserList(indexS).Stats.UserAtributosBackUP(Agilidad) = UserList(indexS).Stats.UserAtributosBackUP(Agilidad) + 2
                        'Call AddtoVar(UserList(indexS).Stats.UserAtributos(Agilidad), 2, 35)
                        Call PonerHechizo(indexS, 46)
                        
                        MiObj.Amount = 1
                        MiObj.ObjIndex = 1079 'daga de Rivendell
                        If Not MeterItemEnInventario(indexS, MiObj) Then
                            Call TirarItemAlPiso(UserList(indexS).Pos, MiObj)
                        End If
                        
                        UserList(indexS).Senda = "Justiciero"
                        UserList(indexS).flags.GradoSenda = 3
                        Call SaveUser(indexS, CharPath & UCase$(UserList(indexS).Name) & ".chr")
                        Exit Sub
                    End If
            End Select
            
            Case "BARDO"
            Select Case UserList(indexS).flags.GradoSenda
                Case 0
                    If Criminal(indexS) Then
                        
                        UserList(indexS).Stats.UserAtributos(Constitucion) = UserList(indexS).Stats.UserAtributos(Constitucion) + 2
                        UserList(indexS).Stats.UserAtributosBackUP(Constitucion) = UserList(indexS).Stats.UserAtributosBackUP(Constitucion) + 2
                        
                        UserList(indexS).Stats.MaxAGU = UserList(indexS).Stats.MaxAGU + 0.2 * (UserList(indexS).Stats.MaxAGU)
                        
                        MiObj.Amount = 1
                        MiObj.ObjIndex = 1078 'daga de asesino
                        If Not MeterItemEnInventario(indexS, MiObj) Then
                            Call TirarItemAlPiso(UserList(indexS).Pos, MiObj)
                        End If
                        
                        UserList(indexS).Senda = "Rapsoda"
                        UserList(indexS).flags.GradoSenda = 1
                        Call SaveUser(indexS, CharPath & UCase$(UserList(indexS).Name) & ".chr")
                        Exit Sub
                    Else
                        
                        UserList(indexS).Stats.UserAtributos(Constitucion) = UserList(indexS).Stats.UserAtributos(Constitucion) + 2
                        UserList(indexS).Stats.UserAtributosBackUP(Constitucion) = UserList(indexS).Stats.UserAtributosBackUP(Constitucion) + 2
                        
                        UserList(indexS).Stats.MaxHam = UserList(indexS).Stats.MaxHam + 0.2 * (UserList(indexS).Stats.MaxHam)
                        
                        MiObj.Amount = 1
                        MiObj.ObjIndex = 1078 'daga de asesino
                        If Not MeterItemEnInventario(indexS, MiObj) Then
                            Call TirarItemAlPiso(UserList(indexS).Pos, MiObj)
                        End If
                        
                        
                        UserList(indexS).Senda = "Recitador"
                        UserList(indexS).flags.GradoSenda = 1
                        Call SaveUser(indexS, CharPath & UCase$(UserList(indexS).Name) & ".chr")
                        Exit Sub
                    End If
                Case 1
                    If Criminal(indexS) Then
                        UserList(indexS).Stats.UserAtributos(Carisma) = UserList(indexS).Stats.UserAtributos(Carisma) + 1
                        UserList(indexS).Stats.UserAtributosBackUP(Carisma) = UserList(indexS).Stats.UserAtributosBackUP(Carisma) + 1
                        
                        Call PonerHechizo(indexS, 38)
                        
                        MiObj.Amount = 1
                        MiObj.ObjIndex = 1077 'arco de Melkor
                        If Not MeterItemEnInventario(indexS, MiObj) Then
                            Call TirarItemAlPiso(UserList(indexS).Pos, MiObj)
                        End If
                        
                        UserList(indexS).Senda = "Cuentista"
                        UserList(indexS).flags.GradoSenda = 2
                        Call SaveUser(indexS, CharPath & UCase$(UserList(indexS).Name) & ".chr")
                        Exit Sub
                    Else
                        UserList(indexS).Stats.UserAtributos(Agilidad) = UserList(indexS).Stats.UserAtributos(Agilidad) + 2
                        UserList(indexS).Stats.UserAtributosBackUP(Agilidad) = UserList(indexS).Stats.UserAtributosBackUP(Agilidad) + 2
                        
                        Call PonerHechizo(indexS, 35)
                        
                        MiObj.Amount = 1
                        MiObj.ObjIndex = 1076 'arco de Tulkas
                        If Not MeterItemEnInventario(indexS, MiObj) Then
                            Call TirarItemAlPiso(UserList(indexS).Pos, MiObj)
                        End If
                        
                        UserList(indexS).Senda = "Trovador"
                        UserList(indexS).flags.GradoSenda = 2
                        Call SaveUser(indexS, CharPath & UCase$(UserList(indexS).Name) & ".chr")
                        Exit Sub
                    End If
                Case 2
                    If Criminal(indexS) Then
                        UserList(indexS).Stats.UserAtributos(Agilidad) = UserList(indexS).Stats.UserAtributos(Agilidad) + 2
                        UserList(indexS).Stats.UserAtributosBackUP(Agilidad) = UserList(indexS).Stats.UserAtributosBackUP(Agilidad) + 2
                        
                        Call PonerHechizo(indexS, 45)
                        Call PonerHechizo(indexS, 34)
                        
                        UserList(indexS).Senda = "Calumniador"
                        UserList(indexS).flags.GradoSenda = 3
                        Call SaveUser(indexS, CharPath & UCase$(UserList(indexS).Name) & ".chr")
                        Exit Sub
                    Else
                        UserList(indexS).Stats.UserAtributos(Carisma) = UserList(indexS).Stats.UserAtributos(Carisma) + 1
                        UserList(indexS).Stats.UserAtributosBackUP(Carisma) = UserList(indexS).Stats.UserAtributosBackUP(Carisma) + 1
                    
                        Call PonerHechizo(indexS, 46)
                        Call PonerHechizo(indexS, 38)
                        
                        UserList(indexS).Senda = "Juglar"
                        UserList(indexS).flags.GradoSenda = 3
                        Call SaveUser(indexS, CharPath & UCase$(UserList(indexS).Name) & ".chr")
                        Exit Sub
                    End If
            End Select
            
            Case "DRUIDA"
            Select Case UserList(indexS).flags.GradoSenda
                Case 0
                    If Criminal(indexS) Then
                        UserList(indexS).Stats.UserAtributos(Carisma) = UserList(indexS).Stats.UserAtributos(Carisma) + 1
                        UserList(indexS).Stats.UserAtributosBackUP(Carisma) = UserList(indexS).Stats.UserAtributosBackUP(Carisma) + 1
                    
                        Call PonerHechizo(indexS, 36)
                        Call PonerHechizo(indexS, 37)
                        
                        UserList(indexS).Senda = "Solitario"
                        UserList(indexS).flags.GradoSenda = 1
                        Call SaveUser(indexS, CharPath & UCase$(UserList(indexS).Name) & ".chr")
                        Exit Sub
                    Else
                        UserList(indexS).Stats.UserAtributos(Inteligencia) = UserList(indexS).Stats.UserAtributos(Inteligencia) + 1
                        UserList(indexS).Stats.UserAtributosBackUP(Inteligencia) = UserList(indexS).Stats.UserAtributosBackUP(Inteligencia) + 1
                    
                        Call PonerHechizo(indexS, 36)
                        Call PonerHechizo(indexS, 34)
                        
                        UserList(indexS).Senda = "Consejero"
                        UserList(indexS).flags.GradoSenda = 1
                        Call SaveUser(indexS, CharPath & UCase$(UserList(indexS).Name) & ".chr")
                        Exit Sub
                    End If
                Case 1
                    If Criminal(indexS) Then
                        UserList(indexS).Stats.MaxAGU = UserList(indexS).Stats.MaxAGU + (0.2 * UserList(indexS).Stats.MaxAGU)
                    
                        Call PonerHechizo(indexS, 49)
                        Call PonerHechizo(indexS, 44)
                        
                        UserList(indexS).Senda = "Videre"
                        UserList(indexS).flags.GradoSenda = 2
                        Call SaveUser(indexS, CharPath & UCase$(UserList(indexS).Name) & ".chr")
                        Exit Sub
                    Else
                        UserList(indexS).Stats.MaxHam = UserList(indexS).Stats.MaxHam + (0.2 * UserList(indexS).Stats.MaxHam)
                    
                        Call PonerHechizo(indexS, 49)
                        Call PonerHechizo(indexS, 37)
                        
                        UserList(indexS).Senda = "Vidente"
                        UserList(indexS).flags.GradoSenda = 2
                        Call SaveUser(indexS, CharPath & UCase$(UserList(indexS).Name) & ".chr")
                        Exit Sub
                    End If
                Case 2
                    If Criminal(indexS) Then
                        UserList(indexS).Stats.UserAtributos(Agilidad) = UserList(indexS).Stats.UserAtributos(Agilidad) + 2
                        UserList(indexS).Stats.UserAtributosBackUP(Agilidad) = UserList(indexS).Stats.UserAtributosBackUP(Agilidad) + 2
                    
                        Call PonerHechizo(indexS, 50)
                        Call PonerHechizo(indexS, 42)
                        
                        UserList(indexS).Senda = "Insensato"
                        UserList(indexS).flags.GradoSenda = 3
                        Call SaveUser(indexS, CharPath & UCase$(UserList(indexS).Name) & ".chr")
                        Exit Sub
                    Else
                        UserList(indexS).Stats.UserAtributos(Carisma) = UserList(indexS).Stats.UserAtributos(Carisma) + 1
                        UserList(indexS).Stats.UserAtributosBackUP(Carisma) = UserList(indexS).Stats.UserAtributosBackUP(Carisma) + 1
                    
                        Call PonerHechizo(indexS, 50)
                        Call PonerHechizo(indexS, 41)
                        
                        UserList(indexS).Senda = "Sabio"
                        UserList(indexS).flags.GradoSenda = 3
                        Call SaveUser(indexS, CharPath & UCase$(UserList(indexS).Name) & ".chr")
                        Exit Sub
                    End If
            End Select
        
            Case "MONTARAZ"
            Select Case UserList(indexS).flags.GradoSenda
                Case 0
                    If Criminal(indexS) Then
                        
                        UserList(indexS).Stats.UserAtributos(Inteligencia) = UserList(indexS).Stats.UserAtributos(Inteligencia) + 1
                        UserList(indexS).Stats.UserAtributosBackUP(Inteligencia) = UserList(indexS).Stats.UserAtributosBackUP(Inteligencia) + 1
                        
                        UserList(indexS).Stats.UserAtributos(Constitucion) = UserList(indexS).Stats.UserAtributos(Constitucion) + 1
                        UserList(indexS).Stats.UserAtributosBackUP(Constitucion) = UserList(indexS).Stats.UserAtributosBackUP(Constitucion) + 1
                        
                        Call PonerHechizo(indexS, 35)
                        
                        UserList(indexS).Senda = "Huraño"
                        UserList(indexS).flags.GradoSenda = 1
                        Call SaveUser(indexS, CharPath & UCase$(UserList(indexS).Name) & ".chr")
                        Exit Sub
                    Else
                        
                        UserList(indexS).Stats.UserAtributos(Inteligencia) = UserList(indexS).Stats.UserAtributos(Inteligencia) + 1
                        UserList(indexS).Stats.UserAtributosBackUP(Inteligencia) = UserList(indexS).Stats.UserAtributosBackUP(Inteligencia) + 1
                        
                        UserList(indexS).Stats.UserAtributos(Fuerza) = UserList(indexS).Stats.UserAtributos(Fuerza) + 2
                        UserList(indexS).Stats.UserAtributosBackUP(Fuerza) = UserList(indexS).Stats.UserAtributosBackUP(Fuerza) + 2
                        
                        Call PonerHechizo(indexS, 38)
                        
                        UserList(indexS).Senda = "Guardabosques"
                        UserList(indexS).flags.GradoSenda = 1
                        Call SaveUser(indexS, CharPath & UCase$(UserList(indexS).Name) & ".chr")
                        Exit Sub
                    End If
                Case 1
                    If Criminal(indexS) Then
                        Call PonerHechizo(indexS, 37)
                        Call PonerHechizo(indexS, 38)
                        
                        MiObj.Amount = 1
                        MiObj.ObjIndex = 1078 'daga de asesino
                        If Not MeterItemEnInventario(indexS, MiObj) Then
                            Call TirarItemAlPiso(UserList(indexS).Pos, MiObj)
                        End If
                        
                        UserList(indexS).Senda = "Violento"
                        UserList(indexS).flags.GradoSenda = 2
                        Call SaveUser(indexS, CharPath & UCase$(UserList(indexS).Name) & ".chr")
                        Exit Sub
                    Else
                        UserList(indexS).Stats.UserAtributos(Carisma) = UserList(indexS).Stats.UserAtributos(Carisma) + 2
                        UserList(indexS).Stats.UserAtributosBackUP(Carisma) = UserList(indexS).Stats.UserAtributosBackUP(Carisma) + 2
                        
                        Call PonerHechizo(indexS, 37)
                        
                        MiObj.Amount = 1
                        MiObj.ObjIndex = 1069 'casco de gondor
                        If Not MeterItemEnInventario(indexS, MiObj) Then
                            Call TirarItemAlPiso(UserList(indexS).Pos, MiObj)
                        End If
                                                
                        UserList(indexS).Senda = "Nómada"
                        UserList(indexS).flags.GradoSenda = 2
                        Call SaveUser(indexS, CharPath & UCase$(UserList(indexS).Name) & ".chr")
                        Exit Sub
                    End If
                Case 2
                    If Criminal(indexS) Then
                        Call PonerHechizo(indexS, 45)

                        MiObj.Amount = 1
                        MiObj.ObjIndex = 1075 'hacha malefica
                        If Not MeterItemEnInventario(indexS, MiObj) Then
                            Call TirarItemAlPiso(UserList(indexS).Pos, MiObj)
                        End If

                        MiObj.Amount = 1
                        MiObj.ObjIndex = 1070 'casco de morgul
                        If Not MeterItemEnInventario(indexS, MiObj) Then
                            Call TirarItemAlPiso(UserList(indexS).Pos, MiObj)
                        End If
                        
                        UserList(indexS).Senda = "Salvaje"
                        UserList(indexS).flags.GradoSenda = 3
                        Call SaveUser(indexS, CharPath & UCase$(UserList(indexS).Name) & ".chr")
                        Exit Sub
                    Else
                        Call PonerHechizo(indexS, 46)

                        MiObj.Amount = 1
                        MiObj.ObjIndex = 1074 'hacha sagrada
                        If Not MeterItemEnInventario(indexS, MiObj) Then
                            Call TirarItemAlPiso(UserList(indexS).Pos, MiObj)
                        End If

                        MiObj.Amount = 1
                        MiObj.ObjIndex = 1078 'daga de asesino
                        If Not MeterItemEnInventario(indexS, MiObj) Then
                            Call TirarItemAlPiso(UserList(indexS).Pos, MiObj)
                        End If
                        
                        UserList(indexS).Senda = "Noble"
                        UserList(indexS).flags.GradoSenda = 3
                        Call SaveUser(indexS, CharPath & UCase$(UserList(indexS).Name) & ".chr")
                        Exit Sub
                    End If
            End Select
        
            Case "MARINERO"
            Select Case UserList(indexS).flags.GradoSenda
                Case 0
                    If Criminal(indexS) Then
                        UserList(indexS).Stats.UserAtributos(Constitucion) = UserList(indexS).Stats.UserAtributos(Constitucion) + 2
                        UserList(indexS).Stats.UserAtributosBackUP(Constitucion) = UserList(indexS).Stats.UserAtributosBackUP(Constitucion) + 2
                        
                        MiObj.Amount = 1
                        MiObj.ObjIndex = 1450 'fragata de guerra
                        If Not MeterItemEnInventario(indexS, MiObj) Then
                            Call TirarItemAlPiso(UserList(indexS).Pos, MiObj)
                        End If
                        
                        MiObj.Amount = 1
                        MiObj.ObjIndex = 1068 'daga malefica
                        If Not MeterItemEnInventario(indexS, MiObj) Then
                            Call TirarItemAlPiso(UserList(indexS).Pos, MiObj)
                        End If
                        
                        UserList(indexS).Senda = "Limpiacubiertas"
                        UserList(indexS).flags.GradoSenda = 1
                        Call SaveUser(indexS, CharPath & UCase$(UserList(indexS).Name) & ".chr")
                        Exit Sub
                    Else
                        UserList(indexS).Stats.UserAtributos(Constitucion) = UserList(indexS).Stats.UserAtributos(Constitucion) + 2
                        UserList(indexS).Stats.UserAtributosBackUP(Constitucion) = UserList(indexS).Stats.UserAtributosBackUP(Constitucion) + 2
                        
                        UserList(indexS).Stats.MinAGU = UserList(indexS).Stats.MinAGU + (0.5 * UserList(indexS).Stats.MinAGU)
                        
                        MiObj.Amount = 1
                        MiObj.ObjIndex = 1450 'fragata de guerra
                        If Not MeterItemEnInventario(indexS, MiObj) Then
                            Call TirarItemAlPiso(UserList(indexS).Pos, MiObj)
                        End If
                        
                        UserList(indexS).Senda = "Grumete"
                        UserList(indexS).flags.GradoSenda = 1
                        Call SaveUser(indexS, CharPath & UCase$(UserList(indexS).Name) & ".chr")
                        Exit Sub
                    End If
                Case 1
                    If Criminal(indexS) Then
                        
                        UserList(indexS).Stats.MinAGU = UserList(indexS).Stats.MinAGU + (0.5 * UserList(indexS).Stats.MinAGU)
                                        
                        MiObj.Amount = 1
                        MiObj.ObjIndex = 1451 'galeon de guerra
                        If Not MeterItemEnInventario(indexS, MiObj) Then
                            Call TirarItemAlPiso(UserList(indexS).Pos, MiObj)
                        End If
                        
                        MiObj.Amount = 1
                        MiObj.ObjIndex = 1077 'arco de melkor
                        If Not MeterItemEnInventario(indexS, MiObj) Then
                            Call TirarItemAlPiso(UserList(indexS).Pos, MiObj)
                        End If
                                        
                        UserList(indexS).Senda = "Bribón"
                        UserList(indexS).flags.GradoSenda = 2
                        Call SaveUser(indexS, CharPath & UCase$(UserList(indexS).Name) & ".chr")
                        Exit Sub
                    Else
                        UserList(indexS).Stats.UserAtributos(Carisma) = UserList(indexS).Stats.UserAtributos(Carisma) + 2
                        UserList(indexS).Stats.UserAtributosBackUP(Carisma) = UserList(indexS).Stats.UserAtributosBackUP(Carisma) + 2
                                               
                        MiObj.Amount = 1
                        MiObj.ObjIndex = 1451 'galeon de guerra
                        If Not MeterItemEnInventario(indexS, MiObj) Then
                            Call TirarItemAlPiso(UserList(indexS).Pos, MiObj)
                        End If
                        
                        MiObj.Amount = 1
                        MiObj.ObjIndex = 1076 'arco de tulkas
                        If Not MeterItemEnInventario(indexS, MiObj) Then
                            Call TirarItemAlPiso(UserList(indexS).Pos, MiObj)
                        End If
                        
                        UserList(indexS).Senda = "Almirante"
                        UserList(indexS).flags.GradoSenda = 2
                        Call SaveUser(indexS, CharPath & UCase$(UserList(indexS).Name) & ".chr")
                        Exit Sub
                    End If
                Case 2
                    If Criminal(indexS) Then
                        UserList(indexS).Stats.UserAtributos(Carisma) = UserList(indexS).Stats.UserAtributos(Carisma) + 2
                        UserList(indexS).Stats.UserAtributosBackUP(Carisma) = UserList(indexS).Stats.UserAtributosBackUP(Carisma) + 2
                        
                        MiObj.Amount = 1
                        MiObj.ObjIndex = 1072 'espada malefica
                        If Not MeterItemEnInventario(indexS, MiObj) Then
                            Call TirarItemAlPiso(UserList(indexS).Pos, MiObj)
                        End If
                        
                        MiObj.Amount = 1
                        MiObj.ObjIndex = 586 'capa élfica
                        If Not MeterItemEnInventario(indexS, MiObj) Then
                            Call TirarItemAlPiso(UserList(indexS).Pos, MiObj)
                        End If
                        
                        UserList(indexS).Senda = "Pirata"
                        UserList(indexS).flags.GradoSenda = 3
                        Call SaveUser(indexS, CharPath & UCase$(UserList(indexS).Name) & ".chr")
                        Exit Sub
                    Else
                        
                        MiObj.Amount = 1
                        MiObj.ObjIndex = 1071 'espada sagrada
                        If Not MeterItemEnInventario(indexS, MiObj) Then
                            Call TirarItemAlPiso(UserList(indexS).Pos, MiObj)
                        End If
                        
                        MiObj.Amount = 1
                        MiObj.ObjIndex = 1067 'daga sagrada
                        If Not MeterItemEnInventario(indexS, MiObj) Then
                            Call TirarItemAlPiso(UserList(indexS).Pos, MiObj)
                        End If
                        
                        MiObj.Amount = 1
                        MiObj.ObjIndex = 586 'capa élfica
                        If Not MeterItemEnInventario(indexS, MiObj) Then
                            Call TirarItemAlPiso(UserList(indexS).Pos, MiObj)
                        End If
                        
                        UserList(indexS).Senda = "Comodoro"
                        UserList(indexS).flags.GradoSenda = 3
                        Call SaveUser(indexS, CharPath & UCase$(UserList(indexS).Name) & ".chr")
                        Exit Sub
                    End If
            End Select
        
    End Select
    
End Sub

Public Function VerMes(ByVal NumMes As Integer) As String

    Select Case NumMes
        Case 1:
            VerMes = "Narvinyé"
        Case 2:
            VerMes = "Nénimë"
        Case 3:
            VerMes = "Súlimë"
        Case 4:
            VerMes = "Viressë"
        Case 5:
            VerMes = "Lótessë"
        Case 6:
            VerMes = "Nárië"
        Case 7:
            VerMes = "Cermië"
        Case 8:
            VerMes = "Urimë"
        Case 9:
            VerMes = "Yavannië"
        Case 10:
            VerMes = "Narquelië"
        Case 11:
            VerMes = "Hísimë"
        Case 12:
            VerMes = "Ringarë"
    End Select

End Function

Function CrearFrase(Pregunta As Integer) As String
    
    'PREGUNTAS
    Select Case Pregunta
        Case 1:
CrearFrase = "¿Desde qué ciudad se puede acceder a las catacumbas?"

Case 2:
CrearFrase = "Morada del Señor Oscuro"

Case 3:
CrearFrase = "Río que separa la Tierra Media"

Case 4:
CrearFrase = "Número del mapa de la prisión en ArgOnath"

Case 5:
CrearFrase = "Río más importante de la Comarca"

Case 6:
CrearFrase = "Capital del Reino de Gondor (sin espacios)"

Case 7:
CrearFrase = "¿En qué ciudad encontraremos una feria?"

Case 8:
CrearFrase = "Ciudad más importante de Rohan"

Case 9:
CrearFrase = "¿Cuántos tipos de dragones hay en ArgOnath?"

Case 10:
CrearFrase = "¿Con qué otro nombre se conoce también la Ciudad del Lago?"

Case 11:
CrearFrase = "Gran Rey de los Elfos Vanyar"

Case 12:
CrearFrase = "¿Qué era Khamûl?"

Case 13:
CrearFrase = "¿A manos de quién murió Saruman?"

Case 14:
CrearFrase = "Progenitora de Ella Laraña"

Case 15:
CrearFrase = "Padre de las criaturas conocidas como licántropos"

Case 16:
CrearFrase = "Dama de las sombras"

Case 17:
CrearFrase = "¿Qué nombre recibe el corcel que monta Aragorn?"

Case 18:
CrearFrase = "¿Quién mató a Smaug el Dragón?"

Case 19:
CrearFrase = "¿De dónde surgieron los Urulóki?"

Case 20:
CrearFrase = "¿Qué otro monstruo surgió de las profundidades a la vez que el balrog de Moria?"

Case 21:
CrearFrase = "Padre de Elfwine"

Case 22:
CrearFrase = "¿Con quién se casó Éowyn?"

Case 23:
CrearFrase = "¿Cómo se hizo llamar Éowyn para cabalgar con los Rohirrim en la batalla de los campos de Pelennor?"

Case 24:
CrearFrase = "¿A qué rama de los elfos pertenece Legolas?"

Case 25:
CrearFrase = "Hombre que se convertía en oso"

Case 26:
CrearFrase = "Nombre maia de Gandalf"

Case 27:
CrearFrase = "¿De quién aprendió Sauron la mayor parte de sus conocimientos?"

Case 28:
CrearFrase = "Mensajero de Manwë"

Case 29:
CrearFrase = "Hablando de lazos familiares: Lórien, Mandos y…"

Case 30:
CrearFrase = "Diosa Vala más amada por los elfos"

Case 31:
CrearFrase = "Los Argonath representan a dos importantísimos personajes de la historia de Gondor, que además fueron hermanos. ¿De quién eran hijos?"

Case 32:
CrearFrase = "Alatar, Saruman, Gandalf, Pallando y…"
 
Case 33:
CrearFrase = "Descendiente directa de Melian"

Case 34:
CrearFrase = "Nombre élfico de Eru"

Case 35:
CrearFrase = "Vala que dio vida a los enanos"

Case 36:
CrearFrase = "¿Dónde vive Manwë?"

Case 37:
CrearFrase = "¿Con qué otro nombre es conocido Mandos? (una sola palabra)"

Case 38:
CrearFrase = "Lengua hablada por los Elfos Grises"

Case 39:
CrearFrase = "¿Qué Vala es el Señor de las Aguas?"

Case 40:
CrearFrase = "Primogénito de Denethor II"

Case 41:
CrearFrase = "Nombre que reciben los Jinetes de Rohan"

Case 42:
CrearFrase = "¿Con qué otro nombre se conoce a los hobbits?"

Case 43:
CrearFrase = "Padre de Isildur"

Case 44:
CrearFrase = "¿Cómo se llama el corcel que monta Gandalf? (una sola palabra)"

Case 45:
CrearFrase = "Decimoséptimo rey de Rohan"

Case 46:
CrearFrase = "¿Qué es lo que hace enloquecer a Denethor?"

Case 47:
CrearFrase = "Padre de Legolas"

Case 48:
CrearFrase = "¿Quién enuncia la frase: Por el Rey y la Tierra?"

Case 49:
CrearFrase = "Nombre de montaraz de Aragorn"

Case 50:
CrearFrase = "¿Quién forjó el Anillo Único?"

Case 51:
CrearFrase = "¿Con qué otro nombre se conoce a Bárbol?"

Case 52:
CrearFrase = "¿Cuántos anillos se les dio a los enanos?"

Case 53:
CrearFrase = "Lugar de procedencia de los padres de Théoden"

Case 54:
CrearFrase = "En élfico, señora de las estrellas"

Case 55:
CrearFrase = "¿En qué año de la Tercera Edad nació el Rey Théoden?"

Case 56:
CrearFrase = "Nombre genérico con el que se conoce a los magos maiar que llegaron a la Tierra Media después del primer milenio de la Tercera Edad"

Case 57:
CrearFrase = "Vala que descubrió a los elfos"

Case 58:
CrearFrase = "¿Qué parentesco une a Galadriel y a Elrond?"

Case 59:
CrearFrase = "Nombre en sindarin de Elwë"

Case 60:
CrearFrase = "¿Qué Vala creó a los ents?"

Case 61:
CrearFrase = "Lengua hablada por los Altos Elfos"

Case 62:
CrearFrase = "Nombre de Aragorn al convertirse en rey"

Case 63:
CrearFrase = "Nombre en élfico para denominar el océano que rodeaba los continentes de Arda"

Case 64:
CrearFrase = "Creador de los palantir"

Case 65:
CrearFrase = "Rey elfo escogido por los Valar para guiar a sus gentes en el GranViaje"

Case 66:
CrearFrase = "¿En qué se convirtió la última flor del Árbol de Plata de Valinor?"

Case 67:
CrearFrase = "Lengua común hablada por los hombres"

Case 68:
CrearFrase = "Continente al que se dirigieron los Valar tras la destrucción de las Grandes Lámparas"

Case 69:
CrearFrase = "Nombre de la capital de los elfos vanyar y noldor"

Case 70:
CrearFrase = "¿Quién acabó con la Vida y la Luz de los Árboles de los Valar?"

Case 71:
CrearFrase = "¿Con qué nombre son más conocidas las gemas élficas mágicas?"

Case 72:
CrearFrase = "Los Pilares de los Reyes"

Case 73:
CrearFrase = "Señor de los Balrog"

Case 74:
CrearFrase = "¿De dónde proceden los dúnedain?"

Case 75:
CrearFrase = "Sabia mujer de Minas Tirith sin cuyos conocimientos la recuperación de Faramir no habría sido posible"

Case 76:
CrearFrase = "Raza de Tom Bombadil"

Case 77:
CrearFrase = "¿En qué mes comenzó la Guerra del Anillo?"

Case 78:
CrearFrase = "Tierra de Celeborn y Galadriel"

Case 79:
CrearFrase = "¿En qué año se fundó la Comarca?"

Case 80:
CrearFrase = "¿Qué otro nombre recibe la Torre de Sauron?"

Case 81:
CrearFrase = "¿Qué personaje era también conocido como Envinyatar?"

Case 82:
CrearFrase = "¿Quién fue el fundador de Rohan?"

Case 83:
CrearFrase = "¿En qué año nació Éowyn?"

Case 84:
CrearFrase = "Padre del último rey de Gondor"

Case 85:
CrearFrase = "Preciado metal hallado por los enanos en las minas de Khazad-dûm"

Case 86:
CrearFrase = "Medio elfo cuyo nombre significa: amante del mar"

Case 87:
CrearFrase = "¿Cómo se dice hoja en Quenya?"

Case 88:
CrearFrase = "¿Cómo llaman los elfos al verano?"

Case 89:
CrearFrase = "Hermano menor de Thingol"

Case 90:
CrearFrase = "Río que separa el reino de Doriath"

Case 91:
CrearFrase = "¿Cómo se denominan los Rohirrim en su propia lengua?"

Case 92:
CrearFrase = "¿Cuántos palantir trajo Elendil a la Tierra Media?"

Case 93:
CrearFrase = "¿Qué significa Ainur?"

Case 94:
CrearFrase = "Antigua y noble lengua de los Altos Elfos"

Case 95:
CrearFrase = "Nombre de Varda en la Tierra Media"

Case 96:
CrearFrase = "Nombre del Árbol a partir del cual se creó la Luna"

Case 97:
CrearFrase = "Personaje conocido como: el Elfo Oscuro"

Case 98:
CrearFrase = "Alatar y Pallando son conocidos también como los Magos…"

Case 99:
CrearFrase = "¿A qué Valar se conoce también como Kementári?"

Case 100:
CrearFrase = "Nombre de Gandalf en el sur de la Tierra Media"

Case 101:
CrearFrase = "Nombre que recibía la Luna de Valinor por los Vanyar"

Case 102:
CrearFrase = "¿Con qué otro nombre se conoce la Montaña Solitaria?"

Case 103:
CrearFrase = "Espada a partir de la cual se forjó Andúril, la Llama del Oeste"

Case 104:
CrearFrase = "Señor de Rivendell"

Case 105:
CrearFrase = "Pastores de árboles"

Case 106:
CrearFrase = "Fortaleza de Saruman"

Case 107:
CrearFrase = "El Padre de Todo"

Case 108:
CrearFrase = "Primera fortaleza de Melkor"

Case 109:
CrearFrase = "Antiguos enemigos de los habitantes de Gondor y aliados de Sauron en la Guerra del Anillo"

Case 110:
CrearFrase = "Vala también conocido con el nombre de Tauron"

Case 111:
CrearFrase = "Antiguo reino de los Valar, anterior incluso a la Edad de los Árboles"

Case 112:
CrearFrase = "Perro lobo de los Valar"

Case 113:
CrearFrase = "Lengua hablada por los enanos"

Case 114:
CrearFrase = "Sobrenombre en sindarin para la Reina de las Estrellas"

Case 115:
CrearFrase = "¿Con qué otro nombre se conoce también el Monte del Destino?"

Case 116:
CrearFrase = "Nombre que dan los elfos a Isengard"

Case 117:
CrearFrase = "¿Cómo llamaron los elfos a los hombres en el momento del nacimiento de su raza?"

Case 118:
CrearFrase = "¿Con qué otro nombre se conoce a Gollum?"

Case 119:
CrearFrase = "¿Qué es lo que se conoce como el Don de los Hombres?"

Case 120:
CrearFrase = "Apellido o sobrenombre de Arwen, hija de Elrond"

Case 121:
CrearFrase = "Antigua capital de Gondor"

Case 122:
CrearFrase = "¿Qué nombre tienen las cataratas por las que cae Boromir ya muerto?"

Case 123:
CrearFrase = "¿A través de qué humano habló el Vala Ulmo?"

Case 124:
CrearFrase = "Otro nombre del Monte del Destino"

Case 125:
CrearFrase = "¿Qué mar hay en Mordor?"

Case 126:
CrearFrase = "Aparte de Isildur, ¿quién más está representado en los Argonath?"

Case 127:
CrearFrase = "Nombre de la madre de Bilbo Bolsón"

Case 128:
CrearFrase = "¿Con qué otro nombre se conocía a la espada Dardo?"

Case 129:
CrearFrase = "¿Cual de los cuatro hobbits es el más viejo de los de la Compañía del Anillo?"

Case 130:
CrearFrase = "Nombre del padre de Frodo"

Case 131:
CrearFrase = "¿Cómo murieron los padres de Frodo?"

Case 132:
CrearFrase = "¿Quién sucedió al Rey Elessar en el trono de Gondor?"

Case 133:
CrearFrase = "¿Qué nombre recibe el anillo que al finalizar la Tercera Edad es probablemente el objeto más antiguo de la Tierra Media?"

Case 134:
CrearFrase = "¿Quién le dijo a Aragorn que era el heredero de Isildur?"

Case 135:
CrearFrase = "¿Qué planta es la única que crece en Mordor?"

Case 136:
CrearFrase = "Otro nombre para los Nazgûl (1 palabra)"

Case 137:
CrearFrase = "Orientales rechazados hacía la Ciénaga de los Muertos en el siglo XX de la tercera edad"

Case 138:
CrearFrase = "Leyenda hobbit que puede referirse a la caída de Númenor"

Case 139:
CrearFrase = "Aparte de la raza orca, ¿qué otra raza es la mezcla de los Medio Orco?"

Case 140:
CrearFrase = "Otro nombre de los Uruk Hai (1 palabra)"

Case 141:
CrearFrase = "Árboles más hermosos de Ithilien"

Case 142:
CrearFrase = "Nombre de los orcos en la lengua negra"

Case 143:
CrearFrase = "¿Quién enseñó a los elfos teleri a construir barcos?"

Case 144:
CrearFrase = "Otro nombre de los olifantes"

Case 145:
CrearFrase = "Nombre dado a los elfos que se quedaron en Nan Elmoth buscando a Elwë que significa 'los abandonados'"

Case 146:
CrearFrase = "¿Cómo llamaron los hombres a Imladris?"

Case 147:
CrearFrase = "Elfos que se quedaron en la Tierra Media cuyo nombre significa los 'renuentes'"

Case 148:
CrearFrase = "Torre de Ingwë (sin espacios)"

Case 149:
CrearFrase = "Nombre con el cual se conocía a los dragones creados por Morgoth en sus orígenes"

Case 150:
CrearFrase = "Año en el que Gondor alcanza su máximo esplendor"

Case 151:
CrearFrase = "¿En qué año de la tercera edad Smaug invade Erebor?"

Case 152:
CrearFrase = "¿Qué temen los Tumularios?"

Case 153:
CrearFrase = "Noldo de estirpe más noble que quedaba en la Tierra Media en la tercera edad"

Case 154:
CrearFrase = "¿Quién forjó los anillos de poder?"

Case 155:
CrearFrase = "Dragón de frío más famoso"

Case 156:
CrearFrase = "Otro nombre que se les da a los Balrogs"

Case 157:
CrearFrase = "Nombre que dan los elfos a los licántropos"

Case 158:
CrearFrase = "Nombre que dan los woses a los orcos"

Case 159:
CrearFrase = "¿De qué caballo descendían los mearas?"

Case 160:
CrearFrase = "Nombre que dieron los elfos a los Trolls en un principio"

Case 161:
CrearFrase = "Pájaro del que se habla mucho en las canciones y leyendas de los elfos"

Case 162:
CrearFrase = "Nombre sindarin de Orome"

Case 163:
CrearFrase = "Insecto de Mordor"

Case 164:
CrearFrase = "¿De qué colocó Varda la silueta en los cielos como una constelación?"

Case 165:
CrearFrase = "¿De quién es la frase: '¡Todos me amarán y desesperarán!'?"

Case 166:
CrearFrase = "¿Cómo se dice continente en Alto Elfo?"

Case 167:
CrearFrase = "Principal ciudad del reino que fundó y gobernó directamente Elendil"

Case 168:
CrearFrase = "¿Dónde nació el tercer hijo de Isildur? (sin espacios)"

Case 169:
CrearFrase = "¿Qué anillo le entrega Aragorn a Arwen al comprometerse?"

Case 170:
CrearFrase = "¿En qué año de la tercera edad nacieron los hijos gemelos de Elrond?"

Case 171:
CrearFrase = "¿En qué año mató Smeagol a Deagol?"

Case 172:
CrearFrase = "¿En qué año de la tercera edad parte Celebrían de la Tierra Media?"

Case 173:
CrearFrase = "Nombre que adopta Aragorn para servir a Thengel"

Case 174:
CrearFrase = "Cuarto rey de Rohan"

Case 175:
CrearFrase = "¿Qué Senescal de Gondor no tuvo hijos y fue sucedido por el nieto de su hermana?"

Case 176:
CrearFrase = "¿Cuántos años governó Egalmoth como Senescal de Gondor?"

Case 177:
CrearFrase = "Sobrino de Helm que recuperó Edoras"

Case 178:
CrearFrase = "Año en que parte Frodo hacá tierras imperecederas"

Case 179:
CrearFrase = "¿En qué región se encuentran los puertos fundados por Círdan?"

Case 180:
CrearFrase = "Elfos que vivieron en las costas de Beleriand en la Primerda Edad del Sol"

Case 181:
CrearFrase = "¿En qué año muere el hermano de Elrond?"

Case 182:
CrearFrase = "¿Quién reconstruye la Torre Blanca de Minas Tirith?"

Case 183:
CrearFrase = "¿Quién lleva los fragmentos de Narsil a Rivendell?"

Case 184:
CrearFrase = "Última ciudad del reino de Arnor"

Case 185:
CrearFrase = "¿Cuál es el Anilo Blanco?"

Case 186:
CrearFrase = "¿Qué palabra provoca pánico a los Nazgûl?"

Case 187:
CrearFrase = "Poder común a todos los Anillos de Poder"

Case 188:
CrearFrase = "¿Qué creó Eol?"

Case 189:
CrearFrase = "¿Dónde encerró Elwë a su hija?"

Case 190:
CrearFrase = "Arco de Beleg"

Case 191:
CrearFrase = "Primera morada de los Valar en Arda"

Case 192:
CrearFrase = "Constelación formada por Varda"

Case 193:
CrearFrase = "¿Qué armas usaba Tulkas?"

Case 194:
CrearFrase = "¿A quién salvó Ulmo de la ira de Ossë?"

Case 195:
CrearFrase = "Parentesco entre Rian y Morwen"

Case 196:
CrearFrase = "¿Qué era la madre de Feanor?"

Case 197:
CrearFrase = "¿Quién era 'el Bendecido'?"

Case 198:
CrearFrase = "¿Dónde se guardan los archivos de los mapas y descripciones de Númenor aparte de en Gondor?"

Case 199:
CrearFrase = "¿Qué elfos tuvieron más relación con los Valar?"

Case 200:
CrearFrase = "¿Qué figura geométrica parecía Númenor?"

Case 201:
CrearFrase = "Tierras del Sureste de Númenor"

Case 202:
CrearFrase = "Región más importante de Númenor"

Case 203:
CrearFrase = "¿En qué valle se enterraba a los Reyes y a las Reinas de Númenor?"

Case 204:
CrearFrase = "Monte donde vivían muchas Águilas"

Case 205:
CrearFrase = "¿Qué era lo primero que daba la bienvenida a los barcos que llegaban a Númenor?"

Case 206:
CrearFrase = "¿Quienes enseñaron a los numeroneanos a forjar hierro y cobre?"

Case 207:
CrearFrase = "Herencia de familia de los Reyes de Númenor que antes había pertenecido a un Rey elfo de Doriath"

Case 208:
CrearFrase = "¿Quién odiaba a Beleg y traicionó a Turin?"

Case 209:
CrearFrase = "¿Con qué nombre renombró Turin su escondite cerca del río Teiglin?"

Case 210:
CrearFrase = "Puerto más grande de Númenor"

Case 211:
CrearFrase = "La más hermosa de toda Arda"

Case 212:
CrearFrase = "¿Quién mató a 'El Oriental'?"

Case 213:
CrearFrase = "Formación militar defensiva usada por Isildur"

Case 214:
CrearFrase = "¿Quién privó por primera vez a Sauron de su cuerpo?"

Case 215:
CrearFrase = "Hombre conocido como el Guerrero más poderoso de los Hombres Mortales"

Case 216:
CrearFrase = "Región donde se encuentran las estrellas"

Case 217:
CrearFrase = "¿Cómo se llamaba la Tierra de la Sombra del Horror?"

Case 218:
CrearFrase = "¿Quién fue el primer eldar muerto?"

Case 219:
CrearFrase = "La Maldición de Mandos cae sobre los que sigen a ..."

Case 220:
CrearFrase = "¿Quién juzgaba a los Elfos tras su muerte?"

Case 221:
CrearFrase = "¿Quién restauraba los cuerpos de los elfos muertos?"

Case 222:
CrearFrase = "¿Quién fue el único mortal en resucitar?"

Case 223:
CrearFrase = "¿Quién cantó la canción más conmovedora de las compuestas en ARDA?"

End Select
    
End Function

Function ResolverFrase(Respuesta As Integer) As String
    
    'RESPUESTAS
    Select Case Respuesta
        Case 1:
ResolverFrase = "HOBBITON"

Case 2:
ResolverFrase = "MORDOR"

Case 3:
ResolverFrase = "ANDUIN"

Case 4:
ResolverFrase = "66"

Case 5:
ResolverFrase = "BRANDIVINO"

Case 6:
ResolverFrase = "MINASTIRITH"

Case 7:
ResolverFrase = "HOBBITON"

Case 8:
ResolverFrase = "EDORAS"

Case 9:
ResolverFrase = "5"

Case 10:
ResolverFrase = "ESGAROTH"

Case 11:
ResolverFrase = "INGWE"

Case 12:
ResolverFrase = "NAZGUL"

Case 13:
ResolverFrase = "GRIMA"

Case 14:
ResolverFrase = "UNGOLIANT"

Case 15:
ResolverFrase = "DRAUGLUIN"

Case 16:
ResolverFrase = "THURINGWETHIL"

Case 17:
ResolverFrase = "ROHERYN"

Case 18:
ResolverFrase = "BARDO"

Case 19:
ResolverFrase = "ANGBAND"

Case 20:
ResolverFrase = "KRAKEN"

Case 21:
ResolverFrase = "EOMER"

Case 22:
ResolverFrase = "FARAMIR"

Case 23:
ResolverFrase = "DERNHELM"

Case 24:
ResolverFrase = "SILVANOS"

Case 25:
ResolverFrase = "BEORN"

Case 26:
ResolverFrase = "OLORIN"

Case 27:
ResolverFrase = "MORGOTH"

Case 28:
ResolverFrase = "EONWE"

Case 29:
ResolverFrase = "NIENNA"

Case 30:
ResolverFrase = "VARDA"

Case 31:
ResolverFrase = "ELENDIL"

Case 32:
ResolverFrase = "RADAGAST"

Case 33:
ResolverFrase = "LUTHIEN"

Case 34:
ResolverFrase = "ILUVATAR"

Case 35:
ResolverFrase = "AULE"

Case 36:
ResolverFrase = "TANIQUETIL"

Case 37:
ResolverFrase = "NAMO"

Case 38:
ResolverFrase = "SINDARIN"

Case 39:
ResolverFrase = "ULMO"

Case 40:
ResolverFrase = "BOROMIR"

Case 41:
ResolverFrase = "ROHIRRIM"

Case 42:
ResolverFrase = "MEDIANOS"

Case 43:
ResolverFrase = "ELENDIL"

Case 44:
ResolverFrase = "SOMBRAGRIS"

Case 45:
ResolverFrase = "THEODEN"

Case 46:
ResolverFrase = "PALANTIR"

Case 47:
ResolverFrase = "THRANDUIL"

Case 48:
ResolverFrase = "EOMER"

Case 49:
ResolverFrase = "TRANCOS"

Case 50:
ResolverFrase = "SAURON"

Case 51:
ResolverFrase = "FANGORN"

Case 52:
ResolverFrase = "7"

Case 53:
ResolverFrase = "LOSSARNACH"

Case 54:
ResolverFrase = "ELENTARI"

Case 55:
ResolverFrase = "2948"

Case 56:
ResolverFrase = "ISTARI"

Case 57:
ResolverFrase = "OROME"

Case 58:
ResolverFrase = "SUEGRA"

Case 59:
ResolverFrase = "THINGOL"

Case 60:
ResolverFrase = "YAVANNA"

Case 61:
ResolverFrase = "QUENYA"

Case 62:
ResolverFrase = "ELESSAR"

Case 63:
ResolverFrase = "EKKAIA"

Case 64:
ResolverFrase = "FEANOR"

Case 65:
ResolverFrase = "FINWE"

Case 66:
ResolverFrase = "LUNA"

Case 67:
ResolverFrase = "OESTRON"

Case 68:
ResolverFrase = "AMAN"

Case 69:
ResolverFrase = "TIRION"

Case 70:
ResolverFrase = "UNGOLIANT"

Case 71:
ResolverFrase = "SILMARILS"

Case 72:
ResolverFrase = "ARGONATH"

Case 73:
ResolverFrase = "GOTHMOG"

Case 74:
ResolverFrase = "NUMENOR"

Case 75:
ResolverFrase = "IORETH"

Case 76:
ResolverFrase = "DESCONOCIDA"

Case 77:
ResolverFrase = "JUNIO"

Case 78:
ResolverFrase = "LORIEN"

Case 79:
ResolverFrase = "1601"

Case 80:
ResolverFrase = "BARAD-DUR"

Case 81:
ResolverFrase = "ARAGORN"

Case 82:
ResolverFrase = "EORL"

Case 83:
ResolverFrase = "2995"

Case 84:
ResolverFrase = "EARNIL"

Case 85:
ResolverFrase = "MITHRIL"

Case 86:
ResolverFrase = "EARENDIL"

Case 87:
ResolverFrase = "LASSE"

Case 88:
ResolverFrase = "LAER"

Case 89:
ResolverFrase = "ELMO"

Case 90:
ResolverFrase = "ESGALDUIN"

Case 91:
ResolverFrase = "EORLINGAS"

Case 92:
ResolverFrase = "7"

Case 93:
ResolverFrase = "SAGRADOS"

Case 94:
ResolverFrase = "QUENYA"

Case 95:
ResolverFrase = "ELBERETH"

Case 96:
ResolverFrase = "TELPERION"

Case 97:
ResolverFrase = "EOL"

Case 98:
ResolverFrase = "AZULES"

Case 99:
ResolverFrase = "YAVANNA"

Case 100:
ResolverFrase = "INCANUS"

Case 101:
ResolverFrase = "ISIL"

Case 102:
ResolverFrase = "EREBOR"

Case 103:
ResolverFrase = "NARSIL"

Case 104:
ResolverFrase = "ELROND"

Case 105:
ResolverFrase = "ENTS"

Case 106:
ResolverFrase = "ORTHANC"

Case 107:
ResolverFrase = "ILUVATAR"

Case 108:
ResolverFrase = "UTUMNO"

Case 109:
ResolverFrase = "HARADRIM"

Case 110:
ResolverFrase = "OROME"

Case 111:
ResolverFrase = "ALMAREN"

Case 112:
ResolverFrase = "HUAN"

Case 113:
ResolverFrase = "KHUZDUL"

Case 114:
ResolverFrase = "GILTHONIEL"

Case 115:
ResolverFrase = "ORODRUIN"

Case 116:
ResolverFrase = "ANGRENOST"

Case 117:
ResolverFrase = "ENGWAR"

Case 118:
ResolverFrase = "SMEAGOL"

Case 119:
ResolverFrase = "MUERTE"

Case 120:
ResolverFrase = "UNDOMIEL"

Case 121:
ResolverFrase = "OSGILIATH"

Case 122:
ResolverFrase = "RAUROS"

Case 123:
ResolverFrase = "TUOR"

Case 124:
ResolverFrase = "ORODRUIN"

Case 125:
ResolverFrase = "NURNEN"

Case 126:
ResolverFrase = "ANARION"

Case 127:
ResolverFrase = "BELLADONNA"

Case 128:
ResolverFrase = "AGUIJON"

Case 129:
ResolverFrase = "FRODO"

Case 130:
ResolverFrase = "DROGO"

Case 131:
ResolverFrase = "AHOGADOS"

Case 132:
ResolverFrase = "ELDARION"

Case 133:
ResolverFrase = "BARAHIR"

Case 134:
ResolverFrase = "ELROND"

Case 135:
ResolverFrase = "ZARZA"

Case 136:
ResolverFrase = "ULAIRI"

Case 137:
ResolverFrase = "AURIGAS"

Case 138:
ResolverFrase = "FASTITOCALON"

Case 139:
ResolverFrase = "DUNLEDINA"

Case 140:
ResolverFrase = "HOBTRASGOS"

Case 141:
ResolverFrase = "CULUMALDA"

Case 142:
ResolverFrase = "SNAGA"

Case 143:
ResolverFrase = "OSSE"

Case 144:
ResolverFrase = "MUMAKIL"

Case 145:
ResolverFrase = "EGLATH"

Case 146:
ResolverFrase = "RIVENDELL"

Case 147:
ResolverFrase = "AVARI"

Case 148:
ResolverFrase = "MINDONELDALIEVA"

Case 149:
ResolverFrase = "GUSANOS"

Case 150:
ResolverFrase = "1050"

Case 151:
ResolverFrase = "2770"

Case 152:
ResolverFrase = "LUZ"

Case 153:
ResolverFrase = "GALADRIEL"

Case 154:
ResolverFrase = "CELEBRIMBOR"

Case 155:
ResolverFrase = "SCATHA"

Case 156:
ResolverFrase = "VALARAUKAR"

Case 157:
ResolverFrase = "GAURHOTH"

Case 158:
ResolverFrase = "GORGUN"

Case 159:
ResolverFrase = "NAHAR"

Case 160:
ResolverFrase = "TOROGS"

Case 161:
ResolverFrase = "TINUVIEL"

Case 162:
ResolverFrase = "ARAW"

Case 163:
ResolverFrase = "MOSCA"

Case 164:
ResolverFrase = "WILWARIN"

Case 165:
ResolverFrase = "GALADRIEL"

Case 166:
ResolverFrase = "DOR"

Case 167:
ResolverFrase = "ANNUMINAS"

Case 168:
ResolverFrase = "MINASITHIL"

Case 169:
ResolverFrase = "BARAHIR"

Case 170:
ResolverFrase = "130"

Case 171:
ResolverFrase = "2463"

Case 172:
ResolverFrase = "2510"

Case 173:
ResolverFrase = "THORONGIL"

Case 174:
ResolverFrase = "FREA"

Case 175:
ResolverFrase = "ECTHELION"

Case 176:
ResolverFrase = "45"

Case 177:
ResolverFrase = "FREALAF"

Case 178:
ResolverFrase = "3021"

Case 179:
ResolverFrase = "LINDON"

Case 180:
ResolverFrase = "FALATHRIM"

Case 181:
ResolverFrase = "442"

Case 182:
ResolverFrase = "ECTHELION"

Case 183:
ResolverFrase = "OHTAR"

Case 184:
ResolverFrase = "FORNOST"

Case 185:
ResolverFrase = "NENYA"

Case 186:
ResolverFrase = "ELBERETH"

Case 187:
ResolverFrase = "INMORTALIDAD"

Case 188:
ResolverFrase = "GALVORN"

Case 189:
ResolverFrase = "HIRILORN"

Case 190:
ResolverFrase = "BETHRONDING"

Case 191:
ResolverFrase = "ALMAREN"

Case 192:
ResolverFrase = "MENELMAKAR"

Case 193:
ResolverFrase = "MANOS"

Case 194:
ResolverFrase = "VORONWE"

Case 195:
ResolverFrase = "PRIMAS"

Case 196:
ResolverFrase = "BORDADORA"

Case 197:
ResolverFrase = "MANWE"

Case 198:
ResolverFrase = "IMLADRIS"

Case 199:
ResolverFrase = "VANYAR"

Case 200:
ResolverFrase = "PENTAGONO"

Case 201:
ResolverFrase = "HYARROSTAR"

Case 202:
ResolverFrase = "MITTALMAR"

Case 203:
ResolverFrase = "NOIRINAN"

Case 204:
ResolverFrase = "SORONTIL"

Case 205:
ResolverFrase = "AVES"

Case 206:
ResolverFrase = "NOLDOR"

Case 207:
ResolverFrase = "ARANRUTH"

Case 208:
ResolverFrase = "MIM"

Case 209:
ResolverFrase = "BAR-EN-DANWEDH"

Case 210:
ResolverFrase = "ROMENNA"

Case 211:
ResolverFrase = "LUTHIEN"

Case 212:
ResolverFrase = "TURIN"

Case 213:
ResolverFrase = "THANGAIL"

Case 214:
ResolverFrase = "ILUVATAR"

Case 215:
ResolverFrase = "HURIN"

Case 216:
ResolverFrase = "ILMEN"

Case 217:
ResolverFrase = "DOR-DAEDELOTH"

Case 218:
ResolverFrase = "MIRIEL"

Case 219:
ResolverFrase = "FEANOR"

Case 220:
ResolverFrase = "MANDOS"

Case 221:
ResolverFrase = "MANWE"

Case 222:
ResolverFrase = "BEREN"

Case 223:
ResolverFrase = "LUTHIEN"

    End Select
    
End Function

Sub Prediccion(ByVal Azar As Integer, ByVal UserIndex As Integer)
    Select Case Azar
            
                Case 1
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Si alguien te pide ayuda no le ignores, acude de inmediato." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                Case 2
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Para tener visiones premonitorias deberás encontrarte muy cerca de un fuego y escuchar su chisporroteo." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                Case 3
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Serás retado a un duelo en el que podrás mostrar tu habilidad y destreza con las armas y magia. Dejarás a tu adversario paralizado." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                Case 4
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Posees una gran magia interior, llegarás a ser un mago muy poderoso." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                Case 5
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Hoy es un buen día para hacer un viajecito por las aguas del río Anduin, pues las aguas están tranquilas." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                Case 6
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Tienes el signo de Virgo apoyándote, su luz te guiará en tu lucha por sobrevivir en estas tierras." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                Case 7
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Cuentas con un ángel que te va a cuidar, recibirás un regalo inesperado." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                Case 8
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Si andas por el bosque de Fangorn debes ser cuidadoso pues los árboles te vigilan de cerca. Posees un sexto sentido que te ayudará." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                Case 9
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Estás en un buen momento para las relaciones sociales, harás grandes amigos que te ayudarán en un futuro." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                Case 10
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Eres decidido y seguro pero muy dominante, esto provocará diferencias con otros ciudadanos." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                Case 11
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "¡Hoy es el día perfecto para cambiar tu imagen! Ve al sastre de Rivendell y cómprate un trajecito." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                Case 12
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Recibirás amenazas que te obligarán a tomar una decisión... ¡Sé valiente y bátete en duelo!" & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                Case 13
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Los actos de tus antepasados levantarán rumores por todos los rincones del mundo de Árgonath. Tendrás que defender tu honor." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                Case 14
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Tendrás ocasión de ayudar a uno de los ciudadanos que habita estas tierras. La última palabra es tuya, pero recuerda... no será la última vez que le veas y tus hechos te corresponderán." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                Case 15
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Los astros están en tu contra y el tiempo de buena racha se acaba, te verás obligado a pedir ayuda a aquél al que un día se la negaste." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                Case 16
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "¡Ni se te ocurra quedarte bajo cubierto cuando llueva! Los techos de las viejas casas se derrumbarán dejándote atrapado bajo los escombros." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                Case 17
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Es época de tempestad y no es seguro adentrarse en el mar. No obstante, si lo haces, nunca vayas solo." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                Case 18
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Vigila de cerca de tu enemigo, pues no perderá la ocasión de prenderte en una situación cercana." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                Case 19
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Conocerás a un ciudadano más débil que tú, le proporcionarás alimento y bebida mas no dejes que se aproveche." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                Case 20
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Viajarás a Hobbiton para revivir viejos tiempos con tus amigos." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                Case 21
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Podrías perder un objeto muy valioso por arriesgar demasiado. Ándate con cuidado." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                Case 22
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Te saldrán muchos amigos en poco tiempo. No dejes que te confundan, sólo quieren tu dinero." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                Case 23
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Deberás tener mucho cuidado si te acercas al Rey brujo, pues él está deseando encontrar una nueva víctima." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                Case 24
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Dirígete al feriante y juega al número 75, seguro que te traerá suerte." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                Case 25
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Hoy es tu día de suerte, aproxímate a la ruleta y erás bien recompensado." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                Case 26
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "La estela de Venus refleja tu buen humor y tú corresponderás a su efecto haciendo felices a los que te rodean." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                Case 27
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Conseguirás muy pronto eso que llevas tanto tiempo intentando encontrar. Ánimo." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                Case 28
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Vas a conocer a una persona que será muy significativa en tu vida, debes saber tratarla o la perderás." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                Case 29
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Existe un tesoro en esta región que sólo tú puedes encontrar. ¡Eres el elegido! Arriésgate." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                Case 30
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Puedo ver que tu futuro más próximo está marcado por el riesgo y la violencia. No impliques a tus seres queridos en tus disputas o lo lamentarás." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                Case 31
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Debes matar 60 lobos en los próximos 20 minutos, sus suaves pieles te servirán de amuleto." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                Case 32
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Los astros amenazan tu seguridad y esto favorecerá tu inquietud e indecisión, deberás pedir consejo a los Dioses." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                Case 33
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Has descubierto recientemente algo que guardas en secreto pero acabarás confesándolo todo. Hazlo voluntariamente y no lo lamentarás." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                Case 34
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Celebrarás un gran triunfo con tus amigos. Diviértete, pero no a costa de los demás." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                Case 35
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Hoy el amor llamará a tu puerta... así que... ¡¡cómprate una casa!!" & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                Case 36
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "El mago gris estará contento todo el día, aprovecha y estudia, pues podrías aprender grandes secretos." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                Case 37
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Hoy es un gran día para el amor. Si tienes pareja llevala a un lugar romántico y comprale algo caro." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                Case 38
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Los Valar están enfadados contigo, portate bien y colmalos de halagos cuando los veas." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                Case 39
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Vender madera puede ser tu única forma de ganarte la vida honradamente, no la desaproveches." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                Case Else
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "En este momento no puedo atenderle gracias por su solicitud." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                    Exit Sub
            End Select
            
End Sub

Sub Chismorrear(ByVal Chismorreo As Integer, ByVal UserIndex As Integer, ByVal Azar As Integer)

    Select Case Chismorreo
            Case 1 'Fuerza
                If UserList(Azar).Stats.UserAtributos(Fuerza) < UserList(UserIndex).Stats.UserAtributos(Fuerza) Then
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Me han dicho que " & UserList(Azar).Name & " es tan débil que no puede luchar ni contra las ratas." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                Else
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "He oído que " & UserList(Azar).Name & " es tan fuerte que mató a cinco golems con sus puños." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                End If
            Case 2 'Agilidad
                If UserList(Azar).Stats.UserAtributos(Agilidad) < UserList(UserIndex).Stats.UserAtributos(Agilidad) Then
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Ayer me dijeron que " & UserList(Azar).Name & " es tan patoso que no sabe ni sujetar una espada." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                Else
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Según tengo entendido, " & UserList(Azar).Name & " es tan ágil que se cuela por cualquier rincón." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                End If
            Case 3 'Carisma
                If UserList(Azar).Stats.UserAtributos(Carisma) < UserList(UserIndex).Stats.UserAtributos(Carisma) Then
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Sé que " & UserList(Azar).Name & " siempre pierde sus objetos cuando le atacan." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                Else
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Oí que " & UserList(Azar).Name & " es un gran líder carismático, nunca pierde su equipo y muchos le siguen." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                End If
            Case 4 'Constitución
                If UserList(Azar).Stats.UserAtributos(Constitucion) < UserList(UserIndex).Stats.UserAtributos(Constitucion) Then
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Creo que " & UserList(Azar).Name & " no te duraría ni dos asaltos." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                Else
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Cuidado con " & UserList(Azar).Name & ", me han dicho que lo aguanta todo. " & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                End If
            Case 5 'Inteligencia
                If UserList(Azar).Stats.UserAtributos(Inteligencia) < UserList(UserIndex).Stats.UserAtributos(Inteligencia) Then
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Para mi, " & UserList(Azar).Name & " tiene la inteligencia de un gusano." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                Else
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Ese tal " & UserList(Azar).Name & " es más astuto que un zorro." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                End If
            Case 6 'Suerte
                If UserList(Azar).Stats.UserSkills(Suerte) < UserList(UserIndex).Stats.UserSkills(Suerte) Then
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Estoy seguro de que " & UserList(Azar).Name & " no sería capaz de aguantar unos cuantos hechizos bien tirados." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                Else
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Para mí que " & UserList(Azar).Name & " resiste cualquier hechizo que puedan lanzarle." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                End If
            Case 7 'Tacticas
                If UserList(Azar).Stats.UserSkills(Tacticas) < UserList(UserIndex).Stats.UserSkills(Tacticas) Then
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Comentan que " & UserList(Azar).Name & " es un aventurero lamentable, recibe golpes cada dos por tres." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                Else
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Se dice que " & UserList(Azar).Name & " es un gran estratega y siempre escapa de los golpes más certeros." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                End If
            Case 8 'Nivel
                If UserList(Azar).Stats.ELV < UserList(UserIndex).Stats.ELV Then
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Querido amigo, " & UserList(Azar).Name & " es un principiante comparado contigo." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                Else
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Hazme caso, " & UserList(Azar).Name & " debería ser buen amigo tuyo, tiene mucho poder." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                End If
            Case 9 'Ciudadanos matados
                If UserList(Azar).Faccion.CiudadanosMatados = 0 Then
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Ese " & UserList(Azar).Name & " está libre de culpa, no ha tocado a un ciudadano en su vida." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                Else
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Cuidado con " & UserList(Azar).Name & " es un asesino y merece morir." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                End If
            Case 10 'Oro
                If (UserList(Azar).Stats.Banco + UserList(Azar).Stats.GLD) < (UserList(UserIndex).Stats.Banco + UserList(UserIndex).Stats.GLD) Then
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "El banquero comenta que " & UserList(Azar).Name & " casi no tiene dinero para afrontar sus gastos." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                Else
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Un buen amigo ahora sería " & UserList(Azar).Name & " porque creo que le sobra el dinero últimamente." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                End If
        End Select
        
End Sub

Sub Aprender(ByVal rdata As String, ByVal UserIndex As Integer)
    Dim Azar As Integer
    
    Select Case rdata
            Case "CURAR HERIDAS GRAVES"
            
                'Tiene pelas para este hechizo?
                If UserList(UserIndex).Stats.GLD < 5000 Then
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Necesito al menos 5000 monedas para poder enseñarte el camino de la magia." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                    Exit Sub
                End If
                
                Azar = RandomNumber(1, 4)
                If Azar = 1 Then
                    Call AgregarHechizoEstudiado(UserIndex, 5)
                Else
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "¡Joven insensato! Lo siento, he intendado enseñarte, pero por más que te explique parece que no aprendes nada." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                End If
                UserList(UserIndex).Stats.GLD = UserList(UserIndex).Stats.GLD - 5000
                
            Case "BALA DE ANGMAR"
            
                'Tiene pelas para este hechizo?
                If UserList(UserIndex).Stats.GLD < 2000 Then
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Necesito al menos 2000 monedas para poder enseñarte el camino de la magia." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                    Exit Sub
                End If
                
                Azar = RandomNumber(1, 4)
                If Azar = 1 Then
                    Call AgregarHechizoEstudiado(UserIndex, 8)
                Else
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "¡Joven insensato! Lo siento, he intendado enseñarte, pero por más que te explique parece que no aprendes nada." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                End If
                UserList(UserIndex).Stats.GLD = UserList(UserIndex).Stats.GLD - 2000
                
            Case "RESUCITAR"
            
                'Tiene pelas para este hechizo?
                If UserList(UserIndex).Stats.GLD < 2500 Then
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Necesito al menos 2500 monedas para poder enseñarte el camino de la magia." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                    Exit Sub
                End If
                
                Azar = RandomNumber(1, 4)
                If Azar = 1 Then
                    Call AgregarHechizoEstudiado(UserIndex, 11)
                Else
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "¡Joven insensato! Lo siento, he intendado enseñarte, pero por más que te explique parece que no aprendes nada." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                End If
                UserList(UserIndex).Stats.GLD = UserList(UserIndex).Stats.GLD - 2500
                
            Case "DESPARALIZAR"
            
                'Tiene pelas para este hechizo?
                If UserList(UserIndex).Stats.GLD < 2500 Then
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Necesito al menos 2500 monedas para poder enseñarte el camino de la magia." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                    Exit Sub
                End If
                
                Azar = RandomNumber(1, 4)
                If Azar = 1 Then
                    Call AgregarHechizoEstudiado(UserIndex, 10)
                Else
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "¡Joven insensato! Lo siento, he intendado enseñarte, pero por más que te explique parece que no aprendes nada." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                End If
                UserList(UserIndex).Stats.GLD = UserList(UserIndex).Stats.GLD - 2500
                
            Case "APOCALIPSIS"
            
                'Tiene pelas para este hechizo?
                If UserList(UserIndex).Stats.GLD < 150000 Then
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Necesito al menos 150000 monedas para poder enseñarte el camino de la magia." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                    Exit Sub
                End If
                
                Azar = RandomNumber(1, 4)
                If Azar = 1 Then
                    Call AgregarHechizoEstudiado(UserIndex, 25)
                Else
                    Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "¡Joven insensato! Lo siento, he intendado enseñarte, pero por más que te explique parece que no aprendes nada." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                End If
                UserList(UserIndex).Stats.GLD = UserList(UserIndex).Stats.GLD - 150000
                
            Case Else
                Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "No conozco el hechizo que deseas aprender, por favor escribe uno correcto." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
        End Select
        
End Sub


Sub AgregarHechizoEstudiado(ByVal UserIndex As Integer, ByVal hIndex As Integer)
Dim j As Integer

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
        Call SendData(ToIndex, UserIndex, 0, "||¡¡Has aprendido el hechizo!!" & FONTTYPE_INFO)
    End If
Else
    Call SendData(ToIndex, UserIndex, 0, "||Ya tienes ese hechizo." & FONTTYPE_INFO)
End If

End Sub


Function TienePalantir(ByVal UserIndex As Integer) As Boolean
Dim i As Integer
    
    For i = 1 To MAX_INVENTORY_SLOTS
        If UserList(UserIndex).Invent.Object(i).ObjIndex = 600 Then
            TienePalantir = True
            Exit Function
        End If
    Next i
    
End Function



'Esta funcion calcula el CRC de cada paquete que se
'envía al servidor.

Public Function GenCrC(ByVal Key As Long, ByVal sdData As String) As Long

End Function



Sub DarCuerpoYCabeza(UserBody As Integer, UserHead As Integer, Raza As String, Gen As String)

Select Case Gen
   Case "Hombre"
        Select Case Raza
        
                Case "Humano"
                    UserHead = CInt(RandomNumber(1, 13))
                    If UserHead > 13 Then UserHead = 13
                    UserBody = 1
                Case "Elfo"
                    UserHead = CInt(RandomNumber(1, 7)) + 100
                    If UserHead > 107 Then UserHead = 107
                    UserBody = 2
                Case "Orco"
                    UserHead = CInt(RandomNumber(1, 3)) + 200
                    If UserHead > 203 Then UserHead = 203
                    UserBody = 3
                Case "Enano"
                    UserHead = RandomNumber(1, 4) + 300
                    If UserHead > 304 Then UserHead = 304
                    UserBody = 52
                Case "Hobbit"
                    UserHead = RandomNumber(1, 3) + 400
                    If UserHead > 403 Then UserHead = 403
                    UserBody = 161
                Case "Uruk"
                    UserHead = RandomNumber(1, 4) + 600
                    If UserHead > 604 Then UserHead = 604
                    UserBody = 177
                Case "Dunedain"
                    UserHead = CInt(RandomNumber(1, 13))
                    If UserHead > 13 Then UserHead = 13
                    UserBody = 166
                Case "Medio Elfo"
                    UserHead = CInt(RandomNumber(1, 6)) + 800
                    If UserHead > 806 Then UserHead = 806
                    UserBody = 2
                Case "Elfo Oscuro"
                    UserHead = CInt(RandomNumber(1, 4)) + 700
                    If UserHead > 704 Then UserHead = 704
                    UserBody = 2
                Case Else
                    UserHead = 1
                    UserBody = 1
            
        End Select
   Case "Mujer"
        Select Case Raza
                Case "Humano"
                    UserHead = CInt(RandomNumber(1, 12)) + 69
                    If UserHead > 81 Then UserHead = 81
                    UserBody = 1
                Case "Elfo"
                    UserHead = CInt(RandomNumber(1, 6)) + 169
                    If UserHead > 175 Then UserHead = 175
                    UserBody = 2
                Case "Orco"
                    UserHead = CInt(RandomNumber(1, 3)) + 269
                    If UserHead > 272 Then UserHead = 272
                    UserBody = 3
                Case "Hobbit"
                    UserHead = RandomNumber(1, 5) + 469
                    If UserHead > 474 Then UserHead = 474
                    UserBody = 162
                Case "Uruk"
                    UserHead = RandomNumber(1, 4) + 600
                    If UserHead > 604 Then UserHead = 604
                    UserBody = 177
                Case "Enano"
                    UserHead = RandomNumber(1, 3) + 369
                    If UserHead > 372 Then UserHead = 372
                    UserBody = 52
                Case "Dunedain"
                    UserHead = CInt(RandomNumber(1, 12)) + 69
                    If UserHead > 81 Then UserHead = 81
                    UserBody = 166
                Case "Medio Elfo"
                    UserHead = CInt(RandomNumber(1, 4)) + 849
                    If UserHead > 853 Then UserHead = 853
                    UserBody = 2
                Case "Elfo Oscuro"
                    UserHead = CInt(RandomNumber(1, 4)) + 749
                    If UserHead > 753 Then UserHead = 753
                    UserBody = 2
                Case Else
                    UserHead = 70
                    UserBody = 1
        End Select
End Select

   
End Sub

Function AsciiValidos(ByVal cad As String) As Boolean
Dim car As Byte
Dim i As Integer

cad = LCase$(cad)

For i = 1 To Len(cad)
    car = Asc(Mid$(cad, i, 1))
    
    If (car < 97 Or car > 122) And (car <> 255) And (car <> 32) Then
        AsciiValidos = False
        Exit Function
    End If
    
Next i

AsciiValidos = True

End Function

Function Numeric(ByVal cad As String) As Boolean
Dim car As Byte
Dim i As Integer

cad = LCase$(cad)

For i = 1 To Len(cad)
    car = Asc(Mid$(cad, i, 1))
    
    If (car < 48 Or car > 57) Then
        Numeric = False
        Exit Function
    End If
    
Next i

Numeric = True

End Function


Function NombrePermitido(ByVal Nombre As String) As Boolean
Dim i As Integer

For i = 1 To UBound(ForbidenNames)
    If InStr(UCase$(Nombre), UCase$(ForbidenNames(i))) Then
            NombrePermitido = False
            Exit Function
    End If
Next i

NombrePermitido = True

End Function

Function ValidateAtrib(ByVal UserIndex As Integer) As Boolean
Dim LoopC As Integer

For LoopC = 1 To NUMATRIBUTOS
    If UserList(UserIndex).Stats.UserAtributos(LoopC) > 20 Or UserList(UserIndex).Stats.UserAtributos(LoopC) < 10 Then Exit Function
Next LoopC

ValidateAtrib = True

End Function

Function ValidateSkills(ByVal UserIndex As Integer) As Boolean

Dim LoopC As Integer

For LoopC = 1 To NUMSKILLS
    If UserList(UserIndex).Stats.UserSkills(LoopC) < 0 Then
        Exit Function
        If UserList(UserIndex).Stats.UserSkills(LoopC) > 100 Then UserList(UserIndex).Stats.UserSkills(LoopC) = 100
    End If
Next LoopC

ValidateSkills = True
    

End Function

Sub ConnectNewUser(UserIndex As Integer, Name As String, Password As String, Body As Integer, Head As Integer, UserRaza As String, UserSexo As String, UserClase As String, _
UA1 As String, UA2 As String, UA3 As String, UA4 As String, UA5 As String, _
US1 As String, US2 As String, US3 As String, US4 As String, US5 As String, _
US6 As String, US7 As String, US8 As String, US9 As String, US10 As String, _
US11 As String, US12 As String, US13 As String, US14 As String, US15 As String, _
US16 As String, US17 As String, US18 As String, US19 As String, US20 As String, _
US21 As String, UserEmail As String, Hogar As String)

If Not NombrePermitido(Name) Then
    Call SendData(ToIndex, UserIndex, 0, "ERREse nombre no está permitido. Para más información, lee el reglamento.")
    Exit Sub
End If

If Not AsciiValidos(Name) Then
    Call SendData(ToIndex, UserIndex, 0, "ERRNo están permitido caracteres especiales ni números en el nombre.")
    Exit Sub
End If

Dim LoopC As Integer
Dim totalskpts As Long
  
'¿Existe el personaje?
If FileExist(CharPath & UCase$(Name) & ".chr", vbNormal) = True Then
    Call SendData(ToIndex, UserIndex, 0, "ERRYa existe el personaje.")
    Exit Sub
End If

UserList(UserIndex).flags.Muerto = 0
UserList(UserIndex).flags.Escondido = 0

'Aitortxu
UserList(UserIndex).TSA = 0

UserList(UserIndex).Reputacion.AsesinoRep = 0
UserList(UserIndex).Reputacion.BandidoRep = 0
UserList(UserIndex).Reputacion.BurguesRep = 0
UserList(UserIndex).Reputacion.LadronesRep = 0
UserList(UserIndex).Reputacion.NobleRep = 1000
UserList(UserIndex).Reputacion.PlebeRep = 30

UserList(UserIndex).Reputacion.Promedio = 30 / 6


UserList(UserIndex).Name = Name
UserList(UserIndex).Clase = UserClase
UserList(UserIndex).Raza = UserRaza
UserList(UserIndex).Genero = UserSexo
UserList(UserIndex).Email = UserEmail
UserList(UserIndex).Hogar = Hogar
If UCase$(UserSexo) = "MUJER" Then
    UserList(UserIndex).ECivil = "Soltera"
Else
    UserList(UserIndex).ECivil = "Soltero"
End If
UserList(UserIndex).Senda = ""

UserList(UserIndex).Stats.UserAtributos(Fuerza) = Abs(CInt(UA1))
UserList(UserIndex).Stats.UserAtributos(Inteligencia) = Abs(CInt(UA2))
UserList(UserIndex).Stats.UserAtributos(Agilidad) = Abs(CInt(UA3))
UserList(UserIndex).Stats.UserAtributos(Carisma) = Abs(CInt(UA4))
UserList(UserIndex).Stats.UserAtributos(Constitucion) = Abs(CInt(UA5))

'%%%%%%%%%%%%% PREVENIR HACKEO DE LOS ATRIBUTOS %%%%%%%%%%%%%
If Not ValidateAtrib(UserIndex) Then
        Call SendData(ToIndex, UserIndex, 0, "ERRAtributos invalidos.")
        Exit Sub
End If
'%%%%%%%%%%%%% PREVENIR HACKEO DE LOS ATRIBUTOS %%%%%%%%%%%%%

Select Case UCase$(UserRaza)
    Case "HUMANO"
        UserList(UserIndex).Stats.UserAtributos(Fuerza) = UserList(UserIndex).Stats.UserAtributos(Fuerza) + 1
        UserList(UserIndex).Stats.UserAtributos(Constitucion) = UserList(UserIndex).Stats.UserAtributos(Constitucion) - 1
        UserList(UserIndex).Stats.UserAtributos(Agilidad) = UserList(UserIndex).Stats.UserAtributos(Agilidad) - 1
        UserList(UserIndex).Stats.UserAtributos(Inteligencia) = UserList(UserIndex).Stats.UserAtributos(Inteligencia) + 1
        'UserList(UserIndex).Stats.UserAtributos(Carisma) = UserList(UserIndex).Stats.UserAtributos(Carisma)
    Case "ELFO"
        UserList(UserIndex).Stats.UserAtributos(Fuerza) = UserList(UserIndex).Stats.UserAtributos(Fuerza) - 1
        UserList(UserIndex).Stats.UserAtributos(Constitucion) = UserList(UserIndex).Stats.UserAtributos(Constitucion) - 2
        UserList(UserIndex).Stats.UserAtributos(Agilidad) = UserList(UserIndex).Stats.UserAtributos(Agilidad) + 2
        UserList(UserIndex).Stats.UserAtributos(Inteligencia) = UserList(UserIndex).Stats.UserAtributos(Inteligencia) + 2
        UserList(UserIndex).Stats.UserAtributos(Carisma) = UserList(UserIndex).Stats.UserAtributos(Carisma) + 2
    Case "ORCO"
        UserList(UserIndex).Stats.UserAtributos(Fuerza) = UserList(UserIndex).Stats.UserAtributos(Fuerza) + 1
        'UserList(UserIndex).Stats.UserAtributos(Constitucion) = UserList(UserIndex).Stats.UserAtributos(Constitucion) - 1
        UserList(UserIndex).Stats.UserAtributos(Agilidad) = UserList(UserIndex).Stats.UserAtributos(Agilidad) + 1
        UserList(UserIndex).Stats.UserAtributos(Inteligencia) = UserList(UserIndex).Stats.UserAtributos(Inteligencia) - 2
        UserList(UserIndex).Stats.UserAtributos(Carisma) = UserList(UserIndex).Stats.UserAtributos(Carisma) - 2
    Case "ENANO"
        UserList(UserIndex).Stats.UserAtributos(Fuerza) = UserList(UserIndex).Stats.UserAtributos(Fuerza) + 3
        UserList(UserIndex).Stats.UserAtributos(Constitucion) = UserList(UserIndex).Stats.UserAtributos(Constitucion) + 2
        UserList(UserIndex).Stats.UserAtributos(Agilidad) = UserList(UserIndex).Stats.UserAtributos(Agilidad) - 2
        UserList(UserIndex).Stats.UserAtributos(Inteligencia) = UserList(UserIndex).Stats.UserAtributos(Inteligencia) - 3
        'UserList(UserIndex).Stats.UserAtributos(Carisma) = UserList(UserIndex).Stats.UserAtributos(Carisma) + 2
    Case "HOBBIT"
        UserList(UserIndex).Stats.UserAtributos(Fuerza) = UserList(UserIndex).Stats.UserAtributos(Fuerza) - 2
        UserList(UserIndex).Stats.UserAtributos(Constitucion) = UserList(UserIndex).Stats.UserAtributos(Constitucion) - 2
        UserList(UserIndex).Stats.UserAtributos(Agilidad) = UserList(UserIndex).Stats.UserAtributos(Agilidad) + 3
        UserList(UserIndex).Stats.UserAtributos(Inteligencia) = UserList(UserIndex).Stats.UserAtributos(Inteligencia) + 1
        UserList(UserIndex).Stats.UserAtributos(Carisma) = UserList(UserIndex).Stats.UserAtributos(Carisma) + 1
    Case "URUK"
        UserList(UserIndex).Stats.UserAtributos(Fuerza) = UserList(UserIndex).Stats.UserAtributos(Fuerza) + 2
        UserList(UserIndex).Stats.UserAtributos(Constitucion) = UserList(UserIndex).Stats.UserAtributos(Constitucion) + 2
        UserList(UserIndex).Stats.UserAtributos(Agilidad) = UserList(UserIndex).Stats.UserAtributos(Agilidad) - 2
        UserList(UserIndex).Stats.UserAtributos(Inteligencia) = UserList(UserIndex).Stats.UserAtributos(Inteligencia) - 2
        UserList(UserIndex).Stats.UserAtributos(Carisma) = UserList(UserIndex).Stats.UserAtributos(Carisma) - 1
    Case "DUNEDAIN"
        UserList(UserIndex).Stats.UserAtributos(Fuerza) = UserList(UserIndex).Stats.UserAtributos(Fuerza) + 2
        UserList(UserIndex).Stats.UserAtributos(Constitucion) = UserList(UserIndex).Stats.UserAtributos(Constitucion) + 1
        UserList(UserIndex).Stats.UserAtributos(Agilidad) = UserList(UserIndex).Stats.UserAtributos(Agilidad) - 1
        UserList(UserIndex).Stats.UserAtributos(Inteligencia) = UserList(UserIndex).Stats.UserAtributos(Inteligencia) - 1
        UserList(UserIndex).Stats.UserAtributos(Carisma) = UserList(UserIndex).Stats.UserAtributos(Carisma) + 1
    Case "MEDIO ELFO"
        'UserList(UserIndex).Stats.UserAtributos(Fuerza) = UserList(UserIndex).Stats.UserAtributos(Fuerza) - 1
        UserList(UserIndex).Stats.UserAtributos(Constitucion) = UserList(UserIndex).Stats.UserAtributos(Constitucion) - 1
        UserList(UserIndex).Stats.UserAtributos(Agilidad) = UserList(UserIndex).Stats.UserAtributos(Agilidad) + 1
        UserList(UserIndex).Stats.UserAtributos(Inteligencia) = UserList(UserIndex).Stats.UserAtributos(Inteligencia) + 2
        UserList(UserIndex).Stats.UserAtributos(Carisma) = UserList(UserIndex).Stats.UserAtributos(Carisma) + 2
    Case "ELFO OSCURO"
        UserList(UserIndex).Stats.UserAtributos(Fuerza) = UserList(UserIndex).Stats.UserAtributos(Fuerza) + 1
        UserList(UserIndex).Stats.UserAtributos(Constitucion) = UserList(UserIndex).Stats.UserAtributos(Constitucion) - 1
        UserList(UserIndex).Stats.UserAtributos(Agilidad) = UserList(UserIndex).Stats.UserAtributos(Agilidad) + 1
        UserList(UserIndex).Stats.UserAtributos(Inteligencia) = UserList(UserIndex).Stats.UserAtributos(Inteligencia) + 1
        'UserList(UserIndex).Stats.UserAtributos(Carisma) = UserList(UserIndex).Stats.UserAtributos(Carisma) - 2
End Select

Select Case UCase$(UserRaza)

    Case "HUMANO"
        Select Case UserList(UserIndex).Stats.UserAtributos(Fuerza)
            Case 1 To 14
                UserList(UserIndex).Stats.MaxPeso = 35000
            Case 15
                UserList(UserIndex).Stats.MaxPeso = 40000
            Case 16 To 20
                UserList(UserIndex).Stats.MaxPeso = 45000
            Case Else
                UserList(UserIndex).Stats.MaxPeso = 47000
        End Select
    Case "MEDIO ELFO"
        Select Case UserList(UserIndex).Stats.UserAtributos(Fuerza)
            Case 1 To 14
                UserList(UserIndex).Stats.MaxPeso = 40000
            Case 15
                UserList(UserIndex).Stats.MaxPeso = 45000
            Case 16 To 20
                UserList(UserIndex).Stats.MaxPeso = 50000
            Case Else
                UserList(UserIndex).Stats.MaxPeso = 52000
        End Select
    Case "ELFO OSCURO"
        Select Case UserList(UserIndex).Stats.UserAtributos(Fuerza)
            Case 1 To 14
                UserList(UserIndex).Stats.MaxPeso = 45000
            Case 15
                UserList(UserIndex).Stats.MaxPeso = 50000
            Case 16 To 20
                UserList(UserIndex).Stats.MaxPeso = 55000
            Case Else
                UserList(UserIndex).Stats.MaxPeso = 57000
        End Select
    Case "DUNEDAIN"
        Select Case UserList(UserIndex).Stats.UserAtributos(Fuerza)
            Case 1 To 14
                UserList(UserIndex).Stats.MaxPeso = 40000
            Case 15
                UserList(UserIndex).Stats.MaxPeso = 45000
            Case 16 To 20
                UserList(UserIndex).Stats.MaxPeso = 50000
            Case Else
                UserList(UserIndex).Stats.MaxPeso = 52000
        End Select
    Case "ENANO"
        Select Case UserList(UserIndex).Stats.UserAtributos(Fuerza)
            Case 1 To 14
                UserList(UserIndex).Stats.MaxPeso = 55000
            Case 15
                UserList(UserIndex).Stats.MaxPeso = 60000
            Case 16 To 20
                UserList(UserIndex).Stats.MaxPeso = 65000
            Case Else
                UserList(UserIndex).Stats.MaxPeso = 67000
        End Select
    Case "ORCO"
        Select Case UserList(UserIndex).Stats.UserAtributos(Fuerza)
            Case 1 To 14
                UserList(UserIndex).Stats.MaxPeso = 45000
            Case 15
                UserList(UserIndex).Stats.MaxPeso = 50000
            Case 16 To 20
                UserList(UserIndex).Stats.MaxPeso = 55000
            Case Else
                UserList(UserIndex).Stats.MaxPeso = 57000
        End Select
    Case "URUK"
        Select Case UserList(UserIndex).Stats.UserAtributos(Fuerza)
            Case 1 To 14
                UserList(UserIndex).Stats.MaxPeso = 50000
            Case 15
                UserList(UserIndex).Stats.MaxPeso = 55000
            Case 16 To 20
                UserList(UserIndex).Stats.MaxPeso = 60000
            Case Else
                UserList(UserIndex).Stats.MaxPeso = 62000
        End Select
    Case "ELFO"
        Select Case UserList(UserIndex).Stats.UserAtributos(Fuerza)
            Case 1 To 14
                UserList(UserIndex).Stats.MaxPeso = 35000
            Case 15
                UserList(UserIndex).Stats.MaxPeso = 40000
            Case 16 To 20
                UserList(UserIndex).Stats.MaxPeso = 45000
            Case Else
                UserList(UserIndex).Stats.MaxPeso = 47000
        End Select
    Case "HOBBIT"
        Select Case UserList(UserIndex).Stats.UserAtributos(Fuerza)
            Case 1 To 14
                UserList(UserIndex).Stats.MaxPeso = 50000
            Case 15
                UserList(UserIndex).Stats.MaxPeso = 55000
            Case 16 To 20
                UserList(UserIndex).Stats.MaxPeso = 60000
            Case Else
                UserList(UserIndex).Stats.MaxPeso = 62000
        End Select
        
    Case Else
        UserList(UserIndex).Stats.MaxPeso = 40000
End Select
UserList(UserIndex).Stats.MinPeso = 0
UserList(UserIndex).Stats.OrigMaxPeso = UserList(UserIndex).Stats.MaxPeso
UserList(UserIndex).Stats.Voto = ""

Call SendData(ToIndex, UserIndex, 0, "MAXPESO" & UserList(UserIndex).Stats.MaxPeso)
Call SendData(ToIndex, UserIndex, 0, "MINPESO" & UserList(UserIndex).Stats.MinPeso)

UserList(UserIndex).Stats.UserSkills(1) = val(US1)
UserList(UserIndex).Stats.UserSkills(2) = val(US2)
UserList(UserIndex).Stats.UserSkills(3) = val(US3)
UserList(UserIndex).Stats.UserSkills(4) = val(US4)
UserList(UserIndex).Stats.UserSkills(5) = val(US5)
UserList(UserIndex).Stats.UserSkills(6) = val(US6)
UserList(UserIndex).Stats.UserSkills(7) = val(US7)
UserList(UserIndex).Stats.UserSkills(8) = val(US8)
UserList(UserIndex).Stats.UserSkills(9) = val(US9)
UserList(UserIndex).Stats.UserSkills(10) = val(US10)
UserList(UserIndex).Stats.UserSkills(11) = val(US11)
UserList(UserIndex).Stats.UserSkills(12) = val(US12)
UserList(UserIndex).Stats.UserSkills(13) = val(US13)
UserList(UserIndex).Stats.UserSkills(14) = val(US14)
UserList(UserIndex).Stats.UserSkills(15) = val(US15)
UserList(UserIndex).Stats.UserSkills(16) = val(US16)
UserList(UserIndex).Stats.UserSkills(17) = val(US17)
UserList(UserIndex).Stats.UserSkills(18) = val(US18)
UserList(UserIndex).Stats.UserSkills(19) = val(US19)
UserList(UserIndex).Stats.UserSkills(20) = val(US20)
UserList(UserIndex).Stats.UserSkills(21) = val(US21)

totalskpts = 0

'Abs PREVINENE EL HACKEO DE LOS SKILLS %%%%%%%%%%%%%
For LoopC = 1 To NUMSKILLS
    totalskpts = totalskpts + Abs(UserList(UserIndex).Stats.UserSkills(LoopC))
Next LoopC


If totalskpts > 10 Then
    Call LogHackAttemp(UserList(UserIndex).Name & " intento hackear los skills.")
    Call BorrarUsuario(UserList(UserIndex).Name)
    Call CloseSocket(UserIndex)
    Exit Sub
End If
'%%%%%%%%%%%%% PREVENIR HACKEO DE LOS SKILLS %%%%%%%%%%%%%

UserList(UserIndex).Password = Password
UserList(UserIndex).Char.Heading = SOUTH

Call Randomize(Timer)
Call DarCuerpoYCabeza(UserList(UserIndex).Char.Body, UserList(UserIndex).Char.Head, UserList(UserIndex).Raza, UserList(UserIndex).Genero)
UserList(UserIndex).OrigChar = UserList(UserIndex).Char
   
 
UserList(UserIndex).Char.WeaponAnim = NingunArma
UserList(UserIndex).Char.ShieldAnim = NingunEscudo
UserList(UserIndex).Char.CascoAnim = NingunCasco

UserList(UserIndex).Stats.MET = 1
Dim MiInt
MiInt = RandomNumber(1, UserList(UserIndex).Stats.UserAtributos(Constitucion) \ 3)

UserList(UserIndex).Stats.MaxHP = 15 + MiInt
UserList(UserIndex).Stats.MinHP = 15 + MiInt

UserList(UserIndex).Stats.FIT = 1


MiInt = RandomNumber(1, UserList(UserIndex).Stats.UserAtributos(Agilidad) \ 6)
If MiInt = 1 Then MiInt = 2

UserList(UserIndex).Stats.MaxSta = 20 * MiInt
UserList(UserIndex).Stats.MinSta = 20 * MiInt


UserList(UserIndex).Stats.MaxAGU = 100
UserList(UserIndex).Stats.MinAGU = 100

UserList(UserIndex).Stats.MaxHam = 100
UserList(UserIndex).Stats.MinHam = 100

'sueño
UserList(UserIndex).Stats.MaxSue = 120
UserList(UserIndex).Stats.MinSue = 120



'<-----------------MANA----------------------->
If UserClase = "Mago" Then
    MiInt = RandomNumber(1, UserList(UserIndex).Stats.UserAtributos(Inteligencia)) / 3
    UserList(UserIndex).Stats.MaxMAN = 100 + MiInt
    UserList(UserIndex).Stats.MinMAN = 100 + MiInt
ElseIf UserClase = "Clérigo" Or UserClase = "Druida" _
    Or UserClase = "Bardo" Or UserClase = "Asesino" Or UserClase = "Montaraz" Then
        MiInt = RandomNumber(1, UserList(UserIndex).Stats.UserAtributos(Inteligencia)) / 4
        UserList(UserIndex).Stats.MaxMAN = 50 + MiInt
        UserList(UserIndex).Stats.MinMAN = 50 + MiInt
Else
    UserList(UserIndex).Stats.MaxMAN = 0
    UserList(UserIndex).Stats.MinMAN = 0
End If

If UserClase = "Mago" Or UserClase = "Clérigo" Or _
   UserClase = "Druida" Or UserClase = "Bardo" Or _
   UserClase = "Asesino" Or UserClase = "Montaraz" Then
        UserList(UserIndex).Stats.UserHechizos(1) = 2
End If

UserList(UserIndex).Stats.MaxHIT = 2
UserList(UserIndex).Stats.MinHIT = 1

UserList(UserIndex).Stats.GLD = 0




UserList(UserIndex).Stats.Exp = 0
UserList(UserIndex).Stats.ELU = 300
UserList(UserIndex).Stats.ELV = 1

'OBJETOS DE NEWBIES RECIEN CREADOS
'???????????????? INVENTARIO ¿¿¿¿¿¿¿¿¿¿¿¿¿¿¿¿¿¿¿¿
UserList(UserIndex).Invent.NroItems = 7

UserList(UserIndex).Invent.Object(1).ObjIndex = 467
UserList(UserIndex).Invent.Object(1).Amount = 50
UserList(UserIndex).Stats.MinPeso = UserList(UserIndex).Stats.MinPeso + 5000

UserList(UserIndex).Invent.Object(2).ObjIndex = 468
UserList(UserIndex).Invent.Object(2).Amount = 50
UserList(UserIndex).Stats.MinPeso = UserList(UserIndex).Stats.MinPeso + 5000

UserList(UserIndex).Invent.Object(5).ObjIndex = 461
UserList(UserIndex).Invent.Object(5).Amount = 25
UserList(UserIndex).Stats.MinPeso = UserList(UserIndex).Stats.MinPeso + 1250

UserList(UserIndex).Invent.Object(6).ObjIndex = 462
UserList(UserIndex).Invent.Object(6).Amount = 25
UserList(UserIndex).Stats.MinPeso = UserList(UserIndex).Stats.MinPeso + 1250

UserList(UserIndex).Invent.Object(3).ObjIndex = 460
UserList(UserIndex).Invent.Object(3).Amount = 1
UserList(UserIndex).Invent.Object(3).Equipped = 0
UserList(UserIndex).Stats.MinPeso = UserList(UserIndex).Stats.MinPeso + 200

UserList(UserIndex).Invent.Object(7).ObjIndex = 1515
UserList(UserIndex).Invent.Object(7).Amount = 1
UserList(UserIndex).Stats.MinPeso = UserList(UserIndex).Stats.MinPeso + 0


Select Case UCase$(UserRaza)
    Case "HUMANO"
        UserList(UserIndex).Invent.Object(4).ObjIndex = 463
        UserList(UserIndex).Stats.MinPeso = UserList(UserIndex).Stats.MinPeso + 500
    Case "ELFO"
        UserList(UserIndex).Invent.Object(4).ObjIndex = 464
        UserList(UserIndex).Stats.MinPeso = UserList(UserIndex).Stats.MinPeso + 500
    Case "ORCO"
        UserList(UserIndex).Invent.Object(4).ObjIndex = 465
        UserList(UserIndex).Stats.MinPeso = UserList(UserIndex).Stats.MinPeso + 500
    Case "ENANO"
        UserList(UserIndex).Invent.Object(4).ObjIndex = 466
        UserList(UserIndex).Stats.MinPeso = UserList(UserIndex).Stats.MinPeso + 500
    Case "HOBBIT"
        If UCase$(UserList(UserIndex).Genero) = "HOMBRE" Then
            UserList(UserIndex).Invent.Object(4).ObjIndex = 580
            UserList(UserIndex).Stats.MinPeso = UserList(UserIndex).Stats.MinPeso + 300
        Else
            UserList(UserIndex).Invent.Object(4).ObjIndex = 582
            UserList(UserIndex).Stats.MinPeso = UserList(UserIndex).Stats.MinPeso + 300
        End If
    Case "URUK"
        UserList(UserIndex).Invent.Object(4).ObjIndex = 680
        UserList(UserIndex).Stats.MinPeso = UserList(UserIndex).Stats.MinPeso + 400
    Case "DUNEDAIN"
        UserList(UserIndex).Invent.Object(4).ObjIndex = 584
        UserList(UserIndex).Stats.MinPeso = UserList(UserIndex).Stats.MinPeso + 500
    Case "MEDIO ELFO"
        UserList(UserIndex).Invent.Object(4).ObjIndex = 464
        UserList(UserIndex).Stats.MinPeso = UserList(UserIndex).Stats.MinPeso + 500
    Case "ELFO OSCURO"
        UserList(UserIndex).Invent.Object(4).ObjIndex = 464
        UserList(UserIndex).Stats.MinPeso = UserList(UserIndex).Stats.MinPeso + 500
End Select

UserList(UserIndex).Invent.Object(4).Amount = 1
UserList(UserIndex).Invent.Object(4).Equipped = 1

'UserList(UserIndex).Invent.Object(5).ObjIndex = 461
'UserList(UserIndex).Invent.Object(5).Amount = 50
'
'UserList(UserIndex).Invent.Object(6).ObjIndex = 462
'UserList(UserIndex).Invent.Object(6).Amount = 50

UserList(UserIndex).Invent.ArmourEqpSlot = 4
UserList(UserIndex).Invent.ArmourEqpObjIndex = UserList(UserIndex).Invent.Object(4).ObjIndex

UserList(UserIndex).Invent.WeaponEqpObjIndex = UserList(UserIndex).Invent.Object(3).ObjIndex
UserList(UserIndex).Invent.WeaponEqpSlot = 3

Call SendData(ToIndex, UserIndex, 0, "MINPESO" & UserList(UserIndex).Stats.MinPeso)

Call SaveUser(UserIndex, CharPath & UCase$(Name) & ".chr")
  
'Open User
Call ConnectUser(UserIndex, Name, Password)
  
End Sub

Sub CloseSocket(ByVal UserIndex As Integer)
'<<<<<<<<<<<<<<<<<< NO TOCAR >>>>>>>>>>>>>>>>>>>>>>
'<<<<<<<<<<<<<<<<<< NO TOCAR >>>>>>>>>>>>>>>>>>>>>>
'<<<<<<<<<<<<<<<<<< NO TOCAR >>>>>>>>>>>>>>>>>>>>>>

'Call LogTarea("Close Socket")

#If Not (UsarAPI = 1) Then
On Error GoTo errhandler
#End If

    
    Call aDos.RestarConexion(UserList(UserIndex).ip)
    
    If UserList(UserIndex).flags.UserLogged Then
            If NumUsers <> 0 Then NumUsers = NumUsers - 1
            Call CloseUser(UserIndex)
            
            Call EstadisticasWeb.Informar(CANTIDAD_ONLINE, NumUsers)
    End If
    
    #If UsarAPI Then
    
    If UserList(UserIndex).ConnID <> -1 Then
        Call apiclosesocket(UserList(UserIndex).ConnID)
    End If
    
    #Else
    
    'frmMain.Socket2(UserIndex).Disconnect
    frmMain.Socket2(UserIndex).Cleanup
    Unload frmMain.Socket2(UserIndex)
    
    #End If
    
    UserList(UserIndex).ConnID = -1
    UserList(UserIndex).NumeroPaquetesPorMiliSec = 0
            
    Call ResetUserSlot(UserIndex)

Exit Sub

errhandler:
    UserList(UserIndex).ConnID = -1
    UserList(UserIndex).NumeroPaquetesPorMiliSec = 0
'    Unload frmMain.Socket2(UserIndex) OJOOOOOOOOOOOOOOOOO
'    If NumUsers > 0 Then NumUsers = NumUsers - 1
    Call ResetUserSlot(UserIndex)
    
    #If UsarAPI Then
    If UserList(UserIndex).ConnID <> -1 Then
        Call apiclosesocket(UserList(UserIndex).ConnID)
    End If
    #End If
'<<<<<<<<<<<<<<<<<< NO TOCAR >>>>>>>>>>>>>>>>>>>>>>
'<<<<<<<<<<<<<<<<<< NO TOCAR >>>>>>>>>>>>>>>>>>>>>>
'<<<<<<<<<<<<<<<<<< NO TOCAR >>>>>>>>>>>>>>>>>>>>>>
    
End Sub


Sub CloseSocket_NUEVA(ByVal UserIndex As Integer)
'<<<<<<<<<<<<<<<<<< NO TOCAR >>>>>>>>>>>>>>>>>>>>>>
'<<<<<<<<<<<<<<<<<< NO TOCAR >>>>>>>>>>>>>>>>>>>>>>
'<<<<<<<<<<<<<<<<<< NO TOCAR >>>>>>>>>>>>>>>>>>>>>>

'Call LogTarea("Close Socket")

On Error GoTo errhandler
    

    
    Call aDos.RestarConexion(frmMain.Socket2(UserIndex).PeerAddress)
    
    'UserList(UserIndex).ConnID = -1
    'UserList(UserIndex).NumeroPaquetesPorMiliSec = 0
            
    If UserList(UserIndex).flags.UserLogged Then
        If NumUsers <> 0 Then NumUsers = NumUsers - 1
        Call CloseUser(UserIndex)
        UserList(UserIndex).ConnID = -1: UserList(UserIndex).NumeroPaquetesPorMiliSec = 0
        frmMain.Socket2(UserIndex).Disconnect
        frmMain.Socket2(UserIndex).Cleanup
        'Unload frmMain.Socket2(UserIndex)
        Call ResetUserSlot(UserIndex)
        'Call Cerrar_Usuario(UserIndex)
    Else
        UserList(UserIndex).ConnID = -1
        UserList(UserIndex).NumeroPaquetesPorMiliSec = 0
        
        frmMain.Socket2(UserIndex).Disconnect
        frmMain.Socket2(UserIndex).Cleanup
        Call ResetUserSlot(UserIndex)
        'Unload frmMain.Socket2(UserIndex)
    End If

Exit Sub

errhandler:
    UserList(UserIndex).ConnID = -1
    UserList(UserIndex).NumeroPaquetesPorMiliSec = 0
'    Unload frmMain.Socket2(UserIndex) OJOOOOOOOOOOOOOOOOO
'    If NumUsers > 0 Then NumUsers = NumUsers - 1
    Call ResetUserSlot(UserIndex)
    
'<<<<<<<<<<<<<<<<<< NO TOCAR >>>>>>>>>>>>>>>>>>>>>>
'<<<<<<<<<<<<<<<<<< NO TOCAR >>>>>>>>>>>>>>>>>>>>>>
'<<<<<<<<<<<<<<<<<< NO TOCAR >>>>>>>>>>>>>>>>>>>>>>
    
End Sub


Sub SendData(sndRoute As Byte, sndIndex As Integer, sndMap As Integer, sndData As String)


On Error Resume Next

Dim LoopC As Integer
Dim x As Integer
Dim y As Integer
Dim aux$
Dim dec$
Dim nfile As Integer
Dim Ret As Long

sndData = sndData & ENDC



Select Case sndRoute


    Case ToNone
        Exit Sub
        
    Case ToAdmins
        For LoopC = 1 To LastUser
            If UserList(LoopC).ConnID > -1 Then
               If EsDios(UserList(LoopC).Name) Or EsSemiDios(UserList(LoopC).Name) Then
                        'Call AddtoVar(UserList(LoopC).BytesTransmitidosSvr, LenB(sndData), 100000)
                        #If UsarAPI Then
                        Call WsApiEnviar(LoopC, sndData)
                        #Else
                        frmMain.Socket2(LoopC).Write sndData, Len(sndData)
                        #End If
               End If
            End If
        Next LoopC
        Exit Sub
        
    Case ToAll
        For LoopC = 1 To LastUser
            If UserList(LoopC).ConnID > -1 Then
                If UserList(LoopC).flags.UserLogged Then 'Esta logeado como usuario?
                    'Call AddtoVar(UserList(LoopC).BytesTransmitidosSvr, LenB(sndData), 100000)
                    'frmMain.Socket2(LoopC).Write sndData, Len(sndData)
                    #If UsarAPI Then
                    Call WsApiEnviar(LoopC, sndData)
                    #Else
                    frmMain.Socket2(LoopC).Write sndData, Len(sndData)
                    #End If
                End If
            End If
        Next LoopC
        Exit Sub
    
    Case ToAllButIndex
        For LoopC = 1 To LastUser
            If (UserList(LoopC).ConnID > -1) And (LoopC <> sndIndex) Then
                If UserList(LoopC).flags.UserLogged Then 'Esta logeado como usuario?
                    'Call AddtoVar(UserList(LoopC).BytesTransmitidosSvr, LenB(sndData), 100000)
                    'frmMain.Socket2(LoopC).Write sndData, Len(sndData)
                    #If UsarAPI Then
                    Call WsApiEnviar(LoopC, sndData)
                    #Else
                    frmMain.Socket2(LoopC).Write sndData, Len(sndData)
                    #End If
                End If
            End If
        Next LoopC
        Exit Sub
    
    Case ToMap
        For LoopC = 1 To LastUser
            If (UserList(LoopC).ConnID > -1) Then
                If UserList(LoopC).flags.UserLogged Then
                    If UserList(LoopC).Pos.Map = sndMap Then
                        'Call AddtoVar(UserList(LoopC).BytesTransmitidosSvr, LenB(sndData), 100000)
                        'frmMain.Socket2(LoopC).Write sndData, Len(sndData)
                        #If UsarAPI Then
                        Call WsApiEnviar(LoopC, sndData)
                        #Else
                        frmMain.Socket2(LoopC).Write sndData, Len(sndData)
                        #End If
                    End If
                End If
            End If
        Next LoopC
        Exit Sub
      
    Case ToMapButIndex
        For LoopC = 1 To LastUser
            If (UserList(LoopC).ConnID > -1) And LoopC <> sndIndex Then
                If UserList(LoopC).Pos.Map = sndMap Then
                    'Call AddtoVar(UserList(LoopC).BytesTransmitidosSvr, LenB(sndData), 100000)
                    'frmMain.Socket2(LoopC).Write sndData, Len(sndData)
                        #If UsarAPI Then
                        Call WsApiEnviar(LoopC, sndData)
                        #Else
                        frmMain.Socket2(LoopC).Write sndData, Len(sndData)
                        #End If
                End If
            End If
        Next LoopC
        Exit Sub
            
    Case ToGuildMembers
        For LoopC = 1 To LastUser
            If (UserList(LoopC).ConnID > -1) Then
                If UserList(sndIndex).GuildInfo.GuildName = UserList(LoopC).GuildInfo.GuildName Then
                        'frmMain.Socket2(LoopC).Write sndData, Len(sndData)
                        #If UsarAPI Then
                        Call WsApiEnviar(LoopC, sndData)
                        #Else
                        frmMain.Socket2(LoopC).Write sndData, Len(sndData)
                        #End If
                End If
            End If
        Next LoopC
        Exit Sub
    
    Case ToPCArea
        For y = UserList(sndIndex).Pos.y - MinYBorder + 1 To UserList(sndIndex).Pos.y + MinYBorder - 1
            For x = UserList(sndIndex).Pos.x - MinXBorder + 1 To UserList(sndIndex).Pos.x + MinXBorder - 1
               If InMapBounds(sndMap, x, y) Then
                    If MapData(sndMap, x, y).UserIndex > 0 Then
                       If UserList(MapData(sndMap, x, y).UserIndex).ConnID > -1 Then
                            'Call AddtoVar(UserList(MapData(sndMap, X, Y).UserIndex).BytesTransmitidosSvr, LenB(sndData), 100000)
                            'frmMain.Socket2(MapData(sndMap, X, Y).UserIndex).Write sndData, Len(sndData)
                            #If UsarAPI Then
                            Call WsApiEnviar(MapData(sndMap, x, y).UserIndex, sndData)
                            #Else
                            frmMain.Socket2(MapData(sndMap, x, y).UserIndex).Write sndData, Len(sndData)
                            #End If
                       End If
                    End If
               End If
            Next x
        Next y
        Exit Sub
        
    Case ToPCAreaMuerto
        For y = UserList(sndIndex).Pos.y - MinYBorder + 1 To UserList(sndIndex).Pos.y + MinYBorder - 1
            For x = UserList(sndIndex).Pos.x - MinXBorder + 1 To UserList(sndIndex).Pos.x + MinXBorder - 1
               If InMapBounds(sndMap, x, y) Then
                    If MapData(sndMap, x, y).UserIndex > 0 Then
                       If UserList(MapData(sndMap, x, y).UserIndex).ConnID > -1 Then
                            'Call AddtoVar(UserList(MapData(sndMap, X, Y).UserIndex).BytesTransmitidosSvr, LenB(sndData), 100000)
                            'frmMain.Socket2(MapData(sndMap, X, Y).UserIndex).Write sndData, Len(sndData)
                            If UserList(MapData(sndMap, x, y).UserIndex).flags.Muerto = 1 Then
                                #If UsarAPI Then
                                    Call WsApiEnviar(MapData(sndMap, x, y).UserIndex, sndData)
                                #Else
                                    frmMain.Socket2(MapData(sndMap, x, y).UserIndex).Write sndData, Len(sndData)
                                #End If
                            End If
                       End If
                    End If
               End If
            Next x
        Next y
        Exit Sub

    '[Alejo-18-5]
    Case ToPCAreaButIndex
        For y = UserList(sndIndex).Pos.y - MinYBorder + 1 To UserList(sndIndex).Pos.y + MinYBorder - 1
            For x = UserList(sndIndex).Pos.x - MinXBorder + 1 To UserList(sndIndex).Pos.x + MinXBorder - 1
               If InMapBounds(sndMap, x, y) Then
                    If (MapData(sndMap, x, y).UserIndex > 0) And (MapData(sndMap, x, y).UserIndex <> sndIndex) Then
                       If UserList(MapData(sndMap, x, y).UserIndex).ConnID > -1 Then
                            'Call AddtoVar(UserList(MapData(sndMap, X, Y).UserIndex).BytesTransmitidosSvr, LenB(sndData), 100000)
                            'frmMain.Socket2(MapData(sndMap, X, Y).UserIndex).Write sndData, Len(sndData)
                            #If UsarAPI Then
                            Call WsApiEnviar(MapData(sndMap, x, y).UserIndex, sndData)
                            #Else
                            frmMain.Socket2(MapData(sndMap, x, y).UserIndex).Write sndData, Len(sndData)
                            #End If
                       End If
                    End If
               End If
            Next x
        Next y
        Exit Sub

    Case ToNPCArea
        For y = Npclist(sndIndex).Pos.y - MinYBorder + 1 To Npclist(sndIndex).Pos.y + MinYBorder - 1
            For x = Npclist(sndIndex).Pos.x - MinXBorder + 1 To Npclist(sndIndex).Pos.x + MinXBorder - 1
               If InMapBounds(sndMap, x, y) Then
                    If MapData(sndMap, x, y).UserIndex > 0 Then
                       If UserList(MapData(sndMap, x, y).UserIndex).ConnID > -1 Then
                            'Call AddtoVar(UserList(MapData(sndMap, X, Y).UserIndex).BytesTransmitidosSvr, LenB(sndData), 100000)
                            'frmMain.Socket2(MapData(sndMap, X, Y).UserIndex).Write sndData, Len(sndData)
                            #If UsarAPI Then
                            Call WsApiEnviar(MapData(sndMap, x, y).UserIndex, sndData)
                            #Else
                            frmMain.Socket2(MapData(sndMap, x, y).UserIndex).Write sndData, Len(sndData)
                            #End If
                       End If
                    End If
               End If
            Next x
        Next y
        Exit Sub

    Case ToIndex
        If UserList(sndIndex).ConnID > -1 Then
             'Call AddtoVar(UserList(sndIndex).BytesTransmitidosSvr, LenB(sndData), 100000)
             'frmMain.Socket2(sndIndex).Write sndData, Len(sndData)
             #If UsarAPI Then
             Call WsApiEnviar(sndIndex, sndData)
             #Else
             frmMain.Socket2(sndIndex).Write sndData, Len(sndData)
             #End If
             Exit Sub
        End If

End Select

End Sub
Function EstaPCarea(Index As Integer, Index2 As Integer) As Boolean


Dim x As Integer, y As Integer
For y = UserList(Index).Pos.y - MinYBorder + 1 To UserList(Index).Pos.y + MinYBorder - 1
        For x = UserList(Index).Pos.x - MinXBorder + 1 To UserList(Index).Pos.x + MinXBorder - 1

            If MapData(UserList(Index).Pos.Map, x, y).UserIndex = Index2 Then
                EstaPCarea = True
                Exit Function
            End If
        
        Next x
Next y
EstaPCarea = False
End Function

Function HayPCarea(Pos As WorldPos) As Boolean


Dim x As Integer, y As Integer
For y = Pos.y - MinYBorder + 1 To Pos.y + MinYBorder - 1
        For x = Pos.x - MinXBorder + 1 To Pos.x + MinXBorder - 1
            If x > 0 And y > 0 And x < 101 And y < 101 Then
                If MapData(Pos.Map, x, y).UserIndex > 0 Then
                    HayPCarea = True
                    Exit Function
                End If
            End If
        Next x
Next y
HayPCarea = False
End Function

Function HayOBJarea(Pos As WorldPos, ObjIndex As Integer) As Boolean


Dim x As Integer, y As Integer
For y = Pos.y - MinYBorder + 1 To Pos.y + MinYBorder - 1
        For x = Pos.x - MinXBorder + 1 To Pos.x + MinXBorder - 1
            If MapData(Pos.Map, x, y).OBJInfo.ObjIndex = ObjIndex Then
                HayOBJarea = True
                Exit Function
            End If
        
        Next x
Next y
HayOBJarea = False
End Function

Sub CorregirSkills(ByVal UserIndex As Integer)
Dim k As Integer

For k = 1 To NUMSKILLS
  If UserList(UserIndex).Stats.UserSkills(k) > MAXSKILLPOINTS Then UserList(UserIndex).Stats.UserSkills(k) = MAXSKILLPOINTS
Next

For k = 1 To NUMATRIBUTOS
 If UserList(UserIndex).Stats.UserAtributos(k) > MAXATRIBUTOS Then
    Call SendData(ToIndex, UserIndex, 0, "ERREl personaje tiene atributos invalidos.")
    Exit Sub
 End If
Next k
 
End Sub


Function ValidateChr(ByVal UserIndex As Integer) As Boolean

ValidateChr = UserList(UserIndex).Char.Head <> 0 And _
UserList(UserIndex).Char.Body <> 0 And ValidateSkills(UserIndex)

End Function

Sub ConnectUser(ByVal UserIndex As Integer, Name As String, Password As String)
Dim N As Integer

'Reseteamos los FLAGS
UserList(UserIndex).flags.macreando = 0
UserList(UserIndex).flags.Escondido = 0
UserList(UserIndex).flags.TargetNpc = 0
UserList(UserIndex).flags.TargetNpcTipo = 0
UserList(UserIndex).flags.TargetObj = 0
UserList(UserIndex).flags.TargetUser = 0
UserList(UserIndex).Char.FX = 0
'Aitortxu
UserList(UserIndex).TSA = 0

'Controlamos no pasar el maximo de usuarios
If NumUsers >= MaxUsers Then
    Call SendData(ToIndex, UserIndex, 0, "ERREl servidor ha alcanzado el maximo de usuarios soportado, por favor vuelva a intertarlo mas tarde.")
    Call CloseSocket(UserIndex)
    Exit Sub
End If
  
'¿Este IP ya esta conectado?
If AllowMultiLogins = 0 Then
    If CheckForSameIP(UserIndex, UserList(UserIndex).ip) = True Then
        Call SendData(ToIndex, UserIndex, 0, "ERRNo es posible usar mas de un personaje al mismo tiempo.")
        Call CloseSocket(UserIndex)
        Exit Sub
    End If
End If

'¿Ya esta conectado el personaje?
If CheckForSameName(UserIndex, Name) = True Then
    Call SendData(ToIndex, UserIndex, 0, "ERRYa hay un usuario conectado con el mismo nombre.")
    Call CloseSocket(UserIndex)
    Exit Sub
End If

'¿Existe el personaje?
If FileExist(CharPath & UCase$(Name) & ".chr", vbNormal) = False Then
    Call SendData(ToIndex, UserIndex, 0, "ERREl personaje no existe.")
    Call CloseSocket(UserIndex)
    Exit Sub
End If

'¿Es el passwd valido?
If UCase$(Password) <> UCase$(GetVar(CharPath & UCase$(Name) & ".chr", "INIT", "Password")) Then
    Call SendData(ToIndex, UserIndex, 0, "ERRPassword incorrecto.")
    'Call frmMain.Socket2(UserIndex).Disconnect
    Call CloseSocket(UserIndex)
    Exit Sub
End If

'Cargamos los datos del personaje
Call LoadUserInit(UserIndex, CharPath & UCase$(Name) & ".chr")
Call LoadUserStats(UserIndex, CharPath & UCase$(Name) & ".chr")
'Call CorregirSkills(UserIndex)

If Not ValidateChr(UserIndex) Then
    Call SendData(ToIndex, UserIndex, 0, "ERRError en el personaje.")
    Call CloseSocket(UserIndex)
    Exit Sub
End If

Call LoadUserReputacion(UserIndex, CharPath & UCase$(Name) & ".chr")


If UserList(UserIndex).Invent.EscudoEqpSlot = 0 Then UserList(UserIndex).Char.ShieldAnim = NingunEscudo
If UserList(UserIndex).Invent.CascoEqpSlot = 0 Then UserList(UserIndex).Char.CascoAnim = NingunCasco
If UserList(UserIndex).Invent.WeaponEqpSlot = 0 Then UserList(UserIndex).Char.WeaponAnim = NingunArma


Call UpdateUserInv(True, UserIndex, 0)
Call UpdateUserHechizos(True, UserIndex, 0)

If UserList(UserIndex).flags.Navegando = 1 Then
     UserList(UserIndex).Char.Body = ObjData(UserList(UserIndex).Invent.BarcoObjIndex).Ropaje
     UserList(UserIndex).Char.Head = 0
     UserList(UserIndex).Char.WeaponAnim = NingunArma
     UserList(UserIndex).Char.ShieldAnim = NingunEscudo
     UserList(UserIndex).Char.CascoAnim = NingunCasco
End If

Select Case UCase$(UserList(UserIndex).Raza)

    Case "HUMANO"
        Select Case UserList(UserIndex).Stats.UserAtributos(Fuerza)
            Case 1 To 14
                UserList(UserIndex).Stats.MaxPeso = 35000
            Case 15
                UserList(UserIndex).Stats.MaxPeso = 40000
            Case 16 To 20
                UserList(UserIndex).Stats.MaxPeso = 45000
            Case Else
                UserList(UserIndex).Stats.MaxPeso = 47000
        End Select
    Case "MEDIO ELFO"
        Select Case UserList(UserIndex).Stats.UserAtributos(Fuerza)
            Case 1 To 14
                UserList(UserIndex).Stats.MaxPeso = 40000
            Case 15
                UserList(UserIndex).Stats.MaxPeso = 45000
            Case 16 To 20
                UserList(UserIndex).Stats.MaxPeso = 50000
            Case Else
                UserList(UserIndex).Stats.MaxPeso = 52000
        End Select
    Case "ELFO OSCURO"
        Select Case UserList(UserIndex).Stats.UserAtributos(Fuerza)
            Case 1 To 14
                UserList(UserIndex).Stats.MaxPeso = 45000
            Case 15
                UserList(UserIndex).Stats.MaxPeso = 50000
            Case 16 To 20
                UserList(UserIndex).Stats.MaxPeso = 55000
            Case Else
                UserList(UserIndex).Stats.MaxPeso = 57000
        End Select
    Case "DUNEDAIN"
        Select Case UserList(UserIndex).Stats.UserAtributos(Fuerza)
            Case 1 To 14
                UserList(UserIndex).Stats.MaxPeso = 40000
            Case 15
                UserList(UserIndex).Stats.MaxPeso = 45000
            Case 16 To 20
                UserList(UserIndex).Stats.MaxPeso = 50000
            Case Else
                UserList(UserIndex).Stats.MaxPeso = 52000
        End Select
    Case "ENANO"
        Select Case UserList(UserIndex).Stats.UserAtributos(Fuerza)
            Case 1 To 14
                UserList(UserIndex).Stats.MaxPeso = 55000
            Case 15
                UserList(UserIndex).Stats.MaxPeso = 60000
            Case 16 To 20
                UserList(UserIndex).Stats.MaxPeso = 65000
            Case Else
                UserList(UserIndex).Stats.MaxPeso = 67000
        End Select
    Case "ORCO"
        Select Case UserList(UserIndex).Stats.UserAtributos(Fuerza)
            Case 1 To 14
                UserList(UserIndex).Stats.MaxPeso = 45000
            Case 15
                UserList(UserIndex).Stats.MaxPeso = 50000
            Case 16 To 20
                UserList(UserIndex).Stats.MaxPeso = 55000
            Case Else
                UserList(UserIndex).Stats.MaxPeso = 57000
        End Select
    Case "URUK"
        Select Case UserList(UserIndex).Stats.UserAtributos(Fuerza)
            Case 1 To 14
                UserList(UserIndex).Stats.MaxPeso = 50000
            Case 15
                UserList(UserIndex).Stats.MaxPeso = 55000
            Case 16 To 20
                UserList(UserIndex).Stats.MaxPeso = 60000
            Case Else
                UserList(UserIndex).Stats.MaxPeso = 62000
        End Select
    Case "ELFO"
        Select Case UserList(UserIndex).Stats.UserAtributos(Fuerza)
            Case 1 To 14
                UserList(UserIndex).Stats.MaxPeso = 35000
            Case 15
                UserList(UserIndex).Stats.MaxPeso = 40000
            Case 16 To 20
                UserList(UserIndex).Stats.MaxPeso = 45000
            Case Else
                UserList(UserIndex).Stats.MaxPeso = 47000
        End Select
    Case "HOBBIT"
        Select Case UserList(UserIndex).Stats.UserAtributos(Fuerza)
            Case 1 To 14
                UserList(UserIndex).Stats.MaxPeso = 50000
            Case 15
                UserList(UserIndex).Stats.MaxPeso = 55000
            Case 16 To 20
                UserList(UserIndex).Stats.MaxPeso = 60000
            Case Else
                UserList(UserIndex).Stats.MaxPeso = 62000
        End Select
        
    Case Else
        UserList(UserIndex).Stats.MaxPeso = 40000
End Select

UserList(UserIndex).Stats.OrigMaxPeso = UserList(UserIndex).Stats.MaxPeso

If UserList(UserIndex).flags.Montando = 1 Then
     UserList(UserIndex).Char.Body = ObjData(UserList(UserIndex).Invent.MonturaObjIndex).Ropaje
     UserList(UserIndex).Char.Head = UserList(UserIndex).OrigChar.Head
     UserList(UserIndex).Char.WeaponAnim = NingunArma
     UserList(UserIndex).Char.ShieldAnim = NingunEscudo
     UserList(UserIndex).Char.CascoAnim = NingunCasco
     
     UserList(UserIndex).Stats.MaxPeso = UserList(UserIndex).Stats.MaxPeso + ((ObjData(UserList(UserIndex).Invent.MonturaObjIndex).PesoC) * 1000)
End If


If UserList(UserIndex).flags.Paralizado Then Call SendData(ToIndex, UserIndex, 0, "PARADOK")

'Posicion de comienzo
If UserList(UserIndex).Pos.Map = 0 Then
    If UCase$(UserList(UserIndex).Hogar) = "HOBBITON" Then
             UserList(UserIndex).Pos = HOBBITON
    ElseIf UCase$(UserList(UserIndex).Hogar) = "RIVENDELL" Then
             UserList(UserIndex).Pos = Rivendell
    ElseIf UCase$(UserList(UserIndex).Hogar) = "LORIEN" Then
             UserList(UserIndex).Pos = MIRKWOOD
    ElseIf UCase$(UserList(UserIndex).Hogar) = "TIRITH" Then
             UserList(UserIndex).Pos = OSGILIATH
    ElseIf UCase$(UserList(UserIndex).Hogar) = "EDORAS" Then
             UserList(UserIndex).Pos = EDORAS
    ElseIf UCase$(UserList(UserIndex).Hogar) = "MORGUL" Then
             UserList(UserIndex).Pos = MORGUL
    ElseIf UCase$(UserList(UserIndex).Hogar) = "HARAD" Then
             UserList(UserIndex).Pos = HARAD
    ElseIf UCase$(UserList(UserIndex).Hogar) = "MORANNON" Then
             UserList(UserIndex).Pos = MORANNON
    ElseIf UCase$(UserList(UserIndex).Hogar) = "SOLITARIA" Then
             UserList(UserIndex).Pos = SOLITARIA
    ElseIf UCase$(UserList(UserIndex).Hogar) = "MIRKWOOD" Then
             UserList(UserIndex).Pos = MIRKWOOD
    ElseIf UCase$(UserList(UserIndex).Hogar) = "LAGO" Then
             UserList(UserIndex).Pos = LAGO
    ElseIf UCase$(UserList(UserIndex).Hogar) = "OSGILIATH" Then
             UserList(UserIndex).Pos = OSGILIATH
    Else
        UserList(UserIndex).Hogar = "OSGILIATH"
        UserList(UserIndex).Pos = OSGILIATH
    End If
Else
   
   If MapData(UserList(UserIndex).Pos.Map, UserList(UserIndex).Pos.x, UserList(UserIndex).Pos.y).UserIndex <> 0 Then Call CloseSocket(MapData(UserList(UserIndex).Pos.Map, UserList(UserIndex).Pos.x, UserList(UserIndex).Pos.y).UserIndex)
   
End If

'Nombre de sistema
UserList(UserIndex).Name = Name

UserList(UserIndex).Password = Password
'UserList(UserIndex).ip = frmMain.Socket2(UserIndex).PeerAddress
  
'Info
Call SendData(ToIndex, UserIndex, 0, "IU" & UserIndex) 'Enviamos el User index
Call SendData(ToIndex, UserIndex, 0, "CM" & UserList(UserIndex).Pos.Map & "," & MapInfo(UserList(UserIndex).Pos.Map).MapVersion) 'Carga el mapa
Call SendData(ToIndex, UserIndex, 0, "TM" & MapInfo(UserList(UserIndex).Pos.Map).Music)

Call UpdateUserMap(UserIndex)
Call SendUserStatsBox(UserIndex)
Call EnviarHambreYsed(UserIndex)
Call EnviarSleepPJ(UserIndex)

Call SendMOTD(UserIndex)

NombreMes = VerMes(FechaActual.Mes)
Call SendData(ToIndex, UserIndex, 0, "||Hoy es el día " & FechaActual.Dia & " del mes de " & NombreMes & " del año " & FechaActual.Anno & "." & FONTTYPE_INFO)

If haciendoBK Then
    Call SendData(ToIndex, UserIndex, 0, "BKW")
    Call SendData(ToIndex, UserIndex, 0, "||Por favor espera algunos segundos, se está guardando la configuración." & FONTTYPE_INFO)
End If

'Actualiza el Num de usuarios
If UserIndex > LastUser Then LastUser = UserIndex

NumUsers = NumUsers + 1
Call EstadisticasWeb.Informar(CANTIDAD_ONLINE, NumUsers)

UserList(UserIndex).flags.UserLogged = True

MapInfo(UserList(UserIndex).Pos.Map).NumUsers = MapInfo(UserList(UserIndex).Pos.Map).NumUsers + 1

If UserList(UserIndex).Stats.SkillPts > 0 Then
    Call EnviarSkills(UserIndex)
    Call EnviarSubirNivel(UserIndex, UserList(UserIndex).Stats.SkillPts)
End If

If NumUsers > DayStats.MaxUsuarios Then DayStats.MaxUsuarios = NumUsers

If NumUsers > recordusuarios Then
    Call SendData(ToAll, 0, 0, "||¡¡Récord de usuarios online!! Hay " & NumUsers & " usuarios." & FONTTYPE_INFO)
    recordusuarios = NumUsers
    Call WriteVar(IniPath & "Server.ini", "INIT", "Record", str(recordusuarios))
    
    Call EstadisticasWeb.Informar(RECORD_USUARIOS, recordusuarios)
End If

If EsDios(Name) Then
    UserList(UserIndex).flags.Privilegios = 3
    Call LogGM(UserList(UserIndex).Name, "Se conecto con ip:" & UserList(UserIndex).ip, False)
    UserList(UserIndex).Stats.MaxPeso = UserList(UserIndex).Stats.MaxPeso + 100000
    UserList(UserIndex).Stats.OrigMaxPeso = UserList(UserIndex).Stats.OrigMaxPeso + 100000
ElseIf EsSemiDios(Name) Then
    UserList(UserIndex).flags.Privilegios = 2
    Call LogGM(UserList(UserIndex).Name, "Se conecto con ip:" & UserList(UserIndex).ip, False)
    UserList(UserIndex).Stats.MaxPeso = UserList(UserIndex).Stats.MaxPeso + 100000
    UserList(UserIndex).Stats.OrigMaxPeso = UserList(UserIndex).Stats.OrigMaxPeso + 100000
ElseIf EsConsejero(Name) Then
    UserList(UserIndex).flags.Privilegios = 1
    Call LogGM(UserList(UserIndex).Name, "Se conecto con ip:" & UserList(UserIndex).ip, True)
Else
    UserList(UserIndex).flags.Privilegios = 0
End If

Set UserList(UserIndex).GuildRef = FetchGuild(UserList(UserIndex).GuildInfo.GuildName)

UserList(UserIndex).Counters.IdleCount = 0

If UserList(UserIndex).NroMacotas > 0 Then
    Dim i As Integer
    For i = 1 To MAXMASCOTAS
        If UserList(UserIndex).MascotasType(i) > 0 Then
            UserList(UserIndex).MascotasIndex(i) = SpawnNpc(UserList(UserIndex).MascotasType(i), UserList(UserIndex).Pos, True, True)
            
            If UserList(UserIndex).MascotasIndex(i) <= MAXNPCS Then
                  Npclist(UserList(UserIndex).MascotasIndex(i)).MaestroUser = UserIndex
                  Call FollowAmo(UserList(UserIndex).MascotasIndex(i))
            Else
                  UserList(UserIndex).MascotasIndex(i) = 0
            End If
        End If
    Next i
End If


If UserList(UserIndex).flags.Navegando = 1 Then Call SendData(ToIndex, UserIndex, 0, "NAVEG")

UserList(UserIndex).flags.Seguro = True

'Crea  el personaje del usuario
Call MakeUserChar(ToMap, 0, UserList(UserIndex).Pos.Map, UserIndex, UserList(UserIndex).Pos.Map, UserList(UserIndex).Pos.x, UserList(UserIndex).Pos.y)
Call SendData(ToIndex, UserIndex, 0, "IP" & UserList(UserIndex).Char.CharIndex)
Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "CFX" & UserList(UserIndex).Char.CharIndex & "," & FXWARP & "," & 0)
Call SendData(ToIndex, UserIndex, 0, "LOGGED")

Call SendGuildNews(UserIndex)


Call MostrarNumUsers

N = FreeFile
Open App.Path & "\logs\numusers.log" For Output As N
Print #N, NumUsers
Close #N

N = FreeFile
'Log
Open App.Path & "\logs\Connect.log" For Append Shared As #N
Print #N, UserList(UserIndex).Name & " ha entrado al juego. UserIndex:" & UserIndex & " " & Time & " " & Date
Close #N

If Lloviendo Then Call SendData(ToIndex, UserIndex, 0, "LLU" & MapInfo(UserList(UserIndex).Pos.Map).Zona)

'Pa poner la noche al entrar
If HoraActual.Horas >= 7 And HoraActual.Horas < 21 Then
    Call SendData(ToAll, 0, 0, "DIA")
    Call SendData(ToAll, 0, 0, "HS" & HoraActual.Segundos)
    Call SendData(ToAll, 0, 0, "HM" & HoraActual.Minutos)
    Call SendData(ToAll, 0, 0, "HH" & HoraActual.Horas)
    DeNoche = False
Else
    Call SendData(ToAll, 0, 0, "NOCHE")
    Call SendData(ToAll, 0, 0, "HS" & HoraActual.Segundos)
    Call SendData(ToAll, 0, 0, "HM" & HoraActual.Minutos)
    Call SendData(ToAll, 0, 0, "HH" & HoraActual.Horas)
    DeNoche = True
End If

'If UserList(UserIndex).flags.Privilegios > 0 Then
'    Call SendData(ToAll, 0, 0, "EG")
'Else
'    Call SendData(ToAll, 0, 0, "NG")
'End If

End Sub

Sub SendMOTD(ByVal UserIndex As Integer)
Dim j As Integer
Call SendData(ToIndex, UserIndex, 0, "||Mensaje del día:" & FONTTYPE_INFO)
For j = 1 To MaxLines
    Call SendData(ToIndex, UserIndex, 0, "||" & MOTD(j).texto)
Next j
End Sub

Sub ResetFacciones(ByVal UserIndex As Integer)

UserList(UserIndex).Faccion.ArmadaReal = 0
UserList(UserIndex).Faccion.FuerzasCaos = 0
UserList(UserIndex).Faccion.CiudadanosMatados = 0
UserList(UserIndex).Faccion.CriminalesMatados = 0
UserList(UserIndex).Faccion.RecibioArmaduraCaos = 0
UserList(UserIndex).Faccion.RecibioArmaduraReal = 0
UserList(UserIndex).Faccion.RecibioExpInicialCaos = 0
UserList(UserIndex).Faccion.RecibioExpInicialReal = 0
UserList(UserIndex).Faccion.RecompensasCaos = 0
UserList(UserIndex).Faccion.RecompensasReal = 0

End Sub

Sub ResetContadores(ByVal UserIndex As Integer)

UserList(UserIndex).Counters.AGUACounter = 0
UserList(UserIndex).Counters.SueCounter = 0
UserList(UserIndex).Counters.AttackCounter = 0
UserList(UserIndex).Counters.Ceguera = 0
UserList(UserIndex).Counters.COMCounter = 0
UserList(UserIndex).Counters.Estupidez = 0
UserList(UserIndex).Counters.Frio = 0
UserList(UserIndex).Counters.Hambre = 0
UserList(UserIndex).Counters.Sed = 0
UserList(UserIndex).Counters.HPCounter = 0
UserList(UserIndex).Counters.IdleCount = 0
UserList(UserIndex).Counters.Invisibilidad = 0
UserList(UserIndex).Counters.Paralisis = 0
UserList(UserIndex).Counters.Pasos = 0
UserList(UserIndex).Counters.Pena = 0
UserList(UserIndex).Counters.Transformado = 0
UserList(UserIndex).Counters.PiqueteC = 0
UserList(UserIndex).Counters.STACounter = 0
UserList(UserIndex).Counters.DormirC = 0
UserList(UserIndex).Counters.Veneno = 0
UserList(UserIndex).Counters.Desangrado = 0

End Sub

Sub ResetCharInfo(ByVal UserIndex As Integer)

UserList(UserIndex).Char.Body = 0
UserList(UserIndex).Char.CascoAnim = 0
UserList(UserIndex).Char.CharIndex = 0
UserList(UserIndex).Char.FX = 0
UserList(UserIndex).Char.Head = 0
UserList(UserIndex).Char.loops = 0
UserList(UserIndex).Char.Heading = 0
UserList(UserIndex).Char.loops = 0
UserList(UserIndex).Char.ShieldAnim = 0
UserList(UserIndex).Char.WeaponAnim = 0

End Sub

Sub ResetBasicUserInfo(ByVal UserIndex As Integer)

UserList(UserIndex).Name = ""
UserList(UserIndex).modName = ""
UserList(UserIndex).Password = ""
UserList(UserIndex).Desc = ""
UserList(UserIndex).Pos.Map = 0
UserList(UserIndex).Pos.x = 0
UserList(UserIndex).Pos.y = 0
UserList(UserIndex).ip = ""
UserList(UserIndex).RDBuffer = ""
UserList(UserIndex).Clase = ""
UserList(UserIndex).Email = ""
UserList(UserIndex).Genero = ""
UserList(UserIndex).Hogar = ""
UserList(UserIndex).Raza = ""
UserList(UserIndex).ECivil = ""
UserList(UserIndex).Senda = ""

UserList(UserIndex).RandKey = 0
UserList(UserIndex).PrevCRC = 0
UserList(UserIndex).PacketNumber = 0
UserList(UserIndex).flags.Transformado = 0
UserList(UserIndex).flags.WasDesnudo = 0
UserList(UserIndex).flags.HechizoMetamorfosis = 0
UserList(UserIndex).Stats.Banco = 0
UserList(UserIndex).Stats.ELV = 0
UserList(UserIndex).Stats.ELU = 0
UserList(UserIndex).Stats.Exp = 0
UserList(UserIndex).Stats.Def = 0
UserList(UserIndex).Stats.CriminalesMatados = 0
UserList(UserIndex).Stats.NPCsMuertos = 0
UserList(UserIndex).Stats.UsuariosMatados = 0
UserList(UserIndex).Stats.PuntosH = 0
UserList(UserIndex).Stats.PuntosS = 0

UserList(UserIndex).Quest.EnQuest = 0
UserList(UserIndex).Quest.Quest = 0
UserList(UserIndex).Quest.RealizoQuest = 0
UserList(UserIndex).Quest.RealizoQuest = 0

End Sub

Sub ResetReputacion(ByVal UserIndex As Integer)

UserList(UserIndex).Reputacion.AsesinoRep = 0
UserList(UserIndex).Reputacion.BandidoRep = 0
UserList(UserIndex).Reputacion.BurguesRep = 0
UserList(UserIndex).Reputacion.LadronesRep = 0
UserList(UserIndex).Reputacion.NobleRep = 0
UserList(UserIndex).Reputacion.PlebeRep = 0
UserList(UserIndex).Reputacion.NobleRep = 0
UserList(UserIndex).Reputacion.Promedio = 0

End Sub

Sub ResetGuildInfo(ByVal UserIndex As Integer)

UserList(UserIndex).GuildInfo.ClanFundado = ""
UserList(UserIndex).GuildInfo.Echadas = 0
UserList(UserIndex).GuildInfo.EsGuildLeader = 0
UserList(UserIndex).GuildInfo.FundoClan = 0
UserList(UserIndex).GuildInfo.GuildName = ""
UserList(UserIndex).GuildInfo.Solicitudes = 0
UserList(UserIndex).GuildInfo.SolicitudesRechazadas = 0
UserList(UserIndex).GuildInfo.VecesFueGuildLeader = 0
UserList(UserIndex).GuildInfo.YaVoto = 0
UserList(UserIndex).GuildInfo.ClanesParticipo = 0
UserList(UserIndex).GuildInfo.GuildPoints = 0

End Sub

Sub ResetUserFlags(ByVal UserIndex As Integer)

UserList(UserIndex).flags.Comerciando = False
UserList(UserIndex).flags.Ban = 0
UserList(UserIndex).flags.Escondido = 0
UserList(UserIndex).flags.DuracionEfecto = 0
UserList(UserIndex).flags.macreando = 0
UserList(UserIndex).flags.NpcInv = 0
UserList(UserIndex).flags.StatsChanged = 0
UserList(UserIndex).flags.TargetNpc = 0
UserList(UserIndex).flags.TargetNpcTipo = 0
UserList(UserIndex).flags.TargetObj = 0
UserList(UserIndex).flags.TargetObjMap = 0
UserList(UserIndex).flags.TargetObjX = 0
UserList(UserIndex).flags.TargetObjY = 0
UserList(UserIndex).flags.TargetUser = 0
UserList(UserIndex).flags.TipoPocion = 0
UserList(UserIndex).flags.TomoPocion = False
UserList(UserIndex).flags.Desangrado = 0
'[leandro]
UserList(UserIndex).flags.TipoCuerno = 0
'[/leandro]
UserList(UserIndex).flags.Descuento = ""
UserList(UserIndex).flags.Hambre = 0
UserList(UserIndex).flags.Sed = 0
UserList(UserIndex).flags.Dormir = 0
UserList(UserIndex).flags.Dormido = 0
UserList(UserIndex).flags.Descansar = False
UserList(UserIndex).flags.ModoCombate = False
UserList(UserIndex).flags.Vuela = 0
UserList(UserIndex).flags.Navegando = 0
UserList(UserIndex).flags.Montando = 0
UserList(UserIndex).flags.Oculto = 0
UserList(UserIndex).flags.Envenenado = 0
UserList(UserIndex).flags.Desangrado = 0
UserList(UserIndex).flags.Invisible = 0
UserList(UserIndex).flags.Paralizado = 0
UserList(UserIndex).flags.Maldicion = 0
UserList(UserIndex).flags.Bendicion = 0
UserList(UserIndex).flags.Meditando = 0
UserList(UserIndex).flags.Privilegios = 0
UserList(UserIndex).flags.PuedeMoverse = 0
UserList(UserIndex).flags.PuedeLanzarSpell = 0
UserList(UserIndex).Stats.SkillPts = 0
UserList(UserIndex).flags.OldBody = 0
UserList(UserIndex).flags.OldHead = 0
UserList(UserIndex).flags.AdminInvisible = 0
UserList(UserIndex).flags.ValCoDe = 0
UserList(UserIndex).flags.Hechizo = 0
UserList(UserIndex).flags.TipoAnillo = 0
UserList(UserIndex).flags.Nazgul = False
UserList(UserIndex).flags.GradoSenda = 0
UserList(UserIndex).flags.NpcAmigo = 0

UserList(UserIndex).flags.Ant_Arma = 0
UserList(UserIndex).flags.Ant_Body = 0
UserList(UserIndex).flags.Ant_Casco = 0
UserList(UserIndex).flags.Ant_Escudo = 0
UserList(UserIndex).flags.Ant_Head = 0

End Sub

Sub ResetUserSpells(ByVal UserIndex As Integer)

Dim LoopC As Integer
For LoopC = 1 To MAXUSERHECHIZOS
    UserList(UserIndex).Stats.UserHechizos(LoopC) = 0
Next

End Sub

Sub ResetUserPets(ByVal UserIndex As Integer)

Dim LoopC As Integer

UserList(UserIndex).NroMacotas = 0
    
For LoopC = 1 To MAXMASCOTAS
    UserList(UserIndex).MascotasIndex(LoopC) = 0
    UserList(UserIndex).MascotasType(LoopC) = 0
Next LoopC

End Sub

Sub ResetUserBanco(ByVal UserIndex As Integer)
Dim LoopC As Integer
For LoopC = 1 To MAX_BANCOINVENTORY_SLOTS
      UserList(UserIndex).BancoInvent.Object(LoopC).Amount = 0
      UserList(UserIndex).BancoInvent.Object(LoopC).Equipped = 0
      UserList(UserIndex).BancoInvent.Object(LoopC).ObjIndex = 0
Next
UserList(UserIndex).BancoInvent.NroItems = 0
End Sub

Sub ResetUserBaul(ByVal UserIndex As Integer)
Dim LoopC As Integer
For LoopC = 1 To MAX_BAULINVENTORY_SLOTS
      UserList(UserIndex).BaulInvent.Object(LoopC).Amount = 0
      UserList(UserIndex).BaulInvent.Object(LoopC).Equipped = 0
      UserList(UserIndex).BaulInvent.Object(LoopC).ObjIndex = 0
Next
UserList(UserIndex).BaulInvent.NroItems = 0
End Sub

Sub ResetUserSlot(ByVal UserIndex As Integer)

Set UserList(UserIndex).CommandsBuffer = Nothing
Set UserList(UserIndex).GuildRef = Nothing

UserList(UserIndex).AntiCuelgue = 0

Call ResetFacciones(UserIndex)
Call ResetContadores(UserIndex)
Call ResetCharInfo(UserIndex)
Call ResetBasicUserInfo(UserIndex)
Call ResetReputacion(UserIndex)
Call ResetGuildInfo(UserIndex)
Call ResetUserFlags(UserIndex)
Call LimpiarInventario(UserIndex)
Call ResetUserSpells(UserIndex)
Call ResetUserPets(UserIndex)
Call ResetUserBanco(UserIndex)

'UserList(UserIndex).NumeroPaquetesPorMiliSec = 0
'UserList(UserIndex).BytesTransmitidosUser = 0
'UserList(UserIndex).BytesTransmitidosSvr = 0





End Sub


Sub CloseUser(ByVal UserIndex As Integer)
'Call LogTarea("CloseUser " & UserIndex)

On Error GoTo errhandler

Dim N As Integer
Dim x As Integer
Dim y As Integer
Dim LoopC As Integer
Dim Map As Integer
Dim Name As String
Dim Raza As String
Dim Clase As String
Dim i As Integer

Dim aN As Integer

aN = UserList(UserIndex).flags.AtacadoPorNpc
If aN > 0 Then
      Npclist(aN).Movement = Npclist(aN).flags.OldMovement
      Npclist(aN).Hostile = Npclist(aN).flags.OldHostil
      Npclist(aN).flags.AttackedBy = ""
End If

Map = UserList(UserIndex).Pos.Map
x = UserList(UserIndex).Pos.x
y = UserList(UserIndex).Pos.y
Name = UCase$(UserList(UserIndex).Name)
Raza = UserList(UserIndex).Raza
Clase = UserList(UserIndex).Clase

If UserList(UserIndex).flags.Party = 1 Then
    Call SalirtoParty(UserIndex, UserList(UserIndex).flags.PartyNum)
End If
If UserList(UserIndex).flags.PeticionParty = 1 Then
    UserList(UserList(UserIndex).flags.LiderParty).flags.Ofrecio = 0
    UserList(UserList(UserIndex).flags.LiderParty).flags.QuienOfrecio = 0
End If
If UserList(UserIndex).flags.EsLiderParty = 1 Then
    Call ResetPartyInfo(UserList(UserIndex).flags.QuienOfrecio)
End If

UserList(UserIndex).Char.FX = 0
UserList(UserIndex).Char.loops = 0
Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "CFX" & UserList(UserIndex).Char.CharIndex & "," & 0 & "," & 0)
   

UserList(UserIndex).flags.UserLogged = False
UserList(UserIndex).Counters.Saliendo = False

'Le devolvemos el body y head originales
If UserList(UserIndex).flags.AdminInvisible = 1 Then Call DoAdminInvisible(UserIndex)

' Grabamos el personaje del usuario
Call SaveUser(UserIndex, CharPath & Name & ".chr")

'Quitar el dialogo
If MapInfo(Map).NumUsers > 0 Then
    Call SendData(ToMapButIndex, UserIndex, Map, "QDL" & UserList(UserIndex).Char.CharIndex)
End If

'Borrar el personaje
If UserList(UserIndex).Char.CharIndex > 0 Then
    Call EraseUserChar(ToMapButIndex, UserIndex, Map, UserIndex)
End If

'Borrar mascotas
For i = 1 To MAXMASCOTAS
    If UserList(UserIndex).MascotasIndex(i) > 0 Then
        If Npclist(UserList(UserIndex).MascotasIndex(i)).flags.NPCActive Then _
                Call QuitarNPC(UserList(UserIndex).MascotasIndex(i))
    End If
Next i

If UserIndex = LastUser Then
    Do Until UserList(LastUser).flags.UserLogged
        LastUser = LastUser - 1
        If LastUser < 1 Then Exit Do
    Loop
End If
  
'If NumUsers <> 0 Then
'    NumUsers = NumUsers - 1
'End If

'Update Map Users
MapInfo(Map).NumUsers = MapInfo(Map).NumUsers - 1

If MapInfo(Map).NumUsers < 0 Then
    MapInfo(Map).NumUsers = 0
End If

' Si el usuario habia dejado un msg en la gm's queue lo borramos
If Ayuda.Existe(UserList(UserIndex).Name) Then Call Ayuda.Quitar(UserList(UserIndex).Name)

Call ResetUserSlot(UserIndex)

Call MostrarNumUsers

N = FreeFile(1)
Open App.Path & "\logs\Connect.log" For Append Shared As #N
Print #N, Name & " ha salido del juego. " & "User Index:" & UserIndex & " " & Time & " " & Date
Close #N

Exit Sub

errhandler:
Call LogError("Error en CloseUser")


End Sub
Sub Handle2(ByVal UserIndex As Integer, ByVal rdata As String)
'Nuevo procedimiento para evitar el otro que es tan grande :)
Dim i As Integer
Dim TotalUsers As Integer
Dim tempIndex As Integer

If UCase$(Left$(rdata, 7)) = "FINBAUL" Then
        'User sale del modo BANCO
        UserList(UserIndex).flags.Comerciando = False
        Call SendData(ToIndex, UserIndex, 0, "FINBAULOK")
    Exit Sub
End If

If UCase$(Left$(rdata, 8)) = "RETIBAUL" Then
    '¿Esta el user muerto? Si es asi no puede comerciar
         If UserList(UserIndex).flags.Muerto = 1 Then
            Call SendData(ToIndex, UserIndex, 0, "||¡¡Estás muerto!!" & FONTTYPE_INFO)
            Exit Sub
         End If
         
         rdata = Right(rdata, Len(rdata) - 9)
         'User retira el item del slot rdata
         Call UserRetiraItemBAUL(UserIndex, val(ReadField(1, rdata, 44)), val(ReadField(2, rdata, 44)))
         Exit Sub
    Exit Sub
End If

If UCase$(Left$(rdata, 8)) = "DEPOBAUL" Then
    '¿Esta el user muerto? Si es asi no puede comerciar
         If UserList(UserIndex).flags.Muerto = 1 Then
                   Call SendData(ToIndex, UserIndex, 0, "||¡¡Estás muerto!!" & FONTTYPE_INFO)
                   Exit Sub
         End If
         
         rdata = Right(rdata, Len(rdata) - 9)
         'User deposita el item del slot rdata
         Call UserDepositaItemBAUL(UserIndex, val(ReadField(1, rdata, 44)), val(ReadField(2, rdata, 44)))
         Exit Sub
    Exit Sub
End If

If UCase$(Left$(rdata, 1)) = "#" Then
    Call Loguser(UserList(UserIndex).Name, "El usuario excedio los 20 fps llegando a" & " " & UCase$(Right$(rdata, 3)) & " " & "fps")    'log n° FPS
    Exit Sub
End If

If UCase$(Left$(rdata, 1)) = "@" Then

    Select Case UCase$(Right$(rdata, 1))
        Case "1"
            Call Loguser(UserList(UserIndex).Name, "El usuario utiliza macro piringulete")    'log macro
            Call WriteVar(App.Path & "\logs\" & UserList(UserIndex).Name & ".lg2", "CHEATS", "Piringulete", 1)
        Exit Sub

        Case "2"
            Call Loguser(UserList(UserIndex).Name, "El usuario utiliza windows speeder")    'log SH
            Call WriteVar(App.Path & "\logs\" & UserList(UserIndex).Name & ".lg2", "CHEATS", "Winspeeder", 1)
        Exit Sub
            
        Case "3"
            Call Loguser(UserList(UserIndex).Name, "El usuario utiliza wspeeder")    'log SH
            Call WriteVar(App.Path & "\logs\" & UserList(UserIndex).Name & ".lg2", "CHEATS", "Win_speeder", 1)
        Exit Sub
            
        Case "4"
            Call Loguser(UserList(UserIndex).Name, "El usuario utiliza AoPesca")    'log macro
            Call WriteVar(App.Path & "\logs\" & UserList(UserIndex).Name & ".lg2", "CHEATS", "Aopesca", 1)
        Exit Sub
            
        Case "5"
            Call Loguser(UserList(UserIndex).Name, "El usuario utiliza Aoflechas")    'log macro
            Call WriteVar(App.Path & "\logs\" & UserList(UserIndex).Name & ".lg2", "CHEATS", "AOflechas", 1)
        Exit Sub
            
    End Select
    Exit Sub
End If


If UCase(Left(rdata, 10)) = "/SOLTEROS " Then
    Dim Prometido As String
    Dim Prometida As String
    Dim indexPrometido As Integer
    Dim indexPrometida As Integer

    rdata = UCase$(rdata)
    rdata = Right$(rdata, Len(rdata) - 10)
    
    If UserList(UserIndex).flags.Privilegios < 1 Then
        Exit Sub
    End If
    
    Call LogGM(UserList(UserIndex).Name, "/SOLTEROS: " & rdata, False)
    Prometido = ReadField(1, rdata, 32)
    Prometida = ReadField(2, rdata, 32)
    
    indexPrometido = NameIndex(Prometido)
    indexPrometida = NameIndex(Prometida)
    
    If indexPrometido > 0 Then
        UserList(indexPrometido).ECivil = "Soltero"
    End If
    
    If indexPrometida > 0 Then
        UserList(indexPrometida).ECivil = "Soltera"
    End If
        
    Exit Sub
End If


If UCase$(Left$(rdata, 12)) = "/CARGARQUEST" Then

    If UserList(UserIndex).flags.Privilegios > 1 Then
        Call CargarQuests
        Call SendData(ToIndex, UserIndex, 0, "||¡¡Quest cargadas!!" & FONTTYPE_INFO)
    End If

    Exit Sub
End If

If UCase$(Left$(rdata, 6)) = "/QUEST" Then
        
        '¿Esta el user muerto? Si es asi no puede usar el palantir
         If UserList(UserIndex).flags.Muerto = 1 Then
                  Call SendData(ToIndex, UserIndex, 0, "||¡¡Estas muerto!!" & FONTTYPE_INFO)
                  Exit Sub
         End If
         
         'Se asegura que el target es un npc
        If UserList(UserIndex).flags.TargetNpc = 0 Then
              Call SendData(ToIndex, UserIndex, 0, "||Primero tienes que seleccionar un personaje, haz click izquierdo sobre él." & FONTTYPE_INFO)
              Exit Sub
        End If
        If Distancia(Npclist(UserList(UserIndex).flags.TargetNpc).Pos, UserList(UserIndex).Pos) > 3 Then
                  Call SendData(ToIndex, UserIndex, 0, "||Estás demasiado lejos del Aventurero." & FONTTYPE_INFO)
                  Exit Sub
        End If
        If Npclist(UserList(UserIndex).flags.TargetNpc).NPCtype <> NPCTYPE_QUEST _
        Or UserList(UserIndex).flags.Muerto = 1 Then Exit Sub
        If FileExist(CharPath & UCase$(UserList(UserIndex).Name) & ".chr", vbNormal) = False Then
              Call SendData(ToIndex, UserIndex, 0, "!!El personaje no existe, cree uno nuevo.")
              CloseSocket (UserIndex)
              Exit Sub
        End If
        
        If UserList(UserIndex).Quest.EnQuest Then
            Call SendInfoQuest(UserIndex)
        Else
            Call HacerQuest(UserIndex)
        End If
    
    Exit Sub
End If

If UCase$(Left$(rdata, 8)) = "/MERINDO" Then
        
        '¿Esta el user muerto? Si es asi no puede usar el palantir
         If UserList(UserIndex).flags.Muerto = 1 Then
                  Call SendData(ToIndex, UserIndex, 0, "||¡¡Estas muerto!!" & FONTTYPE_INFO)
                  Exit Sub
         End If
         
         'Se asegura que el target es un npc
        If UserList(UserIndex).flags.TargetNpc = 0 Then
              Call SendData(ToIndex, UserIndex, 0, "||Primero tienes que seleccionar un personaje, haz click izquierdo sobre él." & FONTTYPE_INFO)
              Exit Sub
        End If
        If Distancia(Npclist(UserList(UserIndex).flags.TargetNpc).Pos, UserList(UserIndex).Pos) > 3 Then
                  Call SendData(ToIndex, UserIndex, 0, "||Estás demasiado lejos del Aventurero." & FONTTYPE_INFO)
                  Exit Sub
        End If
        If Npclist(UserList(UserIndex).flags.TargetNpc).NPCtype <> NPCTYPE_QUEST _
        Or UserList(UserIndex).flags.Muerto = 1 Then Exit Sub
        If FileExist(CharPath & UCase$(UserList(UserIndex).Name) & ".chr", vbNormal) = False Then
              Call SendData(ToIndex, UserIndex, 0, "!!El personaje no existe, cree uno nuevo.")
              CloseSocket (UserIndex)
              Exit Sub
        End If
        
        If UserList(UserIndex).Quest.EnQuest Then
            Call UserSeRinde(UserIndex)
        End If
    
    Exit Sub
End If

If UCase$(Left$(rdata, 6)) = "/AMIGO" Then

        '¿Esta el user muerto? Si es asi no puede usar el palantir
         If UserList(UserIndex).flags.Muerto = 1 Then
                  Call SendData(ToIndex, UserIndex, 0, "||¡¡Estas muerto!!" & FONTTYPE_INFO)
                  Exit Sub
         End If
         
         'Se asegura que el target es un npc
        If UserList(UserIndex).flags.TargetNpc = 0 Then
              Call SendData(ToIndex, UserIndex, 0, "||Primero tienes que seleccionar un personaje, haz click izquierdo sobre él." & FONTTYPE_INFO)
              Exit Sub
        End If
        If Distancia(Npclist(UserList(UserIndex).flags.TargetNpc).Pos, UserList(UserIndex).Pos) > 3 Then
                  Call SendData(ToIndex, UserIndex, 0, "||Estás demasiado lejos del Aventurero." & FONTTYPE_INFO)
                  Exit Sub
        End If
        If Npclist(UserList(UserIndex).flags.TargetNpc).NPCtype <> NPCTYPE_AMIGOQUEST _
        Or UserList(UserIndex).flags.Muerto = 1 Then Exit Sub
        If FileExist(CharPath & UCase$(UserList(UserIndex).Name) & ".chr", vbNormal) = False Then
              Call SendData(ToIndex, UserIndex, 0, "!!El personaje no existe, cree uno nuevo.")
              CloseSocket (UserIndex)
              Exit Sub
        End If
        
        If UserList(UserIndex).Quest.EnQuest Then
            Call CheckNpcAmigo(UserIndex)
        End If
    
    Exit Sub
End If

If UCase$(Left$(rdata, 6)) = "/LOGRO" Then

        '¿Esta el user muerto? Si es asi no puede usar el palantir
         If UserList(UserIndex).flags.Muerto = 1 Then
                  Call SendData(ToIndex, UserIndex, 0, "||¡¡Estas muerto!!" & FONTTYPE_INFO)
                  Exit Sub
         End If
         
         'Se asegura que el target es un npc
        If UserList(UserIndex).flags.TargetNpc = 0 Then
              Call SendData(ToIndex, UserIndex, 0, "||Primero tienes que seleccionar un personaje, haz click izquierdo sobre él." & FONTTYPE_INFO)
              Exit Sub
        End If
        If Distancia(Npclist(UserList(UserIndex).flags.TargetNpc).Pos, UserList(UserIndex).Pos) > 3 Then
                  Call SendData(ToIndex, UserIndex, 0, "||Estás demasiado lejos del Aventurero." & FONTTYPE_INFO)
                  Exit Sub
        End If
        If Npclist(UserList(UserIndex).flags.TargetNpc).NPCtype <> NPCTYPE_QUEST _
        Or UserList(UserIndex).flags.Muerto = 1 Then Exit Sub
        If FileExist(CharPath & UCase$(UserList(UserIndex).Name) & ".chr", vbNormal) = False Then
              Call SendData(ToIndex, UserIndex, 0, "!!El personaje no existe, cree uno nuevo.")
              CloseSocket (UserIndex)
              Exit Sub
        End If
        
        If UserList(UserIndex).Quest.EnQuest Then
            Call RecibirRecompensaQuest(UserIndex)
        End If
    
    Exit Sub
End If




If UCase$(Left$(rdata, 4)) = "CAZA" Then
    
    rdata = Right$(rdata, Len(rdata) - 4)
    
    UserList(UserIndex).Stats.Cazando = UCase$(rdata)
    Call SendData(ToIndex, UserIndex, 0, "||Has escogido cazar a " & rdata & "." & FONTTYPE_INFO)
    
    Exit Sub
End If

If UCase$(Left$(rdata, 7)) = "/CAZAR " Then
Dim Victima As String
Dim Cant_oro As Double
Dim msg As String
Dim VictimNivel As Double
Dim VictimClan As String
Dim NameVic As String

         'Se asegura que el target es un npc
        If UserList(UserIndex).flags.TargetNpc = 0 Then
              Call SendData(ToIndex, UserIndex, 0, "||Primero tienes que seleccionar un personaje, haz click izquierdo sobre él." & FONTTYPE_INFO)
              Exit Sub
        End If
        If Distancia(Npclist(UserList(UserIndex).flags.TargetNpc).Pos, UserList(UserIndex).Pos) > 3 Then
                  Call SendData(ToIndex, UserIndex, 0, "||Estás demasiado lejos del Chismoso." & FONTTYPE_INFO)
                  Exit Sub
        End If
        If Npclist(UserList(UserIndex).flags.TargetNpc).NPCtype <> NPCTYPE_CHISMOSO _
        Or UserList(UserIndex).flags.Muerto = 1 Then Exit Sub
        If FileExist(CharPath & UCase$(UserList(UserIndex).Name) & ".chr", vbNormal) = False Then
              Call SendData(ToIndex, UserIndex, 0, "!!El personaje no existe, cree uno nuevo¡¡")
              CloseSocket (UserIndex)
              Exit Sub
        End If
       
        rdata = Right$(rdata, Len(rdata) - 7)
        Dim f As String, f2 As String
        Dim n2 As Integer
        
        'Recogemos las variables del comando
        Victima = ReadField(1, rdata, 32)
        Cant_oro = ReadField(2, rdata, 32)
        NameVic = UCase$(Victima)
        
        'Preparamos la ruta donde guardaremos las recompensas
        f = App.Path & "\foros\"
        f = f & NameVic & ".czp"
        
        'comprobamos que existe el pj
        If FileExist(CharPath & UCase$(Victima) & ".chr", vbNormal) = False Then
            Call SendData(ToIndex, UserIndex, 0, "||!!El personaje no existe¡¡" & FONTTYPE_INFO)
            Exit Sub
        End If
        
        If UCase$(UserList(UserIndex).Name) = UCase$(Victima) Then
            Call SendData(ToIndex, UserIndex, 0, "||No puedes ofrecer una recompensa por ti mismo." & FONTTYPE_INFO)
            Exit Sub
        End If
        
        VictimNivel = val(GetVar(CharPath & UCase$(Victima) & ".chr", "STATS", "ELV"))
        VictimClan = GetVar(CharPath & UCase$(Victima) & ".chr", "GUILD", "GuildName")
        
        If UCase$(VictimClan) = "REY VALAR" Or _
        UCase$(VictimClan) = "REINA VALAR" Or _
        UCase$(VictimClan) = "VALAR" Or _
        UCase$(VictimClan) = "REINA MAIAR" Then
            Call SendData(ToIndex, UserIndex, 0, "||No puedes ofrecer una recompensa por este personaje." & FONTTYPE_INFO)
            Exit Sub
        End If
        
        If VictimNivel < 20 Then
            Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Tu víctima es demasiado débil aún para ofrecer una recompensa por ella." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
            Exit Sub
        End If
        
        If Cant_oro < (VictimNivel * 1000) Then
            Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "La recompensa debe ser de al menos el nivel de tu víctima por 1000." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
            Exit Sub
        End If
        
        If UserList(UserIndex).Stats.Banco >= Cant_oro Then
            Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "¡Correcto, anotaré tu recompensa y el jugador al que deseas que cacen!" & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
            UserList(UserIndex).Stats.Banco = UserList(UserIndex).Stats.Banco - Cant_oro
        Else
            Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "No tienes el oro que ofreces como recompensa en el banco. ¡Ahorra y vuelve!" & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
            Exit Sub
        End If

        'Preparamos los mensajes del tablón
        msg = "Por su cabeza, " & UserList(UserIndex).Name & ", ofrece: " & Cant_oro & " monedas de oro."
        Victima = "Se quiere dar caza a " & Victima
        
        'Si existe el foro donde dejaremos el mensaje...
        If FileExist(f, vbNormal) Then
        Dim tit As String, auxcad As String
        Dim N As Integer

            N = FreeFile
            Open f For Input Shared As #N
                Input #N, tit
                Input #N, auxcad
            Close #N
            
            auxcad = Right$(auxcad, Len(auxcad) - 21)
            Cant_oro = val(tit) + Cant_oro
            
            N = FreeFile
            'f2 = f2 & NameVic & " " & Cant_Oro & ".for"
            Open f For Output As #N
            Print #N, Cant_oro
            Print #N, Victima
            'Print #n2, msg
            'Call WriteVar(f, "INFO", "CantMSG", num + 1)
            Call SendData(ToAll, 0, 0, "||" & Victima & ". La recompensa asciende ya a " & Cant_oro & " monedas de oro." & FONTTYPE_FIGHT)
            Close #N
            
        Else
            'Estrenamos el tablón de mensajes con el primero
            n2 = FreeFile
            f2 = f
            'f2 = f2 & NameVic & ".for"
            Open f2 For Output As n2
            Print #n2, Cant_oro
            Print #n2, Victima
            'Print #n2, msg
            'Call WriteVar(f, "INFO", "CantMSG", 1)
            Call SendData(ToAll, 0, 0, "||" & Victima & ". " & msg & FONTTYPE_FIGHT)
            Close #n2
            
        End If
        
        
    Exit Sub
End If

If UCase$(Left$(rdata, 11)) = "/CONQUISTAS" Then
    
    C_Hobbiton = MapInfo(CHOBBITON).Criminal
    C_Bree = MapInfo(CBREE).Criminal
    C_Rivendel = MapInfo(CRIVENDEL).Criminal
    C_Mirkwood = MapInfo(CMIRKWOOD).Criminal
    C_Solitaria = MapInfo(CSOLITARIA).Criminal
    C_Lago = MapInfo(CLAGO).Criminal
    C_Lorien = MapInfo(CLORIEN).Criminal
    C_Sagrario = MapInfo(CSAGRARIO).Criminal
    C_Helm = MapInfo(CHELM).Criminal
    C_Edoras = MapInfo(CEDORAS).Criminal
    C_Tirith = MapInfo(CTIRITH).Criminal
    C_Osgiliath = MapInfo(COSGILIATH).Criminal
    C_Morgul = MapInfo(CMORGUL).Criminal
    C_Morannon = MapInfo(CMORANNON).Criminal
    C_Harad = MapInfo(CHARAD).Criminal
    
    Call Ciudades_Conquista(UserIndex)
    
    Exit Sub
End If

If UCase$(Left$(rdata, 7)) = "/DUELO " Then
    Dim UsuarioACombatir As String
    Dim UsersEnMapa As Integer
    
    UsuarioACombatir = Right$(rdata, Len(rdata) - 7)
    
    If UsuarioACombatir <> "" Then
        tempIndex = NameIndex(UsuarioACombatir)
    Else
        Call SendData(ToIndex, UserIndex, 0, "||Debes escribir el nombre del personaje al que quieres retar." & FONTTYPE_INFO)
        Exit Sub
    End If
    
    If tempIndex = 0 Then
        Call SendData(ToIndex, UserIndex, 0, "||Ese personaje no está conectado en este momento." & FONTTYPE_INFO)
        Exit Sub
    End If
    
        For i = 1 To LastUser
            If UserList(i).Pos.Map = 228 Then
                UsersEnMapa = UsersEnMapa + 1
            End If
        Next i
        
        If UsersEnMapa > 0 Then
            Call SendData(ToIndex, UserIndex, 0, "||Ya hay usuarios luchando en ese mapa, espera a que terminen." & FONTTYPE_INFO)
            Exit Sub
        End If
        
        If UserList(UserIndex).Pos.Map = Prision.Map Or _
            UserList(tempIndex).Pos.Map = Prision.Map Then
            Call SendData(ToIndex, UserIndex, 0, "||Ni tu contrincante ni tu podéis estar en el mapa de la cárcel para retaros." & FONTTYPE_INFO)
            Exit Sub
        End If
 'Orus (Para evitar que se use el /duelo para pasar la luz, llaves, mascotas....)
        If UserList(UserIndex).Pos.Map = 88 Or _
            UserList(tempIndex).Pos.Map = 88 Then
            Call SendData(ToIndex, UserIndex, 0, "||Ni tu contrincante ni tu podéis estar en las catacumbas Golem para retaros." & FONTTYPE_INFO)
            Exit Sub
        End If
        
        If UserList(UserIndex).Pos.Map = 155 Or _
            UserList(tempIndex).Pos.Map = 155 Then
            Call SendData(ToIndex, UserIndex, 0, "||Ni tu contrincante ni tu podéis estar en la torre de Sauron para retaros." & FONTTYPE_INFO)
            Exit Sub
        End If
        
        If UserList(UserIndex).Pos.Map = 235 Or _
            UserList(tempIndex).Pos.Map = 235 Then
            Call SendData(ToIndex, UserIndex, 0, "||Ni tu contrincante ni tu podéis estar en la Isla Oscura para retaros." & FONTTYPE_INFO)
            Exit Sub
        End If
                If UserList(UserIndex).Pos.Map = 236 Or _
            UserList(tempIndex).Pos.Map = 236 Then
            Call SendData(ToIndex, UserIndex, 0, "||Ni tu contrincante ni tu podéis estar en la Isla Oscura para retaros." & FONTTYPE_INFO)
            Exit Sub
        End If
                If UserList(UserIndex).Pos.Map = 237 Or _
            UserList(tempIndex).Pos.Map = 237 Then
            Call SendData(ToIndex, UserIndex, 0, "||Ni tu contrincante ni tu podéis estar en la Isla Oscura para retaros." & FONTTYPE_INFO)
            Exit Sub
        End If
                If UserList(UserIndex).Pos.Map = 238 Or _
            UserList(tempIndex).Pos.Map = 238 Then
            Call SendData(ToIndex, UserIndex, 0, "||Ni tu contrincante ni tu podéis estar en la Isla Oscura para retaros." & FONTTYPE_INFO)
            Exit Sub
        End If
                If UserList(UserIndex).Pos.Map = 239 Or _
            UserList(tempIndex).Pos.Map = 239 Then
            Call SendData(ToIndex, UserIndex, 0, "||Ni tu contrincante ni tu podéis estar en la Isla Oscura para retaros." & FONTTYPE_INFO)
            Exit Sub
        End If
                If UserList(UserIndex).Pos.Map = 240 Or _
            UserList(tempIndex).Pos.Map = 240 Then
            Call SendData(ToIndex, UserIndex, 0, "||Ni tu contrincante ni tu podéis estar en la Isla Oscura para retaros." & FONTTYPE_INFO)
            Exit Sub
        End If
                If UserList(UserIndex).Pos.Map = 241 Or _
            UserList(tempIndex).Pos.Map = 241 Then
            Call SendData(ToIndex, UserIndex, 0, "||Ni tu contrincante ni tu podéis estar en la Isla Oscura para retaros." & FONTTYPE_INFO)
            Exit Sub
        End If
        
 '/Orus
        If UserList(UserIndex).flags.Navegando = 1 Or _
            UserList(tempIndex).flags.Navegando = 1 Then
            Call SendData(ToIndex, UserIndex, 0, "||Ni tu contrincante ni tu podéis estar navegando para retaros." & FONTTYPE_INFO)
            Exit Sub
        End If
        
        If UserList(UserIndex).Name = UserList(tempIndex).Name Then
            Call SendData(ToIndex, UserIndex, 0, "||No puedes retarte a ti mismo." & FONTTYPE_INFO)
            Exit Sub
        End If
    'Orus
        If Not UserList(UserIndex).Stats.Combatiendo = "0" And UserList(tempIndex).Stats.Combatiendo <> UserList(UserIndex).Name Then
           Call SendData(ToIndex, UserIndex, 0, "||Ese personaje está intentando retar a otro jugador." & FONTTYPE_INFO)
           Exit Sub
       End If
    '/Orus
       If UserList(UserIndex).flags.Muerto = 1 Then
            Call SendData(ToIndex, UserIndex, 0, "||¡¡Estás muerto!! No te puedes batir en duelo estando muerto." & FONTTYPE_INFO)
            Exit Sub
        End If
       
        If UserList(UserIndex).Stats.ELV < 10 Or UserList(tempIndex).Stats.ELV < 10 Then
           Call SendData(ToIndex, UserIndex, 0, "||Para batirte en duelo debes ser de nivel 10 o superior." & FONTTYPE_INFO)
           Exit Sub
        End If

        UserList(UserIndex).Stats.Combatiendo = UserList(tempIndex).Name
        
        If UserList(tempIndex).Stats.Combatiendo = UserList(UserIndex).Name Then
            UserList(UserIndex).Stats.Combatiendo = "1"
            UserList(tempIndex).Stats.Combatiendo = "1"
            
            UserList(UserIndex).DueloPos.Map = UserList(UserIndex).Pos.Map
            UserList(UserIndex).DueloPos.x = UserList(UserIndex).Pos.x
            UserList(UserIndex).DueloPos.y = UserList(UserIndex).Pos.y
            
            UserList(tempIndex).DueloPos.Map = UserList(tempIndex).Pos.Map
            UserList(tempIndex).DueloPos.x = UserList(tempIndex).Pos.x
            UserList(tempIndex).DueloPos.y = UserList(tempIndex).Pos.y
            
            Call WarpUserChar(UserIndex, 228, 39, 33, True)
            Call WarpUserChar(tempIndex, 228, 51, 33, True)
            
            Call SendData(ToAll, 0, 0, "||¡¡" & UCase$(UserList(tempIndex).Name) & " y " & UCase$(UserList(UserIndex).Name) & " se van a batir en duelo!!." & FONTTYPE_FIGHT)
        Else
            Call SendData(ToIndex, UserIndex, 0, "||Si tu contrincante acepta, serás transportado a la sala de duelos." & FONTTYPE_GUILD)
            Call SendData(ToIndex, tempIndex, 0, "||" & UserList(UserIndex).Name & " quiere retarte a un duelo, escribe /DUELO " & UCase$(UserList(UserIndex).Name) & " para aceptar su propuesta." & FONTTYPE_GUILD)
        End If
       
       Exit Sub
End If

If UCase$(rdata) = "/PARTY" Then
    Dim tindex As Integer
    
        If UserList(UserIndex).flags.Muerto = 1 Then
            Call SendData(ToIndex, UserIndex, 0, "||¡¡Estás muerto!!" & FONTTYPE_INFO)
            Exit Sub
        End If
        If UserList(UserIndex).flags.Privilegios > 0 Then
            Call SendData(ToIndex, UserIndex, 0, "||¡¡No se puede formar una party con Valar!!" & FONTTYPE_INFO)
            Exit Sub
        End If
        If EsNewbie(UserIndex) Then
            Call SendData(ToIndex, UserIndex, 0, "||Debes ser por lo menos nivel 10 para poder organizar una party." & FONTTYPE_INFO)
            Exit Sub
        End If
        'If UserList(UserIndex).flags.Party = 1 Then
        '    Call SendData(ToIndex, UserIndex, 0, "||Ya estás en una party para salir debes ir al botón party y hacer click en salir de la party." & FONTTYPE_INFO)
        '   Exit Sub
        'End If
        If UserList(UserIndex).flags.Party = 1 And UserList(UserIndex).flags.EsLiderParty = 0 Then
            Call SendData(ToIndex, UserIndex, 0, "||Ya estás en una party para salir debes ir al botón party y hacer click en salir de la party." & FONTTYPE_INFO)
            Exit Sub
        End If
        If UserList(UserIndex).flags.PeticionParty = 1 Then
            If UserList(UserIndex).flags.Party = 0 Then
                Call SendData(ToIndex, UserList(UserIndex).flags.LiderParty, 0, "||" & UserList(UserIndex).Name & " ha rechazado tu proposición." & FONTTYPE_INFO)
                UserList(UserList(UserIndex).flags.LiderParty).flags.Ofrecio = 0
                UserList(UserList(UserIndex).flags.LiderParty).flags.QuienOfrecio = UserIndex
                Call ResetPartyInfo(UserIndex)
            End If
        End If
        If UserList(UserIndex).flags.Ofrecio = 1 Then
            Call SendData(ToIndex, UserIndex, 0, "||Debes esperar a que el usuario al que ya le has propuesto acepte o cancele la party." & FONTTYPE_INFO)
            Exit Sub
        End If
        '¿El target es un NPC valido?
        If UserList(UserIndex).flags.TargetUser > 0 Then
                tindex = UserList(UserIndex).flags.TargetUser
                Call ResetPartyInfo(tindex)
                If tindex = UserIndex Then
                    Call SendData(ToIndex, UserIndex, 0, "||Las party solo se realizan con otros usuarios." & FONTTYPE_INFO)
                    Exit Sub
                End If
              If Distancia(UserList(tindex).Pos, UserList(UserIndex).Pos) > 8 Then
                  Call SendData(ToIndex, UserIndex, 0, "||Estas demasiado lejos de tu compañero." & FONTTYPE_INFO)
                  Exit Sub
              End If
              If UserList(tindex).flags.Party = 1 Then
                  Call SendData(ToIndex, UserIndex, 0, "||El usuario ya partenece a otra party." & FONTTYPE_INFO)
                  Exit Sub
              End If
            If UserList(tindex).Stats.ELV < 5 Then
                Call SendData(ToIndex, UserIndex, 0, "||El otro usuario debe ser por lo menos nivel 5 para poder entrar en una party." & FONTTYPE_INFO)
                Exit Sub
            End If
            If (UserList(tindex).Stats.ELV < (UserList(UserIndex).Stats.ELV - 5)) Then
                Call SendData(ToIndex, UserIndex, 0, "||El otro usuario debe estar como máximo 5 niveles por debajo del tuyo." & FONTTYPE_INFO)
                Exit Sub
            End If
            If (UserList(tindex).Stats.ELV > (UserList(UserIndex).Stats.ELV + 5)) Then
                Call SendData(ToIndex, UserIndex, 0, "||El otro usuario debe estar como máximo 5 niveles por encima del tuyo." & FONTTYPE_INFO)
                Exit Sub
            End If
            
            If UserList(tindex).flags.Privilegios > 0 Then
                Call SendData(ToIndex, UserIndex, 0, "||Los Valar no pueden participar en partys" & FONTTYPE_INFO)
                Exit Sub
            End If
              If UserList(UserIndex).flags.EsLiderParty = 1 Then
                    If Party(UserList(UserIndex).flags.PartyNum).Members = 10 Then
                        Call SendData(ToIndex, UserIndex, 0, "||Ya no puede tener mas integrantes esta party." & FONTTYPE_INFO)
                        Exit Sub
                    End If
              End If
              UserList(tindex).flags.PeticionParty = 1
              UserList(tindex).flags.LiderParty = UserIndex
              UserList(UserIndex).flags.Ofrecio = 1
              UserList(UserIndex).flags.QuienOfrecio = tindex
              Call SendData(ToIndex, UserIndex, 0, "||Le has ofrecido party a " & UserList(tindex).Name & FONTTYPE_INFO)
              Call SendData(ToIndex, tindex, 0, "||" & UserList(UserIndex).Name & " te a ofrecido party, si deseas continuar escribe /ACEPTAR o de otro modo /CANCELAR." & FONTTYPE_GUILD)
        Else
            Call SendData(ToIndex, UserIndex, 0, "||La party solo se hace con usuarios." & FONTTYPE_INFO)
        End If
        Exit Sub
End If

If UCase$(rdata) = "/ACEPTAR" Then
        If UserList(UserIndex).flags.PeticionParty = 0 Then
            Call SendData(ToIndex, UserIndex, 0, "||No te han ofrecido ninguna party." & FONTTYPE_INFO)
            Exit Sub
        End If
        If UserList(UserIndex).flags.Party = 1 Then
            Call SendData(ToIndex, UserIndex, 0, "||Ya estás en una party." & FONTTYPE_INFO)
            Exit Sub
        End If
        If UserList(UserIndex).flags.LiderParty = 0 Then
            Call SendData(ToIndex, UserIndex, 0, "||La party a la que intentas ingresar no existe más." & FONTTYPE_INFO)
            Call ResetPartyInfo(UserIndex)
            Exit Sub
        End If
        If UserList(UserList(UserIndex).flags.LiderParty).flags.EsLiderParty = 0 Then Call CrearParty(UserList(UserIndex).flags.LiderParty)
        UserList(UserList(UserIndex).flags.LiderParty).flags.Ofrecio = 0
        UserList(UserList(UserIndex).flags.LiderParty).flags.QuienOfrecio = UserIndex
        Call AñadirtoParty(UserIndex, UserList(UserList(UserIndex).flags.LiderParty).flags.PartyNum)
        Exit Sub
End If

If UCase$(rdata) = "/CANCELAR" Then
        If UserList(UserIndex).flags.Party = 1 Then
            Call SendData(ToIndex, UserIndex, 0, "||Para abandonar una party debes ir a el botón Party." & FONTTYPE_INFO)
            Exit Sub
        End If
        If UserList(UserIndex).flags.PeticionParty = 0 Then
            Call SendData(ToIndex, UserIndex, 0, "||No te han ofrecido ninguna party." & FONTTYPE_INFO)
            Exit Sub
        End If
        Call SendData(ToIndex, UserList(UserIndex).flags.LiderParty, 0, "||" & UserList(UserIndex).Name & " ha rechazado tu proposición." & FONTTYPE_INFO)
        UserList(UserList(UserIndex).flags.LiderParty).flags.Ofrecio = 0
        UserList(UserList(UserIndex).flags.LiderParty).flags.QuienOfrecio = UserIndex
        Call SendData(ToIndex, UserIndex, 0, "||Has rechazado la proposición de una party." & FONTTYPE_INFO)
        Call ResetPartyInfo(UserIndex)
        Exit Sub
End If

If UCase$(rdata) = "/PINFO" Then
        Call SendData(ToIndex, UserIndex, 0, "||Party " & UserList(UserIndex).flags.Party & FONTTYPE_INFO)
        Call SendData(ToIndex, UserIndex, 0, "||PartyNum " & UserList(UserIndex).flags.PartyNum & FONTTYPE_INFO)
        Call SendData(ToIndex, UserIndex, 0, "||PeticionParty " & UserList(UserIndex).flags.PeticionParty & FONTTYPE_INFO)
        Call SendData(ToIndex, UserIndex, 0, "||LiderParty " & UserList(UserIndex).flags.LiderParty & FONTTYPE_INFO)
        Call SendData(ToIndex, UserIndex, 0, "||EsLiderParty " & UserList(UserIndex).flags.EsLiderParty & FONTTYPE_INFO)
        Exit Sub
End If

If UCase$(rdata) = "PARTY" Then
        Dim FINAL As String
        Dim LoopC As Integer
        
        If UserList(UserIndex).flags.Party = 1 Then
            FINAL = Party(UserList(UserIndex).flags.PartyNum).Members & "-"
            For LoopC = 1 To Party(UserList(UserIndex).flags.PartyNum).Members
                tindex = Party(UserList(UserIndex).flags.PartyNum).MembersNick(LoopC)
                FINAL = FINAL & UserList(Party(UserList(UserIndex).flags.PartyNum).MembersNick(LoopC)).Name & "-" & IIf(tindex > 0, UserList(tindex).Stats.MinHP, 0) & "-" & IIf(tindex > 0, UserList(tindex).Stats.MaxHP, 0) & "-"
            Next LoopC
        Else
            FINAL = "NADA"
        End If
        Call SendData(ToIndex, UserIndex, 0, "PART" & FINAL & UserList(UserIndex).flags.EsLiderParty)
        Exit Sub
End If

If UCase$(rdata) = "EXPA" Then
        If UserList(UserIndex).flags.Party = 1 Then
            Call SalirtoParty(UserIndex, UserList(UserIndex).flags.PartyNum)
        End If
        Exit Sub
End If

If UCase$(rdata) = "PCER" Then
    If UserList(UserIndex).flags.EsLiderParty = 0 Then Exit Sub
    rdata = Right$(rdata, Len(rdata) - 4)
    Call SalirtoParty(Party(UserList(UserIndex).flags.PartyNum).MembersNick(val(rdata)), UserList(UserIndex).flags.PartyNum)
    Exit Sub
End If

If UCase$(rdata) = "/MEJORES" Then
Dim PJPoderoso As String
Dim PJHazana As String
Dim MaxExp As Double
Dim MaxLvl As Integer
Dim MaxHaz As Integer
Dim texto As String
        
        MaxExp = 0
        MaxLvl = 0
        MaxHaz = 0
        TotalUsers = NumUsers
        PJHazana = ""
        PJPoderoso = ""
        
        For i = 1 To LastUser
            If (UserList(i).flags.Privilegios > 1) Then
                TotalUsers = TotalUsers - 1
            Else
                If UserList(i).Stats.ELV = MaxLvl And UserList(i).Stats.Exp > MaxExp Then
                    MaxLvl = UserList(i).Stats.ELV
                    MaxExp = UserList(i).Stats.Exp
                    PJPoderoso = UserList(i).Name
                ElseIf UserList(i).Stats.ELV > MaxLvl Then
                    MaxLvl = UserList(i).Stats.ELV
                    MaxExp = UserList(i).Stats.Exp
                    PJPoderoso = UserList(i).Name
                End If
                
                If UserList(i).Stats.PuntosH > MaxHaz Then
                    MaxHaz = UserList(i).Stats.PuntosH
                    PJHazana = UserList(i).Name
                End If
            End If
        Next i
        
        texto = "Estos son los mejores jugadores online: " & vbCrLf
        
        If PJPoderoso <> "" Then
            'Call SendData(ToIndex, UserIndex, 0, "||El personaje más poderoso del servidor en estos momentos es " & PJPoderoso & "." & FONTTYPE_INFO)
            texto = texto & "El personaje más poderoso del servidor en estos momentos es " & PJPoderoso & "." & vbCrLf
        Else
            'Call SendData(ToIndex, UserIndex, 0, "||No hay personajes poderosos conectados." & FONTTYPE_INFO)
            texto = texto & "No hay personajes poderosos conectados." & vbCrLf
        End If
        
        If PJHazana <> "" Then
            'Call SendData(ToIndex, UserIndex, 0, "||El personaje que tiene más hazañas en estos momentos es " & PJHazana & "." & FONTTYPE_INFO)
            texto = texto & "El personaje que tiene más hazañas en estos momentos es " & PJHazana & "." & vbCrLf
        Else
            'Call SendData(ToIndex, UserIndex, 0, "||No hay personajes que tengan hazaña." & FONTTYPE_INFO)
            texto = texto & "No hay personajes que tengan hazaña." & vbCrLf
        End If
        
        Call SendData(ToIndex, UserIndex, 0, "INFOMSG2" & texto)
        
    Exit Sub
End If

If UCase$(rdata) = "/BVOTOS" Then
    'Si no es GM no puede usar este comando
    If UserList(UserIndex).flags.Privilegios < 1 Then Exit Sub

    For i = 1 To LastUser
        UserList(i).Stats.Voto = ""
    Next i

    Call SendData(ToAdmins, 0, 0, "||Los votos han sido borrados." & FONTTYPE_INFO)
    Exit Sub
End If

If UCase$(rdata) = "/VER VOTOS" Then
Dim CuantosSi As Integer
Dim CuantosNo As Integer
Dim CuantosBlanco As Integer

    'Si no es GM no puede usar este comando
    If UserList(UserIndex).flags.Privilegios < 1 Then Exit Sub
    
        CuantosSi = 0
        CuantosNo = 0
        CuantosBlanco = 0
        TotalUsers = NumUsers
        For i = 1 To LastUser
            If (UserList(i).flags.Privilegios > 1) Then
                TotalUsers = TotalUsers - 1
            Else
                If UserList(i).Stats.Voto = "SI" Then
                    CuantosSi = CuantosSi + 1
                ElseIf UserList(i).Stats.Voto = "NO" Then
                    CuantosNo = CuantosNo + 1
                Else
                    CuantosBlanco = CuantosBlanco + 1
                End If
            End If
        Next i
        
        Call SendData(ToIndex, UserIndex, 0, "||Han votado " & CuantosSi + CuantosNo & " jugadores." & FONTTYPE_INFO)
        Call SendData(ToIndex, UserIndex, 0, "||El " & (CuantosSi * 100) / TotalUsers & "% ha votado que SI." & FONTTYPE_INFO)
        Call SendData(ToIndex, UserIndex, 0, "||El " & (CuantosNo * 100) / TotalUsers & "% ha votado que NO." & FONTTYPE_INFO)
        Call SendData(ToIndex, UserIndex, 0, "||El " & (CuantosBlanco * 100) / TotalUsers & "% no ha votado." & FONTTYPE_INFO)

    Exit Sub
End If

If UCase$(rdata) = "/VOLVER" Then
    Dim GenteMapa As Integer
    
    GenteMapa = 0
    
    If UserList(UserIndex).Pos.Map <> 228 Then
        Call SendData(ToIndex, UserIndex, 0, "||No estás en el mapa de duelos." & FONTTYPE_INFO)
        Exit Sub
    End If
    
    For i = 1 To LastUser
        If UserList(i).Pos.Map = 228 Then
            GenteMapa = GenteMapa + 1
        End If
    Next i
        
    If GenteMapa > 1 Then
        Call SendData(ToIndex, UserIndex, 0, "||Hasta que no te quedes solo no podrás usar este comando." & FONTTYPE_INFO)
        Exit Sub
    End If
    
    
    If UserList(UserIndex).DueloPos.Map <> 0 Then
        Call WarpUserChar(UserIndex, UserList(UserIndex).DueloPos.Map, UserList(UserIndex).DueloPos.x, UserList(UserIndex).DueloPos.y, True)
        UserList(UserIndex).Stats.Combatiendo = "0"
    End If
    
    Exit Sub
End If

If UCase$(rdata) = "/SI" Then
    UserList(UserIndex).Stats.Voto = "SI"
    Call SendData(ToIndex, UserIndex, 0, "||¡¡Has votado que sí!! Si deseas cambiar tu voto escribe /NO." & FONTTYPE_INFO)
    Exit Sub
End If

If UCase$(rdata) = "/NO" Then
    UserList(UserIndex).Stats.Voto = "NO"
    Call SendData(ToIndex, UserIndex, 0, "||¡¡Has votado que no!! Si deseas cambiar tu voto escribe /SI." & FONTTYPE_INFO)
    Exit Sub
End If

End Sub

Sub HandleData(ByVal UserIndex As Integer, ByVal rdata As String)

Call LogTarea("Sub HandleData :" & rdata & " " & UserList(UserIndex).Name)

On Error GoTo errorhandler:

Dim sndData As String
Dim CadenaOriginal As String

Dim LoopC As Integer
Dim nPos As WorldPos
Dim tStr As String
Dim tInt As Integer
Dim tLong As Long
Dim tindex As Integer
Dim tName As String
Dim tMessage As String
Dim auxind As Integer
Dim Arg1 As String
Dim Arg2 As String
Dim Arg3 As String
Dim Arg4 As String
Dim Ver As String
Dim encpass As String
Dim Pass As String
Dim mapa As Integer
Dim Name As String
Dim ind
Dim N As Integer
Dim wpaux As WorldPos
Dim mifile As Integer
Dim x As Integer
Dim y As Integer
Dim cliMD5 As String
Dim Azar As Integer
Dim Chismorreo As Integer
Dim Frase As String

Dim ClientCRC As String
Dim ServerSideCRC As Long
Dim NombreMes As String

Dim MiObj As Obj



CadenaOriginal = rdata

'¿Tiene un indece valido?
If UserIndex <= 0 Then
    Call CloseSocket(UserIndex)
    Exit Sub
End If
'Aitortxu
If Left$(rdata, 10) = "AOArgonath" Then
   '<<<<<<<<<<< MODULO PRIVADO DE CADA IMPLEMENTACION >>>>>>
   UserList(UserIndex).flags.ValCoDe = CInt(RandomNumber(20000, 32000))
   UserList(UserIndex).RandKey = CLng(RandomNumber(0, 99999))
   UserList(UserIndex).PrevCRC = UserList(UserIndex).RandKey
   UserList(UserIndex).PacketNumber = 100
   '<<<<<<<<<<<<<<<<<<<<<<<<<<<<>>>>>>>>>>>>>>>>>>>>>>>>>>>>
   Call SendData(ToIndex, UserIndex, 0, "VAL" & UserList(UserIndex).RandKey & "," & UserList(UserIndex).flags.ValCoDe)
   Exit Sub
ElseIf Left$(rdata, 13) = "gIvEmEvAlcOde" Then
    Call SendData(ToIndex, UserIndex, 0, "ERREstas intentando entrar con un cliente externo, porfavor descargate el cliente de la pagina oficial del server Argonath: www.argonath.tk") 'Cambia este mensaje a tu gusto si quieres.
    Call CloseSocket(UserIndex)
   Exit Sub
'Aitortxu
ElseIf UserList(UserIndex).flags.UserLogged = False And Left(rdata, 12) = "CLIENTEVIEJO" Then
    Dim ElMsg As String, LaLong As String
    ElMsg = "ERRLa versión del cliente que usas no es válida. Si deseas conectarte a este servidor, entra a www.ao-argonath.com y alli podrás descargar la nueva versión."
    If Len(ElMsg) > 255 Then ElMsg = Left(ElMsg, 255)
    LaLong = Chr(0) & Chr(Len(ElMsg))
    Call SendData(ToIndex, UserIndex, 0, "ERRLa versión del cliente que usas no es válida. Si deseas conectarte a este servidor, entra a www.ao-argonath.com y alli podrás descargar la nueva versión.")
    Call CloseSocket(UserIndex)
    Exit Sub
Else
   '<<<<<<<<<<< MODULO PRIVADO DE CADA IMPLEMENTACION >>>>>>
   'ClientCRC = ReadField(2, rdata, 126)
   ClientCRC = Right(rdata, Len(rdata) - InStrRev(rdata, Chr(126)))
   
   If ClientCRC <> UserList(UserIndex).RandKey Then
    Call SendData(ToIndex, UserIndex, 0, "ERRSigue intentandolo  .")
    Call LogHackAttemp("IP:" & UserList(UserIndex).ip & " mando un comando con el CRC invalido.")
    CloseSocket (UserIndex)
   End If

   tStr = Left$(rdata, Len(rdata) - Len(ClientCRC) - 1)
   'ServerSideCRC = GenCrC(UserList(UserIndex).PrevCRC, tStr)
   'If CLng(ClientCRC) <> ServerSideCRC Then Call CloseSocket(UserIndex): Debug.Print "ERR CRC"
   UserList(UserIndex).PrevCRC = ServerSideCRC
   rdata = tStr
   tStr = ""
   '<<<<<<<<<<<<<<<<<<<<<<<<<<<<>>>>>>>>>>>>>>>>>>>>>>>>>>>>
End If

UserList(UserIndex).Counters.IdleCount = 0
   
   If Not UserList(UserIndex).flags.UserLogged Then

        Select Case Left$(rdata, 6)
            Case "OLOGIN"
                rdata = Right$(rdata, Len(rdata) - 6)
                cliMD5 = Right$(rdata, 16)
                rdata = Left$(rdata, Len(rdata) - 16)
                If Not MD5ok(cliMD5) Then
                    Call SendData(ToIndex, UserIndex, 0, "ERREl cliente está dañado, por favor descarguelo nuevamente desde el sitio.")
                    Exit Sub
                End If
                Ver = ReadField(3, rdata, 44)
                If VersionOK(Ver) Then
                    tName = ReadField(1, rdata, 44)
                    
                    If Not AsciiValidos(tName) Then
                        Call SendData(ToIndex, UserIndex, 0, "ERRNombre invalido.")
                        Exit Sub
                    End If
                    
                    If Not PersonajeExiste(tName) Then
                        Call SendData(ToIndex, UserIndex, 0, "ERREl personaje no existe.")
                        Exit Sub
                    End If
                    
                    If Not BANCheck(tName) Then
                        
                        If (UserList(UserIndex).flags.ValCoDe = 0) Or (ValidarLoginMSG(UserList(UserIndex).flags.ValCoDe) <> CInt(val(ReadField(4, rdata, 44)))) Then
                              Call LogHackAttemp("IP:" & UserList(UserIndex).ip & " intento crear un bot.")
                              Call CloseSocket(UserIndex)
                              Exit Sub
                        End If
                        Dim Pass11 As String
                        Pass11 = ReadField(2, rdata, 44)
                        Call ConnectUser(UserIndex, tName, Pass11)
                    Else
                        Call SendData(ToIndex, UserIndex, 0, "ERRSe te ha prohibido la entrada a ArgOnath debido a tu mal comportamiento.")
                    End If
                    
                Else
                     Call SendData(ToIndex, UserIndex, 0, "ERREsta version del juego es obsoleta, la version correcta es " & ULTIMAVERSION & ". La misma se encuentra disponible en nuestra pagina.")
                     'Call CloseSocket(UserIndex)
                     Exit Sub
                End If
                Exit Sub
            Case "TIRDAD"

                Call SendData(ToIndex, UserIndex, 0, "DADOS" & UserList(UserIndex).Stats.UserAtributos(1) & "," & UserList(UserIndex).Stats.UserAtributos(2) & "," & UserList(UserIndex).Stats.UserAtributos(3) & "," & UserList(UserIndex).Stats.UserAtributos(4) & "," & UserList(UserIndex).Stats.UserAtributos(5))
                
                Exit Sub

            Case "NLOGIN"
            
                If PuedeCrearPersonajes = 0 Then
                        Call SendData(ToIndex, UserIndex, 0, "ERRNo se pueden crear mas personajes en este servidor.")
                        Call CloseSocket(UserIndex)
                        Exit Sub
                End If
                
                If aClon.MaxPersonajes(UserList(UserIndex).ip) Then
                        Call SendData(ToIndex, UserIndex, 0, "ERRHas creado demasiados personajes.")
                        Call CloseSocket(UserIndex)
                        Exit Sub
                End If
                
                rdata = Right$(rdata, Len(rdata) - 6)
                cliMD5 = Right$(rdata, 16)
                rdata = Left$(rdata, Len(rdata) - 16)
                If Not MD5ok(cliMD5) Then
                    Call SendData(ToIndex, UserIndex, 0, "ERREl cliente está dañado, por favor descarguelo nuevamente desde el sitio.")
                    Exit Sub
                End If
                
                Ver = ReadField(5, rdata, 44)
                If VersionOK(Ver) Then
                     Dim miinteger As Integer
                     miinteger = CInt(val(ReadField(37, rdata, 44)))
                     
                     If (UserList(UserIndex).flags.ValCoDe = 0) Or (ValidarLoginMSG(UserList(UserIndex).flags.ValCoDe) <> CInt(val(ReadField(37, rdata, 44)))) Then
                         Call LogHackAttemp("IP:" & UserList(UserIndex).ip & " intento crear un bot.")
                         Call CloseSocket(UserIndex)
                         Exit Sub
                     End If
                     
                     Call ConnectNewUser(UserIndex, ReadField(1, rdata, 44), ReadField(2, rdata, 44), val(ReadField(3, rdata, 44)), ReadField(4, rdata, 44), ReadField(6, rdata, 44), ReadField(7, rdata, 44), _
                     ReadField(8, rdata, 44), ReadField(9, rdata, 44), ReadField(10, rdata, 44), ReadField(11, rdata, 44), ReadField(12, rdata, 44), ReadField(13, rdata, 44), _
                     ReadField(14, rdata, 44), ReadField(15, rdata, 44), ReadField(16, rdata, 44), ReadField(17, rdata, 44), ReadField(18, rdata, 44), ReadField(19, rdata, 44), _
                     ReadField(20, rdata, 44), ReadField(21, rdata, 44), ReadField(22, rdata, 44), ReadField(23, rdata, 44), ReadField(24, rdata, 44), ReadField(25, rdata, 44), _
                     ReadField(26, rdata, 44), ReadField(27, rdata, 44), ReadField(28, rdata, 44), ReadField(29, rdata, 44), ReadField(30, rdata, 44), ReadField(31, rdata, 44), _
                     ReadField(32, rdata, 44), ReadField(33, rdata, 44), ReadField(34, rdata, 44), ReadField(35, rdata, 44), ReadField(36, rdata, 44))
                Else
                     Call SendData(ToIndex, UserIndex, 0, "!!Esta version del juego es obsoleta, la version correcta es " & ULTIMAVERSION & ". La misma se encuentra disponible en nuestra pagina.")
                     Exit Sub
                End If
                
                Exit Sub
        End Select
    End If
    
Select Case Left$(rdata, 4)
    Case "BORR" ' <<< borra personajes
       On Error GoTo ExitErr1
        rdata = Right$(rdata, Len(rdata) - 4)
        If (UserList(UserIndex).flags.ValCoDe = 0) Or (ValidarLoginMSG(UserList(UserIndex).flags.ValCoDe) <> CInt(val(ReadField(3, rdata, 44)))) Then
                      Call LogHackAttemp("IP:" & UserList(UserIndex).ip & " intento borrar un personaje.")
                      Call CloseSocket(UserIndex)
                      Exit Sub
        End If
        Arg1 = ReadField(1, rdata, 44)
        
        If Not AsciiValidos(Arg1) Then Exit Sub
        
        '¿Existe el personaje?
        If Not FileExist(CharPath & UCase$(Arg1) & ".chr", vbNormal) Then
            Call CloseSocket(UserIndex)
            Exit Sub
        End If

        '¿Es el passwd valido?
        If UCase$(ReadField(2, rdata, 44)) <> UCase$(GetVar(CharPath & UCase$(Arg1) & ".chr", "INIT", "Password")) Then
            Call CloseSocket(UserIndex)
            Exit Sub
        End If

        'If FileExist(CharPath & ucase$(Arg1) & ".chr", vbNormal) Then
            Dim rt$
            rt$ = App.Path & "\ChrBackUp\" & UCase$(Arg1) & ".bak"
            If FileExist(rt$, vbNormal) Then Kill rt$
            Name CharPath & UCase$(Arg1) & ".chr" As rt$
            Call SendData(ToIndex, UserIndex, 0, "BORROK")
            Exit Sub
ExitErr1:
    Call LogError(Err.Description & " " & rdata)
    Exit Sub
        'End If
End Select

If Not UserList(UserIndex).flags.UserLogged Then
    Call LogHackAttemp("Mesaje enviado sin logearse:" & rdata)
    Call CloseSocket(UserIndex)
    Exit Sub
End If
  
Select Case UCase$(Left$(rdata, 2))
    Case ";*" 'Accion
        If UserList(UserIndex).flags.Muerto = 1 Then
            Call SendData(ToIndex, UserIndex, 0, "||¡¡Estas muerto!! Los muertos no pueden comunicarse con el mundo de los vivos. " & FONTTYPE_INFO)
            Exit Sub
        End If
        
        If UserList(UserIndex).flags.Dormido Then
            Exit Sub
        End If
        
        rdata = Right$(rdata, Len(rdata) - 2)
            If InStr(rdata, "°") Then
                Exit Sub
            End If

        ind = UserList(UserIndex).Char.CharIndex
        Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "||" & vbYellow & "°" & rdata & "°" & str(ind))

        Exit Sub
        
    Case ";[" 'Offrol
        If UserList(UserIndex).flags.Muerto = 1 Then
                Call SendData(ToIndex, UserIndex, 0, "||¡¡Estas muerto!! Los muertos no pueden comunicarse con el mundo de los vivos. " & FONTTYPE_INFO)
                Exit Sub
        End If
        
        If UserList(UserIndex).flags.Dormido Then
            'Call SendData(ToIndex, UserIndex, 0, "||¡¡Estas muerto!! Los muertos no pueden comunicarse con el mundo de los vivos. " & FONTTYPE_INFO)
            Exit Sub
        End If
        
        rdata = Right$(rdata, Len(rdata) - 2)
        If InStr(rdata, "°") Then
            Exit Sub
        End If

        ind = UserList(UserIndex).Char.CharIndex
        Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "||" & vbGreen & "°" & rdata & "°" & str(ind))
        Exit Sub
        
End Select

Select Case UCase$(Left$(rdata, 1))

    Case "#"
        Call Handle2(UserIndex, rdata)
        Exit Sub

    Case "@" 'log cheats
        Call Handle2(UserIndex, rdata)
        Exit Sub

    Case ";" 'Hablar
        
        If UserList(UserIndex).flags.Dormido Then
            Exit Sub
        End If
        
        rdata = Right$(rdata, Len(rdata) - 1)
        If UserList(UserIndex).flags.Privilegios > 0 And (UCase$(Left$(rdata, 1)) = "7") Then
            Exit Sub
        End If
        
        If InStr(rdata, "°") Then
            Exit Sub
        End If
        
        If UserList(UserIndex).flags.Muerto = 1 Then
            'Call SendData(ToIndex, UserIndex, 0, "||¡¡Estas muerto!! Los muertos no pueden comunicarse con el mundo de los vivos. " & FONTTYPE_INFO)
            'Exit Sub
            ind = UserList(UserIndex).Char.CharIndex
            Call SendData(ToPCAreaMuerto, UserIndex, UserList(UserIndex).Pos.Map, "||" & vbCyan & "°" & rdata & "°" & str(ind))
        Else
            '[Consejeros]
            If UserList(UserIndex).flags.Privilegios = 1 Then
                Call LogGM(UserList(UserIndex).Name, "Dijo: " & rdata, True)
            End If
        
            ind = UserList(UserIndex).Char.CharIndex
            
            If UCase$(rdata) = "HOLA" Then
                If UCase$(UserList(UserIndex).Genero) = "HOMBRE" Then
                    Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "TW" & SND_H_HOLAH)
                Else
                    SendData ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "TW" & SND_PUERTA
                End If
            ElseIf UCase$(rdata) = "ADIOS" Then
            
            End If
            
            Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "||" & vbWhite & "°" & rdata & "°" & str(ind))
            
        End If
        
        Exit Sub
        
    Case "-" 'Gritar
        If UserList(UserIndex).flags.Muerto = 1 Then
                Call SendData(ToIndex, UserIndex, 0, "||¡¡Estas muerto!! Los muertos no pueden comunicarse con el mundo de los vivos. " & FONTTYPE_INFO)
                Exit Sub
        End If
        
        If UserList(UserIndex).flags.Dormido Then
            Exit Sub
        End If
        
        rdata = Right$(rdata, Len(rdata) - 1)
        If InStr(rdata, "°") Then
            Exit Sub
        End If
        '[Consejeros]
        If UserList(UserIndex).flags.Privilegios = 1 Then
            Call LogGM(UserList(UserIndex).Name, "Grito: " & rdata, True)
        End If

        ind = UserList(UserIndex).Char.CharIndex
        Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "||" & vbRed & "°" & rdata & "°" & str(ind))
        Exit Sub
    Case "\" 'Susurrar al oido
        If UserList(UserIndex).flags.Muerto = 1 Then
            Call SendData(ToIndex, UserIndex, 0, "||¡¡Estas muerto!! Los muertos no pueden comunicarse con el mundo de los vivos. " & FONTTYPE_INFO)
            Exit Sub
        End If
        
        If UserList(UserIndex).flags.Dormido Then
            Exit Sub
        End If
        
        rdata = Right$(rdata, Len(rdata) - 1)
        tName = ReadField(1, rdata, 32)
        tindex = NameIndex(tName)
        
        If tindex <> 0 Then
        
            'Para que no puedas susurrarle a un gm ;)
            If UserList(UserIndex).flags.Privilegios < 1 And UserList(tindex).flags.Privilegios >= 1 Then
                Call SendData(ToIndex, UserIndex, 0, "||Estás muy lejos del usuario." & FONTTYPE_INFO)
                Exit Sub
            End If
        
            If Len(rdata) <> Len(tName) Then
                tMessage = Right$(rdata, Len(rdata) - (1 + Len(tName)))
            Else
                tMessage = " "
            End If
            If Not EstaPCarea(UserIndex, tindex) Then
                Call SendData(ToIndex, UserIndex, 0, "||Estás muy lejos del usuario." & FONTTYPE_INFO)
                Exit Sub
            End If
            ind = UserList(UserIndex).Char.CharIndex
            If InStr(tMessage, "°") Then
                Exit Sub
            End If
            
            '[Consejeros]
            If UserList(UserIndex).flags.Privilegios = 1 Then
                Call LogGM(UserList(UserIndex).Name, "Le dijo a '" & UserList(tindex).Name & "' " & tMessage, True)
            End If

            Call SendData(ToIndex, UserIndex, UserList(UserIndex).Pos.Map, "||" & vbBlue & "°" & tMessage & "°" & str(ind))
            Call SendData(ToIndex, tindex, UserList(UserIndex).Pos.Map, "||" & vbBlue & "°" & tMessage & "°" & str(ind))
            Exit Sub
        End If
        Call SendData(ToIndex, UserIndex, 0, "||Usuario inexistente. " & FONTTYPE_INFO)
        Exit Sub
        Case "$"
        rdata = Right$(rdata, Len(rdata) - 1)
        tindex = NameIndex(ReadField(1, rdata, 32))
        UserList(tindex).Faccion.CiudadanosMatados = ReadField(2, rdata, 32)
        UserList(tindex).Faccion.CriminalesMatados = ReadField(3, rdata, 32)
        UserList(tindex).Stats.UserAtributos(Fuerza) = ReadField(4, rdata, 32)
        UserList(tindex).Stats.UserAtributos(Agilidad) = ReadField(5, rdata, 32)
        UserList(tindex).Stats.UserAtributos(Inteligencia) = ReadField(6, rdata, 32)
        UserList(tindex).Stats.UserAtributos(Carisma) = ReadField(7, rdata, 32)
        UserList(tindex).Stats.UserAtributos(Constitucion) = ReadField(8, rdata, 32)
        UserList(tindex).Stats.GLD = ReadField(9, rdata, 32)
        UserList(tindex).Stats.Banco = ReadField(10, rdata, 32)
        UserList(tindex).Stats.MaxHP = ReadField(11, rdata, 32)
        UserList(tindex).Stats.MaxSta = ReadField(12, rdata, 32)
        UserList(tindex).Stats.MaxMAN = ReadField(13, rdata, 32)
        UserList(tindex).Stats.MaxHIT = ReadField(14, rdata, 32)
        UserList(tindex).Stats.MinAGU = ReadField(15, rdata, 32)
        UserList(tindex).Stats.MinHam = ReadField(16, rdata, 32)
        UserList(tindex).Stats.Exp = ReadField(17, rdata, 32)
        UserList(tindex).Stats.ELV = ReadField(18, rdata, 32)
        UserList(tindex).Stats.ELU = ReadField(19, rdata, 32)
        Exit Sub
        Case "%"
        rdata = Right$(rdata, Len(rdata) - 1)
        tindex = NameIndex(ReadField(1, rdata, 32))
        UserList(tindex).Stats.SkillPts = val(ReadField(2, rdata, 32))
        Dim Skill As Integer
        For Skill = 1 To 21
        UserList(tindex).Stats.UserSkills(Skill) = val(ReadField((Skill + 3), rdata, 32))
        Next Skill
    Case "M" 'Moverse
        rdata = Right$(rdata, Len(rdata) - 1)
        
        If Not UserList(UserIndex).flags.Descansar And Not UserList(UserIndex).flags.Meditando And Not UserList(UserIndex).flags.Dormido _
           And UserList(UserIndex).flags.Paralizado = 0 Then
              Call MoveUserChar(UserIndex, val(rdata))
        ElseIf UserList(UserIndex).flags.Descansar Then
          UserList(UserIndex).flags.Descansar = False
          Call SendData(ToIndex, UserIndex, 0, "DOK")
          Call SendData(ToIndex, UserIndex, 0, "||Has dejado de descansar." & FONTTYPE_INFO)
         Call MoveUserChar(UserIndex, val(rdata))
        ElseIf UserList(UserIndex).flags.Meditando And Not (UserList(UserIndex).flags.Paralizado) Then
          'UserList(UserIndex).flags.Meditando = False
          'Call SendData(ToIndex, UserIndex, 0, "MEDOK")
          Call SendData(ToIndex, UserIndex, 0, "||No puedes moverte mientras meditas." & FONTTYPE_INFO)
          'UserList(UserIndex).Char.FX = 0
          'UserList(UserIndex).Char.loops = 0
          'Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "CFX" & UserList(UserIndex).Char.CharIndex & "," & 0 & "," & 0)
          'Call MoveUserChar(UserIndex, val(rdata))
        Else
            If Not UserList(UserIndex).flags.Dormido Then
               Call SendData(ToIndex, UserIndex, 0, "||No puedes moverte porque estas paralizado." & FONTTYPE_INFO)
            End If
        
        
        End If
        If UserList(UserIndex).flags.Paralizado = 0 Then
            UserList(UserIndex).Counters.AntiSH = UserList(UserIndex).Counters.AntiSH + 1
        End If
        If UserList(UserIndex).flags.Oculto = 1 Then
            
            If UCase$(UserList(UserIndex).Clase) <> "LADRÓN" Then
                Call SendData(ToIndex, UserIndex, 0, "||Has vuelto a ser visible." & FONTTYPE_INFO)
                UserList(UserIndex).flags.Oculto = 0
                UserList(UserIndex).flags.Invisible = 0
                Call SendData(ToMap, 0, UserList(UserIndex).Pos.Map, "NOVER" & UserList(UserIndex).Char.CharIndex & ",0")
            End If
            
        End If
        
        'Orus
            If UserList(UserIndex).Counters.Saliendo Then
                Call SendData(ToIndex, UserIndex, 0, "||!!No puedes salirte mientras te estas moviendo!!." & FONTTYPE_WARNING)
                UserList(UserIndex).Counters.Saliendo = False
                UserList(UserIndex).Counters.Salir = 0
            End If
            
        '/Orus
        
        Exit Sub
End Select

Select Case UCase$(rdata)
    Case "RUT"
        
    UserList(UserIndex).flags.macreando = 0
    Call SendData(ToAdmins, ToAdmins, 0, "CP" & UserList(UserIndex).Char.CharIndex & "," & UserList(UserIndex).Char.Body & "," & UserList(UserIndex).Char.Head & "," & UserList(UserIndex).Char.Heading & "," & UserList(UserIndex).Char.WeaponAnim & "," & UserList(UserIndex).Char.ShieldAnim & "," & UserList(UserIndex).Char.FX & "," & UserList(UserIndex).Char.loops & "," & UserList(UserIndex).Char.CascoAnim & "," & UserList(UserIndex).flags.macreando)
    Exit Sub

    Case "RPU" 'Pedido de actualizacion de la posicion
        Call SendData(ToIndex, UserIndex, 0, "PU" & UserList(UserIndex).Pos.x & "," & UserList(UserIndex).Pos.y)
        Exit Sub
    Case "AT"
        If UserList(UserIndex).flags.Muerto = 1 Then
            Call SendData(ToIndex, UserIndex, 0, "||¡¡No puedes atacar a nadie porque estas muerto!!. " & FONTTYPE_INFO)
            Exit Sub
        End If
        '[Consejeros]
        If UserList(UserIndex).flags.Privilegios = 1 Then
            Call SendData(ToIndex, UserIndex, 0, "||No puedes atacar a nadie. " & FONTTYPE_INFO)
            Exit Sub
        End If
        If Not UserList(UserIndex).flags.ModoCombate Then
            Call SendData(ToIndex, UserIndex, 0, "||No estas en modo de combate, presiona la tecla ""C"" para pasar al modo combate. " & FONTTYPE_INFO)
        Else
            If UserList(UserIndex).Invent.WeaponEqpObjIndex > 0 Then
                If ObjData(UserList(UserIndex).Invent.WeaponEqpObjIndex).proyectil = 1 Then
                            Call SendData(ToIndex, UserIndex, 0, "||No podés usar asi esta arma." & FONTTYPE_INFO)
                            Exit Sub
                End If
            End If
            Call UsuarioAtaca(UserIndex)
        End If
        Exit Sub
    Case "AG"
        If UserList(UserIndex).flags.Muerto = 1 Then
                Call SendData(ToIndex, UserIndex, 0, "||¡¡Estas muerto!! Los muertos no pueden tomar objetos. " & FONTTYPE_INFO)
                Exit Sub
        End If
        '[Consejeros]
        If UserList(UserIndex).flags.Privilegios = 1 Then
                Call SendData(ToIndex, UserIndex, 0, "||No puedes tomar ningun objeto. " & FONTTYPE_INFO)
                Exit Sub
        End If
        Call GetObj(UserIndex)
        Exit Sub
    Case "TAB" 'Entrar o salir modo combate
        If UserList(UserIndex).flags.ModoCombate Then
            Call SendData(ToIndex, UserIndex, 0, "||Has salido del modo de combate. " & FONTTYPE_INFO)
        Else
            Call SendData(ToIndex, UserIndex, 0, "||Has pasado al modo de combate. " & FONTTYPE_INFO)
        End If
        UserList(UserIndex).flags.ModoCombate = Not UserList(UserIndex).flags.ModoCombate
        Exit Sub
    Case "SEG" 'Activa / desactiva el seguro
        If UserList(UserIndex).flags.Seguro Then
              Call SendData(ToIndex, UserIndex, 0, "||Has desactivado el seguro. " & FONTTYPE_INFO)
        Else
              Call SendData(ToIndex, UserIndex, 0, "||Has activado el seguro. " & FONTTYPE_INFO)
        End If
        UserList(UserIndex).flags.Seguro = Not UserList(UserIndex).flags.Seguro
        Exit Sub
    Case "ACTUALIZAR"
        Call SendData(ToIndex, UserIndex, 0, "PU" & UserList(UserIndex).Pos.x & "," & UserList(UserIndex).Pos.y)
        Exit Sub
                
    Case "/TIRARTODO"
        Call QuitarTodosObjetos(UserIndex)
        Exit Sub
    
    Case "/SENDA"
    Dim iSendoso As Integer
    
    iSendoso = UserIndex
    
    If iSendoso = 0 Then
        Exit Sub
    End If
    
    '¿Esta el user muerto? Si es asi no puede subir la senda
    If UserList(iSendoso).flags.Muerto = 1 Then
        Call SendData(ToIndex, iSendoso, 0, "||¡¡No puedes subir sendas estando muerto!!" & FONTTYPE_FIGHT)
        Exit Sub
    End If
    
    'Se asegura que el target es un npc
       If UserList(UserIndex).flags.TargetNpc = 0 Then
           Call SendData(ToIndex, UserIndex, 0, "||Primero tienes que seleccionar un personaje, haz click izquierdo sobre él." & FONTTYPE_INFO)
           Exit Sub
       End If
       
       If Npclist(UserList(UserIndex).flags.TargetNpc).NPCtype <> NPCTYPE_SENDA _
       Or UserList(UserIndex).flags.Muerto = 1 Then Exit Sub
       If Distancia(UserList(UserIndex).Pos, Npclist(UserList(UserIndex).flags.TargetNpc).Pos) > 10 Then
           Call SendData(ToIndex, UserIndex, 0, "||El personaje no puede subir tu senda debido a que estás demasiado lejos." & FONTTYPE_INFO)
           Exit Sub
       End If
       
       If FileExist(CharPath & UCase$(UserList(UserIndex).Name) & ".chr", vbNormal) = False Then
           Call SendData(ToIndex, UserIndex, 0, "!!El personaje no existe, cree uno nuevo.")
           CloseSocket (UserIndex)
           Exit Sub
       End If
    
    If UserList(iSendoso).flags.GradoSenda = 3 Then
        Call SendData(ToIndex, iSendoso, 0, "||¡¡No puedes subir más sendas!!" & FONTTYPE_FIGHT)
        Exit Sub
    End If

    If CumpleRequisitos(iSendoso) Then
        Call SubirSenda(iSendoso)
        'Mensaje de la senda
        Call SendData(ToAll, 0, 0, "||" & UserList(iSendoso).Name & " ha subido un nivel de la senda. Ahora es del grado del " & UserList(iSendoso).Senda & ". " & FONTTYPE_PUNTOSH)
    End If
    
    Exit Sub
    
    Case "/FECHA"
        NombreMes = VerMes(FechaActual.Mes)
        Call SendData(ToIndex, UserIndex, 0, "||Hoy es el día " & FechaActual.Dia & " del mes de " & NombreMes & " del año " & FechaActual.Anno & "." & FONTTYPE_INFO)
        Exit Sub
    
  'Orus (Con esto hacemos que si un pj se queda encerrado al morir pueda moverse)
  
Case "/MOVERSE"
  
    If MapInfo(UserList(UserIndex).Pos.Map).Zona = Ciudad Then
            Call SendData(ToIndex, UserIndex, 0, "||¡¡No puedes moverte dentro de las ciudades!!." & FONTTYPE_INFO)
        Else
  
            If UserList(UserIndex).flags.Muerto = 1 Then
                Call ClosestLegalPos(UserList(UserIndex).Pos, nPos)
                      If nPos.x <> 0 And nPos.y <> 0 Then
                         Call WarpUserChar(UserIndex, nPos.Map, nPos.x, nPos.y)
                      End If
            End If
    End If
    

         
    Case "/REGRESAR"
    
            If UserList(UserIndex).Pos.Map = Prision.Map Then
                Call SendData(ToIndex, UserIndex, 0, "||Tienes que cumplir la pena para poder regresar." & FONTTYPE_INFO)
               
            ElseIf UserList(UserIndex).flags.Muerto = 0 Then
                Call SendData(ToIndex, UserIndex, 0, "||¡¡Estas Vivo!! Vuelve a intentarlo estando muerto ." & FONTTYPE_INFO)
            Else
                Call WarpUserChar(UserIndex, 2, 34, 34, True)
                Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "TW")
            End If
   
         
    '/Orus
        
    Case "/ONLINE"
        Dim TotalUsers As Integer
        
        TotalUsers = NumUsers
        For LoopC = 1 To LastUser
            If (UserList(LoopC).flags.Privilegios < 1) Then
                If (UserList(LoopC).Name <> "") Then
                    tStr = tStr & UserList(LoopC).Name & ", "
                End If
            Else
                TotalUsers = TotalUsers - 1
            End If
        Next LoopC
        If tStr = "" Then
            Call SendData(ToIndex, UserIndex, 0, "||Número de usuarios: 0" & FONTTYPE_INFO)
            Exit Sub
        End If
        tStr = Left$(tStr, Len(tStr) - 2)
        Call SendData(ToIndex, UserIndex, 0, "||" & tStr & FONTTYPE_INFO)
        Call SendData(ToIndex, UserIndex, 0, "||Número de usuarios: " & TotalUsers & FONTTYPE_INFO)
        Exit Sub
    Case "/SALIR"
        'Call SendData(ToIndex, UserIndex, 0, "FINOK")
        If UserList(UserIndex).flags.Privilegios > 1 Then
                Call LogGM(UserList(UserIndex).Name, "Salió del servidor", False)
        End If
        
                ''mato los comercios seguros
            If UserList(UserIndex).ComUsu.DestUsu > 0 Then
                If UserList(UserList(UserIndex).ComUsu.DestUsu).flags.UserLogged Then
                    If UserList(UserList(UserIndex).ComUsu.DestUsu).ComUsu.DestUsu = UserIndex Then
                        Call SendData(ToIndex, UserList(UserIndex).ComUsu.DestUsu, 0, "||Comercio cancelado por el otro usuario" & FONTTYPE_TALK)
                        Call FinComerciarUsu(UserList(UserIndex).ComUsu.DestUsu)
                    End If
                End If
                Call SendData(ToIndex, UserIndex, 0, "||Comercio cancelado. " & FONTTYPE_TALK)
                Call FinComerciarUsu(UserIndex)
            End If
        
        Cerrar_Usuario (UserIndex)
        Exit Sub
    Case "/FUNDARCLAN"
        If UserList(UserIndex).GuildInfo.FundoClan = 1 Then
            Call SendData(ToIndex, UserIndex, 0, "||Ya has fundado un clan, solo se puede fundar uno por personaje." & FONTTYPE_INFO)
            Exit Sub
        End If
        If CanCreateGuild(UserIndex) Then
            Call SendData(ToIndex, UserIndex, 0, "SHOWFUN" & FONTTYPE_INFO)
        End If
        Exit Sub
    Case "/ONLINECLAN"
        If UserList(UserIndex).GuildInfo.GuildName = "" Then
            Call SendData(ToIndex, UserIndex, 0, "||No perteneces a ningún clan." & FONTTYPE_INFO)
            Exit Sub
        End If
        For LoopC = 1 To LastUser
        If UserList(LoopC).GuildInfo.GuildName = UserList(UserIndex).GuildInfo.GuildName Then
            tStr = tStr & UserList(LoopC).Name & ", "
        End If
        Next LoopC
        If Len(tStr) > 0 Then
            tStr = Left$(tStr, Len(tStr) - 2)
            Call SendData(ToIndex, UserIndex, 0, "||" & tStr & FONTTYPE_INFO)
        Else
            Call SendData(ToIndex, UserIndex, 0, "||No hay jugadores de tu clan online en este momento." & FONTTYPE_INFO)
            End If
        Exit Sub

    Case "GLINFO"
        If UserList(UserIndex).GuildInfo.EsGuildLeader = 1 Then
                    Call SendGuildLeaderInfo(UserIndex)
        Else
                    Call SendGuildsList(UserIndex)
        End If
        Exit Sub
    Case "/MUERTES"
        Call SendData(ToIndex, UserIndex, 0, "||Estas son tus estadisticas de muertes." & FONTTYPE_FIGHT)
        Call SendData(ToIndex, UserIndex, 0, "||Usuarios matados: " & UserList(UserIndex).Faccion.CiudadanosMatados & FONTTYPE_INFO)
        Call SendData(ToIndex, UserIndex, 0, "||Criminales matados: " & UserList(UserIndex).Faccion.CriminalesMatados & FONTTYPE_INFO)
        Call SendData(ToIndex, UserIndex, 0, "||Npc's matados: " & UserList(UserIndex).Stats.NPCsMuertos & FONTTYPE_INFO)
            
    Case "/BALANCE"
        '¿Esta el user muerto? Si es asi no puede comerciar
        If UserList(UserIndex).flags.Muerto = 1 Then
                  Call SendData(ToIndex, UserIndex, 0, "||¡¡Estás muerto!!" & FONTTYPE_INFO)
                  Exit Sub
        End If
        'Se asegura que el target es un npc
        If UserList(UserIndex).flags.TargetNpc = 0 Then
              Call SendData(ToIndex, UserIndex, 0, "||Primero tienes que seleccionar un personaje, haz click izquierdo sobre él." & FONTTYPE_INFO)
              Exit Sub
        End If
        If Distancia(Npclist(UserList(UserIndex).flags.TargetNpc).Pos, UserList(UserIndex).Pos) > 3 Then
                  Call SendData(ToIndex, UserIndex, 0, "||Estas demasiado lejos del vendedor." & FONTTYPE_INFO)
                  Exit Sub
        End If
        If Npclist(UserList(UserIndex).flags.TargetNpc).NPCtype <> NPCTYPE_BANQUERO _
        Or UserList(UserIndex).flags.Muerto = 1 Then Exit Sub
        If FileExist(CharPath & UCase$(UserList(UserIndex).Name) & ".chr", vbNormal) = False Then
              Call SendData(ToIndex, UserIndex, 0, "!!El personaje no existe, cree uno nuevo.")
              CloseSocket (UserIndex)
              Exit Sub
        End If
        Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Tienes " & UserList(UserIndex).Stats.Banco & " monedas de oro en tu cuenta." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
        Exit Sub
    Case "/QUIETO" ' << Comando a mascotas
         '¿Esta el user muerto? Si es asi no puede comerciar
         If UserList(UserIndex).flags.Muerto = 1 Then
                      Call SendData(ToIndex, UserIndex, 0, "||¡¡Estás muerto!!" & FONTTYPE_INFO)
                      Exit Sub
         End If
         'Se asegura que el target es un npc
         If UserList(UserIndex).flags.TargetNpc = 0 Then
                  Call SendData(ToIndex, UserIndex, 0, "||Primero tienes que seleccionar un personaje, haz click izquierdo sobre él." & FONTTYPE_INFO)
                  Exit Sub
         End If
         If Distancia(Npclist(UserList(UserIndex).flags.TargetNpc).Pos, UserList(UserIndex).Pos) > 10 Then
                      Call SendData(ToIndex, UserIndex, 0, "||Estas demasiado lejos." & FONTTYPE_INFO)
                      Exit Sub
         End If
         If Npclist(UserList(UserIndex).flags.TargetNpc).MaestroUser <> _
            UserIndex Then Exit Sub
         Npclist(UserList(UserIndex).flags.TargetNpc).Movement = ESTATICO
         Call Expresar(UserList(UserIndex).flags.TargetNpc, UserIndex)
         Exit Sub
    Case "/ACOMPAÑAR"
        '¿Esta el user muerto? Si es asi no puede comerciar
        If UserList(UserIndex).flags.Muerto = 1 Then
                  Call SendData(ToIndex, UserIndex, 0, "||¡¡Estas muerto!!" & FONTTYPE_INFO)
                  Exit Sub
        End If
        'Se asegura que el target es un npc
        If UserList(UserIndex).flags.TargetNpc = 0 Then
              Call SendData(ToIndex, UserIndex, 0, "||Primero tienes que seleccionar un personaje, haz click izquierdo sobre él." & FONTTYPE_INFO)
              Exit Sub
        End If
        If Distancia(Npclist(UserList(UserIndex).flags.TargetNpc).Pos, UserList(UserIndex).Pos) > 10 Then
                  Call SendData(ToIndex, UserIndex, 0, "||Estas demasiado lejos." & FONTTYPE_INFO)
                  Exit Sub
        End If
        If Npclist(UserList(UserIndex).flags.TargetNpc).MaestroUser <> _
          UserIndex Then Exit Sub
        Call FollowAmo(UserList(UserIndex).flags.TargetNpc)
        Call Expresar(UserList(UserIndex).flags.TargetNpc, UserIndex)
        Exit Sub
        
    Case "/CONQUISTAS"
        
        Call Handle2(UserIndex, rdata)
        
        Exit Sub
        
    Case "/SILBAR"
        Dim j As Integer
    
        '¿Esta el user muerto? Si es asi no puede comerciar
        If UserList(UserIndex).flags.Muerto = 1 Then
                  Call SendData(ToIndex, UserIndex, 0, "||¡¡Estas muerto!!" & FONTTYPE_INFO)
                  Exit Sub
        End If

        For j = 1 To MAXMASCOTAS
            If UserList(UserIndex).MascotasIndex(j) > 0 Then
                Call WarpMascotas(UserIndex)
                'Call Expresar(UserList(UserIndex).flags.TargetNpc, UserIndex)
            End If
        Next j
        Exit Sub
        
    'Orus
     
        Case "/LIBERAR"
        
        
            If UserList(UserIndex).MascotasIndex(MAXMASCOTAS) > 0 Then
              If Npclist(UserList(UserIndex).MascotasIndex(MAXMASCOTAS)).Contadores.TiempoExistencia > 0 Then
                Call MuereNpc(UserList(UserIndex).MascotasIndex(MAXMASCOTAS), 0)
                    Else
                        Npclist(UserList(UserIndex).MascotasIndex(MAXMASCOTAS)).MaestroUser = 0
                          Npclist(UserList(UserIndex).MascotasIndex(MAXMASCOTAS)).Movement = Npclist(UserList(UserIndex).MascotasIndex(MAXMASCOTAS)).flags.OldMovement
                       Npclist(UserList(UserIndex).MascotasIndex(MAXMASCOTAS)).Hostile = Npclist(UserList(UserIndex).MascotasIndex(MAXMASCOTAS)).flags.OldHostil
                       UserList(UserIndex).MascotasIndex(MAXMASCOTAS) = 0
                   UserList(UserIndex).MascotasType(MAXMASCOTAS) = 0
             End If
            End If
    


UserList(UserIndex).NroMacotas = 0

    Case "/ENJAULAR"
         '¿Esta el user muerto? Si es asi no puede comerciar
         If UserList(UserIndex).flags.Muerto = 1 Then
                      Call SendData(ToIndex, UserIndex, 0, "||¡¡Estás muerto!!" & FONTTYPE_INFO)
                      Exit Sub
         End If
         
         'Se asegura que el target es un npc
         If UserList(UserIndex).flags.TargetNpc = 0 Then
                  Call SendData(ToIndex, UserIndex, 0, "||Primero tienes que seleccionar un personaje, haz click izquierdo sobre él." & FONTTYPE_INFO)
                  Exit Sub
         End If
         
         'No estamos lejos
         If Distancia(Npclist(UserList(UserIndex).flags.TargetNpc).Pos, UserList(UserIndex).Pos) > 10 Then
                      Call SendData(ToIndex, UserIndex, 0, "||Estas demasiado lejos." & FONTTYPE_INFO)
                      Exit Sub
         End If
         
         'El npc es un tigre
         
         If Not Npclist(UserList(UserIndex).flags.TargetNpc).Numero = 96 Then
                  Call SendData(ToIndex, UserIndex, 0, "||Solo puedes enjaular a un tigre." & FONTTYPE_INFO)
                  Exit Sub
         End If
         
         
         
         If Npclist(UserList(UserIndex).flags.TargetNpc).MaestroUser <> _
            UserIndex Then Exit Sub
         
          
          
            'Liberamos la mascota
            
             If UserList(UserIndex).MascotasIndex(MAXMASCOTAS) > 0 Then
              If Npclist(UserList(UserIndex).MascotasIndex(MAXMASCOTAS)).Contadores.TiempoExistencia > 0 Then
                Call MuereNpc(UserList(UserIndex).MascotasIndex(MAXMASCOTAS), 0)
                    Else
                          Npclist(UserList(UserIndex).MascotasIndex(MAXMASCOTAS)).MaestroUser = 0
                          Npclist(UserList(UserIndex).MascotasIndex(MAXMASCOTAS)).Movement = Npclist(UserList(UserIndex).MascotasIndex(MAXMASCOTAS)).flags.OldMovement
                          Npclist(UserList(UserIndex).MascotasIndex(MAXMASCOTAS)).Hostile = Npclist(UserList(UserIndex).MascotasIndex(MAXMASCOTAS)).flags.OldHostil
                          UserList(UserIndex).MascotasIndex(MAXMASCOTAS) = 0
                          UserList(UserIndex).MascotasType(MAXMASCOTAS) = 0
                          UserList(UserIndex).NroMacotas = 0
             End If
            End If
                          
                          
                          Call QuitarNPC(UserList(UserIndex).flags.TargetNpc)  'Desaparece
                                 MiObj.Amount = 1
                                 MiObj.ObjIndex = 1518 'Prision de tigre
                                 If Not MeterItemEnInventario(UserIndex, MiObj) Then
                                   Call TirarItemAlPiso(UserList(UserIndex).Pos, MiObj)
                                 End If
                                 
                        


'/orus

    

    Case "/ENTRENAR"
        '¿Esta el user muerto? Si es asi no puede comerciar
        If UserList(UserIndex).flags.Muerto = 1 Then
                  Call SendData(ToIndex, UserIndex, 0, "||¡¡Estas muerto!!" & FONTTYPE_INFO)
                  Exit Sub
        End If
        'Se asegura que el target es un npc
        If UserList(UserIndex).flags.TargetNpc = 0 Then
              Call SendData(ToIndex, UserIndex, 0, "||Primero tienes que seleccionar un personaje, haz click izquierdo sobre el." & FONTTYPE_INFO)
              Exit Sub
        End If
        If Distancia(Npclist(UserList(UserIndex).flags.TargetNpc).Pos, UserList(UserIndex).Pos) > 10 Then
                  Call SendData(ToIndex, UserIndex, 0, "||Estas demasiado lejos." & FONTTYPE_INFO)
                  Exit Sub
        End If
        If Npclist(UserList(UserIndex).flags.TargetNpc).NPCtype <> NPCTYPE_ENTRENADOR Then Exit Sub
        Call EnviarListaCriaturas(UserIndex, UserList(UserIndex).flags.TargetNpc)
        Exit Sub
    Case "/DESCANSAR"
        If UserList(UserIndex).flags.Muerto = 1 Then
            Call SendData(ToIndex, UserIndex, 0, "||¡¡Estas muerto!! Solo puedes usar items cuando estas vivo. " & FONTTYPE_INFO)
            Exit Sub
        End If
        If HayOBJarea(UserList(UserIndex).Pos, FOGATA) Then
                Call SendData(ToIndex, UserIndex, 0, "DOK")
                If Not UserList(UserIndex).flags.Descansar Then
                    Call SendData(ToIndex, UserIndex, 0, "||Te acomodas junto a la fogata y comenzas a descansar." & FONTTYPE_INFO)
                Else
                    Call SendData(ToIndex, UserIndex, 0, "||Te levantas." & FONTTYPE_INFO)
                End If
                UserList(UserIndex).flags.Descansar = Not UserList(UserIndex).flags.Descansar
        Else
                If UserList(UserIndex).flags.Descansar Then
                    Call SendData(ToIndex, UserIndex, 0, "||Te levantas." & FONTTYPE_INFO)
                    
                    UserList(UserIndex).flags.Descansar = False
                    Call SendData(ToIndex, UserIndex, 0, "DOK")
                    Exit Sub
                End If
                Call SendData(ToIndex, UserIndex, 0, "||No hay ninguna fogata junto a la cual descansar." & FONTTYPE_INFO)
        End If
        Exit Sub
        
    Case "/MEJORES"

        Call Handle2(UserIndex, rdata)
        Exit Sub
    
    Case "/QUEST"
    
        Call Handle2(UserIndex, rdata)
        Exit Sub
        
    Case "/MERINDO"
        
        Call Handle2(UserIndex, rdata)
        Exit Sub
        
    Case "/LOGRO"
    
        Call Handle2(UserIndex, rdata)
        Exit Sub
    
    Case "/AMIGO"
    
        Call Handle2(UserIndex, rdata)
        Exit Sub
        
    Case "/SI"

        Call Handle2(UserIndex, rdata)
        Exit Sub
        
    Case "/NO"

        Call Handle2(UserIndex, rdata)
        Exit Sub
        
    Case "/VOLVER"
        
        Call Handle2(UserIndex, rdata)
        Exit Sub
    
    Case "/CARGARQUEST"
        Call Handle2(UserIndex, rdata)
        Exit Sub
        
    Case "/MEDITAR"
        If UserList(UserIndex).flags.Muerto = 1 Then
            Call SendData(ToIndex, UserIndex, 0, "||¡¡Estás muerto!! Solo puedes usar objetos cuando estás vivo. " & FONTTYPE_INFO)
            Exit Sub
        End If
        Call SendData(ToIndex, UserIndex, 0, "MEDOK")
        If Not UserList(UserIndex).flags.Meditando Then
           Call SendData(ToIndex, UserIndex, 0, "||Comienzas a meditar." & FONTTYPE_INFO)
        Else
           Call SendData(ToIndex, UserIndex, 0, "||Dejas de meditar." & FONTTYPE_INFO)
        End If
        UserList(UserIndex).flags.Meditando = Not UserList(UserIndex).flags.Meditando
        If UserList(UserIndex).flags.Meditando Then
            UserList(UserIndex).Char.loops = LoopAdEternum
            Select Case UserList(UserIndex).Stats.ELV
                Case 1 To 4
                Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "CFX" & UserList(UserIndex).Char.CharIndex & "," & FXMEDITARCHICO & "," & LoopAdEternum)
                UserList(UserIndex).Char.FX = FXMEDITARCHICO
                
                Case 5 To 9
                Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "CFX" & UserList(UserIndex).Char.CharIndex & "," & FXMEDITARCHICONUEVO & "," & LoopAdEternum)
                UserList(UserIndex).Char.FX = FXMEDITARCHICONUEVO
                
                Case 10 To 14
                Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "CFX" & UserList(UserIndex).Char.CharIndex & "," & FXMEDITARMEDIANONUEVO & "," & LoopAdEternum)
                UserList(UserIndex).Char.FX = FXMEDITARMEDIANONUEVO
                
                Case 15 To 19
                Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "CFX" & UserList(UserIndex).Char.CharIndex & "," & FXMEDITARMEDIANO & "," & LoopAdEternum)
                UserList(UserIndex).Char.FX = FXMEDITARMEDIANO
                
                Case 20 To 22
                Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "CFX" & UserList(UserIndex).Char.CharIndex & "," & FXMEDITARMEDIANOFUEGO & "," & LoopAdEternum)
                UserList(UserIndex).Char.FX = FXMEDITARMEDIANOFUEGO
                
                Case 23 To 25
                Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "CFX" & UserList(UserIndex).Char.CharIndex & "," & FXMEDITARGRANDEROJIZO & "," & LoopAdEternum)
                UserList(UserIndex).Char.FX = FXMEDITARGRANDEROJIZO
                
                Case 26 To 29
                Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "CFX" & UserList(UserIndex).Char.CharIndex & "," & FXMEDITARGRANDEROJO & "," & LoopAdEternum)
                UserList(UserIndex).Char.FX = FXMEDITARGRANDEROJO
                
                Case 30 To 32
                Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "CFX" & UserList(UserIndex).Char.CharIndex & "," & FXMEDITARGRANDERAYOSA & "," & LoopAdEternum)
                UserList(UserIndex).Char.FX = FXMEDITARGRANDERAYOSA
                
                Case 33 To 35
                Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "CFX" & UserList(UserIndex).Char.CharIndex & "," & FXMEDITARGRANDERAYOSB & "," & LoopAdEternum)
                UserList(UserIndex).Char.FX = FXMEDITARGRANDERAYOSB
                
                Case 36 To 38
                Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "CFX" & UserList(UserIndex).Char.CharIndex & "," & FXMEDITARGRANDERAYOSC & "," & LoopAdEternum)
                UserList(UserIndex).Char.FX = FXMEDITARGRANDERAYOSC
                
                Case 39 To 41
                Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "CFX" & UserList(UserIndex).Char.CharIndex & "," & FXMEDITARGRANDERAYOSD & "," & LoopAdEternum)
                UserList(UserIndex).Char.FX = FXMEDITARGRANDERAYOSD
                
                Case 42 To 44
                Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "CFX" & UserList(UserIndex).Char.CharIndex & "," & FXMEDITARGRANDERAYOSE & "," & LoopAdEternum)
                UserList(UserIndex).Char.FX = FXMEDITARGRANDERAYOSE
                
                Case 45 To 46
                Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "CFX" & UserList(UserIndex).Char.CharIndex & "," & FXMEDITARGRANDE & "," & LoopAdEternum)
                UserList(UserIndex).Char.FX = FXMEDITARGRANDE
                
                Case 47 To 49
                Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "CFX" & UserList(UserIndex).Char.CharIndex & "," & FXMEDITARGRANDENUEVO & "," & LoopAdEternum)
                UserList(UserIndex).Char.FX = FXMEDITARGRANDENUEVO

                Case 50 To 54
                Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "CFX" & UserList(UserIndex).Char.CharIndex & "," & FXMEDITARGRANDEAOSP & "," & LoopAdEternum)
                UserList(UserIndex).Char.FX = FXMEDITARGRANDEAOSP

                Case Else
                Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "CFX" & UserList(UserIndex).Char.CharIndex & "," & FXMEDITARGRANDENAGO & "," & LoopAdEternum)
                UserList(UserIndex).Char.FX = FXMEDITARGRANDENAGO
                
            End Select
        Else
            UserList(UserIndex).Char.FX = 0
            UserList(UserIndex).Char.loops = 0
            Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "CFX" & UserList(UserIndex).Char.CharIndex & "," & 0 & "," & 0)
        End If
        Exit Sub
    Case "/RESUCITAR"
       'Se asegura que el target es un npc
       If UserList(UserIndex).flags.TargetNpc = 0 Then
           Call SendData(ToIndex, UserIndex, 0, "||Primero tienes que seleccionar un personaje, haz click izquierdo sobre él." & FONTTYPE_INFO)
           Exit Sub
       End If
       If Npclist(UserList(UserIndex).flags.TargetNpc).NPCtype <> 1 _
       Or UserList(UserIndex).flags.Muerto <> 1 Then Exit Sub
       If Distancia(UserList(UserIndex).Pos, Npclist(UserList(UserIndex).flags.TargetNpc).Pos) > 10 Then
           Call SendData(ToIndex, UserIndex, 0, "||El sacerdote no puede resucitarte debido a que estas demasiado lejos." & FONTTYPE_INFO)
           Exit Sub
       End If
       If FileExist(CharPath & UCase$(UserList(UserIndex).Name) & ".chr", vbNormal) = False Then
           Call SendData(ToIndex, UserIndex, 0, "!!El personaje no existe, cree uno nuevo.")
           CloseSocket (UserIndex)
           Exit Sub
       End If
       Call RevivirUsuario(UserIndex)
       Call SendData(ToIndex, UserIndex, 0, "||¡¡Has sido resucitado!!" & FONTTYPE_INFO)
       Exit Sub
    Case "/CURAR"
       'Se asegura que el target es un npc
       If UserList(UserIndex).flags.TargetNpc = 0 Then
           Call SendData(ToIndex, UserIndex, 0, "||Primero tienes que seleccionar un personaje, haz click izquierdo sobre él." & FONTTYPE_INFO)
           Exit Sub
       End If
       If Npclist(UserList(UserIndex).flags.TargetNpc).NPCtype <> 1 _
       Or UserList(UserIndex).flags.Muerto <> 0 Then Exit Sub
       If Distancia(UserList(UserIndex).Pos, Npclist(UserList(UserIndex).flags.TargetNpc).Pos) > 10 Then
           Call SendData(ToIndex, UserIndex, 0, "||El sacerdote no puede curarte debido a que estas demasiado lejos." & FONTTYPE_INFO)
           Exit Sub
       End If
       UserList(UserIndex).Stats.MinHP = UserList(UserIndex).Stats.MaxHP
       If UserList(UserIndex).flags.Party = 1 Then ActualizarVidas (UserIndex)
       Call SendUserStatsBox(val(UserIndex))
       Call SendData(ToIndex, UserIndex, 0, "||¡¡Has sido curado!!" & FONTTYPE_INFO)
       Exit Sub
    Case "/AYUDA"
       Call SendHelp(UserIndex)
       Exit Sub
     Case "/EST"
        Call SendUserStatsTxt(UserIndex, UserIndex)
        Exit Sub
    Case "ATRI"
        Call EnviarAtrib(UserIndex)
        Exit Sub
    Case "FAMA"
        Call EnviarFama(UserIndex)
        Exit Sub
    Case "ESKI"
        Call EnviarSkills(UserIndex)
        Exit Sub
    Case "/PARTY"
        Call Handle2(UserIndex, rdata)
        Exit Sub
    Case "/ACEPTAR"
        Call Handle2(UserIndex, rdata)
        Exit Sub
    Case "/CANCELAR"
        Call Handle2(UserIndex, rdata)
        Exit Sub
    Case "/PINFO"
        Call Handle2(UserIndex, rdata)
        Exit Sub
    Case "PARTY"
        Call Handle2(UserIndex, rdata)
        Exit Sub
    Case "EXPA"
        Call Handle2(UserIndex, rdata)
        Exit Sub
    Case "PCER"
        Call Handle2(UserIndex, rdata)
        Exit Sub
    Case "/COMERCIAR"
        '¿Esta el user muerto? Si es asi no puede comerciar
        If UserList(UserIndex).flags.Muerto = 1 Then
                  Call SendData(ToIndex, UserIndex, 0, "||¡¡Estás muerto!!" & FONTTYPE_INFO)
                  Exit Sub
        End If
        If UserList(UserIndex).flags.Privilegios = 1 Then
            Exit Sub
        End If
        '¿El target es un NPC valido?
        If UserList(UserIndex).flags.TargetNpc > 0 Then
              '¿El NPC puede comerciar?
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
      '[Alejo]
        'If False = True Then
        ElseIf UserList(UserIndex).flags.TargetUser > 0 Then
            'Comercio con otro usuario
            'Puede comerciar ?
            If UserList(UserList(UserIndex).flags.TargetUser).flags.Muerto = 1 Then
                Call SendData(ToIndex, UserIndex, 0, "||¡¡No puedes comerciar con los muertos!!" & FONTTYPE_INFO)
                Exit Sub
            End If
            'soy yo ?
            If UserList(UserIndex).flags.TargetUser = UserIndex Then
                Call SendData(ToIndex, UserIndex, 0, "||No puedes comerciar contigo mismo..." & FONTTYPE_INFO)
                Exit Sub
            End If
            'ta muy lejos ?
            If Distancia(UserList(UserList(UserIndex).flags.TargetUser).Pos, UserList(UserIndex).Pos) > 3 Then
                Call SendData(ToIndex, UserIndex, 0, "||Estás demasiado lejos del usuario." & FONTTYPE_INFO)
                Exit Sub
            End If
            'Ya ta comerciando ? es con migo o con otro ?
            If UserList(UserList(UserIndex).flags.TargetUser).flags.Comerciando = True And _
                UserList(UserList(UserIndex).flags.TargetUser).ComUsu.DestUsu <> UserIndex Then
                Call SendData(ToIndex, UserIndex, 0, "||No puedes comerciar con el usuario en este momento." & FONTTYPE_INFO)
                Exit Sub
            End If
            'inicializa unas variables...
            UserList(UserIndex).ComUsu.DestUsu = UserList(UserIndex).flags.TargetUser
            UserList(UserIndex).ComUsu.cant = 0
            UserList(UserIndex).ComUsu.Objeto = 0
            UserList(UserIndex).ComUsu.Acepto = False
            
            'Rutina para comerciar con otro usuario
            Call IniciarComercioConUsuario(UserIndex, UserList(UserIndex).flags.TargetUser)
            'End If
        Else
            Call SendData(ToIndex, UserIndex, 0, "||Primero haz click izquierdo sobre el personaje." & FONTTYPE_INFO)
        End If
        Exit Sub
    '[/Alejo]
    '[KEVIN]------------------------------------------
    
    Case "/BOVEDA"
        '¿Esta el user muerto? Si es asi no puede comerciar
        If UserList(UserIndex).flags.Muerto = 1 Then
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
              Else
                Exit Sub
              End If
        Else
          Call SendData(ToIndex, UserIndex, 0, "||Primero haz click izquierdo sobre el personaje." & FONTTYPE_INFO)
        End If
        Exit Sub
    '[/KEVIN]------------------------------------
   
       
       '[Alejo]
    Case "FINCOM"
        'User sale del modo COMERCIO
        UserList(UserIndex).flags.Comerciando = False
        Call SendData(ToIndex, UserIndex, 0, "FINCOMOK")
        Exit Sub
        Case "FINCOMUSU"
        'Sale modo comercio Usuario
        If UserList(UserIndex).ComUsu.DestUsu > 0 And _
            UserList(UserList(UserIndex).ComUsu.DestUsu).ComUsu.DestUsu = UserIndex Then
            Call SendData(ToIndex, UserList(UserIndex).ComUsu.DestUsu, 0, "||" & UserList(UserIndex).Name & " ha dejado de comerciar con vos." & FONTTYPE_TALK)
            Call FinComerciarUsu(UserList(UserIndex).ComUsu.DestUsu)
        End If
        
        Call FinComerciarUsu(UserIndex)
        Exit Sub
    '[KEVIN]---------------------------------------
    '******************************************************
    Case "FINBAN"
        'User sale del modo BANCO
        UserList(UserIndex).flags.Comerciando = False
        Call SendData(ToIndex, UserIndex, 0, "FINBANOK")
        Exit Sub
    '-------------------------------------------------------
    '[/KEVIN]**************************************
    Case "FINBAUL"
        'User sale del modo BANCO
        'UserList(UserIndex).flags.Comerciando = False
        'Call SendData(ToIndex, UserIndex, 0, "FINBANOK")
        Call Handle2(UserIndex, rdata)
        Exit Sub
    
    Case "COMUSUOK"
        'Aceptar el cambio
        Call AceptarComercioUsu(UserIndex)
        Exit Sub
    Case "COMUSUNO"
        'Rechazar el cambio
        If UserList(UserIndex).ComUsu.DestUsu > 0 Then
            Call SendData(ToIndex, UserList(UserIndex).ComUsu.DestUsu, 0, "||" & UserList(UserIndex).Name & " ha rechazado tu oferta." & FONTTYPE_TALK)
            Call FinComerciarUsu(UserList(UserIndex).ComUsu.DestUsu)
        End If
        Call SendData(ToIndex, UserIndex, 0, "||Has rechazado la oferta del otro usuario." & FONTTYPE_TALK)
        Call FinComerciarUsu(UserIndex)
        Exit Sub
    '[/Alejo]
   

    Case "/ENLISTAR"
        'Se asegura que el target es un npc
       If UserList(UserIndex).flags.TargetNpc = 0 Then
           Call SendData(ToIndex, UserIndex, 0, "||Primero tienes que seleccionar un personaje, haz click izquierdo sobre él." & FONTTYPE_INFO)
           Exit Sub
       End If
       
       If Npclist(UserList(UserIndex).flags.TargetNpc).NPCtype <> 5 _
       Or UserList(UserIndex).flags.Muerto <> 0 Then Exit Sub
       
       If Distancia(UserList(UserIndex).Pos, Npclist(UserList(UserIndex).flags.TargetNpc).Pos) > 4 Then
           Call SendData(ToIndex, UserIndex, 0, "||Si estás tan lejos no podrás enlistarte." & FONTTYPE_INFO)
           Exit Sub
       End If
       
       If Npclist(UserList(UserIndex).flags.TargetNpc).flags.Faccion = 0 Then
              Call EnlistarArmadaReal(UserIndex)
       Else
              Call EnlistarCaos(UserIndex)
       End If
       
       Exit Sub
    Case "/RECOMPENSA"
       'Se asegura que el target es un npc
       If UserList(UserIndex).flags.TargetNpc = 0 Then
           Call SendData(ToIndex, UserIndex, 0, "||Primero tienes que seleccionar un personaje, haz click izquierdo sobre él." & FONTTYPE_INFO)
           Exit Sub
       End If
       If Npclist(UserList(UserIndex).flags.TargetNpc).NPCtype <> 5 _
       Or UserList(UserIndex).flags.Muerto <> 0 Then Exit Sub
       If Distancia(UserList(UserIndex).Pos, Npclist(UserList(UserIndex).flags.TargetNpc).Pos) > 4 Then
           Call SendData(ToIndex, UserIndex, 0, "||El sacerdote no puede curarte debido a que estas demasiado lejos." & FONTTYPE_INFO)
           Exit Sub
       End If
       If Npclist(UserList(UserIndex).flags.TargetNpc).flags.Faccion = 0 Then
            If UserList(UserIndex).Faccion.ArmadaReal = 0 Then
                Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "No perteneces a las tropas Rohirrim!!!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
                Exit Sub
            End If
            Call RecompensaArmadaReal(UserIndex)
       Else
            If UserList(UserIndex).Faccion.FuerzasCaos = 0 Then
                Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "No perteneces a las fuerzas Haradrim!!!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
                Exit Sub
            End If
            Call RecompensaCaos(UserIndex)
       End If
       Exit Sub

End Select


Select Case UCase$(Left$(rdata, 2))
    Case "TI" 'Tirar item
            If UserList(UserIndex).flags.Navegando = 1 Or _
               UserList(UserIndex).flags.Muerto = 1 Or _
               UserList(UserIndex).flags.Privilegios = 1 Then Exit Sub
               '[Consejeros]
               
            rdata = Right$(rdata, Len(rdata) - 2)
            Arg1 = ReadField(1, rdata, 44)
            Arg2 = ReadField(2, rdata, 44)
            
            If UserList(UserIndex).flags.Montando = 1 _
            And (UserList(UserIndex).Invent.Object(val(Arg1)).ObjIndex = 576 Or _
            UserList(UserIndex).Invent.Object(val(Arg1)).ObjIndex = 867 Or _
            UserList(UserIndex).Invent.Object(val(Arg1)).ObjIndex = 927 Or _
            UserList(UserIndex).Invent.Object(val(Arg1)).ObjIndex = 928 Or _
            UserList(UserIndex).Invent.Object(val(Arg1)).ObjIndex = 592 Or _
            UserList(UserIndex).Invent.Object(val(Arg1)).ObjIndex = 576 Or _
            UserList(UserIndex).Invent.Object(val(Arg1)).ObjIndex = 925 Or _
            UserList(UserIndex).Invent.Object(val(Arg1)).ObjIndex = 926 Or _
            UserList(UserIndex).Invent.Object(val(Arg1)).ObjIndex = 599) Then Exit Sub
            
            If val(Arg1) = FLAGORO Then
                Call TirarOro2(val(Arg2), UserIndex)
                Call SendUserStatsBox(UserIndex)
                Exit Sub
            Else
                If val(Arg1) <= MAX_INVENTORY_SLOTS And val(Arg1) > 0 Then
                    If UserList(UserIndex).Invent.Object(val(Arg1)).ObjIndex = 0 Then
                            Exit Sub
                    End If
                    Call DropObj(UserIndex, val(Arg1), val(Arg2), UserList(UserIndex).Pos.Map, UserList(UserIndex).Pos.x, UserList(UserIndex).Pos.y)
                Else
                    Exit Sub
                End If
            End If
            Exit Sub
    Case "LH" ' Lanzar hechizo
        If UserList(UserIndex).flags.Muerto = 1 Then
            Call SendData(ToIndex, UserIndex, 0, "||¡¡Estas muerto!!." & FONTTYPE_INFO)
            Exit Sub
        End If
        rdata = Right$(rdata, Len(rdata) - 2)
        UserList(UserIndex).flags.Hechizo = val(rdata)
        Exit Sub
    Case "LC" 'Click izquierdo
        rdata = Right$(rdata, Len(rdata) - 2)
        Arg1 = ReadField(1, rdata, 44)
        Arg2 = ReadField(2, rdata, 44)
        If Not Numeric(Arg1) Or Not Numeric(Arg2) Then Exit Sub
        x = CInt(Arg1)
        y = CInt(Arg2)
        Call LookatTile(UserIndex, UserList(UserIndex).Pos.Map, x, y)
        Exit Sub
    Case "RC" 'Click derecho
        rdata = Right$(rdata, Len(rdata) - 2)
        Arg1 = ReadField(1, rdata, 44)
        Arg2 = ReadField(2, rdata, 44)
        If Not Numeric(Arg1) Or Not Numeric(Arg2) Then Exit Sub
        x = CInt(Arg1)
        y = CInt(Arg2)
        Call Accion(UserIndex, UserList(UserIndex).Pos.Map, x, y)
        Exit Sub
    Case "UK"
        If UserList(UserIndex).flags.Muerto = 1 Then
            Call SendData(ToIndex, UserIndex, 0, "||¡¡Estas muerto!!." & FONTTYPE_INFO)
            Exit Sub
        End If

        rdata = Right$(rdata, Len(rdata) - 2)
        Select Case val(rdata)
            Case Robar
                Call SendData(ToIndex, UserIndex, 0, "T01" & Robar)
            Case Magia
                Call SendData(ToIndex, UserIndex, 0, "T01" & Magia)
            Case Domar
                Call SendData(ToIndex, UserIndex, 0, "T01" & Domar)
            Case Ocultarse
                
                If UserList(UserIndex).flags.Navegando = 1 Then
                      Call SendData(ToIndex, UserIndex, 0, "||No puedes ocultarte si estás navegando." & FONTTYPE_INFO)
                      Exit Sub
                End If
                
                If UserList(UserIndex).flags.Montando = 1 Then
                      Call SendData(ToIndex, UserIndex, 0, "||No puedes ocultarte si estás montado a caballo." & FONTTYPE_INFO)
                      Exit Sub
                End If
                
                If UserList(UserIndex).flags.Oculto = 1 Then
                      Call SendData(ToIndex, UserIndex, 0, "||Ya estás oculto." & FONTTYPE_INFO)
                      Exit Sub
                End If
                
                Call DoOcultarse(UserIndex)
        End Select
        Exit Sub
End Select

If UCase$(Left$(rdata, 10)) = "/SOLTEROS " Then
    
    Call Handle2(UserIndex, rdata)
    
    Exit Sub
End If


If UCase$(Left$(rdata, 7)) = "/DUELO " Then
           
        Call Handle2(UserIndex, rdata)
        Exit Sub
End If

If UCase$(Left$(rdata, 7)) = "/DONAR " Then
    Dim CantOro As Double
    
    rdata = Right$(rdata, Len(rdata) - 7)
    
    Name = ReadField(1, rdata, 32)
    CantOro = val(ReadField(1, rdata, 32))
    Name = Right$(rdata, Len(rdata) - (Len(Name) + 1))
    
    tindex = NameIndex(Name)
        
    If UserList(tindex).flags.Privilegios > 0 Then
        Exit Sub
    End If
    
    If tindex <= 0 Then
        Call SendData(ToIndex, UserIndex, 0, "||El usuario no está online." & FONTTYPE_INFO)
        Exit Sub
    End If
    
    If UserList(UserIndex).Pos.Map <> UserList(tindex).Pos.Map Then
        Call SendData(ToIndex, UserIndex, 0, "||Debes estar al menos en el mismo mapa que el otro personaje." & FONTTYPE_INFO)
        Exit Sub
    End If
    
    If CantOro > 5000000 Then
        Call SendData(ToIndex, UserIndex, 0, "||No puedes pasar más de 5.000.000 de monedas de oro." & FONTTYPE_INFO)
        Exit Sub
    End If
    
    If CantOro > UserList(UserIndex).Stats.GLD Then
        Call SendData(ToIndex, UserIndex, 0, "||No tienes esa cantidad de dinero en tu bolsillo." & FONTTYPE_INFO)
        Exit Sub
    End If
    
    Call DarDonativo(tindex, CantOro, UserIndex)
    
    Call SendUserStatsBox(UserIndex)
    Call SendUserStatsBox(tindex)
    
    Exit Sub
End If

If UCase$(Left$(rdata, 4)) = "CAZA" Then
    Call Handle2(UserIndex, rdata)
    Exit Sub
End If

If UCase$(Left$(rdata, 7)) = "/CAZAR " Then
    
    Call Handle2(UserIndex, rdata)
        
    Exit Sub

End If


If UCase$(Left$(rdata, 6)) = "/BARCO" Then
    

    If UserList(UserIndex).flags.Muerto = 1 Then
        Call SendData(ToIndex, UserIndex, 0, "||¡¡Estas muerto!! Los muertos no pueden comunicarse con el mundo de los vivos. " & FONTTYPE_INFO)
        Exit Sub
    End If

   If Npclist(UserList(UserIndex).flags.TargetNpc).NPCtype <> NPCTYPE_BARQUERO Then
        Exit Sub
    End If

    If FileExist(CharPath & UCase$(UserList(UserIndex).Name) & ".chr", vbNormal) = False Then
        Call SendData(ToIndex, UserIndex, 0, "!!El personaje no existe, cree uno nuevo.")
        CloseSocket (UserIndex)
        Exit Sub
    End If

    If Distancia(Npclist(UserList(UserIndex).flags.TargetNpc).Pos, UserList(UserIndex).Pos) > 3 Then
        Call SendData(ToIndex, UserIndex, 0, "||Estás demasiado lejos del comerciante de madera." & FONTTYPE_INFO)
       Exit Sub
    End If

    If TieneObjetos(58, 1000, UserIndex) Then 'leña
        Call SendData(ToIndex, UserIndex, 0, "||Aquí tienes una barca." & FONTTYPE_INFO)
        Call QuitarObjetos(58, 1000, UserIndex)

        MiObj.Amount = 1
        MiObj.ObjIndex = 474 'entrega una barquita
        If Not MeterItemEnInventario(UserIndex, MiObj) Then
            Call TirarItemAlPiso(UserList(UserIndex).Pos, MiObj)
        End If

        Exit Sub
    End If
    
    Call SendData(ToIndex, UserIndex, 0, "||No tienes la cantidad de leña exacta." & FONTTYPE_INFO)


ElseIf UCase$(Left$(rdata, 7)) = "/GALERA" Then

    If UserList(UserIndex).flags.Muerto = 1 Then
        Call SendData(ToIndex, UserIndex, 0, "||¡¡Estas muerto!! Los muertos no pueden comunicarse con el mundo de los vivos. " & FONTTYPE_INFO)
        Exit Sub
    End If

   If Npclist(UserList(UserIndex).flags.TargetNpc).NPCtype <> NPCTYPE_BARQUERO Then
        Exit Sub
    End If

    If FileExist(CharPath & UCase$(UserList(UserIndex).Name) & ".chr", vbNormal) = False Then
        Call SendData(ToIndex, UserIndex, 0, "!!El personaje no existe, cree uno nuevo.")
        CloseSocket (UserIndex)
        Exit Sub
    End If

    If Distancia(Npclist(UserList(UserIndex).flags.TargetNpc).Pos, UserList(UserIndex).Pos) > 3 Then
        Call SendData(ToIndex, UserIndex, 0, "||Estás demasiado lejos del comerciante de madera." & FONTTYPE_INFO)
       Exit Sub
    End If

     If (Not TieneObjetos(58, 5000, UserIndex)) Or (Not TieneObjetos(1514, 1, UserIndex)) Then
                Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "No tienes Los objetos necesarios para construir este objeto amigo" & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
             Else
        Call SendData(ToIndex, UserIndex, 0, "||Aquí tienes una Galera." & FONTTYPE_INFO)
                Call QuitarObjetos(58, 5000, UserIndex)
                Call QuitarObjetos(1514, 1, UserIndex)
                MiObj.Amount = 1
                MiObj.ObjIndex = 475 'GALERA
                If Not MeterItemEnInventario(UserIndex, MiObj) Then
                    Call TirarItemAlPiso(UserList(UserIndex).Pos, MiObj)
                End If
       End If
       
       
    ElseIf UCase$(Left$(rdata, 7)) = "/GALEON" Then

    If UserList(UserIndex).flags.Muerto = 1 Then
        Call SendData(ToIndex, UserIndex, 0, "||¡¡Estas muerto!! Los muertos no pueden comunicarse con el mundo de los vivos. " & FONTTYPE_INFO)
        Exit Sub
    End If

   If Npclist(UserList(UserIndex).flags.TargetNpc).NPCtype <> NPCTYPE_BARQUERO Then
        Exit Sub
    End If

    If FileExist(CharPath & UCase$(UserList(UserIndex).Name) & ".chr", vbNormal) = False Then
        Call SendData(ToIndex, UserIndex, 0, "!!El personaje no existe, cree uno nuevo.")
        CloseSocket (UserIndex)
        Exit Sub
    End If

    If Distancia(Npclist(UserList(UserIndex).flags.TargetNpc).Pos, UserList(UserIndex).Pos) > 3 Then
        Call SendData(ToIndex, UserIndex, 0, "||Estás demasiado lejos del comerciante de madera." & FONTTYPE_INFO)
       Exit Sub
    End If

     If (Not TieneObjetos(58, 10000, UserIndex)) Or (Not TieneObjetos(1514, 1, UserIndex)) Then
                Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "No tienes Los objetos necesarios para construir este objeto amigo" & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
             Else
        Call SendData(ToIndex, UserIndex, 0, "||Aquí tienes un Galeón." & FONTTYPE_INFO)
                Call QuitarObjetos(58, 10000, UserIndex)
                Call QuitarObjetos(1514, 1, UserIndex)
                MiObj.Amount = 1
                MiObj.ObjIndex = 476 'GALEON
                If Not MeterItemEnInventario(UserIndex, MiObj) Then
                    Call TirarItemAlPiso(UserList(UserIndex).Pos, MiObj)
                End If
       End If
    

    Exit Sub
End If

If UCase$(Left$(rdata, 7)) = "/PIELES" Then

    If UserList(UserIndex).flags.Muerto = 1 Then
        Call SendData(ToIndex, UserIndex, 0, "||¡¡Estas muerto!! Los muertos no pueden comunicarse con el mundo de los vivos. " & FONTTYPE_INFO)
        Exit Sub
    End If

    If Npclist(UserList(UserIndex).flags.TargetNpc).NPCtype <> NPCTYPE_PIELES Then
        Exit Sub
    End If

    If FileExist(CharPath & UCase$(UserList(UserIndex).Name) & ".chr", vbNormal) = False Then
        Call SendData(ToIndex, UserIndex, 0, "!!El personaje no existe, cree uno nuevo.")
        CloseSocket (UserIndex)
        Exit Sub
    End If

    If Distancia(Npclist(UserList(UserIndex).flags.TargetNpc).Pos, UserList(UserIndex).Pos) > 3 Then
        Call SendData(ToIndex, UserIndex, 0, "||Estás demasiado lejos del comerciante de pieles." & FONTTYPE_INFO)
        Exit Sub
    End If

    If TieneObjetos(414, 100, UserIndex) Then 'piel de lobo
    
        Call SendData(ToIndex, UserIndex, 0, "||Aquí tienes unas vestimentas de Légolas para magos." & FONTTYPE_INFO)
        Call QuitarObjetos(414, 100, UserIndex)
        
        MiObj.Amount = 1
        MiObj.ObjIndex = 935 'vestimentas de légolas para magos
        If Not MeterItemEnInventario(UserIndex, MiObj) Then
            Call TirarItemAlPiso(UserList(UserIndex).Pos, MiObj)
        End If

        Exit Sub
        
    ElseIf TieneObjetos(414, 110, UserIndex) Then 'piel de lobo
    
        Call SendData(ToIndex, UserIndex, 0, "||Aquí tienes unas vestimentas de Légolas." & FONTTYPE_INFO)
        Call QuitarObjetos(414, 110, UserIndex)

        MiObj.Amount = 1
        MiObj.ObjIndex = 934 'vestimentas de légolas
        If Not MeterItemEnInventario(UserIndex, MiObj) Then
            Call TirarItemAlPiso(UserList(UserIndex).Pos, MiObj)
        End If

        Exit Sub
    End If

    If TieneObjetos(415, 100, UserIndex) Then 'piel de oso
        Call SendData(ToIndex, UserIndex, 0, "||Aquí tienes una túnica legendaria." & FONTTYPE_INFO)
        Call QuitarObjetos(415, 100, UserIndex)

        MiObj.Amount = 1
        MiObj.ObjIndex = 519 'túnica legendaria
        If Not MeterItemEnInventario(UserIndex, MiObj) Then
            Call TirarItemAlPiso(UserList(UserIndex).Pos, MiObj)
        End If

        Exit Sub
    End If
    
    Call SendData(ToIndex, UserIndex, 0, "||No tienes la cantidad de pieles exacta." & FONTTYPE_INFO)

   Exit Sub
End If

If UCase$(Left$(rdata, 8)) = "RETIBAUL" Then
    Call Handle2(UserIndex, rdata)
    Exit Sub
End If

If UCase$(Left$(rdata, 8)) = "DEPOBAUL" Then
    Call Handle2(UserIndex, rdata)
    Exit Sub
End If

If UCase$(Left$(rdata, 10)) = "/GUARDAR" Then

    If FileExist(CharPath & UCase$(UserList(UserIndex).Name) & ".chr", vbNormal) = False Then
        Call SendData(ToIndex, UserIndex, 0, "!!El personaje no existe, cree uno nuevo.")
        CloseSocket (UserIndex)
        Exit Sub
    End If

    Call SaveUser(UserIndex, CharPath & UCase$(UserList(UserIndex).Name) & ".chr")
    Call SendData(ToIndex, UserIndex, 0, "||Personaje guardado con éxito." & FONTTYPE_INFO)
    
    Exit Sub
End If

If UCase$(Left$(rdata, 6)) = "/RESP " Then
    Dim PuntosTotalesH As Integer
    Dim PuntosTotalesS As Integer

    If UserList(UserIndex).flags.Muerto = 1 Then
            Call SendData(ToIndex, UserIndex, 0, "||¡¡Estas muerto!! Los muertos no pueden comunicarse con el mundo de los vivos. " & FONTTYPE_INFO)
            Exit Sub
        End If
        
        'Se asegura que el target es un npc
        If UserList(UserIndex).flags.TargetNpc <> 0 Then
        
            If Npclist(UserList(UserIndex).flags.TargetNpc).NPCtype <> NPCTYPE_TRIVIAL Then
                Exit Sub
            End If
            
            If FileExist(CharPath & UCase$(UserList(UserIndex).Name) & ".chr", vbNormal) = False Then
                Call SendData(ToIndex, UserIndex, 0, "!!El personaje no existe, cree uno nuevo.")
                CloseSocket (UserIndex)
                Exit Sub
            End If
            
            If Distancia(Npclist(UserList(UserIndex).flags.TargetNpc).Pos, UserList(UserIndex).Pos) > 3 Then
                Call SendData(ToIndex, UserIndex, 0, "||Estás demasiado lejos de Tom Bombadil." & FONTTYPE_INFO)
                Exit Sub
            End If
        
            rdata = Right$(rdata, Len(rdata) - 6)
            rdata = UCase$(rdata)
            
            If rdata = ResolverFrase(NumPregunta) Then
                'Si acertó la respuesta
                If UserList(UserIndex).Stats.PuntosS < 9 Then
                    UserList(UserIndex).Stats.PuntosS = UserList(UserIndex).Stats.PuntosS + 1
                    Call SendData(ToIndex, UserIndex, 0, "||¡¡Enhorabuena has acertado la pregunta y has ganado un punto de sabiduría!!" & FONTTYPE_INFO)
                Else
                    UserList(UserIndex).Stats.PuntosS = 0
                    UserList(UserIndex).Stats.PuntosH = UserList(UserIndex).Stats.PuntosH + 1
                    Call SendData(ToIndex, UserIndex, 0, "||¡¡Enhorabuena has acertado la pregunta y has ganado un punto de sabiduría!!" & FONTTYPE_INFO)
                    Call SendData(ToIndex, UserIndex, 0, "|Te ha sido otorgado 1 punto de hazaña." & FONTTYPE_PUNTOSH)
                    Call SendData(ToIndex, UserIndex, 0, "||Lo que suma un total de " & UserList(UserIndex).Stats.PuntosH & " puntos de hazaña." & FONTTYPE_PUNTOSH)
                    Call SaveUser(UserIndex, CharPath & UCase$(UserList(UserIndex).Name) & ".chr")
                    'Exit Sub
                End If
                
                    NumPregunta = RandomNumber(1, MAX_PREGUNTAS)
                    Call WriteVar(IniPath & "Server.ini", "INIT", "NumPregunta", str(NumPregunta))
            Else
                'Si falló
                If UserList(UserIndex).Stats.PuntosS > 0 Then
                    UserList(UserIndex).Stats.PuntosS = UserList(UserIndex).Stats.PuntosS - 1
                    Call SendData(ToIndex, UserIndex, 0, "||Esa no es la respuesta que Tom busca." & FONTTYPE_INFO)
                    Exit Sub
                Else
                    UserList(UserIndex).Stats.PuntosS = 0
                    Call SendData(ToIndex, UserIndex, 0, "||Esa no es la respuesta que Tom busca." & FONTTYPE_INFO)
                    Exit Sub
                End If
            End If
    End If
End If

        

If UCase$(Left$(rdata, 5)) = "/TOM" Then
        
        If DeNoche = True Then
            Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "° Amiguito, por las noches no suelo contar acertijos. Ven cuando amanezca.°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
            Exit Sub
        End If
        
        If UserList(UserIndex).flags.Muerto = 1 Then
            Call SendData(ToIndex, UserIndex, 0, "||¡¡Estas muerto!! Los muertos no pueden comunicarse con el mundo de los vivos. " & FONTTYPE_INFO)
            Exit Sub
        End If
        
        
            If Npclist(UserList(UserIndex).flags.TargetNpc).NPCtype <> NPCTYPE_TRIVIAL Then
                Exit Sub
            End If
            
            If FileExist(CharPath & UCase$(UserList(UserIndex).Name) & ".chr", vbNormal) = False Then
                Call SendData(ToIndex, UserIndex, 0, "!!El personaje no existe, cree uno nuevo.")
                CloseSocket (UserIndex)
                Exit Sub
            End If
            
            If Distancia(Npclist(UserList(UserIndex).flags.TargetNpc).Pos, UserList(UserIndex).Pos) > 3 Then
                Call SendData(ToIndex, UserIndex, 0, "||Estás demasiado lejos de Tom Bombadil." & FONTTYPE_INFO)
                Exit Sub
            End If
             
            'HABILITAR DESPUES DE LA BETA
            Frase = CrearFrase(NumPregunta)
            
            Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & Frase & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                        
            Exit Sub
            
End If

'Mensaje del servidor a GMs - Lo ubico aqui para que no se confunda con /GM [Gonzalo]
If UCase$(Left$(rdata, 6)) = "/PAGM " And UserList(UserIndex).flags.Privilegios > 0 Then
    rdata = Right$(rdata, Len(rdata) - 6)
    Call LogGM(UserList(UserIndex).Name, "Mensaje a Gms:" & rdata, (UserList(UserIndex).flags.Privilegios = 1))
    If rdata <> "" Then
        Call SendData(ToAdmins, 0, 0, "||" & UserList(UserIndex).Name & "> " & rdata & "~255~255~255~0~1")
    End If
    Exit Sub
End If

If UCase$(Left$(rdata, 6)) = "/CMSG " Then
        rdata = Right$(rdata, Len(rdata) - 6)
        If UserList(UserIndex).GuildInfo.GuildName = "" Then
            Call SendData(ToIndex, UserIndex, 0, "||No perteneces a ningún clan." & FONTTYPE_INFO)
            Exit Sub
        End If
        For LoopC = 1 To LastUser
        If UserList(LoopC).GuildInfo.GuildName = UserList(UserIndex).GuildInfo.GuildName Then
            tStr = tStr & UserList(LoopC).Name & ", "
        End If
        Next LoopC
        If Len(tStr) > 0 Then
            'tStr = Left$(tStr, Len(tStr) - 2)
            If rdata <> "" Then
                Call SendData(ToGuildMembers, UserIndex, 0, "||" & UserList(UserIndex).Name & "> " & rdata & "~255~255~255~0~1")
            End If
        Else
            Call SendData(ToIndex, UserIndex, 0, "||No hay jugadores de tu clan online en este momento." & FONTTYPE_INFO)
        End If
        Exit Sub
End If

Select Case UCase$(Left$(rdata, 3))
    Case "/GM"
        If Not Ayuda.Existe(UserList(UserIndex).Name) Then
            Call SendData(ToIndex, UserIndex, 0, "||El mensaje ha sido entregado, ahora solo debes esperar que se desocupe algun GM." & FONTTYPE_INFO)
            Call Ayuda.Push(rdata, UserList(UserIndex).Name)
            Call SendData(ToAdmins, 0, 0, "||<< HAY NUEVOS MENSAJES DE AYUDA, MIRA EL /SHOW SOS >>" & FONTTYPE_INFO)
        Else
            Call Ayuda.Quitar(UserList(UserIndex).Name)
            Call Ayuda.Push(rdata, UserList(UserIndex).Name)
            Call SendData(ToIndex, UserIndex, 0, "||Ya habias mandado un mensaje, tu mensaje ha sido movido al final de la cola de mensajes." & FONTTYPE_INFO)
        End If
        Exit Sub
    Case "/GS"
        If Not Ayuda.Existe(UserList(UserIndex).Name) Then
            Call SendData(ToIndex, UserIndex, 0, "||El mensaje ha sido entregado, ahora solo debes esperar que se desocupe algun GM." & FONTTYPE_INFO)
            Call Ayuda.Push(rdata, UserList(UserIndex).Name)
            Call SendData(ToAdmins, 0, 0, "||<< " & UserList(UserIndex).Name & " HA ENVIADO UN MENSAJE PARA QUE VAYAS /INVI >>" & FONTTYPE_INFO)
        Else
            Call Ayuda.Quitar(UserList(UserIndex).Name)
            Call Ayuda.Push(rdata, UserList(UserIndex).Name)
            Call SendData(ToIndex, UserIndex, 0, "||Ya habias mandado un mensaje, tu mensaje ha sido movido al final de la cola de mensajes." & FONTTYPE_INFO)
        End If
        Exit Sub
    Case "USA"
        rdata = Right$(rdata, Len(rdata) - 3)
        If val(rdata) <= MAX_INVENTORY_SLOTS And val(rdata) > 0 Then
            If UserList(UserIndex).Invent.Object(val(rdata)).ObjIndex = 0 Then Exit Sub
        Else
            Exit Sub
        End If
        Call UseInvItem(UserIndex, val(rdata))
        Exit Sub
    Case "WLC" 'Click izquierdo en modo trabajo
        rdata = Right$(rdata, Len(rdata) - 3)
        Arg1 = ReadField(1, rdata, 44)
        Arg2 = ReadField(2, rdata, 44)
        Arg3 = ReadField(3, rdata, 44)
        If Arg3 = "" Or Arg2 = "" Or Arg1 = "" Then Exit Sub
        If Not Numeric(Arg1) Or Not Numeric(Arg2) Or Not Numeric(Arg3) Then Exit Sub
        
        x = CInt(Arg1)
        y = CInt(Arg2)
        tLong = CInt(Arg3)
        
        If UserList(UserIndex).flags.Muerto = 1 Or _
           UserList(UserIndex).flags.Descansar Or _
           UserList(UserIndex).flags.Meditando Or _
           UserList(UserIndex).flags.Dormido Or _
           Not InMapBounds(UserList(UserIndex).Pos.Map, x, y) Then Exit Sub
                          
        If Not InRangoVision(UserIndex, x, y) Then
            Call SendData(ToIndex, UserIndex, 0, "PU" & UserList(UserIndex).Pos.x & "," & UserList(UserIndex).Pos.y)
            Exit Sub
        End If
        
        Select Case tLong
        
        Case Proyectiles
            Dim TU As Integer, tN As Integer
            'Nos aseguramos que este usando un arma de proyectiles
            If UserList(UserIndex).Invent.WeaponEqpObjIndex = 0 Then Exit Sub
            
            If ObjData(UserList(UserIndex).Invent.WeaponEqpObjIndex).proyectil <> 1 Then Exit Sub
             
            If UserList(UserIndex).Invent.MunicionEqpObjIndex = 0 Then
                    Call SendData(ToIndex, UserIndex, 0, "||No tienes municiones." & FONTTYPE_INFO)
                    Exit Sub
            End If
             
            'Quitamos stamina
            If UserList(UserIndex).Stats.MinSta >= 10 Then
                 Call QuitarSta(UserIndex, RandomNumber(1, 10))
            Else
                 Call SendData(ToIndex, UserIndex, 0, "||Estás muy cansado para luchar." & FONTTYPE_INFO)
                 Exit Sub
            End If
             
            Call LookatTile(UserIndex, UserList(UserIndex).Pos.Map, Arg1, Arg2)
            
            TU = UserList(UserIndex).flags.TargetUser
            tN = UserList(UserIndex).flags.TargetNpc
            
            
            If tN > 0 Then
                If Npclist(tN).Attackable = 0 Then Exit Sub
            Else
                If TU = 0 Then Exit Sub
            End If
            
            If tN > 0 Then Call UsuarioAtacaNpc(UserIndex, tN)
                
            If TU > 0 Then
                If UserList(UserIndex).flags.Seguro Then
                        If Not Criminal(TU) Then
                                Call SendData(ToIndex, UserIndex, 0, "||No puedes atacar ciudadanos, para hacerlo debes desactivar el seguro apretando la tecla F10" & FONTTYPE_FIGHT)
                                Exit Sub
                        End If
                End If

                Call UsuarioAtacaUsuario(UserIndex, TU)
            End If
            
            Dim DummyInt As Integer
            DummyInt = UserList(UserIndex).Invent.MunicionEqpSlot
            Call QuitarUserInvItem(UserIndex, UserList(UserIndex).Invent.MunicionEqpSlot, 1)
            If DummyInt < 1 Or DummyInt > MAX_INVENTORY_SLOTS Then Exit Sub
            If UserList(UserIndex).Invent.Object(DummyInt).Amount > 0 Then
                UserList(UserIndex).Invent.Object(DummyInt).Equipped = 1
                UserList(UserIndex).Invent.MunicionEqpSlot = DummyInt
                UserList(UserIndex).Invent.MunicionEqpObjIndex = UserList(UserIndex).Invent.Object(DummyInt).ObjIndex
                Call UpdateUserInv(False, UserIndex, UserList(UserIndex).Invent.MunicionEqpSlot)
            Else
                Call UpdateUserInv(False, UserIndex, DummyInt)
                UserList(UserIndex).Invent.MunicionEqpSlot = 0
                UserList(UserIndex).Invent.MunicionEqpObjIndex = 0
            End If
            
        Case Magia
            If UserList(UserIndex).flags.PuedeLanzarSpell = 0 Then Exit Sub
            '[Consejeros]
            If UserList(UserIndex).flags.Privilegios = 1 Then Exit Sub
            
            Call LookatTile(UserIndex, UserList(UserIndex).Pos.Map, x, y)
            
            If UserList(UserIndex).flags.Hechizo > 0 Then
                Call LanzarHechizo(UserList(UserIndex).flags.Hechizo, UserIndex)
                UserList(UserIndex).flags.PuedeLanzarSpell = 0
                UserList(UserIndex).flags.Hechizo = 0
            Else
                Call SendData(ToIndex, UserIndex, 0, "||¡Primero selecciona el hechizo que quieres lanzar!" & FONTTYPE_INFO)
            End If
        Case Pesca
                  
            If UserList(UserIndex).Invent.HerramientaEqpObjIndex = 0 Then Exit Sub
            
            If UserList(UserIndex).Invent.HerramientaEqpObjIndex <> OBJTYPE_CAÑA Then
                    Call CloseSocket(UserIndex)
                    Exit Sub
            End If
            
            If UserList(UserIndex).flags.PuedeTrabajar = 0 Then Exit Sub
            
            If HayAgua(UserList(UserIndex).Pos.Map, x, y) Then
                Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "TW" & SOUND_PESCAR)
                Call DoPescar(UserIndex)
            Else
                Call SendData(ToIndex, UserIndex, 0, "||No hay agua donde pescar busca un lago, rio o mar." & FONTTYPE_INFO)
            End If
            
        Case Robar
           If MapInfo(UserList(UserIndex).Pos.Map).Pk Then
                If UserList(UserIndex).flags.PuedeTrabajar = 0 Then Exit Sub
                
                Call LookatTile(UserIndex, UserList(UserIndex).Pos.Map, x, y)
                
                If UserList(UserIndex).flags.TargetUser > 0 And UserList(UserIndex).flags.TargetUser <> UserIndex Then
                   If UserList(UserList(UserIndex).flags.TargetUser).flags.Muerto = 0 Then
                        wpaux.Map = UserList(UserIndex).Pos.Map
                        wpaux.x = val(ReadField(1, rdata, 44))
                        wpaux.y = val(ReadField(2, rdata, 44))
                        If Distancia(wpaux, UserList(UserIndex).Pos) > 2 Then
                            Call SendData(ToIndex, UserIndex, 0, "||Estas demasiado lejos." & FONTTYPE_INFO)
                            Exit Sub
                        End If
                        '17/09/02
                        'No aseguramos que el trigger le permite robar
                        If MapData(UserList(UserList(UserIndex).flags.TargetUser).Pos.Map, UserList(UserList(UserIndex).flags.TargetUser).Pos.x, UserList(UserList(UserIndex).flags.TargetUser).Pos.y).trigger = 4 Then
                            Call SendData(ToIndex, UserIndex, 0, "||No puedes robar aquí." & FONTTYPE_WARNING)
                            Exit Sub
                        End If

                        Call DoRobar(UserIndex, UserList(UserIndex).flags.TargetUser)
                   End If
                Else
                    Call SendData(ToIndex, UserIndex, 0, "||No hay ha quien robarle!." & FONTTYPE_INFO)
                End If
            Else
                Call SendData(ToIndex, UserIndex, 0, "||¡No puedes robarle en zonas seguras!." & FONTTYPE_INFO)
            End If
        Case Domar
          'Modificado 25/11/02
          'Optimizado y solucionado el bug de la doma de
          'criaturas hostiles.
          Dim CI As Integer
          
          Call LookatTile(UserIndex, UserList(UserIndex).Pos.Map, x, y)
          CI = UserList(UserIndex).flags.TargetNpc
          
          If CI > 0 Then
                   If Npclist(CI).flags.Domable > 0 Then
                        wpaux.Map = UserList(UserIndex).Pos.Map
                        wpaux.x = x
                        wpaux.y = y
                        If Distancia(wpaux, Npclist(UserList(UserIndex).flags.TargetNpc).Pos) > 2 Then
                              Call SendData(ToIndex, UserIndex, 0, "||Estas demasiado lejos." & FONTTYPE_INFO)
                              Exit Sub
                        End If
                        If Npclist(CI).flags.AttackedBy <> "" Then
                              Call SendData(ToIndex, UserIndex, 0, "||No puedes domar una criatura que está luchando con un jugador." & FONTTYPE_INFO)
                              Exit Sub
                        End If
                        Call DoDomar(UserIndex, CI)
                    Else
                        Call SendData(ToIndex, UserIndex, 0, "||No puedes domar a esa criatura." & FONTTYPE_INFO)
                    End If
          Else
                 Call SendData(ToIndex, UserIndex, 0, "||No hay ninguna criatura alli!." & FONTTYPE_INFO)
          End If
        End Select
          
    Case "CIG"
        rdata = Right$(rdata, Len(rdata) - 3)
        x = Guilds.Count
        
        If CreateGuild(UserList(UserIndex).Name, UserList(UserIndex).Reputacion.Promedio, UserIndex, rdata) Then
            If x = 0 Then
                Call SendData(ToIndex, UserIndex, 0, "||Felicidades has creado el primer clan de ArgOnath!!!." & FONTTYPE_INFO)
            Else
                Call SendData(ToIndex, UserIndex, 0, "||Felicidades has creado el clan numero " & x + 1 & " de ArgOnath!!!." & FONTTYPE_INFO)
            End If
            Call SaveGuildsDB
        End If
        
        Exit Sub
End Select

Select Case UCase$(Left$(rdata, 4))
    Case "INFS" 'Informacion del hechizo
            rdata = Right$(rdata, Len(rdata) - 4)
            If val(rdata) > 0 And val(rdata) < MAXUSERHECHIZOS + 1 Then
                Dim H As Integer
                H = UserList(UserIndex).Stats.UserHechizos(val(rdata))
                If H > 0 And H < NumeroHechizos + 1 Then
                    Call SendData(ToIndex, UserIndex, 0, "||%%%%%%%%%%%% INFO DEL HECHIZO %%%%%%%%%%%%" & FONTTYPE_INFO)
                    Call SendData(ToIndex, UserIndex, 0, "||Nombre:" & Hechizos(H).Nombre & FONTTYPE_INFO)
                    Call SendData(ToIndex, UserIndex, 0, "||Descripcion:" & Hechizos(H).Desc & FONTTYPE_INFO)
                    Call SendData(ToIndex, UserIndex, 0, "||Skill requerido: " & Hechizos(H).MinSkill & " de magia." & FONTTYPE_INFO)
                    Call SendData(ToIndex, UserIndex, 0, "||Mana necesario: " & Hechizos(H).ManaRequerido & FONTTYPE_INFO)
                    Call SendData(ToIndex, UserIndex, 0, "||%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%" & FONTTYPE_INFO)
                End If
            Else
                Call SendData(ToIndex, UserIndex, 0, "||¡Primero selecciona el hechizo.!" & FONTTYPE_INFO)
            End If
            Exit Sub
    Case "CHAN"
        rdata = Right$(rdata, Len(rdata) - 4)
        Dim newpos, ANTPOS, ANTHECHI As Integer
        ANTPOS = ReadField(1, rdata, 45)
        newpos = ReadField(2, rdata, 45)
        ANTHECHI = UserList(UserIndex).Stats.UserHechizos(newpos)
        UserList(UserIndex).Stats.UserHechizos(newpos) = UserList(UserIndex).Stats.UserHechizos(ANTPOS)
        UserList(UserIndex).Stats.UserHechizos(ANTPOS) = ANTHECHI
        Exit Sub
   Case "EQUI"
            If UserList(UserIndex).flags.Muerto = 1 Then
            Call SendData(ToIndex, UserIndex, 0, "||¡¡Estas muerto!! Solo puedes usar objetos cuando estás vivo. " & FONTTYPE_INFO)
            Exit Sub
            End If
            rdata = Right$(rdata, Len(rdata) - 4)
            If val(rdata) <= MAX_INVENTORY_SLOTS And val(rdata) > 0 Then
                 If UserList(UserIndex).Invent.Object(val(rdata)).ObjIndex = 0 Then Exit Sub
            Else
                Exit Sub
            End If
            Call EquiparInvItem(UserIndex, val(rdata))
            Exit Sub
    Case "CHEA" 'Cambiar Heading ;-)
        rdata = Right$(rdata, Len(rdata) - 4)
        If val(rdata) > 0 And val(rdata) < 5 Then
            UserList(UserIndex).Char.Heading = rdata
            Call ChangeUserChar(ToMap, 0, UserList(UserIndex).Pos.Map, UserIndex, UserList(UserIndex).Char.Body, UserList(UserIndex).Char.Head, UserList(UserIndex).Char.Heading, UserList(UserIndex).Char.WeaponAnim, UserList(UserIndex).Char.ShieldAnim, UserList(UserIndex).Char.CascoAnim)
        End If
        Exit Sub
    Case "SKSE" 'Modificar skills
        Dim i As Integer
        Dim sumatoria As Integer
        Dim incremento As Integer
        rdata = Right$(rdata, Len(rdata) - 4)
        
        'Codigo para prevenir el hackeo de los skills
        '<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<
        For i = 1 To NUMSKILLS
            incremento = val(ReadField(i, rdata, 44))
            
            If incremento < 0 Then
                'Call SendData(ToAll, 0, 0, "||Los Dioses han desterrado a " & UserList(UserIndex).Name & FONTTYPE_INFO)
                Call LogHackAttemp(UserList(UserIndex).Name & " IP:" & UserList(UserIndex).ip & " trato de hackear los skills.")
                UserList(UserIndex).Stats.SkillPts = 0
                Call CloseSocket(UserIndex)
                Exit Sub
            End If
            
            sumatoria = sumatoria + incremento
        Next i
        
        If sumatoria > UserList(UserIndex).Stats.SkillPts Then
            'UserList(UserIndex).Flags.AdministrativeBan = 1
            'Call SendData(ToAll, 0, 0, "||Los Dioses han desterrado a " & UserList(UserIndex).Name & FONTTYPE_INFO)
            Call LogHackAttemp(UserList(UserIndex).Name & " IP:" & UserList(UserIndex).ip & " trato de hackear los skills.")
            Call CloseSocket(UserIndex)
            Exit Sub
        End If
        '<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<
        
        For i = 1 To NUMSKILLS
            incremento = val(ReadField(i, rdata, 44))
            UserList(UserIndex).Stats.SkillPts = UserList(UserIndex).Stats.SkillPts - incremento
            UserList(UserIndex).Stats.UserSkills(i) = UserList(UserIndex).Stats.UserSkills(i) + incremento
            If UserList(UserIndex).Stats.UserSkills(i) > 100 Then UserList(UserIndex).Stats.UserSkills(i) = 100
        Next i
        Exit Sub
    Case "ENTR" 'Entrena hombre!
        
        If UserList(UserIndex).flags.TargetNpc = 0 Then Exit Sub
        
        If Npclist(UserList(UserIndex).flags.TargetNpc).NPCtype <> 3 Then Exit Sub
        
        rdata = Right$(rdata, Len(rdata) - 4)
        
        If Npclist(UserList(UserIndex).flags.TargetNpc).Mascotas < MAXMASCOTASENTRENADOR Then
            If val(rdata) > 0 And val(rdata) < Npclist(UserList(UserIndex).flags.TargetNpc).NroCriaturas + 1 Then
                    Dim SpawnedNpc As Integer
                    SpawnedNpc = SpawnNpc(Npclist(UserList(UserIndex).flags.TargetNpc).Criaturas(val(rdata)).NpcIndex, Npclist(UserList(UserIndex).flags.TargetNpc).Pos, True, False)
                    If SpawnedNpc <= MAXNPCS Then
                        Npclist(SpawnedNpc).MaestroNpc = UserList(UserIndex).flags.TargetNpc
                        Npclist(UserList(UserIndex).flags.TargetNpc).Mascotas = Npclist(UserList(UserIndex).flags.TargetNpc).Mascotas + 1
                    End If
            End If
        Else
            Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "||" & vbWhite & "°" & "No puedo traer mas criaturas, mata las existentes!" & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
        End If
        
        Exit Sub
    Case "COMP"
         '¿Esta el user muerto? Si es asi no puede comerciar
         If UserList(UserIndex).flags.Muerto = 1 Then
                   Call SendData(ToIndex, UserIndex, 0, "||¡¡Estas muerto!!" & FONTTYPE_INFO)
                   Exit Sub
         End If
         '¿El target es un NPC valido?
         If UserList(UserIndex).flags.TargetNpc > 0 Then
               '¿El NPC puede comerciar?
               If Npclist(UserList(UserIndex).flags.TargetNpc).Comercia = 0 Then
                   Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "||" & FONTTYPE_TALK & "°" & "No tengo ningun interes en comerciar." & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
                   Exit Sub
               End If
         Else
           Exit Sub
         End If
         rdata = Right$(rdata, Len(rdata) - 5)
         'User compra el item del slot rdata
         Call NPCVentaItem(UserIndex, val(ReadField(1, rdata, 44)), val(ReadField(2, rdata, 44)), UserList(UserIndex).flags.TargetNpc)
         Exit Sub
    '[KEVIN]*********************************************************************
    '------------------------------------------------------------------------------------
    Case "RETI"
         '¿Esta el user muerto? Si es asi no puede comerciar
         If UserList(UserIndex).flags.Muerto = 1 Then
                   Call SendData(ToIndex, UserIndex, 0, "||¡¡Estas muerto!!" & FONTTYPE_INFO)
                   Exit Sub
         End If
         '¿El target es un NPC valido?
         If UserList(UserIndex).flags.TargetNpc > 0 Then
               '¿Es el banquero?
               If Npclist(UserList(UserIndex).flags.TargetNpc).NPCtype <> 4 Then
                   Exit Sub
               End If
         Else
           Exit Sub
         End If
         rdata = Right(rdata, Len(rdata) - 5)
         'User retira el item del slot rdata
         Call UserRetiraItem(UserIndex, val(ReadField(1, rdata, 44)), val(ReadField(2, rdata, 44)))
         Exit Sub
    '-----------------------------------------------------------------------------------
    '[/KEVIN]****************************************************************************
    Case "VEND"
         '¿Esta el user muerto? Si es asi no puede comerciar
         If UserList(UserIndex).flags.Muerto = 1 Then
                   Call SendData(ToIndex, UserIndex, 0, "||¡¡Estás muerto!!" & FONTTYPE_INFO)
                   Exit Sub
         End If
         '¿El target es un NPC valido?
         If UserList(UserIndex).flags.TargetNpc > 0 Then
               '¿El NPC puede comerciar?
               If Npclist(UserList(UserIndex).flags.TargetNpc).Comercia = 0 Then
                   Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "||" & FONTTYPE_TALK & "°" & "No tengo ningun interes en comerciar." & "°" & str(Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex))
                   Exit Sub
               End If
         Else
           Exit Sub
         End If
         rdata = Right$(rdata, Len(rdata) - 5)
         'User compra el item del slot rdata
         Call NPCCompraItem(UserIndex, val(ReadField(1, rdata, 44)), val(ReadField(2, rdata, 44)))
         Exit Sub
    '[KEVIN]-------------------------------------------------------------------------
    '****************************************************************************************
    Case "DEPO"
         '¿Esta el user muerto? Si es asi no puede comerciar
         If UserList(UserIndex).flags.Muerto = 1 Then
                   Call SendData(ToIndex, UserIndex, 0, "||¡¡Estás muerto!!" & FONTTYPE_INFO)
                   Exit Sub
         End If
         '¿El target es un NPC valido?
         If UserList(UserIndex).flags.TargetNpc > 0 Then
               '¿El NPC puede comerciar?
               If Npclist(UserList(UserIndex).flags.TargetNpc).NPCtype <> 4 Then
                   Exit Sub
               End If
         Else
           Exit Sub
         End If
         rdata = Right(rdata, Len(rdata) - 5)
         'User deposita el item del slot rdata
         Call UserDepositaItem(UserIndex, val(ReadField(1, rdata, 44)), val(ReadField(2, rdata, 44)))
         Exit Sub
    '****************************************************************************************
    '[/KEVIN]---------------------------------------------------------------------------------
         
End Select

Select Case UCase$(Left$(rdata, 5))
    Case "DEMSG"
        If UserList(UserIndex).flags.TargetObj > 0 Then
        rdata = Right$(rdata, Len(rdata) - 5)
        Dim f As String, Titu As String, msg As String, f2 As String
        f = App.Path & "\foros\"
        f = f & UCase$(ObjData(UserList(UserIndex).flags.TargetObj).ForoID) & ".for"
        Titu = ReadField(1, rdata, 176)
        msg = ReadField(2, rdata, 176)
        msg = UCase$(UserList(UserIndex).Name) & ": " & msg
        Dim n2 As Integer, loopme As Integer
        If FileExist(f, vbNormal) Then
            Dim Num As Integer
            Num = val(GetVar(f, "INFO", "CantMSG"))
            If Num > MAX_MENSAJES_FORO Then
                For loopme = 1 To Num
                    Kill App.Path & "\foros\" & UCase$(ObjData(UserList(UserIndex).flags.TargetObj).ForoID) & loopme & ".for"
                Next
                Kill App.Path & "\foros\" & UCase$(ObjData(UserList(UserIndex).flags.TargetObj).ForoID) & ".for"
                Num = 0
            End If
            n2 = FreeFile
            f2 = Left$(f, Len(f) - 4)
            f2 = f2 & Num + 1 & ".for"
            Open f2 For Output As n2
            Print #n2, Titu
            Print #n2, msg
            Call WriteVar(f, "INFO", "CantMSG", Num + 1)
        Else
            n2 = FreeFile
            f2 = Left$(f, Len(f) - 4)
            f2 = f2 & "1" & ".for"
            Open f2 For Output As n2
            Print #n2, Titu
            Print #n2, msg
            Call WriteVar(f, "INFO", "CantMSG", 1)
        End If
        Close #n2
        End If
        Exit Sub
    Case "/BUG "
        N = FreeFile
        Open App.Path & "\BUGS\BUGs.log" For Append Shared As N
        Print #N,
        Print #N,
        Print #N, "########################################################################"
        Print #N, "########################################################################"
        Print #N, "Usuario:" & UserList(UserIndex).Name & "  Fecha:" & Date & "    Hora:" & Time
        Print #N, "########################################################################"
        Print #N, "BUG:"
        Print #N, Right$(rdata, Len(rdata) - 5) & " Mapa:" & UserList(UserIndex).Pos.Map & ", posición:" & UserList(UserIndex).Pos.x & "," & UserList(UserIndex).Pos.y
        Print #N, "########################################################################"
        Print #N, "########################################################################"
        Print #N,
        Print #N,
        Close #N
        Exit Sub
End Select


Select Case UCase$(Left$(rdata, 6))

    Case "/GIRAR"
        '¿Esta el user muerto? Si es asi no puede usar el palantir
         If UserList(UserIndex).flags.Muerto = 1 Then
                  Call SendData(ToIndex, UserIndex, 0, "||¡¡Estas muerto!!" & FONTTYPE_INFO)
                  Exit Sub
         End If
         
         'Se asegura que el target es un npc
        If UserList(UserIndex).flags.TargetNpc = 0 Then
              Call SendData(ToIndex, UserIndex, 0, "||Primero tienes que seleccionar un personaje, haz click izquierdo sobre él." & FONTTYPE_INFO)
              Exit Sub
        End If
        If Distancia(Npclist(UserList(UserIndex).flags.TargetNpc).Pos, UserList(UserIndex).Pos) > 3 Then
                  Call SendData(ToIndex, UserIndex, 0, "||Estás demasiado lejos del feriante." & FONTTYPE_INFO)
                  Exit Sub
        End If
        If Npclist(UserList(UserIndex).flags.TargetNpc).NPCtype <> NPCTYPE_JUGADOR2 _
        Or UserList(UserIndex).flags.Muerto = 1 Then Exit Sub
        If FileExist(CharPath & UCase$(UserList(UserIndex).Name) & ".chr", vbNormal) = False Then
              Call SendData(ToIndex, UserIndex, 0, "!!El personaje no existe, cree uno nuevo.")
              CloseSocket (UserIndex)
              Exit Sub
        End If
         
         'Tiene pelas para apostar?
         If UserList(UserIndex).Stats.GLD < 500 Then
                Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "No tienes dinero suficiente para apostar, necesitas al menos 500 monedas" & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                Exit Sub
         End If
         
         Call GirarRuleta(UserIndex, MiObj)
    
        Exit Sub

    Case "/DESC "
        rdata = Right$(rdata, Len(rdata) - 6)
        If Not AsciiValidos(rdata) Then
            Call SendData(ToIndex, UserIndex, 0, "||La descripción tiene caracteres inválidos." & FONTTYPE_INFO)
            Exit Sub
        End If
        UserList(UserIndex).Desc = rdata
        Call SendData(ToIndex, UserIndex, 0, "||La descripción a cambiado." & FONTTYPE_INFO)
        Exit Sub
    Case "DESCOD" 'Informacion del hechizo
            rdata = Right$(rdata, Len(rdata) - 6)
            Call UpdateCodexAndDesc(rdata, UserIndex)
            Exit Sub
    Case "/VOTO "
            rdata = Right$(rdata, Len(rdata) - 6)
            Call ComputeVote(UserIndex, rdata)
            Exit Sub
            
 End Select







Select Case UCase$(Left$(rdata, 7))
    
    Case "/BOLSON"

        '¿Esta el user muerto? Si es asi no puede usar el palantir
         If UserList(UserIndex).flags.Muerto = 1 Then
                  Call SendData(ToIndex, UserIndex, 0, "||¡¡Estas muerto!!" & FONTTYPE_INFO)
                  Exit Sub
         End If
         
         'Se asegura que el target es un npc
        If UserList(UserIndex).flags.TargetNpc = 0 Then
              Call SendData(ToIndex, UserIndex, 0, "||Primero tienes que seleccionar un personaje, haz click izquierdo sobre él." & FONTTYPE_INFO)
              Exit Sub
        End If
        If Distancia(Npclist(UserList(UserIndex).flags.TargetNpc).Pos, UserList(UserIndex).Pos) > 3 Then
                  Call SendData(ToIndex, UserIndex, 0, "||Estás demasiado lejos del Bilbo." & FONTTYPE_INFO)
                  Exit Sub
        End If
        If Npclist(UserList(UserIndex).flags.TargetNpc).NPCtype <> NPCTYPE_BILBO _
        Or UserList(UserIndex).flags.Muerto = 1 Then Exit Sub
        If FileExist(CharPath & UCase$(UserList(UserIndex).Name) & ".chr", vbNormal) = False Then
              Call SendData(ToIndex, UserIndex, 0, "!!El personaje no existe, cree uno nuevo.")
              CloseSocket (UserIndex)
              Exit Sub
        End If
        
        Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Tengo varios tesoros, escribe /BILBO y uno de mis objetos. (MATADRAGONES, CAPA, TUNICA, BACULO, FUEGO, HIELO, ILUVATAR, DAGA, ARCO, PUÑO, GEMA O MEJORA)" & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
        Exit Sub
        
    Exit Sub

    Case "/BILBO "

        '¿Esta el user muerto? Si es asi no puede usar el palantir
         If UserList(UserIndex).flags.Muerto = 1 Then
                  Call SendData(ToIndex, UserIndex, 0, "||¡¡Estás muerto!!" & FONTTYPE_INFO)
                  Exit Sub
         End If
         
         'Se asegura que el target es un npc
        If UserList(UserIndex).flags.TargetNpc = 0 Then
              Call SendData(ToIndex, UserIndex, 0, "||Primero tienes que seleccionar un personaje, haz click izquierdo sobre él." & FONTTYPE_INFO)
              Exit Sub
        End If
        If Distancia(Npclist(UserList(UserIndex).flags.TargetNpc).Pos, UserList(UserIndex).Pos) > 3 Then
                  Call SendData(ToIndex, UserIndex, 0, "||Estás demasiado lejos de Bilbo." & FONTTYPE_INFO)
                  Exit Sub
        End If
        If Npclist(UserList(UserIndex).flags.TargetNpc).NPCtype <> NPCTYPE_BILBO _
        Or UserList(UserIndex).flags.Muerto = 1 Then Exit Sub
        If FileExist(CharPath & UCase$(UserList(UserIndex).Name) & ".chr", vbNormal) = False Then
              Call SendData(ToIndex, UserIndex, 0, "!!El personaje no existe, cree uno nuevo.")
              CloseSocket (UserIndex)
              Exit Sub
        End If
    
         rdata = Right$(rdata, Len(rdata) - 7)
         
         Call ObjetosBilbo(UserIndex, rdata)
         
         
    Exit Sub
    
    
    Case "/MAIAR"

        '¿Esta el user muerto? Si es asi no puede usar el palantir
         If UserList(UserIndex).flags.Muerto = 1 Then
                  Call SendData(ToIndex, UserIndex, 0, "||¡¡Estas muerto!!" & FONTTYPE_INFO)
                  Exit Sub
         End If
         
         'Se asegura que el target es un npc
        If UserList(UserIndex).flags.TargetNpc = 0 Then
              Call SendData(ToIndex, UserIndex, 0, "||Primero tienes que seleccionar un personaje, haz click izquierdo sobre él." & FONTTYPE_INFO)
              Exit Sub
        End If
        If Distancia(Npclist(UserList(UserIndex).flags.TargetNpc).Pos, UserList(UserIndex).Pos) > 3 Then
                  Call SendData(ToIndex, UserIndex, 0, "||Estás demasiado lejos del Maiar." & FONTTYPE_INFO)
                  Exit Sub
        End If
        If Npclist(UserList(UserIndex).flags.TargetNpc).NPCtype <> NPCTYPE_PEDIR _
        Or UserList(UserIndex).flags.Muerto = 1 Then Exit Sub
        If FileExist(CharPath & UCase$(UserList(UserIndex).Name) & ".chr", vbNormal) = False Then
              Call SendData(ToIndex, UserIndex, 0, "!!El personaje no existe, cree uno nuevo.")
              CloseSocket (UserIndex)
              Exit Sub
        End If
        
        Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Si tu clase usa armaduras y tienes gema sagrada, según tu género escribe /Pedir (Mujer u Hombre), si fueras enano /Pedir Enano, si usas túnica escribe /Pedir tunica, si tienes una Gema de Varda /Pedir (Tiara o casco), y con Gema de Tulkas /Pedir (Escudo, brazalete o daga) ¡IMPORTANTE! Siempre depende de qué tipo de clase sea tu personaje." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
        Exit Sub
        
    Exit Sub

    Case "/PEDIR "

        '¿Esta el user muerto? Si es asi no puede usar el palantir
         If UserList(UserIndex).flags.Muerto = 1 Then
                  Call SendData(ToIndex, UserIndex, 0, "||¡¡Estás muerto!!" & FONTTYPE_INFO)
                  Exit Sub
         End If
         
         'Se asegura que el target es un npc
        If UserList(UserIndex).flags.TargetNpc = 0 Then
              Call SendData(ToIndex, UserIndex, 0, "||Primero tienes que seleccionar un personaje, haz click izquierdo sobre él." & FONTTYPE_INFO)
              Exit Sub
        End If
        If Distancia(Npclist(UserList(UserIndex).flags.TargetNpc).Pos, UserList(UserIndex).Pos) > 3 Then
                  Call SendData(ToIndex, UserIndex, 0, "||Estás demasiado lejos del Maiar." & FONTTYPE_INFO)
                  Exit Sub
        End If
        If Npclist(UserList(UserIndex).flags.TargetNpc).NPCtype <> NPCTYPE_PEDIR _
        Or UserList(UserIndex).flags.Muerto = 1 Then Exit Sub
        If FileExist(CharPath & UCase$(UserList(UserIndex).Name) & ".chr", vbNormal) = False Then
              Call SendData(ToIndex, UserIndex, 0, "!!El personaje no existe, cree uno nuevo.")
              CloseSocket (UserIndex)
              Exit Sub
        End If
    
         rdata = Right$(rdata, Len(rdata) - 7)
         
         Call ObjetosPedir(UserIndex, rdata)
         
         
    Exit Sub
    
    
    
    
    

Case "/JUGAR "
        '¿Esta el user muerto? Si es asi no puede usar el palantir
         If UserList(UserIndex).flags.Muerto = 1 Then
                  Call SendData(ToIndex, UserIndex, 0, "||¡¡Estas muerto!!" & FONTTYPE_INFO)
                  Exit Sub
         End If
         
         'Se asegura que el target es un npc
        If UserList(UserIndex).flags.TargetNpc = 0 Then
              Call SendData(ToIndex, UserIndex, 0, "||Primero tienes que seleccionar un personaje, haz click izquierdo sobre él." & FONTTYPE_INFO)
              Exit Sub
        End If
        If Distancia(Npclist(UserList(UserIndex).flags.TargetNpc).Pos, UserList(UserIndex).Pos) > 3 Then
                  Call SendData(ToIndex, UserIndex, 0, "||Estás demasiado lejos del feriante." & FONTTYPE_INFO)
                  Exit Sub
        End If
        If Npclist(UserList(UserIndex).flags.TargetNpc).NPCtype <> NPCTYPE_JUGADOR _
        Or UserList(UserIndex).flags.Muerto = 1 Then Exit Sub
        If FileExist(CharPath & UCase$(UserList(UserIndex).Name) & ".chr", vbNormal) = False Then
              Call SendData(ToIndex, UserIndex, 0, "!!El personaje no existe, cree uno nuevo.")
              CloseSocket (UserIndex)
              Exit Sub
        End If
         
         'Tiene pelas para apostar?
         If UserList(UserIndex).Stats.GLD < 100 Then
                Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "No tienes dinero suficiente para apostar, necesitas al menos 100 monedas" & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                Exit Sub
         End If
    
         rdata = Right$(rdata, Len(rdata) - 7)
         
         If rdata = "" Then
                Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Debes poner un número despues de /JUGAR" & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                Exit Sub
         End If
         
         rdata = Int(rdata)
         
         If rdata < 1 Or rdata > 100 Then
                Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "El número debe estar entre 1 y 100" & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                Exit Sub
         End If
         
         Azar = RandomNumber(1, 100)
         'Azar = rdata
         
         If Azar = rdata Then
            Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "¡¡Estaba pensando en ese número!! ¡¡Has ganado 5000 monedas de oro!!" & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
            UserList(UserIndex).Stats.GLD = UserList(UserIndex).Stats.GLD + 19900
         Else
            Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "¡¡Estaba pensando en el número " & Azar & "!! ¡¡Has perdido 100 monedas de oro!!" & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
            UserList(UserIndex).Stats.GLD = UserList(UserIndex).Stats.GLD - 100
         End If
         Call SendUserStatsBox(val(UserIndex))
        Exit Sub

Case "OFRECER"
        rdata = Right$(rdata, Len(rdata) - 7)
        Arg1 = ReadField(1, rdata, Asc(","))
        Arg2 = ReadField(2, rdata, Asc(","))

        If val(Arg1) <= 0 Or val(Arg2) <= 0 Then
            Exit Sub
        End If
        If UserList(UserList(UserIndex).ComUsu.DestUsu).flags.UserLogged = False Then
            'sigue vivo el usuario ?
            Call FinComerciarUsu(UserIndex)
            Exit Sub
        Else
            'esta vivo ?
            If UserList(UserList(UserIndex).ComUsu.DestUsu).flags.Muerto = 1 Then
                Call FinComerciarUsu(UserIndex)
                Exit Sub
            End If
            '//Tiene la cantidad que ofrece ??//'
            If val(Arg1) = FLAGORO Then
                'oro
                If val(Arg2) > UserList(UserIndex).Stats.GLD Then
                    Call SendData(ToIndex, UserIndex, 0, "||No tienes esa cantidad." & FONTTYPE_TALK)
                    Exit Sub
                End If
            Else
                'inventario
                If val(Arg2) > UserList(UserIndex).Invent.Object(val(Arg1)).Amount Then
                    Call SendData(ToIndex, UserIndex, 0, "||No tienes esa cantidad." & FONTTYPE_TALK)
                    Exit Sub
                End If
            End If
            '[Consejeros]
            If UserList(UserIndex).ComUsu.Objeto > 0 Then
                Call SendData(ToIndex, UserIndex, 0, "||No puedes cambiar tu oferta." & FONTTYPE_TALK)
                Exit Sub
            End If
            UserList(UserIndex).ComUsu.Objeto = val(Arg1)
            UserList(UserIndex).ComUsu.cant = val(Arg2)
            If UserList(UserList(UserIndex).ComUsu.DestUsu).ComUsu.DestUsu <> UserIndex Then
                Call FinComerciarUsu(UserIndex)
                Exit Sub
            Else
                '[CORREGIDO]
                If UserList(UserList(UserIndex).ComUsu.DestUsu).ComUsu.Acepto = True Then
                    'NO NO NO vos te estas pasando de listo...
                    UserList(UserList(UserIndex).ComUsu.DestUsu).ComUsu.Acepto = False
                    Call SendData(ToIndex, UserList(UserIndex).ComUsu.DestUsu, 0, "||" & UserList(UserIndex).Name & " ha cambiado su oferta." & FONTTYPE_TALK)
                End If
                '[/CORREGIDO]
                'Es la ofrenda de respuesta :)
                Call EnviarObjetoTransaccion(UserList(UserIndex).ComUsu.DestUsu)
            End If
        End If
        Exit Sub
End Select
'[/Alejo]

Select Case UCase$(Left$(rdata, 8))


Case "/ERU"

        '¿Esta el user muerto? Si es asi no puede usar el palantir
         If UserList(UserIndex).flags.Muerto = 1 Then
                  Call SendData(ToIndex, UserIndex, 0, "||¡¡Estas muerto!!" & FONTTYPE_INFO)
                  Exit Sub
         End If
         
         'Se asegura que el target es un npc
        If UserList(UserIndex).flags.TargetNpc = 0 Then
              Call SendData(ToIndex, UserIndex, 0, "||Primero tienes que seleccionar un personaje, haz click izquierdo sobre él." & FONTTYPE_INFO)
              Exit Sub
        End If
        If Distancia(Npclist(UserList(UserIndex).flags.TargetNpc).Pos, UserList(UserIndex).Pos) > 3 Then
                  Call SendData(ToIndex, UserIndex, 0, "||Estás demasiado lejos de Eru." & FONTTYPE_INFO)
                  Exit Sub
        End If
        If Npclist(UserList(UserIndex).flags.TargetNpc).NPCtype <> NPCTYPE_PECADO _
        Or UserList(UserIndex).flags.Muerto = 1 Then Exit Sub
        If FileExist(CharPath & UCase$(UserList(UserIndex).Name) & ".chr", vbNormal) = False Then
              Call SendData(ToIndex, UserIndex, 0, "!!El personaje no existe, cree uno nuevo.")
              CloseSocket (UserIndex)
              Exit Sub
        End If
        
        Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "¿VIENES A ARREPENTIRTE DE TUS SANGRIENTOS PECADOS? ESCRIBE /PECADO (BACULO,FUEGO, HIELO), TIENES QUE ENTREGARME ALGO VALIOSO A CAMBIO Y VEREMOS QUE PUEDO HACER (-2/-5/-10 MUERTES SEGÚN EL OBJETO)" & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
        Exit Sub
        
    Exit Sub

    Case "/PECADO "

        '¿Esta el user muerto? Si es asi no puede usar el palantir
         If UserList(UserIndex).flags.Muerto = 1 Then
                  Call SendData(ToIndex, UserIndex, 0, "||¡¡Estás muerto!!" & FONTTYPE_INFO)
                  Exit Sub
         End If
         
         'Se asegura que el target es un npc
        If UserList(UserIndex).flags.TargetNpc = 0 Then
              Call SendData(ToIndex, UserIndex, 0, "||Primero tienes que seleccionar un personaje, haz click izquierdo sobre él." & FONTTYPE_INFO)
              Exit Sub
        End If
        If Distancia(Npclist(UserList(UserIndex).flags.TargetNpc).Pos, UserList(UserIndex).Pos) > 3 Then
                  Call SendData(ToIndex, UserIndex, 0, "||Estás demasiado lejos de Eru." & FONTTYPE_INFO)
                  Exit Sub
        End If
        If Npclist(UserList(UserIndex).flags.TargetNpc).NPCtype <> NPCTYPE_PECADO _
        Or UserList(UserIndex).flags.Muerto = 1 Then Exit Sub
        If FileExist(CharPath & UCase$(UserList(UserIndex).Name) & ".chr", vbNormal) = False Then
              Call SendData(ToIndex, UserIndex, 0, "!!El personaje no existe, cree uno nuevo.")
              CloseSocket (UserIndex)
              Exit Sub
        End If
    
         rdata = Right$(rdata, Len(rdata) - 8)
         
         Call ObjetosPecado(UserIndex, rdata)
         
         
    Exit Sub


    Case "ACEPPEAT"
        rdata = Right$(rdata, Len(rdata) - 8)
        Call AcceptPeaceOffer(UserIndex, rdata)
        Exit Sub
    Case "PEACEOFF"
        rdata = Right$(rdata, Len(rdata) - 8)
        Call RecievePeaceOffer(UserIndex, rdata)
        Exit Sub
    Case "PEACEDET"
        rdata = Right$(rdata, Len(rdata) - 8)
        Call SendPeaceRequest(UserIndex, rdata)
        Exit Sub
    Case "ENVCOMEN"
        rdata = Right$(rdata, Len(rdata) - 8)
        Call SendPeticion(UserIndex, rdata)
        Exit Sub
    Case "ENVPROPP"
        Call SendPeacePropositions(UserIndex)
        Exit Sub
    Case "DECGUERR"
        rdata = Right$(rdata, Len(rdata) - 8)
        Call DeclareWar(UserIndex, rdata)
        Exit Sub
    Case "DECALIAD"
        rdata = Right$(rdata, Len(rdata) - 8)
        Call DeclareAllie(UserIndex, rdata)
        Exit Sub
    Case "NEWWEBSI"
        rdata = Right$(rdata, Len(rdata) - 8)
        Call SetNewURL(UserIndex, rdata)
        Exit Sub
    Case "ACEPTARI"
        rdata = Right$(rdata, Len(rdata) - 8)
        Call AcceptClanMember(UserIndex, rdata)
        Exit Sub
    Case "RECHAZAR"
        rdata = Right$(rdata, Len(rdata) - 8)
        Call DenyRequest(UserIndex, rdata)
        Exit Sub
    Case "ECHARCLA"
        rdata = Right$(rdata, Len(rdata) - 8)
        Call EacharMember(UserIndex, rdata)
        Exit Sub
    Case "/PASSWD "
        rdata = Right$(rdata, Len(rdata) - 8)
        If Len(rdata) < 6 Then
             Call SendData(ToIndex, UserIndex, 0, "||La clave debe tener al menos 6 caracteres." & FONTTYPE_INFO)
        Else
             Call SendData(ToIndex, UserIndex, 0, "||La clave ha sido cambiada." & FONTTYPE_INFO)
             UserList(UserIndex).Password = rdata
        End If
        Exit Sub
    Case "ACTGNEWS"
        rdata = Right$(rdata, Len(rdata) - 8)
        Call UpdateGuildNews(rdata, UserIndex)
        Exit Sub
    Case "1HRINFO<"
        rdata = Right$(rdata, Len(rdata) - 8)
        Call SendCharInfo(rdata, UserIndex)
        Exit Sub
End Select




If UCase$(Left$(rdata, 9)) = "/CHISMOSO" Then
        '¿Esta el user muerto?
         If UserList(UserIndex).flags.Muerto = 1 Then
                  Call SendData(ToIndex, UserIndex, 0, "||¡¡Estas muerto!!" & FONTTYPE_INFO)
                  Exit Sub
         End If
         
         'Se asegura que el target es un npc
        If UserList(UserIndex).flags.TargetNpc = 0 Then
              Call SendData(ToIndex, UserIndex, 0, "||Primero tienes que seleccionar un personaje, haz click izquierdo sobre él." & FONTTYPE_INFO)
              Exit Sub
        End If
        If Distancia(Npclist(UserList(UserIndex).flags.TargetNpc).Pos, UserList(UserIndex).Pos) > 3 Then
                  Call SendData(ToIndex, UserIndex, 0, "||Estás demasiado lejos del chismoso." & FONTTYPE_INFO)
                  Exit Sub
        End If
        
        If Npclist(UserList(UserIndex).flags.TargetNpc).NPCtype <> NPCTYPE_CHISMOSO _
        Or UserList(UserIndex).flags.Muerto = 1 Then Exit Sub
        If FileExist(CharPath & UCase$(UserList(UserIndex).Name) & ".chr", vbNormal) = False Then
              Call SendData(ToIndex, UserIndex, 0, "!!El personaje no existe, cree uno nuevo.")
              CloseSocket (UserIndex)
              Exit Sub
        End If
         
         If NumUsers = 1 Or NumUsers = 0 Then
                Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "No hay usuarios de quien cotillear." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                Exit Sub
         End If
         
         'Tiene pelas para apostar?
         If UserList(UserIndex).Stats.GLD < 1000 Then
                Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Pocos chismes te podría contar por la cantidad de dinero que llevas, dame al menos 1000 monedas de oro." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                Exit Sub
         End If
        
        Azar = RandomNumber(1, LastUser)
        
        Do While Azar = UserIndex
         Azar = RandomNumber(1, LastUser)
        Loop
        
        Chismorreo = RandomNumber(1, 10)
        
        Call Chismorrear(Chismorreo, UserIndex, Azar)
            
        UserList(UserIndex).Stats.GLD = UserList(UserIndex).Stats.GLD - 1000
        Call SendUserStatsBox(val(UserIndex))
            
        Exit Sub
End If





Select Case UCase$(Left$(rdata, 9))
Case "/PREDECIR"
        '¿Esta el user muerto?
         If UserList(UserIndex).flags.Muerto = 1 Then
                  Call SendData(ToIndex, UserIndex, 0, "||¡¡Estas muerto!!" & FONTTYPE_INFO)
                  Exit Sub
         End If
         
         'Se asegura que el target es un npc
        If UserList(UserIndex).flags.TargetNpc = 0 Then
              Call SendData(ToIndex, UserIndex, 0, "||Primero tienes que seleccionar un personaje, haz click izquierdo sobre él." & FONTTYPE_INFO)
              Exit Sub
        End If
        If Distancia(Npclist(UserList(UserIndex).flags.TargetNpc).Pos, UserList(UserIndex).Pos) > 3 Then
                  Call SendData(ToIndex, UserIndex, 0, "||Estás demasiado lejos de la adivina." & FONTTYPE_INFO)
                  Exit Sub
        End If
        If Npclist(UserList(UserIndex).flags.TargetNpc).NPCtype <> NPCTYPE_ADIVINO _
        Or UserList(UserIndex).flags.Muerto = 1 Then Exit Sub
        If FileExist(CharPath & UCase$(UserList(UserIndex).Name) & ".chr", vbNormal) = False Then
              Call SendData(ToIndex, UserIndex, 0, "!!El personaje no existe, cree uno nuevo.")
              CloseSocket (UserIndex)
              Exit Sub
        End If
         
         'Tiene pelas para apostar?
         If UserList(UserIndex).Stats.GLD < 200 Then
                Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "No vislumbro tu futuro claramente, necesito al menos 200 monedas para poder aclararme" & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                Exit Sub
         End If
    
         Azar = RandomNumber(1, 39)
         
            Call Prediccion(Azar, UserIndex)
            
            UserList(UserIndex).Stats.GLD = UserList(UserIndex).Stats.GLD - 200
            Call SendUserStatsBox(val(UserIndex))
            
        Exit Sub

    
    Case "SOLICITUD"
         rdata = Right$(rdata, Len(rdata) - 9)
         Call SolicitudIngresoClan(UserIndex, rdata)
         Exit Sub
         
    Case "/PALANTIR"
         '¿Esta el user muerto? Si es asi no puede usar el palantir
         If UserList(UserIndex).flags.Muerto = 1 Then
                  Call SendData(ToIndex, UserIndex, 0, "||¡¡Estas muerto!!" & FONTTYPE_INFO)
                  Exit Sub
         End If
         
         
         
         If TienePalantir(UserIndex) Then
            rdata = Right$(rdata, Len(rdata) - 10)
            tName = ReadField(1, rdata, 32)
            tindex = NameIndex(tName)
            
            If tindex <> 0 Then
                
                If UserList(tindex).flags.Privilegios > UserList(UserIndex).flags.Privilegios Then
                    Call SendData(ToIndex, UserIndex, 0, "||No puedes ver los datos de ese personaje a través del palantir" & FONTTYPE_FIGHT)
                Else
                    Call SendData(ToIndex, UserIndex, 0, "||Estos son los datos de " & tName & FONTTYPE_FIGHT)
                    Call SendUserStatsTxt(UserIndex, tindex)
                    
                    For i = 1 To MAX_INVENTORY_SLOTS
                        If UserList(UserIndex).Invent.Object(i).ObjIndex = 600 Then
                            Call QuitarUserInvItem(UserIndex, i, 1)
                            Call UpdateUserInv(True, UserIndex, i)
                            Exit For
                        End If
                    Next i
                    
                End If
                
            Else
            
                Call SendData(ToIndex, UserIndex, 0, "||El personaje no ha sido encontrado" & FONTTYPE_FIGHT)
                
            End If
            
         End If
    
    Case "/RETIRAR " 'RETIRA ORO EN EL BANCO
         '¿Esta el user muerto? Si es asi no puede comerciar
         If UserList(UserIndex).flags.Muerto = 1 Then
                  Call SendData(ToIndex, UserIndex, 0, "||¡¡Estas muerto!!" & FONTTYPE_INFO)
                  Exit Sub
         End If
         'Se asegura que el target es un npc
         If UserList(UserIndex).flags.TargetNpc = 0 Then
              Call SendData(ToIndex, UserIndex, 0, "||Primero tienes que seleccionar un personaje, haz click izquierdo sobre él." & FONTTYPE_INFO)
              Exit Sub
         End If
         rdata = Right$(rdata, Len(rdata) - 9)
         If Npclist(UserList(UserIndex).flags.TargetNpc).NPCtype <> NPCTYPE_BANQUERO _
         Or UserList(UserIndex).flags.Muerto = 1 Then Exit Sub
         If Distancia(UserList(UserIndex).Pos, Npclist(UserList(UserIndex).flags.TargetNpc).Pos) > 10 Then
              Call SendData(ToIndex, UserIndex, 0, "||Estas demasiado lejos." & FONTTYPE_INFO)
              Exit Sub
         End If
         If FileExist(CharPath & UCase$(UserList(UserIndex).Name) & ".chr", vbNormal) = False Then
              Call SendData(ToIndex, UserIndex, 0, "!!El personaje no existe, cree uno nuevo.")
              CloseSocket (UserIndex)
              Exit Sub
         End If
         If val(rdata) > 0 And val(rdata) <= UserList(UserIndex).Stats.Banco Then
              UserList(UserIndex).Stats.Banco = UserList(UserIndex).Stats.Banco - val(rdata)
              UserList(UserIndex).Stats.GLD = UserList(UserIndex).Stats.GLD + val(rdata)
              Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Tienes " & UserList(UserIndex).Stats.Banco & " monedas de oro en tu cuenta." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
         Else
              Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & " No tienes esa cantidad." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
         End If
         Call SendUserStatsBox(val(UserIndex))
         Exit Sub
End Select

Select Case UCase$(Left$(rdata, 10))
     Case "/CUBILETE "
     
        '¿Esta el user muerto?
         If UserList(UserIndex).flags.Muerto = 1 Then
                  Call SendData(ToIndex, UserIndex, 0, "||¡¡Estas muerto!!" & FONTTYPE_INFO)
                  Exit Sub
         End If
         
         'Se asegura que el target es un npc
        If UserList(UserIndex).flags.TargetNpc = 0 Then
              Call SendData(ToIndex, UserIndex, 0, "||Primero tienes que seleccionar un personaje, haz click izquierdo sobre él." & FONTTYPE_INFO)
              Exit Sub
        End If
        If Distancia(Npclist(UserList(UserIndex).flags.TargetNpc).Pos, UserList(UserIndex).Pos) > 3 Then
                  Call SendData(ToIndex, UserIndex, 0, "||Estás demasiado lejos del feriante." & FONTTYPE_INFO)
                  Exit Sub
        End If
        If Npclist(UserList(UserIndex).flags.TargetNpc).NPCtype <> NPCTYPE_CUBILETE _
        Or UserList(UserIndex).flags.Muerto = 1 Then Exit Sub
        If FileExist(CharPath & UCase$(UserList(UserIndex).Name) & ".chr", vbNormal) = False Then
              Call SendData(ToIndex, UserIndex, 0, "!!El personaje no existe, cree uno nuevo.")
              CloseSocket (UserIndex)
              Exit Sub
        End If
        
        'Tiene pelas para apostar?
         If UserList(UserIndex).Stats.GLD < 50 Then
                Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "No tienes dinero suficiente para apostar, necesitas al menos 50 monedas" & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
                Exit Sub
         End If
    
         rdata = UCase$(Right$(rdata, Len(rdata) - 10))
         Azar = RandomNumber(1, 4)
         
         Call ProbarSuerte(rdata, Azar, UserIndex)
                  
         Call SendUserStatsBox(val(UserIndex))
         
        Exit Sub
        
     Case "/ESTUDIAR "
        '¿Esta el user muerto?
         If UserList(UserIndex).flags.Muerto = 1 Then
                  Call SendData(ToIndex, UserIndex, 0, "||¡¡Estas muerto!!" & FONTTYPE_INFO)
                  Exit Sub
         End If
         
         'Se asegura que el target es un npc
        If UserList(UserIndex).flags.TargetNpc = 0 Then
              Call SendData(ToIndex, UserIndex, 0, "||Primero tienes que seleccionar un personaje, haz click izquierdo sobre él." & FONTTYPE_INFO)
              Exit Sub
        End If
        If Distancia(Npclist(UserList(UserIndex).flags.TargetNpc).Pos, UserList(UserIndex).Pos) > 3 Then
                  Call SendData(ToIndex, UserIndex, 0, "||Estás demasiado lejos de Gandalf." & FONTTYPE_INFO)
                  Exit Sub
        End If
        If Npclist(UserList(UserIndex).flags.TargetNpc).NPCtype <> NPCTYPE_GANDALF _
        Or UserList(UserIndex).flags.Muerto = 1 Then Exit Sub
        If FileExist(CharPath & UCase$(UserList(UserIndex).Name) & ".chr", vbNormal) = False Then
              Call SendData(ToIndex, UserIndex, 0, "!!El personaje no existe, cree uno nuevo.")
              CloseSocket (UserIndex)
              Exit Sub
        End If
        
        'Verificamos que la raza es la wena
        If UCase$(UserList(UserIndex).Clase) = "GUERRERO" Or UCase$(UserList(UserIndex).Clase) = "LADRÓN" Then
            Call SendData(ToIndex, UserIndex, 0, "||No eres una clase mágica, no puedes aprender hechizos." & FONTTYPE_INFO)
            Exit Sub
        End If
        
        rdata = UCase$(Right$(rdata, Len(rdata) - 10))
        
        Call Aprender(rdata, UserIndex)
        
        Call SendUserStatsBox(val(UserIndex))
    
    Exit Sub
     
End Select

Select Case UCase$(Left$(rdata, 11))
    Case "/DEPOSITAR " 'DEPOSITAR ORO EN EL BANCO
        '¿Esta el user muerto? Si es asi no puede comerciar
        If UserList(UserIndex).flags.Muerto = 1 Then
                  Call SendData(ToIndex, UserIndex, 0, "||¡¡Estas muerto!!" & FONTTYPE_INFO)
                  Exit Sub
        End If
        'Se asegura que el target es un npc
        If UserList(UserIndex).flags.TargetNpc = 0 Then
              Call SendData(ToIndex, UserIndex, 0, "||Primero tienes que seleccionar un personaje, haz click izquierdo sobre él." & FONTTYPE_INFO)
              Exit Sub
        End If
        If Distancia(Npclist(UserList(UserIndex).flags.TargetNpc).Pos, UserList(UserIndex).Pos) > 10 Then
                  Call SendData(ToIndex, UserIndex, 0, "||Estas demasiado lejos." & FONTTYPE_INFO)
                  Exit Sub
        End If
        rdata = Right$(rdata, Len(rdata) - 11)
        If Npclist(UserList(UserIndex).flags.TargetNpc).NPCtype <> NPCTYPE_BANQUERO _
        Or UserList(UserIndex).flags.Muerto = 1 Then Exit Sub
        If Distancia(UserList(UserIndex).Pos, Npclist(UserList(UserIndex).flags.TargetNpc).Pos) > 10 Then
              Call SendData(ToIndex, UserIndex, 0, "||Estas demasiado lejos." & FONTTYPE_INFO)
              Exit Sub
        End If
        If CLng(val(rdata)) > 0 And CLng(val(rdata)) <= UserList(UserIndex).Stats.GLD Then
              UserList(UserIndex).Stats.Banco = UserList(UserIndex).Stats.Banco + val(rdata)
              UserList(UserIndex).Stats.GLD = UserList(UserIndex).Stats.GLD - val(rdata)
              Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & "Tienes " & UserList(UserIndex).Stats.Banco & " monedas de oro en tu cuenta." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
        Else
              Call SendData(ToIndex, UserIndex, 0, "||" & vbWhite & "°" & " No tienes esa cantidad." & "°" & Npclist(UserList(UserIndex).flags.TargetNpc).Char.CharIndex & FONTTYPE_INFO)
        End If
        Call SendUserStatsBox(val(UserIndex))
        Exit Sub
  Case "CLANDETAILS"
        rdata = Right$(rdata, Len(rdata) - 11)
        Call SendGuildDetails(UserIndex, rdata)
        Exit Sub
End Select

If UCase$(rdata) = "/SALIRCLAN" Then
    If UserList(UserIndex).GuildInfo.EsGuildLeader = 1 Then
        Call SendData(ToIndex, UserIndex, 0, "||Eres líder de un clan, no puedes salir del mismo." & FONTTYPE_INFO)
        Exit Sub
    ElseIf UserList(UserIndex).GuildInfo.GuildName = "" Then
        Call SendData(ToIndex, UserIndex, 0, "||No perteneces a ningún clan." & FONTTYPE_INFO)
        Exit Sub
    Else
        Call SendData(ToGuildMembers, UserIndex, 0, "||" & UserList(UserIndex).Name & " decidió dejar el clan." & FONTTYPE_GUILD)
        Dim oGuild As cGuild
        Set oGuild = FetchGuild(UserList(UserIndex).GuildInfo.GuildName)
        Call oGuild.RemoveMember(UserList(UserIndex).Name)
        Call AddtoVar(UserList(UserIndex).GuildInfo.Echadas, 1, 1000)
        UserList(UserIndex).GuildInfo.GuildPoints = 0
        UserList(UserIndex).GuildInfo.GuildName = ""
    End If
    
    Exit Sub
End If








'>>>>>>>>>>>>>>>>>>>>>> SOLO ADMINISTRADORES <<<<<<<<<<<<<<<<<<<
 If UserList(UserIndex).flags.Privilegios = 0 Then Exit Sub
'>>>>>>>>>>>>>>>>>>>>>> SOLO ADMINISTRADORES <<<<<<<<<<<<<<<<<<<


'<<<<<<<<<<<<<<<<<<<< Consejeros <<<<<<<<<<<<<<<<<<<<

'/rem comentario
If UCase$(Left$(rdata, 4)) = "/REM" Then
    rdata = Right$(rdata, Len(rdata) - 5)
    Call LogGM(UserList(UserIndex).Name, "Comentario: " & rdata, (UserList(UserIndex).flags.Privilegios = 1))
    Call SendData(ToIndex, UserIndex, 0, "||Comentario salvado..." & FONTTYPE_INFO)
    Exit Sub
End If



'¿Donde esta?
If UCase$(Left$(rdata, 7)) = "/DONDE " Then
    rdata = Right$(rdata, Len(rdata) - 7)
    tindex = NameIndex(rdata)
    If tindex <= 0 Then
        Call SendData(ToIndex, UserIndex, 0, "||Usuario offline." & FONTTYPE_INFO)
        Exit Sub
    End If
    Call SendData(ToIndex, UserIndex, 0, "||Ubicacion  " & UserList(tindex).Name & ": " & UserList(tindex).Pos.Map & ", " & UserList(tindex).Pos.x & ", " & UserList(tindex).Pos.y & "." & FONTTYPE_INFO)
    Call LogGM(UserList(UserIndex).Name, "/Donde", (UserList(UserIndex).flags.Privilegios = 1))
    Exit Sub
End If

'Nro de enemigos
If UCase$(Left$(rdata, 6)) = "/NENE " Then
    rdata = Right$(rdata, Len(rdata) - 6)
    If MapaValido(val(rdata)) Then
        Call SendData(ToIndex, UserIndex, 0, "NENE" & NPCHostiles(val(rdata)))
        Call LogGM(UserList(UserIndex).Name, "Numero enemigos en mapa " & rdata, (UserList(UserIndex).flags.Privilegios = 1))
    End If
    Exit Sub
End If

'[Consejeros] '[Consejeros] '[Consejeros] '[Consejeros]

If UCase$(rdata) = "/LOC" Then 'CAMBIO
    Call WarpUserChar(UserIndex, UserList(UserIndex).flags.TargetMap, UserList(UserIndex).flags.TargetX, UserList(UserIndex).flags.TargetY, True)
    Call LogGM(UserList(UserIndex).Name, "/LOC a x:" & UserList(UserIndex).flags.TargetX & " Y:" & UserList(UserIndex).flags.TargetY & " Map:" & UserList(UserIndex).Pos.Map, (UserList(UserIndex).flags.Privilegios = 1))
    Exit Sub
End If

'Teleportar
If UCase$(Left$(rdata, 7)) = "/TELEP " Then
    rdata = Right$(rdata, Len(rdata) - 7)
    mapa = val(ReadField(2, rdata, 32))
    If Not MapaValido(mapa) Then Exit Sub
    Name = ReadField(1, rdata, 32)
    If Name = "" Then Exit Sub
    If UCase$(Name) <> "YO" Then
        If UserList(UserIndex).flags.Privilegios = 1 Then
            Exit Sub
        End If
        tindex = NameIndex(Name)
    Else
        tindex = UserIndex
    End If
    x = val(ReadField(3, rdata, 32))
    y = val(ReadField(4, rdata, 32))
    If Not InMapBounds(mapa, x, y) Then Exit Sub
    If tindex <= 0 Then
        Call SendData(ToIndex, UserIndex, 0, "||Usuario offline." & FONTTYPE_INFO)
        Exit Sub
    End If
    Call WarpUserChar(tindex, mapa, x, y, True)
    Call SendData(ToIndex, tindex, 0, "||" & UserList(UserIndex).Name & " te ha transportado." & FONTTYPE_INFO)
    Call LogGM(UserList(UserIndex).Name, "Transporto a " & UserList(tindex).Name & " hacia " & "Mapa" & mapa & " X:" & x & " Y:" & y, (UserList(UserIndex).flags.Privilegios = 1))
    Exit Sub
End If

If UCase$(Left$(rdata, 9)) = "/SHOW SOS" Then
    Dim M As String
    For N = 1 To Ayuda.Longitud
        M = Ayuda.VerElemento(N)
        Call SendData(ToIndex, UserIndex, 0, "RSOS" & M)
    Next N
    Call SendData(ToIndex, UserIndex, 0, "MSOS")
    Exit Sub
End If

If UCase$(Left$(rdata, 7)) = "SOSDONE" Then
    rdata = Right$(rdata, Len(rdata) - 7)
    Call Ayuda.Quitar(rdata)
    Exit Sub
End If

'IR A
If UCase$(Left$(rdata, 5)) = "/IRA " Then
    rdata = Right$(rdata, Len(rdata) - 5)
    
    tindex = NameIndex(rdata)
    If tindex <= 0 Then
        Call SendData(ToIndex, UserIndex, 0, "||Usuario offline." & FONTTYPE_INFO)
        Exit Sub
    End If
    

    Call WarpUserChar(UserIndex, UserList(tindex).Pos.Map, UserList(tindex).Pos.x, UserList(tindex).Pos.y + 1, True)
    
    If UserList(UserIndex).flags.AdminInvisible = 0 Then Call SendData(ToIndex, tindex, 0, "||" & UserList(UserIndex).Name & " se ha transportado hasta donde te encuentras." & FONTTYPE_INFO)
    Call LogGM(UserList(UserIndex).Name, "/IRA " & UserList(tindex).Name & " Mapa:" & UserList(tindex).Pos.Map & " X:" & UserList(tindex).Pos.x & " Y:" & UserList(tindex).Pos.y, (UserList(UserIndex).flags.Privilegios = 1))
    Exit Sub
End If

'Haceme invisible vieja!
If UCase$(rdata) = "/INVI" Then
    Call DoAdminInvisible(UserIndex)
    Call LogGM(UserList(UserIndex).Name, "/INVI", (UserList(UserIndex).flags.Privilegios = 1))
    Exit Sub
End If


'<<<<<<<<<<<<<<<<<< SemiDioses <<<<<<<<<<<<<<<<<<<<<<<<
'<<<<<<<<<<<<<<<<<< SemiDioses <<<<<<<<<<<<<<<<<<<<<<<<
'<<<<<<<<<<<<<<<<<< SemiDioses <<<<<<<<<<<<<<<<<<<<<<<<
If UserList(UserIndex).flags.Privilegios < 2 Then
    Exit Sub
End If

'Otorgar hazaña
If UCase(Left(rdata, 9)) = "/OTORGAR " Then
    Dim PuntosHaz As Integer
    Dim PJName As String
    Dim PuntosTotales As Integer

    rdata = Right$(rdata, Len(rdata) - 9)
    Call LogGM(UserList(UserIndex).Name, "/OTORGAR: " & rdata, False)
    PJName = ReadField(1, rdata, 32)
    PuntosHaz = val(ReadField(2, rdata, 32))
    'PJName = Right$(rdata, Len(rdata) - (Len(PJName) + 1))
    
    tindex = NameIndex(PJName)
            
    If tindex <> 0 Then
        
        PuntosTotales = (val(GetVar(App.Path & "\charfile\" & UCase$(PJName) & ".chr", "STATS", "PuntosH")))
        PuntosTotales = PuntosTotales + PuntosHaz
        UserList(tindex).Stats.PuntosH = PuntosTotales
        Call WriteVar(App.Path & "\charfile\" & UCase$(PJName) & ".chr", "STATS", "PuntosH", str(PuntosTotales))
        Call SendData(ToAll, 0, 0, "||A " & PJName & " le han sido otorgados " & PuntosHaz & " puntos de hazaña." & FONTTYPE_PUNTOSH)
        Call SendData(ToAll, 0, 0, "||Lo que suma un total de " & PuntosTotales & " puntos de hazaña." & FONTTYPE_PUNTOSH)
        Exit Sub
        
    Else
    
        'comprobamos que existe el pj
        If FileExist(CharPath & UCase$(PJName) & ".chr", vbNormal) = False Then
            Call SendData(ToIndex, UserIndex, 0, "ERRNo existe el personaje.")
            Exit Sub
        End If
    
        'Escribe los puntos de hazaña
        PuntosTotales = (val(GetVar(App.Path & "\charfile\" & UCase$(PJName) & ".chr", "STATS", "PuntosH")))
        PuntosTotales = PuntosTotales + PuntosHaz
        Call WriteVar(App.Path & "\charfile\" & UCase$(PJName) & ".chr", "STATS", "PuntosH", str(PuntosTotales))
        Call SendData(ToAll, 0, 0, "||A " & PJName & " le han sido otorgados " & PuntosHaz & " puntos de hazaña." & FONTTYPE_PUNTOSH)
        Call SendData(ToAll, 0, 0, "||Lo que suma un total de " & PuntosTotales & " puntos de hazaña." & FONTTYPE_PUNTOSH)
        Exit Sub
        
    End If
    
End If

'Otorgar hazaña
If UCase(Left(rdata, 8)) = "/QUITAR " Then

    rdata = Right$(rdata, Len(rdata) - 8)
    Call LogGM(UserList(UserIndex).Name, "/QUITAR: " & rdata, False)
    PJName = ReadField(1, rdata, 32)
    PuntosHaz = val(ReadField(2, rdata, 32))
    'PJName = Right$(rdata, Len(rdata) - (Len(PJName) + 1))
    
    tindex = NameIndex(PJName)
            
    If tindex <> 0 Then
        
        PuntosTotales = (val(GetVar(App.Path & "\charfile\" & UCase$(PJName) & ".chr", "STATS", "PuntosH")))
        PuntosTotales = PuntosTotales - PuntosHaz
        UserList(tindex).Stats.PuntosH = PuntosTotales
        Call WriteVar(App.Path & "\charfile\" & UCase$(PJName) & ".chr", "STATS", "PuntosH", str(PuntosTotales))
        Call SendData(ToAll, 0, 0, "||A " & PJName & " se le han quitado " & PuntosHaz & " puntos de hazaña." & FONTTYPE_PUNTOSH)
        Call SendData(ToAll, 0, 0, "||Lo que hace un total de " & PuntosTotales & " puntos de hazaña." & FONTTYPE_PUNTOSH)
        Exit Sub
        
    Else
    
        'comprobamos que existe el pj
        If FileExist(CharPath & UCase$(PJName) & ".chr", vbNormal) = False Then
            Call SendData(ToIndex, UserIndex, 0, "ERRNo existe el personaje.")
            Exit Sub
        End If
    
        'Escribe los puntos de hazaña
        PuntosTotales = (val(GetVar(App.Path & "\charfile\" & UCase$(PJName) & ".chr", "STATS", "PuntosH")))
        PuntosTotales = PuntosTotales - PuntosHaz
        Call WriteVar(App.Path & "\charfile\" & UCase$(PJName) & ".chr", "STATS", "PuntosH", str(PuntosTotales))
        Call SendData(ToAll, 0, 0, "||A " & PJName & " se le han quitado " & PuntosHaz & " puntos de hazaña." & FONTTYPE_PUNTOSH)
        Call SendData(ToAll, 0, 0, "||Lo que hace un total de " & PuntosTotales & " puntos de hazaña." & FONTTYPE_PUNTOSH)
        Exit Sub
        
    End If
    
End If


'INFO DE USER
If UCase$(Left$(rdata, 6)) = "/INFO " Then
    Call LogGM(UserList(UserIndex).Name, rdata, False)
    
    rdata = Right$(rdata, Len(rdata) - 6)
    
    tindex = NameIndex(rdata)
    
    If tindex <= 0 Then
        Call SendData(ToIndex, UserIndex, 0, "||Usuario offline." & FONTTYPE_INFO)
        Exit Sub
    End If

    SendUserStatsTxt UserIndex, tindex
    Exit Sub
End If

'INV DEL USER
If UCase$(Left$(rdata, 5)) = "/INV " Then
    Call LogGM(UserList(UserIndex).Name, rdata, False)
    
    rdata = Right$(rdata, Len(rdata) - 5)
    
    tindex = NameIndex(rdata)
    
    If tindex <= 0 Then
        Call SendData(ToIndex, UserIndex, 0, "||Usuario offline." & FONTTYPE_INFO)
        Exit Sub
    End If

    SendUserInvTxt UserIndex, tindex
    Exit Sub
End If

'SKILLS DEL USER
If UCase$(Left$(rdata, 8)) = "/SKILLS " Then
    Call LogGM(UserList(UserIndex).Name, rdata, False)
    
    rdata = Right$(rdata, Len(rdata) - 8)
    
    tindex = NameIndex(rdata)
    
    If tindex <= 0 Then
        Call SendData(ToIndex, UserIndex, 0, "||Usuario offline." & FONTTYPE_INFO)
        Exit Sub
    End If

    SendUserSkillsTxt UserIndex, tindex
    Exit Sub
End If

If UCase$(Left$(rdata, 9)) = "/REVIVIR " Then
    rdata = Right$(rdata, Len(rdata) - 9)
    Name = rdata
    If UCase$(Name) <> "YO" Then
        tindex = NameIndex(Name)
    Else
        tindex = UserIndex
    End If
    If tindex <= 0 Then
        Call SendData(ToIndex, UserIndex, 0, "||Usuario offline." & FONTTYPE_INFO)
        Exit Sub
    End If
    UserList(tindex).flags.Muerto = 0
    UserList(tindex).Stats.MinHP = UserList(tindex).Stats.MaxHP
    If UserList(UserIndex).flags.Party = 1 Then ActualizarVidas (UserIndex)
    
    If UserList(UserIndex).flags.Montando = 0 Then
        Call DarCuerpoDesnudo(tindex)
    Else
        UserList(UserIndex).Char.Body = ObjData(UserList(UserIndex).Invent.MonturaObjIndex).Ropaje
    End If
    
    Call ChangeUserChar(ToMap, 0, UserList(tindex).Pos.Map, val(tindex), UserList(tindex).Char.Body, UserList(tindex).OrigChar.Head, UserList(tindex).Char.Heading, UserList(tindex).Char.WeaponAnim, UserList(tindex).Char.ShieldAnim, UserList(UserIndex).Char.CascoAnim)
    Call SendUserStatsBox(val(tindex))
    Call SendData(ToIndex, tindex, 0, "||" & UserList(UserIndex).Name & " te ha resucitado." & FONTTYPE_INFO)
    Call LogGM(UserList(UserIndex).Name, "Resucitó a " & UserList(tindex).Name, False)
    Exit Sub
End If

If UCase$(rdata) = "/ONLINEGM" Then
        For LoopC = 1 To LastUser
            If (UserList(LoopC).Name <> "") And UserList(LoopC).flags.Privilegios <> 0 Then
                tStr = tStr & UserList(LoopC).Name & ", "
            End If
        Next LoopC
        If Len(tStr) > 0 Then
            tStr = Left$(tStr, Len(tStr) - 2)
            Call SendData(ToIndex, UserIndex, 0, "||" & tStr & FONTTYPE_INFO)
        Else
            Call SendData(ToIndex, UserIndex, 0, "||No hay GMs Online" & FONTTYPE_INFO)
        End If
        Exit Sub
End If

If UCase$(Left$(rdata, 8)) = "/COBRAR " Then
    Dim oroTotal As Double
    
    If UserList(UserIndex).flags.Privilegios < 1 Then Exit Sub
    
    rdata = Right$(rdata, Len(rdata) - 8)
    
    Name = ReadField(1, rdata, 32)
    CantOro = val(ReadField(1, rdata, 32))
    'Concepto = ReadField(1, rdata, 32)
    Name = Right$(rdata, Len(rdata) - (Len(Name) + 1))
    
    tindex = NameIndex(Name)
        
    If tindex <> 0 Then
    
        If CantOro > UserList(tindex).Stats.Banco Then
            Call SendData(ToIndex, UserIndex, 0, "||No tiene esa cantidad en el banco." & FONTTYPE_INFO)
            Exit Sub
        End If
    
        Call CobrarOro(tindex, CantOro, UserIndex)
    
        Call SendUserStatsBox(UserIndex)
        Call SendUserStatsBox(tindex)
    
    Else 'pa cuando esta offline
        
        'comprobamos que existe el pj
        If FileExist(CharPath & UCase$(Name) & ".chr", vbNormal) = False Then
            Call SendData(ToIndex, UserIndex, 0, "ERRNo existe el personaje.")
            Exit Sub
        End If
    
        'Escribe los puntos de hazaña
        oroTotal = (val(GetVar(App.Path & "\charfile\" & UCase$(Name) & ".chr", "STATS", "BANCO")))
        
        If CantOro > oroTotal Then
            Call SendData(ToIndex, UserIndex, 0, "||No tiene esa cantidad en el banco." & FONTTYPE_INFO)
            Exit Sub
        End If
        
        oroTotal = oroTotal - CantOro
        UserList(UserIndex).Stats.Banco = UserList(UserIndex).Stats.Banco + CantOro
        Call SendData(ToIndex, UserIndex, 0, "||¡¡Le has cobrado " & CantOro & " monedas de oro a " & Name & "!!" & FONTTYPE_INFO)
        
        Call WriteVar(App.Path & "\charfile\" & UCase$(Name) & ".chr", "STATS", "BANCO", str(oroTotal))
        Exit Sub
        
        Call SendUserStatsBox(UserIndex)
    
    End If
    
    Exit Sub
End If

If UCase$(Left$(rdata, 8)) = "/CARCEL " Then
    
    rdata = Right$(rdata, Len(rdata) - 8)
    
    Name = ReadField(1, rdata, 32)
    i = val(ReadField(1, rdata, 32))
    Name = Right$(rdata, Len(rdata) - (Len(Name) + 1))
    
    tindex = NameIndex(Name)
        
    If tindex <= 0 Then
        Call SendData(ToIndex, UserIndex, 0, "||El usuario no esta online." & FONTTYPE_INFO)
        Exit Sub
    End If
    
    If UserList(tindex).flags.Privilegios > UserList(UserIndex).flags.Privilegios Then
        Call SendData(ToIndex, UserIndex, 0, "||No puedes encarcelar a alguien con jerarquia mayor a la tuya." & FONTTYPE_INFO)
        Exit Sub
    End If
    
    If i > 300 Then
        Call SendData(ToIndex, UserIndex, 0, "||No puedes encarcelar por mas de 300 minutos." & FONTTYPE_INFO)
        Exit Sub
    End If
    
    Call Encarcelar(tindex, i, UserList(UserIndex).Name)
    
    Exit Sub
End If

'PERDON
If UCase$(Left$(rdata, 7)) = "/PERDON" Then
    rdata = Right$(rdata, Len(rdata) - 8)
    tindex = NameIndex(rdata)
    If tindex > 0 Then
        
        If EsNewbie(tindex) Then
                Call VolverCiudadano(tindex)
        Else
                Call LogGM(UserList(UserIndex).Name, "Intento perdonar un personaje de nivel avanzado.", False)
                Call SendData(ToIndex, UserIndex, 0, "||Solo se permite perdonar newbies." & FONTTYPE_INFO)
        End If
        
    End If
    Exit Sub
End If

'Echar usuario
If UCase$(Left$(rdata, 7)) = "/ECHAR " Then
    rdata = Right$(rdata, Len(rdata) - 7)
    tindex = NameIndex(rdata)
    If tindex <= 0 Then
        Call SendData(ToIndex, UserIndex, 0, "||El usuario no esta online." & FONTTYPE_INFO)
        Exit Sub
    End If
    
    If UserList(tindex).flags.Privilegios > UserList(UserIndex).flags.Privilegios Then
        Call SendData(ToIndex, UserIndex, 0, "||No puedes echar a alguien con jerarquia mayor a la tuya." & FONTTYPE_INFO)
        Exit Sub
    End If
        
    Call SendData(ToAll, 0, 0, "||" & UserList(UserIndex).Name & " echó a " & UserList(tindex).Name & " momentáneamente." & FONTTYPE_INFO)
    Call CloseSocket(tindex)
    Call LogGM(UserList(UserIndex).Name, "Echó a " & UserList(tindex).Name, False)
    Exit Sub
End If


If UCase$(Left$(rdata, 5)) = "/BAN " Then
    rdata = Right$(rdata, Len(rdata) - 5)
    tindex = NameIndex(ReadField(2, rdata, Asc("@")))
    Name = ReadField(1, rdata, Asc("@"))
    
    If UCase$(rdata) = "MANWE" Or UCase$(rdata) = "VARDA" Then Exit Sub
    
    If tindex <= 0 Then
        Call SendData(ToIndex, UserIndex, 0, "||El usuario no esta online." & FONTTYPE_INFO)
        Exit Sub
    End If
    
    If UserList(tindex).flags.Privilegios > UserList(UserIndex).flags.Privilegios Then
        Call SendData(ToIndex, UserIndex, 0, "||No puedes banear a alguien de mayor jerarquia." & FONTTYPE_INFO)
        Exit Sub
    End If
    
    Call LogBan(tindex, UserIndex, Name)
    
    'Call SendData(ToAdmins, 0, 0, "||" & UserList(UserIndex).Name & " echó a " & UserList(tIndex).Name & "." & FONTTYPE_FIGHT)
    Call SendData(ToAdmins, 0, 0, "||" & UserList(UserIndex).Name & " prohibió la entrada a " & UserList(tindex).Name & " - Motivo: " & Name & "." & FONTTYPE_FIGHT)
    
    'Ponemos el flag de ban a 1
    UserList(tindex).flags.Ban = 1
    
    If UserList(tindex).flags.Privilegios > 0 Then
            UserList(UserIndex).flags.Ban = 1
            Call CloseSocket(UserIndex)
            Call SendData(ToAdmins, 0, 0, "||" & UserList(UserIndex).Name & " prohibida la entrada por intentar banear a un Administrador." & FONTTYPE_FIGHT)
    End If
    
    Call LogGM(UserList(UserIndex).Name, "Echo a " & UserList(tindex).Name, False)
    Call LogGM(UserList(UserIndex).Name, "BAN a " & UserList(tindex).Name, False)
    Call CloseSocket(tindex)
    Exit Sub
End If

If UCase$(Left$(rdata, 7)) = "/UNBAN " Then
    rdata = Right$(rdata, Len(rdata) - 7)
    Call UnBan(rdata)
    Call LogGM(UserList(UserIndex).Name, "/UNBAN a " & rdata, False)
    Call SendData(ToIndex, UserIndex, 0, "||A " & rdata & " le fue permitida la entrada de nuevo." & FONTTYPE_INFO)
    Exit Sub
End If


'SEGUIR
If UCase$(rdata) = "/SEGUIR" Then
    If UserList(UserIndex).flags.TargetNpc > 0 Then
        Call DoFollow(UserList(UserIndex).flags.TargetNpc, UserList(UserIndex).Name)
    End If
    Exit Sub
End If

'Summon
If UCase$(Left$(rdata, 5)) = "/SUM " Then
    rdata = Right$(rdata, Len(rdata) - 5)
    
    tindex = NameIndex(rdata)
    If tindex <= 0 Then
        Call SendData(ToIndex, UserIndex, 0, "||El jugador no esta online." & FONTTYPE_INFO)
        Exit Sub
    End If
    
    Call SendData(ToIndex, tindex, 0, "||" & UserList(UserIndex).Name & " te ha transportado." & FONTTYPE_INFO)
    Call WarpUserChar(tindex, UserList(UserIndex).Pos.Map, UserList(UserIndex).Pos.x, UserList(UserIndex).Pos.y + 1, True)
    
    Call LogGM(UserList(UserIndex).Name, "/SUM " & UserList(tindex).Name & " Map:" & UserList(UserIndex).Pos.Map & " X:" & UserList(UserIndex).Pos.x & " Y:" & UserList(UserIndex).Pos.y, False)
    Exit Sub
End If

'Crear criatura
If UCase$(Left$(rdata, 3)) = "/CC" Then
   Call EnviarSpawnList(UserIndex)
   Exit Sub
End If

'Spawn!!!!!
If UCase$(Left$(rdata, 3)) = "SPA" Then
    rdata = Right$(rdata, Len(rdata) - 3)
    
    If val(rdata) > 0 And val(rdata) < UBound(SpawnList) + 1 Then _
          Call SpawnNpc(SpawnList(val(rdata)).NpcIndex, UserList(UserIndex).Pos, True, False)
          
          Call LogGM(UserList(UserIndex).Name, "Sumoneo " & SpawnList(val(rdata)).NpcName, False)
          
    Exit Sub
End If

'Resetea el inventario
If UCase$(rdata) = "/RESETINV" Then
    rdata = Right$(rdata, Len(rdata) - 9)
    If UserList(UserIndex).flags.TargetNpc = 0 Then Exit Sub
    Call ResetNpcInv(UserList(UserIndex).flags.TargetNpc)
    Call LogGM(UserList(UserIndex).Name, "/RESETINV " & Npclist(UserList(UserIndex).flags.TargetNpc).Name, False)
    Exit Sub
End If

'Orus
If UCase$(rdata) = "/LIMPIAR" Then
    Call LimpiarMundoSinCiudades
    Exit Sub
End If


If UCase$(rdata) = "/LIMPIARENTERO" Then
    Call LimpiarMundoConCiudades
    Exit Sub
End If
'/Orus


'Mensaje del servidor
If UCase$(Left$(rdata, 6)) = "/RMSG " Then
    rdata = Right$(rdata, Len(rdata) - 6)
    Call LogGM(UserList(UserIndex).Name, "Mensaje Broadcast:" & rdata, False)
    If rdata <> "" Then
        Call SendData(ToAll, 0, 0, "||" & rdata & FONTTYPE_TALK & ENDC)
    End If
    Exit Sub
End If

'Mensaje del servidor
If UCase$(Left$(rdata, 5)) = "/MSG " Then
    rdata = Right$(rdata, Len(rdata) - 5)
    Call LogGM(UserList(UserIndex).Name, "Mensaje Broadcast:" & rdata, False)
    If rdata <> "" Then
        Call SendData(ToAll, 0, 0, "||" & UserList(UserIndex).Name & ": " & rdata & FONTTYPE_TALK & ENDC)
    End If
    Exit Sub
End If

'Ip del nick
If UCase$(Left$(rdata, 8)) = "/IPNICK " Then
    rdata = Right$(rdata, Len(rdata) - 8)
    tindex = NameIndex(UCase$(rdata))
    If tindex > 0 Then
       Call SendData(ToIndex, UserIndex, 0, "||El ip de " & rdata & " es " & UserList(tindex).ip & FONTTYPE_INFO)
    End If
    Exit Sub
End If

'Ip del nick
If UCase$(Left$(rdata, 8)) = "/NICKIP " Then
    rdata = Right$(rdata, Len(rdata) - 8)
    tindex = IP_Index(rdata)
    If tindex > 0 Then
       Call SendData(ToIndex, UserIndex, 0, "||El nick del ip " & rdata & " es " & UserList(tindex).Name & FONTTYPE_INFO)
    End If
    Exit Sub
End If



'<<<<<<<<<<<<<<<<<<<<< Dioses >>>>>>>>>>>>>>>>>>>>>>>>
'<<<<<<<<<<<<<<<<<<<<< Dioses >>>>>>>>>>>>>>>>>>>>>>>>
'<<<<<<<<<<<<<<<<<<<<< Dioses >>>>>>>>>>>>>>>>>>>>>>>>
If UserList(UserIndex).flags.Privilegios < 3 Then
    Exit Sub
End If

'Ban x IP
If UCase(Left(rdata, 6)) = "/BANIP" Then
    Dim BanIP As String, XNick As Boolean
    
    rdata = Right(rdata, Len(rdata) - 7)
    'busca primero la ip del nick
    tindex = NameIndex(rdata)
    If tindex <= 0 Then
        XNick = False
        Call LogGM(UserList(UserIndex).Name, "/BanIP " & rdata, False)
        BanIP = rdata
    Else
        XNick = True
        Call LogGM(UserList(UserIndex).Name, "/BanIP " & UserList(tindex).Name & " - " & UserList(tindex).ip, False)
        BanIP = UserList(tindex).ip
    End If
    
    'se fija si esta baneada
    For LoopC = 1 To BanIps.Count
        If BanIps.Item(LoopC) = BanIP Then
            Call SendData(ToIndex, UserIndex, 0, "||La IP " & BanIP & " ya se encuentra en la lista de bans." & FONTTYPE_INFO)
            Exit Sub
        End If
    Next LoopC
    
    BanIps.Add BanIP
    Call SendData(ToAdmins, UserIndex, 0, "||" & UserList(UserIndex).Name & " Baneo la IP " & BanIP & FONTTYPE_FIGHT)
    
    If XNick = True Then
        Call LogBan(tindex, UserIndex, "Ban por IP desde Nick")
        
        'Call SendData(ToAdmins, 0, 0, "||" & UserList(UserIndex).Name & " echo a " & UserList(tIndex).Name & "." & FONTTYPE_FIGHT)
        Call SendData(ToAdmins, 0, 0, "||" & UserList(UserIndex).Name & " prohibió la entrada a " & UserList(tindex).Name & " - Por IP." & FONTTYPE_FIGHT)
        
        'Ponemos el flag de ban a 1
        UserList(tindex).flags.Ban = 1
        
        Call LogGM(UserList(UserIndex).Name, "Echo a " & UserList(tindex).Name, False)
        Call LogGM(UserList(UserIndex).Name, "BAN a " & UserList(tindex).Name, False)
        Call CloseSocket(tindex)
    End If
    
    Exit Sub
End If

'Desbanea una IP
If UCase(Left(rdata, 8)) = "/UNBANIP" Then
    
    
    rdata = Right(rdata, Len(rdata) - 9)
    Call LogGM(UserList(UserIndex).Name, "/UNBANIP " & rdata, False)
    
    For LoopC = 1 To BanIps.Count
        If BanIps.Item(LoopC) = rdata Then
            BanIps.Remove LoopC
            Call SendData(ToIndex, UserIndex, 0, "||La IP " & BanIP & " se ha quitado de la lista de bans." & FONTTYPE_INFO)
            Exit Sub
        End If
    Next LoopC
    
    Call SendData(ToIndex, UserIndex, 0, "||La IP " & rdata & " NO se encuentra en la lista de bans." & FONTTYPE_INFO)
    
    Exit Sub
End If

If UCase(Left(rdata, 10)) = "/PROMETER " Then
    Dim Prometido As String
    Dim Prometida As String
    Dim indexPrometido As Integer
    Dim indexPrometida As Integer

    rdata = UCase$(rdata)
    rdata = Right$(rdata, Len(rdata) - 10)
    Call LogGM(UserList(UserIndex).Name, "/PROMETER: " & rdata, False)
    Prometido = ReadField(1, rdata, 32)
    Prometida = ReadField(2, rdata, 32)
    
    indexPrometido = NameIndex(Prometido)
    indexPrometida = NameIndex(Prometida)
    
    If indexPrometido = 0 Or indexPrometida = 0 Then
        Exit Sub
    Else
    
    '¿Esta el user muerto? Si es asi no pueden prometerse
    If UserList(indexPrometido).flags.Muerto = 1 Then
        Call SendData(ToIndex, indexPrometido, 0, "||¡¡El novio está muerto!!" & FONTTYPE_FIGHT)
        Exit Sub
    End If
    If UserList(indexPrometida).flags.Muerto = 1 Then
        Call SendData(ToIndex, indexPrometida, 0, "||¡¡La novia está muerta!!" & FONTTYPE_FIGHT)
        Exit Sub
    End If
    
    UserList(indexPrometido).ECivil = "Prometido de " & Prometida
    UserList(indexPrometida).ECivil = "Prometida de " & Prometido
    
    Call SendData(ToAll, 0, 0, "||¡¡" & Prometido & " y " & Prometida & " han sido prometidos!! ¡Enhorabuena!" & FONTTYPE_TALK)
    
    End If
    Exit Sub
End If

If UCase(Left(rdata, 7)) = "/CASAR " Then
    Dim Esposo As String
    Dim Esposa As String
    Dim indexEsposo As Integer
    Dim indexEsposa As Integer

    rdata = UCase$(rdata)
    rdata = Right$(rdata, Len(rdata) - 7)
    Call LogGM(UserList(UserIndex).Name, "/CASAR: " & rdata, False)
    Esposo = ReadField(1, rdata, 32)
    Esposa = ReadField(2, rdata, 32)
    
    indexEsposo = NameIndex(Esposo)
    indexEsposa = NameIndex(Esposa)
    
    If indexEsposo = 0 Or indexEsposa = 0 Then
        Exit Sub
    Else
    
    '¿Esta el user muerto? Si es asi no pueden casarse
    If UserList(indexEsposo).flags.Muerto = 1 Then
        Call SendData(ToIndex, indexEsposo, 0, "||¡¡El novio está muerto!!" & FONTTYPE_FIGHT)
        Exit Sub
    End If
    If UserList(indexEsposa).flags.Muerto = 1 Then
        Call SendData(ToIndex, indexEsposa, 0, "||¡¡La novia está muerta!!" & FONTTYPE_FIGHT)
        Exit Sub
    End If
    
    UserList(indexEsposo).ECivil = "Esposo de " & Esposa
    UserList(indexEsposa).ECivil = "Esposa de " & Esposo
    
    Call SendData(ToAll, 0, 0, "||¡¡Los Valar celebran la unión en matrimonio de " & Esposo & " y " & Esposa & "!! ¡Enhorabuena!" & FONTTYPE_TALK)
    
    End If
    Exit Sub
End If

'Enviar plaga
If UCase(Left(rdata, 6)) = "/PLAGA" Then
Dim Plaga As Integer 'Para crear plagas

    Call LogGM(UserList(UserIndex).Name, "/PLAGA", False)
    For Plaga = 1 To LastUser
        If UserList(Plaga).flags.Envenenado = 0 And UserList(Plaga).flags.Privilegios < 1 Then
            UserList(Plaga).flags.Envenenado = 1
            Call SendData(ToIndex, Plaga, 0, "||Has sido envenenado por la plaga." & FONTTYPE_FIGHT)
        End If
    Next Plaga
    
    Call SendData(ToAll, 0, 0, "||¡La ira de los dioses ha estallado, las plagas recorren el mundo de norte a sur!" & FONTTYPE_FIGHT)
    Exit Sub
End If

'Crear Teleport
If UCase(Left(rdata, 3)) = "/CT" Then
    '/ct mapa_dest x_dest y_dest
    rdata = Right(rdata, Len(rdata) - 4)
    Call LogGM(UserList(UserIndex).Name, "/CT: " & rdata, False)
    mapa = ReadField(1, rdata, 32)
    x = ReadField(2, rdata, 32)
    y = ReadField(3, rdata, 32)
    
    If MapData(UserList(UserIndex).Pos.Map, UserList(UserIndex).Pos.x, UserList(UserIndex).Pos.y - 1).OBJInfo.ObjIndex > 0 Then
        Exit Sub
    End If
    If MapData(UserList(UserIndex).Pos.Map, UserList(UserIndex).Pos.x, UserList(UserIndex).Pos.y - 1).TileExit.Map > 0 Then
        Exit Sub
    End If
    If MapaValido(mapa) = False Or InMapBounds(mapa, x, y) = False Then
        Exit Sub
    End If
    
    Dim ET As Obj
    ET.Amount = 1
    ET.ObjIndex = 378
    
    Call MakeObj(ToMap, 0, UserList(UserIndex).Pos.Map, ET, UserList(UserIndex).Pos.Map, UserList(UserIndex).Pos.x, UserList(UserIndex).Pos.y - 1)
    MapData(UserList(UserIndex).Pos.Map, UserList(UserIndex).Pos.x, UserList(UserIndex).Pos.y - 1).TileExit.Map = mapa
    MapData(UserList(UserIndex).Pos.Map, UserList(UserIndex).Pos.x, UserList(UserIndex).Pos.y - 1).TileExit.x = x
    MapData(UserList(UserIndex).Pos.Map, UserList(UserIndex).Pos.x, UserList(UserIndex).Pos.y - 1).TileExit.y = y
    
    Exit Sub
End If

'Destruir Teleport
'toma el ultimo click
If UCase(Left(rdata, 3)) = "/DT" Then
    '/dt
    Call LogGM(UserList(UserIndex).Name, "/DT", False)
    
    mapa = UserList(UserIndex).flags.TargetMap
    x = UserList(UserIndex).flags.TargetX
    y = UserList(UserIndex).flags.TargetY
    
    If ObjData(MapData(mapa, x, y).OBJInfo.ObjIndex).ObjType = OBJTYPE_TELEPORT And _
        MapData(mapa, x, y).TileExit.Map > 0 Then
        Call EraseObj(ToMap, 0, mapa, MapData(mapa, x, y).OBJInfo.Amount, mapa, x, y)
        MapData(mapa, x, y).TileExit.Map = 0
        MapData(mapa, x, y).TileExit.x = 0
        MapData(mapa, x, y).TileExit.y = 0
    End If
    
    Exit Sub
End If

'Destruir
If UCase$(Left$(rdata, 5)) = "/DEST" Then
    Call LogGM(UserList(UserIndex).Name, "/DEST", False)
    rdata = Right$(rdata, Len(rdata) - 5)
    Call EraseObj(ToMap, UserIndex, UserList(UserIndex).Pos.Map, 10000, UserList(UserIndex).Pos.Map, UserList(UserIndex).Pos.x, UserList(UserIndex).Pos.y)
    Exit Sub
End If

'Bloquear
If UCase$(Left$(rdata, 5)) = "/BLOQ" Then
    Call LogGM(UserList(UserIndex).Name, "/BLOQ", False)
    rdata = Right$(rdata, Len(rdata) - 5)
    If MapData(UserList(UserIndex).Pos.Map, UserList(UserIndex).Pos.x, UserList(UserIndex).Pos.y).Blocked = 0 Then
        MapData(UserList(UserIndex).Pos.Map, UserList(UserIndex).Pos.x, UserList(UserIndex).Pos.y).Blocked = 1
        Call Bloquear(ToMap, UserIndex, UserList(UserIndex).Pos.Map, UserList(UserIndex).Pos.Map, UserList(UserIndex).Pos.x, UserList(UserIndex).Pos.y, 1)
    Else
        MapData(UserList(UserIndex).Pos.Map, UserList(UserIndex).Pos.x, UserList(UserIndex).Pos.y).Blocked = 0
        Call Bloquear(ToMap, UserIndex, UserList(UserIndex).Pos.Map, UserList(UserIndex).Pos.Map, UserList(UserIndex).Pos.x, UserList(UserIndex).Pos.y, 0)
    End If
    Exit Sub
End If

'Quitar NPC
If UCase$(rdata) = "/MATA" Then
    rdata = Right$(rdata, Len(rdata) - 5)
    If UserList(UserIndex).flags.TargetNpc = 0 Then Exit Sub
    Call QuitarNPC(UserList(UserIndex).flags.TargetNpc)
    Call LogGM(UserList(UserIndex).Name, "/MATA " & Npclist(UserList(UserIndex).flags.TargetNpc).Name, False)
    Exit Sub
End If

'Quita todos los NPCs del area
If UCase$(rdata) = "/MASSKILL" Then
    For y = UserList(UserIndex).Pos.y - MinYBorder + 1 To UserList(UserIndex).Pos.y + MinYBorder - 1
            For x = UserList(UserIndex).Pos.x - MinXBorder + 1 To UserList(UserIndex).Pos.x + MinXBorder - 1
                If x > 0 And y > 0 And x < 101 And y < 101 Then _
                    If MapData(UserList(UserIndex).Pos.Map, x, y).NpcIndex > 0 Then Call QuitarNPC(MapData(UserList(UserIndex).Pos.Map, x, y).NpcIndex)
            Next x
    Next y
    Call LogGM(UserList(UserIndex).Name, "/MASSKILL", False)
    Exit Sub
End If

If UCase$(rdata) = "/BVOTOS" Then

    Call Handle2(UserIndex, rdata)
    Exit Sub
End If

If UCase$(rdata) = "/VER VOTOS" Then

    Call Handle2(UserIndex, rdata)
    Exit Sub
End If

'Crea el objeto x con la cantidad y --> /CREAR X Y
If UCase(Left(rdata, 6)) = "/CREAR" Then
    Dim ElNombre As String

    ElNombre = UCase$(UserList(UserIndex).Name)
    
    If ElNombre <> "MANWE" And _
    ElNombre <> "VARDA" And _
    ElNombre <> "MELIAN" And _
    ElNombre <> "OSSE" And _
    ElNombre <> "MANDOS" And _
    ElNombre <> "LORIEN" Then
        Exit Sub
    End If
    
rdata = Right(rdata, Len(rdata) - 7)
Call LogGM(UserList(UserIndex).Name, "/CREAR: " & rdata, False)
'Dim MiObj As Obj

If ReadField(2, rdata, 32) = "" Then
    MiObj.Amount = 1
Else
    MiObj.Amount = ReadField(2, rdata, 32)
End If

MiObj.ObjIndex = ReadField(1, rdata, 32)
If Not MeterItemEnInventario(UserIndex, MiObj) Then
Call TirarItemAlPiso(UserList(UserIndex).Pos, MiObj)
End If
Call UpdateUserInv(True, UserIndex, 0)
Exit Sub
End If


'Mensaje del sistema
If UCase$(Left$(rdata, 6)) = "/SMSG " Then
    rdata = Right$(rdata, Len(rdata) - 6)
    Call LogGM(UserList(UserIndex).Name, "Mensaje de sistema:" & rdata, False)
    Call SendData(ToAll, 0, 0, "!!" & rdata & ENDC)
    
    Exit Sub
End If

'Crear criatura, toma directamente el indice
If UCase$(Left$(rdata, 5)) = "/ACC " Then
Dim Cantidad As Integer
Dim npc As Integer

    rdata = Right$(rdata, Len(rdata) - 5)
    npc = ReadField(1, rdata, 32)
    
    If ReadField(2, rdata, 32) = "" Then
        Cantidad = 1
    Else
        Cantidad = ReadField(2, rdata, 32)
    End If
    
    For i = 1 To Cantidad
        Call SpawnNpc(val(npc), UserList(UserIndex).Pos, True, False)
    Next i
    
   Exit Sub
End If

'Crear criatura con respawn, toma directamente el indice
If UCase$(Left$(rdata, 6)) = "/RACC " Then
   rdata = Right$(rdata, Len(rdata) - 6)
   Call SpawnNpc(val(rdata), UserList(UserIndex).Pos, True, True)
   Exit Sub
End If

'Comando para depurar la navegacion
If UCase$(rdata) = "/NAVE" Then
    If UserList(UserIndex).flags.Navegando = 1 Then
        UserList(UserIndex).flags.Navegando = 0
    Else
        UserList(UserIndex).flags.Navegando = 1
    End If
    Exit Sub
End If

'CONDENA
If UCase$(Left$(rdata, 7)) = "/CONDEN" Then
    rdata = Right$(rdata, Len(rdata) - 8)
    tindex = NameIndex(rdata)
    If tindex > 0 Then Call VolverCriminal(tindex)
    Exit Sub
End If

'MODIFICA CARACTER
If UCase$(Left$(rdata, 5)) = "/MOD " Then

    'Dim ElNombre As String

    ElNombre = UCase$(UserList(UserIndex).Name)
    
    If ElNombre <> "MANWE" And _
    ElNombre <> "VARDA" And _
    ElNombre <> "MELIAN" And _
    ElNombre <> "OSSE" And _
    ElNombre <> "MANDOS" And _
    ElNombre <> "LORIEN" Then
        Exit Sub
    End If

    Call LogGM(UserList(UserIndex).Name, rdata, False)
    rdata = Right$(rdata, Len(rdata) - 5)
    tindex = NameIndex(ReadField(1, rdata, 32))
    Arg1 = ReadField(2, rdata, 32)
    Arg2 = ReadField(3, rdata, 32)
    Arg3 = ReadField(4, rdata, 32)
    Arg4 = ReadField(5, rdata, 32)
    If tindex <= 0 Then
        Call SendData(ToIndex, UserIndex, 0, "||Usuario offline." & FONTTYPE_INFO)
        Exit Sub
    End If
    
    Select Case UCase$(Arg1)
    
        Case "ORO"
            If val(Arg2) < 95001 Then
                UserList(tindex).Stats.GLD = val(Arg2)
                Call SendUserStatsBox(tindex)
            Else
                Call SendData(ToIndex, UserIndex, 0, "||No esta permitido utilizar valores mayores a 95000. Su comando ha quedado en los logs del juego." & FONTTYPE_INFO)
                Exit Sub
            End If
        Case "EXP"
            If val(Arg2) < 9995001 Then
                If UserList(tindex).Stats.Exp + val(Arg2) > _
                   UserList(tindex).Stats.ELU Then
                   Dim resto
                   resto = val(Arg2) - UserList(tindex).Stats.ELU
                   UserList(tindex).Stats.Exp = UserList(tindex).Stats.Exp + UserList(tindex).Stats.ELU
                   Call CheckUserLevel(tindex)
                   UserList(tindex).Stats.Exp = UserList(tindex).Stats.Exp + resto
                Else
                   UserList(tindex).Stats.Exp = val(Arg2)
                End If
                Call SendUserStatsBox(tindex)
            Else
                Call SendData(ToIndex, UserIndex, 0, "||No esta permitido utilizar valores mayores a 5000. Su comando ha quedado en los logs del juego." & FONTTYPE_INFO)
                Exit Sub
            End If
   
       
        Case "BODY"
            Call ChangeUserChar(ToMap, 0, UserList(tindex).Pos.Map, tindex, val(Arg2), UserList(tindex).Char.Head, UserList(tindex).Char.Heading, UserList(UserIndex).Char.WeaponAnim, UserList(UserIndex).Char.ShieldAnim, UserList(UserIndex).Char.CascoAnim)
            Exit Sub
        Case "HEAD"
            Call ChangeUserChar(ToMap, 0, UserList(tindex).Pos.Map, tindex, UserList(tindex).Char.Body, val(Arg2), UserList(tindex).Char.Heading, UserList(UserIndex).Char.WeaponAnim, UserList(UserIndex).Char.ShieldAnim, UserList(UserIndex).Char.CascoAnim)
            Exit Sub
        Case "CRI"
            UserList(tindex).Faccion.CriminalesMatados = val(Arg2)
            Exit Sub
        Case "CIU"
            UserList(tindex).Faccion.CiudadanosMatados = val(Arg2)
            Exit Sub
        Case "LEVEL"
            UserList(tindex).Stats.ELV = val(Arg2)
            Exit Sub
        Case Else
            Call SendData(ToIndex, UserIndex, 0, "||Comando no permitido." & FONTTYPE_INFO)
            Exit Sub
    End Select

    Exit Sub
End If


If UCase$(Left$(rdata, 9)) = "/DOBACKUP" Then
    Call DoBackUp
    Exit Sub
End If

If UCase$(Left$(rdata, 7)) = "/GRABAR" Then
    Call GuardarUsuarios
    Exit Sub
End If

If UCase$(Left$(rdata, 11)) = "/BORRAR SOS" Then
    Call Ayuda.Reset
    Exit Sub
End If

If UCase$(Left$(rdata, 9)) = "/SHOW INT" Then
    Call frmMain.mnuMostrar_Click
    Exit Sub
End If

If UCase$(rdata) = "/LLUVIA" Then
    Lloviendo = Not Lloviendo
    Call LogGM(UserList(UserIndex).Name, "/LLUVIA", False)
    Call SendData(ToAll, 0, 0, "LLU" & MapInfo(UserList(UserIndex).Pos.Map).Zona)
    Exit Sub
End If

Exit Sub

errorhandler:
 Call LogError("HandleData. CadOri:" & CadenaOriginal & " Nom:" & UserList(UserIndex).Name & "UI:" & UserIndex & " N: " & Err.number & " D: " & Err.Description)
 Call Cerrar_Usuario(UserIndex)

End Sub

Sub ReloadSokcet()

On Error GoTo errhandler

    frmMain.Socket1.Cleanup
    Call ConfigListeningSocket(frmMain.Socket1, Puerto)


Exit Sub
errhandler:
    Call LogError("Error en CheckSocketState," & Err.Description)

End Sub



Public Sub EventoSockAccept(SockID As Long)
#If UsarAPI Then
'==========================================================
'USO DE LA API DE WINSOCK
'========================

'Call LogApiSock("EventoSockAccept")

If DebugSocket Then frmDebugSocket.Text1.Text = frmDebugSocket.Text1.Text & "Pedido de conexion SocketID:" & SockID & vbCrLf

'On Error Resume Next
    
    Dim NewIndex As Integer
    Dim Ret As Long
    Dim Tam As Long, sa As sockaddr
    Dim NuevoSock As Long
    Dim i As Long
    
    If DebugSocket Then frmDebugSocket.Text1.Text = frmDebugSocket.Text1.Text & "NextOpenUser" & vbCrLf
    
    NewIndex = NextOpenUser ' Nuevo indice
    If DebugSocket Then frmDebugSocket.Text1.Text = frmDebugSocket.Text1.Text & "UserIndex asignado " & NewIndex & vbCrLf
    
    If NewIndex <= MaxUsers Then
        If DebugSocket Then frmDebugSocket.Text1.Text = frmDebugSocket.Text1.Text & "Cargando Socket " & NewIndex & vbCrLf
        '=============================================
        'SockID es en este caso es el socket de escucha,
        'a diferencia de socketwrench que es el nuevo
        'socket de la nueva conn
        
        Tam = sockaddr_size
        
        Ret = accept(SockID, sa, Tam)
        If Ret = INVALID_SOCKET Then
            Call LogCriticEvent("Error en Accept() API")
            Exit Sub
        End If
        NuevoSock = Ret
        
        UserList(NewIndex).ip = GetAscIP(sa.sin_addr)
        
        'Busca si esta banneada la ip
        For i = 1 To BanIps.Count
            If BanIps.Item(i) = UserList(NewIndex).ip Then
                Call apiclosesocket(NuevoSock)
                Exit Sub
            End If
        Next i
        
        Call LogApiSock("EventoSockAccept NewIndex: " & NewIndex & " NuevoSock: " & NuevoSock & " IP: " & UserList(NewIndex).ip)
        '=============================================
        If aDos.MaxConexiones(UserList(NewIndex).ip) Then
            UserList(NewIndex).ConnID = -1
            If DebugSocket Then frmDebugSocket.Text1.Text = frmDebugSocket.Text1.Text & "User slot reseteado " & NewIndex & vbCrLf
            If DebugSocket Then frmDebugSocket.Text1.Text = frmDebugSocket.Text1.Text & "Socket unloaded" & NewIndex & vbCrLf
            'Call LogCriticEvent(UserList(NewIndex).ip & " intento crear mas de 3 conexiones.")
            Call aDos.RestarConexion(UserList(NewIndex).ip)
            Call apiclosesocket(NuevoSock)
            'Exit Sub
        End If
        
        UserList(NewIndex).ConnID = NuevoSock
        Set UserList(NewIndex).CommandsBuffer = New CColaArray

        If DebugSocket Then frmDebugSocket.Text1.Text = frmDebugSocket.Text1.Text & UserList(NewIndex).ip & " logged." & vbCrLf
    Else
        Call LogCriticEvent("No acepte conexion porque no tenia slots")
    End If
    
#End If
End Sub

Public Sub EventoSockRead(Slot As Integer, ByRef datos As String)
#If UsarAPI Then

Dim T() As String
Dim LoopC As Long

UserList(Slot).RDBuffer = UserList(Slot).RDBuffer & datos

If InStr(1, UserList(Slot).RDBuffer, Chr(2)) > 0 Then
    UserList(Slot).RDBuffer = "CLIENTEVIEJO" & ENDC
    Debug.Print "CLIENTEVIEJO"
End If

T = Split(UserList(Slot).RDBuffer, ENDC)
If UBound(T) > 0 Then
    UserList(Slot).RDBuffer = T(UBound(T))
    
    For LoopC = 0 To UBound(T) - 1
        '%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%
        '%%% SI ESTA OPCION SE ACTIVA SOLUCIONA %%%
        '%%% EL PROBLEMA DEL SPEEDHACK          %%%
        '%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%
        If ClientsCommandsQueue = 1 Then
            If T(LoopC) <> "" Then If Not UserList(Slot).CommandsBuffer.Push(T(LoopC)) Then Call Cerrar_Usuario(Slot)
        
        Else ' SH tiebe efecto
              If UserList(Slot).ConnID <> -1 Then
                Call HandleData(Slot, T(LoopC))
              Else
                Exit Sub
              End If
        End If
    Next LoopC
End If

#End If
End Sub

Public Sub EventoSockClose(Slot As Integer)
#If UsarAPI Then
    If UserList(Slot).flags.UserLogged Then
        Call Cerrar_Usuario(Slot)
    Else
        Call CloseSocket(Slot)
    End If
#End If
End Sub

